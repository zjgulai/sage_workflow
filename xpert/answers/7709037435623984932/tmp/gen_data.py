#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 双12欧洲线8票出口报关申报资料生成器
任务：7709037435623984932 关务与贸易合规工作流 > 生成海关申报资料（wave05-T4）
场景：双12大促欧洲线补货批次8票——7票海运LCL上海港→汉堡/鹿特丹 +
      1票中欧班列40HQ义乌→杜伊斯堡；德国5票进口商=EU GmbH、荷兰3票=EU B.V.；
      FOB Shanghai、EUR结算；生成基准日2025-12-04，船期2025-12-08~12-16。
考点：一票一报（8票各一套单证）；两进口商EORI分口径；发票/箱单/报关单
      三单一致——SH-EU-125发票底稿SW-01误录175件(实装150)差异+245.75EUR，
      按DT-08以装箱实装为准申报并标注发票更正重出。
与参考题差异：参考7705057040905981750=美线单票40HQ、7705057676518215443=欧线
      单票LCL德国；本题=欧洲线8票分报+DE/NL双主体EORI+三单一致差异处理。
生成：
  attachments/附件01_双12欧洲线出货批次总单.xlsx（8票总单+柜型航线）
  attachments/附件02_分票装箱明细.xlsx（35行分票明细+SKU参数）
  attachments/附件03_商品申报要素库.xlsx（14 SKU要素+EC证件代码表）
  attachments/附件04_欧盟申报规则与单证要求.xlsx（DT-01~10+单证套装）
  attachments/附件05_渠道口岸进口商与发票底稿.xlsx（EORI/VAT+8票发票底稿）
  deliverables/双12欧洲线8票出口报关申报资料包.xlsx（7表）
  tmp/stats.json
关键数字：8票/14SKU/35行；10,506件/230箱/净重5,430.7kg/毛重5,614.7kg/
  51.59m³/EUR 46,549.93；DE 5票6,506件/156箱/32,682.93；NL 3票4,000件/74箱/13,867.00。
"""
import json, os, sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

# ============ SKU 要素库（14） ============
# (sku, 商品名称, 类目, HS8, 申报品名, 规格型号, 材质, 用途, EC证, 件/箱, 单件净重kg, 单件体积m³, 采购成本USD)
SKUS = {
 'NB-DB02':   ('纸尿裤夜用NB+','纸尿裤','9619.00.11','纸尿裤','BLOOMBABAY NB-DB02 夜用型38片装','无纺布+SAP+PE膜','婴儿夜用排泄','EC01',50,1.0,0.005,3.80),
 'FW-80':     ('婴儿湿巾80抽','护理','3401.19.90','清洁湿巾','BLOOMBABAY FW-80 清洁型80抽×6包','无纺布+清洁表面活性剂','婴儿肌肤清洁','EC09',100,0.35,0.002,1.10),
 'BF-250':    ('防胀气奶瓶250ml','喂养','3924.10.00','塑料制婴儿喂养瓶','BLOOMBABAY BF-250 250ml PP材质','PP塑料','婴儿喂奶','EC03',50,0.3,0.001,2.80),
 'SC-250':    ('吸管杯250ml','喂养','3924.10.00','塑料制学饮杯','BLOOMBABAY SC-250 250ml防漏','PP+硅胶吸管','婴幼儿学饮','EC03',50,0.3,0.002,3.20),
 'BS-300':    ('二类婴儿洗发沐浴','洗护','3401.30.00','盥洗用制剂','BLOOMBABAY BS-300 洗发沐浴二合一500ml','表面活性剂+保湿剂','婴儿洗护','EC02',80,0.4,0.002,2.20),
 'CM-50':     ('护臀膏50ml','洗护','3304.99.00','护肤品','BLOOMBABAY CM-50 护臀膏50ml软管','氧化锌+凡士林','尿布区皮肤护理','EC02',50,0.15,0.001,1.60),
 'SW-01':     ('防惊跳睡袋','服饰','6209.20.00','棉制婴儿服装','BLOOMBABAY SW-01 分腿连体睡袋','100%棉','婴儿睡眠防惊跳','EC01',25,0.5,0.008,7.80),
 'CM-Winter': ('加厚连体睡衣NB','服饰','6209.20.00','棉制婴儿服装','BLOOMBABAY CM-Winter 加厚连体NB码','100%棉','婴儿冬季睡衣','EC01',25,0.4,0.006,5.20),
 'TK-Xmas':   ('圣诞主题积木','玩具','9503.00.40','积木玩具','BLOOMBABAY TK-Xmas 圣诞主题120pcs','ABS塑料','婴幼儿益智拼搭','EC05',25,0.9,0.012,8.90),
 'BS-4P':     ('婴儿床品四件套','床品','6302.21.90','棉制床上用织物制品成套','BLOOMBABAY BS-4P 床单+被套+枕套×2','100%棉','婴儿床上用品','EC01',15,1.1,0.020,11.00),
 'PT-03':     ('恒温水壶1.5L','电器','8516.79.90','电热饮水器具','BLOOMBABAY PT-03 1.5L恒温水壶','不锈钢内胆+PP外壳','婴儿饮水恒温45-55℃','EC04',20,1.1,0.010,8.40),
 'TP-02':     ('婴儿体温计额温枪','健康','9025.19.90','红外测温仪','BLOOMBABAY TP-02 红外额温枪','红外温度传感器','婴幼儿体温监测(MDR IIa)','EC08',25,0.3,0.002,7.20),
 'CS-200':    ('提篮式安全座椅','出行','9401.80.90','汽车用儿童安全座椅','BLOOMBABAY CS-200 提篮式ECE R44','PP+涤纶+铝合金','车载婴幼儿约束','EC07',4,5.2,0.280,58.00),
 'MP-60':     ('隔尿垫防水床笠','床品','6307.90.90','纺织制护理垫','BLOOMBABAY MP-60 60×80cm','涤纶面料+TPU膜','防尿防水床笠','EC01',50,0.5,0.006,2.80),
}
EUCERT_NAME = {
 'EC01':'纺织品/家纺（REACH SVHC+纺织标签+GPSR）',
 'EC02':'化妆品（EU Reg 1223/2009+CPNP+PIF）',
 'EC03':'食品接触材料（EU Reg 10/2011+GPSR）',
 'EC04':'电器（CE LVD 2014/35+EMC 2014/30+WEEE+ErP）',
 'EC05':'玩具（CE EN71-1/2/3+GPSR 2023/988）',
 'EC06':'寝具/出行（CE EN16890/EN1888+GPSR）',
 'EC07':'汽车用儿童约束（ECE R44/R129+ECE R17）',
 'EC08':'医疗器械（MDR 2017/745 Class IIa CE）',
 'EC09':'清洁剂（EU Detergents Reg 648/2004+纺织标签）',
}
EUR = {k: round(v[11]*1.26, 2) for k, v in SKUS.items()}   # FOB单价EUR=成本USD×1.26

# ============ 进口商主体 ============
ENT = {
 'DE': ('棉朵BloomBaby EU GmbH','德国慕尼黑','DE298765432109','DE298765432','DOO-EU-DE-2512-01'),
 'NL': ('棉朵BloomBaby EU B.V.','荷兰阿姆斯特丹','NL857756482B01','NL857756482B01','DOO-EU-NL-2512-02'),
}
# ============ 8票批次 ============
# (票号, 目的国代码, 航线/口岸, 运输, 渠道, 船期, 报关单预留号, 发票号, [(sku,qty)])
SHIPS = [
 ('SH-EU-121','DE','上海港→汉堡','海运LCL','Amazon FBA DE','2025-12-08','EX20251205-121','BB-EU-INV-2025-121',
  [('NB-DB02',600),('FW-80',1000),('BF-250',400),('SC-250',300),('MP-60',400)]),
 ('SH-EU-122','DE','上海港→汉堡','海运LCL','Amazon FBA DE','2025-12-09','EX20251205-122','BB-EU-INV-2025-122',
  [('BS-300',800),('CM-50',500),('SW-01',250)]),
 ('SH-EU-123','DE','上海港→汉堡','海运LCL','德国自营海外仓(杜塞尔多夫)','2025-12-09','EX20251205-123','BB-EU-INV-2025-123',
  [('CM-Winter',200),('TK-Xmas',200),('BS-4P',150),('TP-02',100)]),
 ('SH-EU-124','NL','上海港→鹿特丹','海运LCL','bol.com NL仓','2025-12-10','EX20251205-124','BB-EU-INV-2025-124',
  [('NB-DB02',400),('FW-80',600),('BF-250',200),('BS-300',400)]),
 ('SH-EU-125','NL','上海港→鹿特丹','海运LCL','NL第三方海外仓(鹿特丹)','2025-12-11','EX20251205-125','BB-EU-INV-2025-125',
  [('SW-01',150),('CM-Winter',150),('MP-60',300),('PT-03',100)]),
 ('SH-EU-126','DE','义乌站→杜伊斯堡','中欧班列40HQ','Amazon FBA DE','2025-12-12','EX20251205-126','BB-EU-INV-2025-126',
  [('NB-DB02',500),('CS-200',24),('BS-4P',75),('PT-03',140),('TP-02',125)]),
 ('SH-EU-127','NL','上海港→鹿特丹','海运LCL','bol.com NL仓','2025-12-15','EX20251205-127','BB-EU-INV-2025-127',
  [('FW-80',800),('SC-250',250),('CM-50',300),('TK-Xmas',100),('MP-60',250)]),
 ('SH-EU-128','DE','上海港→汉堡','海运LCL','德国自营海外仓(杜塞尔多夫)','2025-12-16','EX20251205-128','BB-EU-INV-2025-128',
  [('BS-300',480),('TP-02',75),('CS-200',12),('SW-01',100),('CM-Winter',75)]),
]
# 发票底稿差异（仅SH-EU-125：SW-01误录175件，底稿件数/金额偏离实装）
INV_DIFF = {'SH-EU-125': {'sku':'SW-01','draft_qty_line':175,'note':'SW-01底稿误录175件（实装150件，差25件）'}}

# ============ 计算 ============
lines = []          # 分票明细行
tick_sum = {}       # 票号 -> dict
for (tk, cc, route, mode, chan, sail, decl_no, inv_no, lns) in SHIPS:
    t = {'cc':cc,'route':route,'mode':mode,'chan':chan,'sail':sail,'decl':decl_no,'inv':inv_no,
         'qty':0,'cart':0,'net':0.0,'cbm':0.0,'eur':0.0,'lines':[]}
    for (sku, qty) in lns:
        s = SKUS[sku]
        upc, nw, vol = s[8], s[9], s[10]
        assert qty % upc == 0, (tk, sku, qty, upc)
        eur = EUR[sku]
        cart = qty//upc; net = round(qty*nw,2); cbm = round(qty*vol,3); tot = round(eur*qty,2)
        row = dict(tk=tk, sku=sku, qty=qty, upc=upc, cart=cart, nw=nw, net=net,
                   vol=vol, cbm=cbm, eur=eur, tot=tot)
        lines.append(row); t['lines'].append(row)
        t['qty']+=qty; t['cart']+=cart; t['net']=round(t['net']+net,2)
        t['cbm']=round(t['cbm']+cbm,3); t['eur']=round(t['eur']+tot,2)
    t['gross'] = round(t['net'] + t['cart']*0.8, 1)
    tick_sum[tk] = t

TOT = dict(qty=sum(t['qty'] for t in tick_sum.values()),
           cart=sum(t['cart'] for t in tick_sum.values()),
           net=round(sum(t['net'] for t in tick_sum.values()),1),
           cbm=round(sum(t['cbm'] for t in tick_sum.values()),2),
           eur=round(sum(t['eur'] for t in tick_sum.values()),2))
TOT['gross'] = round(TOT['net'] + TOT['cart']*0.8, 1)
DE = dict(qty=sum(t['qty'] for t in tick_sum.values() if t['cc']=='DE'),
          cart=sum(t['cart'] for t in tick_sum.values() if t['cc']=='DE'),
          eur=round(sum(t['eur'] for t in tick_sum.values() if t['cc']=='DE'),2))
NL = dict(qty=sum(t['qty'] for t in tick_sum.values() if t['cc']=='NL'),
          cart=sum(t['cart'] for t in tick_sum.values() if t['cc']=='NL'),
          eur=round(sum(t['eur'] for t in tick_sum.values() if t['cc']=='NL'),2))
# 发票底稿
inv_draft = {}
for (tk, cc, *_ ) in [(s[0], s[1]) for s in SHIPS]:
    pass
for s in SHIPS:
    tk, cc = s[0], s[1]
    t = tick_sum[tk]
    if tk in INV_DIFF:
        d = INV_DIFF[tk]
        delta_qty = d['draft_qty_line'] - dict((r['sku'], r['qty']) for r in t['lines'])[d['sku']]
        inv_draft[tk] = dict(qty=t['qty']+delta_qty, amt=round(t['eur']+delta_qty*EUR[d['sku']],2), note=d['note'])
    else:
        inv_draft[tk] = dict(qty=t['qty'], amt=t['eur'], note='')

print('lines:', len(lines), 'qty:', TOT['qty'], 'cart:', TOT['cart'],
      'net:', TOT['net'], 'gross:', TOT['gross'], 'cbm:', TOT['cbm'], 'eur:', TOT['eur'])
print('DE:', DE, 'NL:', NL)
print('SH-EU-125 draft:', inv_draft['SH-EU-125'])
assert len(lines) == 35
assert (TOT['qty'], TOT['cart'], TOT['net'], TOT['gross'], TOT['cbm'], TOT['eur']) == (10506, 230, 5430.7, 5614.7, 51.59, 46549.93)
assert (DE['qty'], DE['cart'], DE['eur']) == (6506, 156, 32682.93)
assert (NL['qty'], NL['cart'], NL['eur']) == (4000, 74, 13867.0)
assert inv_draft['SH-EU-125']['qty'] == 725 and inv_draft['SH-EU-125']['amt'] == 4819.75
PV = {k: tick_sum[k]['eur'] for k in tick_sum}
assert PV == {'SH-EU-121':8297.0,'SH-EU-122':5683.5,'SH-EU-123':6538.0,'SH-EU-124':4564.0,
              'SH-EU-125':4574.0,'SH-EU-126':7803.37,'SH-EU-127':4729.0,'SH-EU-128':4361.06}

CC_NAME = {'DE':'德国','NL':'荷兰'}
SPECIAL = {
 'TP-02':  'II类医疗器械→欧盟MDR 2017/745 Class IIa CE（DT-09）',
 'CS-200': '车用儿童约束座椅→ECE R44/R129（DT-09）',
 'TK-Xmas':'圣诞季品正常申报不简化要素（DT-09）',
 'SW-01':  '冬季睡袋季节品正常申报（DT-09）',
 'CM-Winter':'冬装季节品正常申报（DT-09）',
 'FW-80':  '湿巾按EU Detergents 648/2004清洁剂口径（DT-06）',
}
DOC_TYPES = ['报关单(出口货物报关单)','商业发票','装箱单','销售合同/订单确认','原产地声明(非优惠)','欧盟监管证书/DoC']

# ============ 附件01 批次总单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '批次总单'
write_title(ws, '棉朵BloomBaby · 双12欧洲线出货批次总单（8票，生成基准日2025-12-04，FOB Shanghai，EUR结算）', 14)
ws.append(['票号','最终目的国','航线/目的港','运输方式','渠道','进口商主体','船期','报关单预留号','发票号','数量(件)','箱数','毛重(kg)','体积(m³)','FOB货值(EUR)'])
style_header(ws, 2, 14)
for s in SHIPS:
    tk, cc = s[0], s[1]; t = tick_sum[tk]
    ws.append([tk, CC_NAME[cc], t['route'], t['mode'], t['chan'], ENT[cc][0], t['sail'],
               t['decl'], t['inv'], t['qty'], t['cart'], t['gross'], t['cbm'], t['eur']])
ws.append(['合计-德国5票','德国','汉堡/杜伊斯堡','—','—',ENT['DE'][0],'—','—','—',DE['qty'],DE['cart'],'—','—',DE['eur']])
ws.append(['合计-荷兰3票','荷兰','鹿特丹','—','—',ENT['NL'][0],'—','—','—',NL['qty'],NL['cart'],'—','—',NL['eur']])
ws.append(['全8票合计','—','—','—','—','—','—','—','—',TOT['qty'],TOT['cart'],TOT['gross'],TOT['cbm'],TOT['eur']])
autowidth(ws, [11,11,16,13,26,24,11,16,20,10,8,11,10,14]); wrap_all(ws)
ws.append([]); ws.append(['口径','①一票一报：每票独立报关单+独立单证套装；②毛重=净重+箱数×0.8kg纸箱，净重见附件02分票明细；③体积按SKU参数直算未含纸箱间隙；④FOB货值(EUR)=发票FOB价合计；⑤德国5票进口商=EU GmbH、荷兰3票=EU B.V.，EORI见附件05。'])
ws2 = wb.create_sheet('柜型与航线')
ws2.append(['项目','内容','说明']); style_header(ws2, 1, 3)
for r in [
 ['海运LCL','上海港→汉堡(德国)/鹿特丹(荷兰)','7票：SH-EU-121/122/123/124/125/127/128'],
 ['中欧班列40HQ','义乌站→杜伊斯堡(德国)','1票：SH-EU-126（铁路整箱40HQ）'],
 ['贸易术语','FOB Shanghai','运费保险由买方承担；申报单价=发票FOB价(EUR)'],
 ['报关口岸','上海海关(海运7票)/义乌海关(铁路1票)','一般贸易出口，单一窗口申报'],
 ['币制','EUR','申报价值=FOB货值(EUR)'],
 ['原产国/货源地','中国/浙江杭州','全部SKU杭州仓集货'],
]:
    ws2.append(r)
autowidth(ws2, [16,44,50]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件01_双12欧洲线出货批次总单.xlsx'))

# ============ 附件02 分票装箱明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分票装箱明细'
write_title(ws, '棉朵BloomBaby · 双12欧洲线分票装箱明细（8票×35行，装箱实装口径）', 13)
ws.append(['票号','SKU编码','商品名称','数量(件)','件/箱','箱数','单件净重(kg)','净重合计(kg)','单件体积(m³)','体积合计(m³)','FOB单价(EUR)','FOB货值(EUR)','最终目的国'])
style_header(ws, 2, 13)
for s in SHIPS:
    tk, cc = s[0], s[1]
    for r in tick_sum[tk]['lines']:
        ws.append([tk, r['sku'], SKUS[r['sku']][0], r['qty'], r['upc'], r['cart'], r['nw'],
                   r['net'], r['vol'], r['cbm'], r['eur'], r['tot'], CC_NAME[cc]])
    t = tick_sum[tk]
    ws.append([tk+'小计','—','—',t['qty'],'—',t['cart'],'—',t['net'],'—',t['cbm'],'—',t['eur'],CC_NAME[cc]])
ws.append(['全8票合计','—','—',TOT['qty'],'—',TOT['cart'],'—',TOT['net'],'—',TOT['cbm'],'—',TOT['eur'],'—'])
autowidth(ws, [13,11,18,10,8,8,12,12,12,12,12,13,11]); wrap_all(ws)
ws.append([]); ws.append(['口径','①数量=件（可售单位），箱数=数量÷件/箱全部整除；②本表为装箱实装口径，是三单一致核对的基准；③FOB单价(EUR)=采购成本(USD)×1.26（1.4加价×USD→EUR折算0.90），总价=单价×数量；④SH-EU-125实装SW-01为150件（发票底稿误录175件见附件05）。'])
ws2 = wb.create_sheet('SKU参数表')
ws2.append(['SKU编码','商品名称','件/箱','单件净重(kg)','单件体积(m³)','采购成本(USD)','FOB单价(EUR)']); style_header(ws2, 1, 7)
for k, s in SKUS.items():
    ws2.append([k, s[0], s[8], s[9], s[10], s[11], EUR[k]])
autowidth(ws2, [11,20,8,13,13,13,13]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径','FOB单价(EUR)=采购成本(USD)×1.26，保留2位小数。'])
wb.save(os.path.join(ATT, '附件02_分票装箱明细.xlsx'))

# ============ 附件03 要素库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '申报要素库'
write_title(ws, '棉朵BloomBaby · 商品欧盟申报要素库（14 SKU，2025-12版）', 8)
ws.append(['SKU编码','商品名称','HS编码(8位)','申报品名','规格型号','材质','用途','欧盟监管证件代码'])
style_header(ws, 2, 8)
for k, s in SKUS.items():
    ws.append([k, s[0], s[2], s[3], s[4], s[5], s[6], s[7]])
autowidth(ws, [11,18,13,24,42,24,26,16]); wrap_all(ws)
ws.append([]); ws.append(['口径','①申报品名=海关归类规范品名（非营销名）；②规格型号=BLOOMBABAY+SKU编码+关键规格；③HS编码为8位税号，欧盟进口申报按CN8+TARIC细分（提示见附件05）；④证件代码见代码表；⑤原产国=中国、境内货源地=浙江杭州。'])
ws2 = wb.create_sheet('欧盟证件代码表')
ws2.append(['证件代码','证件名称','适用说明']); style_header(ws2, 1, 3)
for k in sorted(EUCERT_NAME):
    skl = [sk for sk, s in SKUS.items() if s[7] == k]
    ws2.append([k, EUCERT_NAME[k], ('适用SKU：'+'、'.join(skl)) if skl else '本批无SKU'])
autowidth(ws2, [10,56,44]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件03_商品申报要素库.xlsx'))

# ============ 附件04 申报规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '申报规则'
write_title(ws, '棉朵BloomBaby · 欧盟出口报关申报资料生成规则（DT-01~10，2025-12分票版）', 2)
ws.append(['规则编号','规则内容']); style_header(ws, 2, 2)
RULES = [
 ('DT-01','一票一报与要素：每张运单（票）独立出具一套报关申报资料；报关单商品行必备要素=票号、HS编码(8位，附TARIC提示)、申报品名、规格型号、材质、用途、成交数量、成交单位(件)、币制(EUR)、单价、总价、原产国(中国)、最终目的国、境内货源地(浙江杭州)、欧盟监管证件代码。'),
 ('DT-02','申报品名与规格型号：申报品名用海关归类规范品名，不得用营销名；规格型号格式=品牌(BLOOMBABAY)+SKU编码+关键规格。'),
 ('DT-03','单价口径：FOB术语直接采用商业发票FOB单价(EUR)=采购成本(USD)×1.26；折扣须在发票价内体现；申报单价不得低于实际成交价格。'),
 ('DT-04','原产国与原产地声明：全部SKU原产国=中国、境内货源地=浙江杭州；中欧无FTA，不适用EUR.1/FORM A优惠原产地证，每票须出具非优惠原产地声明供欧盟进口申报。'),
 ('DT-05','进口商与EORI：最终目的国=德国的票→进口商=棉朵BloomBaby EU GmbH（EORI DE298765432109、VAT DE298765432）；最终目的国=荷兰的票→棉朵BloomBaby EU B.V.（EORI NL857756482B01、VAT NL857756482B01）；不得8票同填一个主体；合同按主体分DOO-EU-DE-2512-01/DOO-EU-NL-2512-02。'),
 ('DT-06','欧盟监管证件匹配：按附件03证件代码逐SKU匹配——纺织家纺EC01、化妆品EC02(EU Reg 1223/2009+CPNP)、食品接触EC03(EU Reg 10/2011)、电器EC04(CE LVD/EMC+WEEE+ErP)、玩具EC05(CE EN71+GPSR)、寝具出行EC06、安全座椅EC07(ECE R44/R129)、医疗器械EC08(MDR IIa CE)、清洁剂EC09(EU Detergents 648/2004)；证书为欧盟口径，中国CCC不直接替代CE。'),
 ('DT-07','随附单证套装：每票一套——报关单+商业发票(EUR)+装箱单+销售合同+原产地声明(非优惠)+欧盟监管证书/DoC；单证间品名/数量/金额必须一致；发票差异未更正前该票不得申报。'),
 ('DT-08','三单一致性：报关单商品行=装箱单实装口径；发票品名/数量/金额与申报一致；发票底稿与装箱实装不一致时，以装箱实装为申报口径并更正发票后重出；毛重=净重+纸箱(0.8kg/箱)；体积按SKU参数直算；箱数=数量÷件/箱。'),
 ('DT-09','特殊商品处理：医疗器械(TP-02→MDR IIa)、车用约束座椅(CS-200→ECE R44/R129)、季节品(TK-Xmas/SW-01/CM-Winter)均按正常申报不简化要素并标注监管属性；湿巾(FW-80)按EU Detergents清洁剂口径；本批无食品类SKU。'),
 ('DT-10','留痕与分票管理：资料包须含总览、分票要素明细、单证套装核对、证书匹配、三单一致性核对、特殊商品备注，每行可回溯至附件01~05；按船期2025-12-08~12-16倒排申报时限。'),
]
for r in RULES:
    ws.append(list(r))
autowidth(ws, [10,130]); wrap_all(ws)
ws2 = wb.create_sheet('单证套装清单')
ws2.append(['单证类型','每票份数','状态','备注']); style_header(ws2, 1, 4)
for r in [
 ['报关单(出口货物报关单)','1套','待生成','商品行=该票SKU行，见附件02分票明细'],
 ['商业发票','1份','已备/待更正','发票号BB-EU-INV-2025-121~128；SH-EU-125底稿差异待更正重出'],
 ['装箱单','1份','已备','与附件02分票明细一致'],
 ['销售合同/订单确认','1份','已备','德国票DOO-EU-DE-2512-01；荷兰票DOO-EU-NL-2512-02'],
 ['原产地声明(非优惠)','1份','已备','中国原产（中欧无FTA，不适用EUR.1）'],
 ['欧盟监管证书/DoC','按SKU归集','已备','CE证书/DoC+MDR(TP-02)+ECE R44(CS-200)；欧盟口径非CCC'],
]:
    ws2.append(r)
autowidth(ws2, [26,12,12,60]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件04_欧盟申报规则与单证要求.xlsx'))

# ============ 附件05 渠道/进口商/发票底稿 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道与进口商'
write_title(ws, '棉朵BloomBaby · 渠道口岸进口商信息（双12欧洲线 DE/NL）', 4)
ws.append(['项目','德国(DE)','荷兰(NL)','说明']); style_header(ws, 2, 4)
for r in [
 ['进口商/IOR',ENT['DE'][0]+'（'+ENT['DE'][1]+'）',ENT['NL'][0]+'（'+ENT['NL'][1]+'）','两个独立欧盟主体'],
 ['EORI号',ENT['DE'][2],ENT['NL'][2],'欧盟进口申报必填，按目的国对应主体'],
 ['VAT号',ENT['DE'][3],ENT['NL'][3],'进口增值税申报'],
 ['销售合同号',ENT['DE'][4],ENT['NL'][4],'按主体分两个合同'],
 ['适用票号','SH-EU-121/122/123/126/128','SH-EU-124/125/127','按附件01目的国对应'],
 ['目的港','汉堡(海运)/杜伊斯堡(铁路)','鹿特丹(海运)','—'],
 ['渠道','Amazon FBA DE+德国自营海外仓','bol.com NL仓+NL第三方海外仓','—'],
 ['TARIC提示','CN8+TARIC 10位细分','同左','HS8为归类基准，材质/用途供TARIC细分'],
]:
    ws.append(r)
autowidth(ws, [14,40,40,40]); wrap_all(ws)
ws.append([]); ws.append(['风险提示','TP-02额温枪为II类医疗器械→MDR IIa CE；CS-200安全座椅→ECE R44/R129；TK-Xmas/SW-01/CM-Winter季节品正常申报；FW-80湿巾按EU Detergents 648/2004清洁剂口径；本批无食品类SKU（另票申报）。'])
ws2 = wb.create_sheet('发票底稿')
write_title(ws2, '8票商业发票底稿（EUR，与装箱实装核对用）', 7)
ws2.append(['票号','发票号','币制','底稿件数(件)','底稿金额(EUR)','与装箱实装核对','底稿备注']); style_header(ws2, 2, 7)
for s in SHIPS:
    tk = s[0]; t = tick_sum[tk]; d = inv_draft[tk]
    chk = '一致' if (d['qty']==t['qty'] and d['amt']==t['eur']) else '不一致→待更正'
    ws2.append([tk, t['inv'], 'EUR', d['qty'], d['amt'], chk, d['note']])
autowidth(ws2, [11,22,8,13,14,16,44]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径','底稿件数/金额为财务发票底稿汇总；与附件02装箱实装核对不一致的票按DT-08以装箱实装为申报口径并更正发票后重出。'])
ws3 = wb.create_sheet('口岸与目的国要素')
ws3.append(['要素','内容','说明']); style_header(ws3, 1, 3)
for r in [
 ['海运口岸','上海港→汉堡(DE)/鹿特丹(NL)','7票LCL'],
 ['铁路口岸','义乌站→杜伊斯堡(DE)','SH-EU-126 中欧班列40HQ'],
 ['欧盟申报编码','CN 8位+TARIC附加码','材质/用途供TARIC细分'],
 ['进口附加要求','GPSR(全部消费品)/REACH SVHC/WEEE(EC04电器)/包装法(德国LUCID、荷兰包装注册)','由证书与DoC覆盖'],
]:
    ws3.append(r)
autowidth(ws3, [16,60,40]); wrap_all(ws3)
wb.save(os.path.join(ATT, '附件05_渠道口岸进口商与发票底稿.xlsx'))

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '资料包总览'
write_title(w, '棉朵BloomBaby · 双12欧洲线8票出口报关申报资料包——资料包总览（基准日2025-12-04）', 12)
w.append(['票号','最终目的国','航线/目的港','运输','渠道','进口商/EORI','报关单预留号','数量(件)','箱数','毛重(kg)','体积(m³)','FOB货值(EUR)'])
style_header(w, 2, 12)
for s in SHIPS:
    tk, cc = s[0], s[1]; t = tick_sum[tk]
    w.append([tk, CC_NAME[cc], t['route'], t['mode'], t['chan'], f"{ENT[cc][0]} / {ENT[cc][2]}",
              t['decl'], t['qty'], t['cart'], t['gross'], t['cbm'], t['eur']])
w.append(['小计-德国5票','德国','—','—','—',ENT['DE'][0],'—',DE['qty'],DE['cart'],'—','—',DE['eur']])
w.append(['小计-荷兰3票','荷兰','—','—','—',ENT['NL'][0],'—',NL['qty'],NL['cart'],'—','—',NL['eur']])
w.append(['全8票合计','—','—','—','—','—','—',TOT['qty'],TOT['cart'],TOT['gross'],TOT['cbm'],TOT['eur']])
autowidth(w, [11,11,15,12,24,42,16,10,8,10,10,14]); wrap_all(w)
w.append([]); w.append(['口径','一票一报；毛重=净重+箱数×0.8kg；体积SKU参数直算；FOB货值=发票FOB价(EUR)；SH-EU-125申报口径=装箱实装700件/4,574.00（发票底稿差异更正）。'])

w = wbk.create_sheet('分票申报要素明细')
write_title(w, '分票报关单商品行申报要素明细（35行）', 16)
w.append(['票号','SKU编码','商品名称','HS编码(8位)','申报品名','规格型号','材质','用途','欧盟监管证件代码','数量(件)','成交单位','单价(EUR)','总价(EUR)','原产国','最终目的国','备注'])
style_header(w, 2, 16)
i = 0
for s in SHIPS:
    tk, cc = s[0], s[1]
    for r in tick_sum[tk]['lines']:
        i += 1
        sku = r['sku']; e = SKUS[sku]
        w.append([tk, sku, e[0], e[2], e[3], e[4], e[5], e[6], e[7], r['qty'], '件',
                  r['eur'], r['tot'], '中国', CC_NAME[cc], SPECIAL.get(sku, '')])
assert i == 35
w.append(['全8票合计','—','—','—','—','—','—','—','—',TOT['qty'],'件','—',TOT['eur'],'—','—',''])
autowidth(w, [11,10,16,12,22,36,20,24,14,9,9,10,11,8,11,36]); wrap_all(w)
w.append([]); w.append(['口径','要素引自附件03要素库；数量/单价/总价引自附件02装箱明细（实装口径）；备注列标注DT-09特殊商品与DT-06口径。'])

w = wbk.create_sheet('随附单证套装核对')
write_title(w, '8票×六类随附单证套装核对（DT-07）', 10)
w.append(['票号','报关单','商业发票','装箱单','销售合同','原产地声明(非优惠)','欧盟监管证书/DoC','套装结论','发票号','备注'])
style_header(w, 2, 10)
for s in SHIPS:
    tk, cc = s[0], s[1]; t = tick_sum[tk]
    inv_st = '待更正重出' if tk in INV_DIFF else '已备'
    concl = '发票更正后申报' if tk in INV_DIFF else '齐套可申报'
    note = '底稿SW-01 175件/4,819.75→更正为150件/4,574.00' if tk in INV_DIFF else ''
    w.append([tk, '待生成(35行要素已编)', inv_st, '已备(与附件02一致)', ENT[cc][4], '已备(中国原产)', '已备(见证书匹配表)', concl, t['inv'], note])
autowidth(w, [11,22,12,18,20,18,22,14,22,40]); wrap_all(w)
w.append([]); w.append(['结论','8票六类单证全部列入；SH-EU-125发票待更正重出（DT-08），其余7票发票已备；原产地声明均为非优惠口径（中欧无FTA）。'])

w = wbk.create_sheet('欧盟监管证书匹配')
write_title(w, '欧盟监管证书匹配表（DT-06，EC01~EC09→SKU→票）', 5)
w.append(['证件代码','证件名称','适用SKU','涉及票号','核对状态']); style_header(w, 2, 5)
cert_skus = {}
for sk, e in SKUS.items():
    cert_skus.setdefault(e[7], []).append(sk)
for k in sorted(cert_skus):
    skl = cert_skus[k]
    tks = [s[0] for s in SHIPS if any(sk in dict((r['sku'],1) for r in tick_sum[s[0]]['lines']) for sk in skl)]
    w.append([k, EUCERT_NAME[k], '、'.join(skl), '、'.join(tks), '已匹配'])
autowidth(w, [10,54,44,56,10]); wrap_all(w)
w.append([]); w.append(['口径','证书为欧盟CE/法规口径，中国CCC不直接替代CE；EC06本批无SKU；EC07覆盖SH-EU-126/128、EC08覆盖SH-EU-123/126/128、EC09覆盖SH-EU-121/124/127。'])

w = wbk.create_sheet('三单一致性核对')
write_title(w, '三单一致性核对（报关要素 vs 装箱明细 vs 发票底稿，DT-08）', 9)
w.append(['票号','申报件数=箱单件数','申报FOB=箱单货值','发票底稿件数','发票底稿金额(EUR)','差异','EORI/收货人核对','结论','处理'])
style_header(w, 2, 9)
for s in SHIPS:
    tk, cc = s[0], s[1]; t = tick_sum[tk]; d = inv_draft[tk]
    if tk in INV_DIFF:
        w.append([tk, f"{t['qty']}={t['qty']}", f"{t['eur']}={t['eur']}", d['qty'], d['amt'],
                  f"25件/+{round(d['amt']-t['eur'],2)}EUR", f"{ENT[cc][0]}/{ENT[cc][2]} 正确", '不一致',
                  '以装箱实装为准申报700件/4,574.00，发票更正后重出(DT-08)'])
    else:
        w.append([tk, f"{t['qty']}={t['qty']}", f"{t['eur']}={t['eur']}", d['qty'], d['amt'],
                  '0', f"{ENT[cc][0]}/{ENT[cc][2]} 正确", '一致', '无需处理'])
w.append(['全8票合计', f"{TOT['qty']}={TOT['qty']}", f"{TOT['eur']}={TOT['eur']}",
          sum(d['qty'] for d in inv_draft.values()), round(sum(d['amt'] for d in inv_draft.values()),2),
          '底稿合计含SH-EU-125差异', '8票EORI分主体正确', '申报口径=箱单口径', '1票更正'])
autowidth(w, [11,17,20,13,16,16,42,10,52]); wrap_all(w)
w.append([]); w.append(['核对项','另核：箱数230/净重5,430.7kg/毛重5,614.7kg/体积51.59m³ 申报=箱单全项一致；德国5票EORI=DE298765432109、荷兰3票=NL857756482B01。'])

w = wbk.create_sheet('特殊商品申报备注')
write_title(w, '特殊商品申报备注（DT-09/DT-06）', 5)
w.append(['SKU','商品','特殊属性','申报备注','涉及票号']); style_header(w, 2, 5)
for r in [
 ['TP-02','红外额温枪','II类医疗器械','MDR 2017/745 Class IIa CE已随附；备注标注监管属性','SH-EU-123/126/128'],
 ['CS-200','提篮式安全座椅','车用儿童约束','ECE R44/R129证书已随附','SH-EU-126/128'],
 ['TK-Xmas','圣诞主题积木','季节品','圣诞季品正常申报不简化要素','SH-EU-123/127'],
 ['SW-01','防惊跳睡袋','季节品','冬装季节品正常申报','SH-EU-122/125/128'],
 ['CM-Winter','加厚连体睡衣','季节品','冬装季节品正常申报','SH-EU-123/125/128'],
 ['FW-80','婴儿湿巾','清洁剂口径','按EU Detergents 648/2004(EC09)非化妆品口径','SH-EU-121/124/127'],
 ['—','食品类','—','本批8票无食品类SKU（另票申报）','—'],
]:
    w.append(r)
autowidth(w, [10,18,14,50,24]); wrap_all(w)

w = wbk.create_sheet('口径说明与发运计划')
write_title(w, '口径说明与分票发运计划（DT-10）', 2)
w.append(['项目','内容']); style_header(w, 2, 2)
for r in [
 ['申报口径','一票一报8套；要素14项；FOB EUR=成本USD×1.26；原产国中国/货源地浙江杭州；非优惠原产地声明'],
 ['主体口径','德国5票→EU GmbH(EORI DE298765432109)；荷兰3票→EU B.V.(EORI NL857756482B01)；合同分DE/NL两号'],
 ['三单口径','以装箱实装为申报基准；SH-EU-125发票底稿差异25件/+245.75EUR已识别，发票更正后重出'],
 ['发运倒排','12-05首批申报(SH-EU-121,船期12-08)；SH-EU-125发票更正须于12-10前完成(船期12-11)；末票SH-EU-128船期12-16'],
 ['单证流','报关行按预留号EX20251205-121~128逐票申报；申报后回执归档至批次总单'],
 ['长期机制','发票底稿与装箱明细双录入校验纳入财务月结；欧盟主体/EORI台账季度复核'],
]:
    w.append(r)
autowidth(w, [14,110]); wrap_all(w)
wbk.save(os.path.join(DEL, '双12欧洲线8票出口报关申报资料包.xlsx'))
print('deliverable saved')

# ============ stats.json ============
stats = {
 'tickets': 8, 'sku_total': 14, 'decl_lines': 35,
 'de_tickets': ['SH-EU-121','SH-EU-122','SH-EU-123','SH-EU-126','SH-EU-128'],
 'nl_tickets': ['SH-EU-124','SH-EU-125','SH-EU-127'],
 'baseline': '2025-12-04', 'sail_window': '2025-12-08~2025-12-16',
 'total_qty': TOT['qty'], 'total_cartons': TOT['cart'], 'net_kg': TOT['net'],
 'gross_kg': TOT['gross'], 'cbm': TOT['cbm'], 'fob_eur': TOT['eur'],
 'de_qty': DE['qty'], 'de_cartons': DE['cart'], 'de_fob_eur': DE['eur'],
 'nl_qty': NL['qty'], 'nl_cartons': NL['cart'], 'nl_fob_eur': NL['eur'],
 'per_ticket_fob_eur': {k: tick_sum[k]['eur'] for k in tick_sum},
 'per_ticket_qty': {k: tick_sum[k]['qty'] for k in tick_sum},
 'per_ticket_cartons': {k: tick_sum[k]['cart'] for k in tick_sum},
 'eori': {'DE': ENT['DE'][2], 'NL': ENT['NL'][2]},
 'invoice_diff': {'ticket':'SH-EU-125','draft_qty':725,'draft_eur':4819.75,
                  'actual_qty':700,'actual_eur':4574.0,'delta_qty':25,'delta_eur':245.75,
                  'cause':'SW-01底稿误录175件(实装150)','handling':'DT-08以装箱实装为准+发票更正重出'},
 'cert_map': {k: cert_skus[k] for k in sorted(cert_skus)},
 'special': {'TP-02':'MDR IIa CE@SH-EU-123/126/128','CS-200':'ECE R44/R129@SH-EU-126/128',
             'seasonal':'TK-Xmas/SW-01/CM-Winter','FW-80':'EU Detergents EC09','food':'无'},
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json saved; total FOB EUR:', TOT['eur'])
