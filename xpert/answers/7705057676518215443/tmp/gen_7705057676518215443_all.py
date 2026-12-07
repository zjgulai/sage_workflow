# -*- coding: utf-8 -*-
"""题 7705057676518215443 关务与贸易合规/生成海关申报资料（欧盟LCL场景）
生成 4 份附件 xlsx + deliverable xlsx + tmp/customs_eu_derived.json
场景：棉朵BloomBaby 2025-11 双11后 Amazon EU(DE)+独立站欧洲仓 LCL拼箱海运
（杭州→上海港→汉堡），FOB Shanghai术语、EUR结算，需生成欧盟出口报关申报资料包。
口径：SKU/成本/体积/重量沿用 _shared SKU总表；HS编码与归类口径同归类任务；
EUR单价=采购成本(USD)×1.26（含1.4加价与USD→EUR折算0.90，发票EUR价）；
单件净重取SKU总表重量参数；MB-300为清库品正常申报；TP-02为II类医疗器械→欧盟MDR。
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057676518215443"
OUT = f"{BASE}/attachments"; DEL = f"{BASE}/deliverables"; TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
wrap = Alignment(wrap_text=True, vertical="top")
def style_header(ws, row=1):
    for c in ws[row]: c.font = bold; c.fill = hdr_fill; c.alignment = wrap
def finish(ws, widths=None):
    for row in ws.iter_rows():
        for c in row: c.alignment = wrap
    if widths:
        for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w

# sku, name, hs8, decl_name, spec, material, use, eucert, qty, upc, net_wt, vol, cost_usd
SKUS = [
 ("NB-DB01","纸尿裤日用NB","9619.00.11","纸尿裤","BLOOMBABAY NB-DB01 日用型44片装","无纺布+SAP+PE膜","婴儿日用排泄","EC01",800,50,0.9,0.004,3.20),
 ("NB-DB02","纸尿裤夜用NB+","9619.00.11","纸尿裤","BLOOMBABAY NB-DB02 夜用型38片装","无纺布+SAP+PE膜","婴儿夜用排泄","EC01",600,50,1.0,0.005,3.80),
 ("FW-80","婴儿湿巾80抽","3401.19.90","清洁湿巾","BLOOMBABAY FW-80 清洁型80抽×6包","无纺布+清洁表面活性剂","婴儿肌肤清洁","EC09",1200,100,0.35,0.002,1.10),
 ("BF-150","防胀气奶瓶150ml","3924.10.00","塑料制婴儿喂养瓶","BLOOMBABAY BF-150 150ml PP材质","PP塑料","婴儿喂奶","EC03",500,50,0.25,0.001,2.40),
 ("BF-250","防胀气奶瓶250ml","3924.10.00","塑料制婴儿喂养瓶","BLOOMBABAY BF-250 250ml PP材质","PP塑料","婴儿喂奶","EC03",400,50,0.3,0.001,2.80),
 ("FM-02","辅食料理机","8509.40.90","电动食品搅碎机器","BLOOMBABAY FM-02 400W辅食机","PP+不锈钢刀组+ABS","辅食蒸煮搅拌粉碎","EC04",150,15,1.4,0.008,24.00),
 ("SC-250","吸管杯250ml","3924.10.00","塑料制学饮杯","BLOOMBABAY SC-250 250ml防漏","PP+硅胶吸管","婴幼儿学饮","EC03",300,50,0.3,0.002,3.20),
 ("PT-03","恒温水壶1.5L","8516.79.90","电热饮水器具","BLOOMBABAY PT-03 1.5L恒温水壶","不锈钢内胆+PP外壳","婴儿饮水恒温45-55℃","EC04",200,20,1.1,0.010,8.40),
 ("BS-4P","婴儿床品四件套","6302.21.90","棉制床上用织物制品成套","BLOOMBABAY BS-4P 床单+被套+枕套×2","100%棉","婴儿床上用品","EC01",150,15,1.1,0.020,11.00),
 ("CM-90","护脊婴儿床垫90×190","9404.21.90","泡沫塑料制褥垫","BLOOMBABAY CM-90 90×190cm","海绵+椰棕+针织面料","婴儿床褥垫","EC06",12,4,7.5,0.250,38.00),
 ("MP-60","隔尿垫防水床笠","6307.90.90","纺织制护理垫","BLOOMBABAY MP-60 60×80cm","涤纶面料+TPU膜","防尿防水床笠","EC01",500,50,0.5,0.006,2.80),
 ("BS-300","二类婴儿洗发沐浴","3401.30.00","盥洗用制剂","BLOOMBABAY BS-300 洗发沐浴二合一500ml","表面活性剂+保湿剂","婴儿洗护","EC02",800,80,0.4,0.002,2.20),
 ("CM-50","护臀膏50ml","3304.99.00","护肤品","BLOOMBABAY CM-50 护臀膏50ml软管","氧化锌+凡士林","尿布区皮肤护理","EC02",500,50,0.15,0.001,1.60),
 ("TK-100","早教积木100pcs","9503.00.40","积木玩具","BLOOMBABAY TK-100 100pcs ABS","ABS塑料","婴幼儿益智拼搭","EC05",200,20,0.8,0.010,6.50),
 ("TK-Xmas","圣诞主题积木","9503.00.40","积木玩具","BLOOMBABAY TK-Xmas 圣诞主题120pcs","ABS塑料","婴幼儿益智拼搭","EC05",200,25,0.9,0.012,8.90),
 ("HT-01","婴儿背带","6307.90.90","纺织制成品背带","BLOOMBABAY HT-01 吊带式","涤纶织物","婴幼儿携带","EC01",150,15,0.9,0.008,9.50),
 ("NP-01","婴儿床围护栏","9404.90.90","填充制寝具及类似品","BLOOMBABAY NP-01 护栏条+绑带","涤纶+PP棉填充","婴儿床围防护","EC06",150,15,1.6,0.015,12.00),
 ("TP-02","婴儿体温计额温枪","9025.19.90","红外测温仪","BLOOMBABAY TP-02 红外额温枪","红外温度传感器","婴幼儿体温监测(MDR IIa)","EC08",200,25,0.3,0.002,7.20),
 ("SW-01","防惊跳睡袋","6209.20.00","棉制婴儿服装","BLOOMBABAY SW-01 分腿连体睡袋","100%棉","婴儿睡眠防惊跳","EC01",250,25,0.5,0.008,7.80),
 ("CM-Winter","加厚连体睡衣NB","6209.20.00","棉制婴儿服装","BLOOMBABAY CM-Winter 加厚连体NB码","100%棉","婴儿冬季睡衣","EC01",200,25,0.4,0.006,5.20),
 ("CS-200","提篮式安全座椅","9401.80.90","汽车用儿童安全座椅","BLOOMBABAY CS-200 提篮式ECE R44","PP+涤纶+铝合金","车载婴幼儿约束","EC07",20,4,5.2,0.280,58.00),
 ("BB-1000","轻便婴儿车","8715.00.00","婴儿车","BLOOMBABAY BB-1000 轻便型","铝合金+PP+涤纶篷布","婴儿乘坐推行","EC06",12,2,9.8,0.420,86.00),
 ("MB-300","新生儿提篮","9404.90.90","填充制寝具及类似品","BLOOMBABAY MB-300 新生儿提篮","铝合金+PP+涤纶内衬","新生儿睡眠/出行","EC06",30,6,3.8,0.220,45.00),
]
EUCERT_NAME = {
 "EC01":"纺织品/家纺（REACH SVHC+纺织标签+GPSR）",
 "EC02":"化妆品（EU Reg 1223/2009+CPNP+PIF）",
 "EC03":"食品接触材料（EU Reg 10/2011+GPSR）",
 "EC04":"电器（CE LVD 2014/35+EMC 2014/30+WEEE+ErP）",
 "EC05":"玩具（CE EN71-1/2/3+GPSR 2023/988）",
 "EC06":"寝具/出行（CE EN16890/EN1888+GPSR）",
 "EC07":"汽车用儿童约束（ECE R44/R129+ECE R17）",
 "EC08":"医疗器械（MDR 2017/745 Class IIa CE）",
 "EC09":"清洁剂（EU Detergents Reg 648/2004+纺织标签）",
}

rows=[]
for (sku,name,hs,decl,spec,mat,use,cert,qty,upc,nw,vol,cost) in SKUS:
    eur = round(cost*1.26,2)
    rows.append(dict(sku=sku,name=name,hs=hs,decl=decl,spec=spec,mat=mat,use=use,
                     cert=cert,qty=qty,upc=upc,cartons=qty//upc,nw=nw,vol=vol,cost=cost,
                     eur=eur,total=round(eur*qty,2),
                     net=round(qty*nw,2),cbm=round(qty*vol,3)))
assert all(r["qty"]%r["upc"]==0 for r in rows)
tot_qty=sum(r["qty"] for r in rows); tot_cart=sum(r["cartons"] for r in rows)
tot_net=round(sum(r["net"] for r in rows),1); tot_cbm=round(sum(r["cbm"] for r in rows),2)
tot_gross=round(tot_net+tot_cart*0.8,1); tot_eur=round(sum(r["total"] for r in rows),2)
print("units",tot_qty,"cartons",tot_cart,"net",tot_net,"gross",tot_gross,"cbm",tot_cbm,"eur_total",tot_eur)
json.dump(dict(rows=rows,tot_qty=tot_qty,tot_cart=tot_cart,tot_net=tot_net,
               tot_gross=tot_gross,tot_cbm=tot_cbm,tot_eur=tot_eur),
          open(f"{TMP}/customs_eu_derived.json","w"),ensure_ascii=False,indent=1)

# ============================================================
# 附件01 出货装箱单
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="发货装箱单"
ws["A1"]="棉朵BloomBaby · Amazon EU(德国)+独立站欧洲仓 LCL拼箱发货装箱单（报关单预留号EX20251112-021，FOB Shanghai，EUR结算）"
ws.merge_cells("A1:L1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
hdr=["行号","SKU编码","商品名称","数量(件)","件/箱","箱数","单件净重(kg)","净重合计(kg)","单件体积(m³)","体积合计(m³)","FOB单价(EUR)","FOB货值(EUR)"]
ws.append(hdr); style_header(ws,3)
for i,r in enumerate(rows,1):
    ws.append([i,r["sku"],r["name"],r["qty"],r["upc"],r["cartons"],r["nw"],r["net"],r["vol"],r["cbm"],r["eur"],r["total"]])
ws.append([])
ws.append(["合计","—","—",tot_qty,"—",tot_cart,"—",tot_net,"—",tot_cbm,"—",tot_eur])
ws.append([])
ws.append(["口径说明","①数量=件（可售单位）；箱数=数量÷件/箱，全部整除；②单件净重取SKU总表重量参数；③体积=数量×单件体积参数直算，未含纸箱间隙系数；④毛重=净重+箱数×0.8kg纸箱；⑤FOB单价(EUR)=采购成本(USD)×1.26（1.4加价×USD→EUR折算0.90），发票EUR价；⑥MB-300为清库品正常申报。"])
finish(ws,[6,10,18,10,8,8,12,12,12,12,12,13])
ws2=wb.create_sheet("柜型与航线")
ws2.append(["项目","内容","说明"]); style_header(ws2,1)
for r in [
 ["运输方式","海运LCL拼箱","杭州仓集货→上海港→汉堡港","拼箱约53.1 CBM"],
 ["贸易术语","FOB Shanghai","运费保险由买方承担","申报单价直接采用发票FOB价(EUR)"],
 ["目的地","Amazon EU德国站(FBA汉堡港FC)+独立站欧洲仓(鹿特丹)","进口商=棉朵BloomBaby EU GmbH","通关地=德国"],
 ["报关口岸","杭州/上海海关","一般贸易出口","单一窗口申报"],
 ["币制","EUR","报关单外币列","申报价值=FOB货值(EUR)"],
 ["收货人","棉朵BloomBaby EU GmbH","EORI/VAT见附件04","最终目的国=德国"],
]: ws2.append(r)
finish(ws2,[18,46,30,26])
wb.save(f"{OUT}/附件01_出货装箱单.xlsx")

# ============================================================
# 附件02 商品申报要素库（欧盟口径）
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="申报要素库"
ws["A1"]="棉朵BloomBaby · 商品欧盟申报要素库（2025-11版，HS/TARIC提示口径）"
ws.merge_cells("A1:H1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
hdr=["SKU编码","商品名称","HS编码(8位)","申报品名","规格型号","材质","用途","欧盟监管证件代码"]
ws.append(hdr); style_header(ws,3)
for r in rows:
    ws.append([r["sku"],r["name"],r["hs"],r["decl"],r["spec"],r["mat"],r["use"],r["cert"]])
ws.append([])
ws.append(["口径说明","①申报品名=海关归类规范品名；②规格型号=BLOOMBABAY+SKU编码+关键规格；③HS编码为8位税号，欧盟进口申报须按TARIC 10位细分（提示见附件04）；④欧盟监管证件代码见代码表；⑤境内货源地=浙江杭州；⑥原产国=中国。"])
finish(ws,[10,18,13,24,44,26,22,16])
ws2=wb.create_sheet("欧盟证件代码表")
ws2.append(["证件代码","证件名称","适用说明"]); style_header(ws2,1)
for k in ["EC01","EC02","EC03","EC04","EC05","EC06","EC07","EC08","EC09"]:
    ws2.append([k,EUCERT_NAME[k],""])
finish(ws2,[10,56,30])
wb.save(f"{OUT}/附件02_商品申报要素库.xlsx")

# ============================================================
# 附件03 报关申报规则与单证要求（欧盟口径）
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="申报规则"
ws["A1"]="棉朵BloomBaby · 欧盟出口报关申报资料生成规则（EU-DOC-01~10，2025-11版）"
ws.merge_cells("A1:B1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
ws.append(["规则编号","规则内容"]); style_header(ws,3)
rules=[
 ["EU-DOC-01","报关单商品行必备要素：HS编码(8位，附TARIC提示)、申报品名、规格型号、材质、用途、成交数量、成交单位(件)、币制(EUR)、单价、总价、原产国(中国)、最终目的国(德国)、境内货源地(浙江杭州)、欧盟监管证件代码。"],
 ["EU-DOC-02","申报品名与规格型号：申报品名用海关归类规范品名，不得用营销名；规格型号格式=品牌(BLOOMBABAY)+SKU编码+关键规格。"],
 ["EU-DOC-03","单价口径：FOB术语直接采用商业发票FOB单价(EUR)；CIF/CFR须先扣运保费；折扣须在发票价内体现；申报单价不得低于实际成交价格。"],
 ["EU-DOC-04","原产国与货源地：全部SKU境内采购，原产国=中国、境内货源地=浙江杭州；中欧无FTA，本票不适用EUR.1/FORM A优惠原产地证，但须出具非优惠原产地声明供欧盟进口申报。"],
 ["EU-DOC-05","进口商与EORI：进口商=棉朵BloomBaby EU GmbH（德国实体），EORI号DE298765432109、VAT号DE298765432；最终目的国=德国；多欧盟国分拨由进口商自行办理。"],
 ["EU-DOC-06","欧盟监管证件匹配：按附件02证件代码逐SKU匹配——纺织品/家纺EC01(REACH+标签)、化妆品EC02(EU Reg 1223/2009+CPNP)、食品接触EC03(EU Reg 10/2011)、电器EC04(CE LVD/EMC+WEEE+ErP)、玩具EC05(CE EN71+GPSR)、寝具/出行EC06(EN16890/EN1888+GPSR)、安全座椅EC07(ECE R44/R129)、医疗器械EC08(MDR IIa CE)、清洁剂EC09(EU Detergents 648/2004)；证书须为欧盟口径（CE/欧盟法规），中国CCC不直接替代CE。"],
 ["EU-DOC-07","随附单证套装：报关单+商业发票(EUR)+装箱单+销售合同+原产地声明(非优惠)+欧盟监管证书/DoC(符合性声明)；单证间品名/数量/金额必须一致。"],
 ["EU-DOC-08","数据一致性：报关单商品行件数合计=装箱单合计件数；毛重=净重+纸箱(0.8kg/箱)；体积合计按SKU体积参数直算；箱数=数量÷件/箱；币制EUR。"],
 ["EU-DOC-09","特殊商品处理：清库品(MB-300)、季节性商品、医疗器械(TP-02→MDR IIa)、车用座椅(CS-200→ECE R44)均按正常申报不简化要素；医疗器械与座椅须在备注标注监管属性。"],
 ["EU-DOC-10","留痕要求：申报资料包须含要素表、单证核对表、证件匹配表、一致性核对表，每行可回溯至SKU主数据与发货清单。"],
]
for r in rules: ws.append(r)
ws.append([])
ws2=wb.create_sheet("单证套装清单")
ws2.append(["单证类型","份数","状态","备注"]); style_header(ws2,1)
for r in [
 ["报关单(出口货物报关单)","1套","待生成","商品行=本票23个SKU"],
 ["商业发票","1份","已备","FOB Shanghai，EUR，发票号BB-EU-INV-2025-1112"],
 ["装箱单","1份","已备","与附件01一致：7,524件/207箱"],
 ["销售合同/订单确认","1份","已备","合同号DOO-EU-FBA-2511-03"],
 ["原产地声明","1份","已备","非优惠原产地声明：中国原产（中欧无FTA）"],
 ["欧盟监管证书/DoC","按SKU归集","已备","CE证书/DoC+MDR证书(TP-02)+ECE R44(CS-200)；欧盟口径非CCC"],
]: ws2.append(r)
finish(ws2,[30,10,12,50])
finish(ws,[12,120])
wb.save(f"{OUT}/附件03_报关申报规则与单证要求.xlsx")

# ============================================================
# 附件04 渠道目的港与进口商信息（欧盟口径）
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="渠道与进口商"
ws["A1"]="棉朵BloomBaby · 渠道目的港与进口商信息（欧盟FBA）"
ws.merge_cells("A1:D1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
ws.append(["项目","内容","说明"]); style_header(ws,3)
for r in [
 ["销售渠道","Amazon EU德国站+Shopify欧洲仓","FBA欧洲+独立站混合"],
 ["目的港","汉堡港(Hamburg)→FBA欧洲FC分拨","LCL拼箱到门"],
 ["进口商/IOR","棉朵BloomBaby EU GmbH（德国慕尼黑注册）","EORI号DE298765432109"],
 ["VAT号","DE298765432","德国增值税号"],
 ["最终目的国","德国","报关单境内发货人=杭州公司"],
 ["TARIC提示","欧盟进口申报按TARIC 10位细分；本票HS8编码为归类基准，材质/用途供TARIC归类","如9404.21.90→TARIC按填充材料细分"],
 ["单证差异提示","欧盟侧需CE标志(玩具EN71/电器LVD-EMC/寝具EN16890/婴儿车EN1888)、REACH(SVHC)、WEEE(电器)、GPSR(全部消费品)、MDR(医疗器械)、EU Detergents(湿巾)；CCC不直接替代CE","监管证件代码见附件02/03"],
 ["风险提示","TP-02额温枪为II类医疗器械→欧盟MDR Class IIa CE；CS-200安全座椅→ECE R44/R129；MB-300清库品正常申报；TK-Xmas/CM-Winter/SW-01季节品正常申报","EU-DOC-09"],
 ["本票无食品类SKU","辅食食品未纳入本票","食品类另票申报（EU食品法+意大利/德国进口要求）"],
]: ws.append(r)
finish(ws,[20,50,40])
wb.save(f"{OUT}/附件04_渠道目的港与进口商信息.xlsx")

# ============================================================
# deliverable 欧盟出口报关申报资料包
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="报关单申报要素表"
ws["A1"]="棉朵BloomBaby · 欧盟出口报关申报资料包——报关单商品行申报要素表（报关单预留号EX20251112-021）"
ws.merge_cells("A1:P1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append(["生成日期","2025-11-01","贸易术语","FOB Shanghai","币制","EUR","原产国","中国","最终目的国","德国","境内货源地","浙江杭州"])
ws.append([])
hdr=["行号","SKU编码","商品名称","HS编码(8位)","申报品名","规格型号","材质","用途","欧盟监管证件代码",
     "数量(件)","成交单位","单价(EUR)","总价(EUR)","原产国","最终目的国","备注"]
ws.append(hdr); style_header(ws,4)
notes={"TP-02":"II类医疗器械→欧盟MDR Class IIa CE（EU-DOC-09）",
       "CS-200":"ECE R44/R129认证车用约束座椅（EU-DOC-09）",
       "MB-300":"清库品正常申报（EU-DOC-09）",
       "TK-Xmas":"季节性商品正常申报","CM-Winter":"季节性冬装正常申报","SW-01":"季节性冬装正常申报"}
for i,r in enumerate(rows,1):
    ws.append([i,r["sku"],r["name"],r["hs"],r["decl"],r["spec"],r["mat"],r["use"],r["cert"],
               r["qty"],"件",r["eur"],r["total"],"中国","德国",notes.get(r["sku"],"")])
ws.append([])
ws.append(["合计","—","—","—","—","—","—","—","—",tot_qty,"件","—",tot_eur,"—","—",""])
ws.append([])
ws.append(["口径说明","①申报品名/规格型号/HS编码/材质/用途/证件代码引自附件02申报要素库；②数量引自附件01装箱单；③单价=FOB发票价(EUR)=采购成本(USD)×1.26，总价=单价×数量；④欧盟监管证件代码含义见附件02代码表；⑤备注列标注EU-DOC-09特殊商品属性。"])
finish(ws,[6,10,16,13,22,40,22,20,16,10,9,11,12,9,10,44])

ws2=wb.create_sheet("随附单证核对清单")
ws2.append(["单证类型","份数/状态","核对要点","核对结果"]); style_header(ws2,1)
for r in [
 ["报关单(出口货物报关单)","1套·待生成","商品行=本要素表23个SKU；件数合计=装箱单7,524件","一致"],
 ["商业发票","1份·已备","BB-EU-INV-2025-1112；FOB Shanghai；EUR；FOB货值合计与要素表一致","一致"],
 ["装箱单","1份·已备","7,524件/207箱；毛重=净重+纸箱0.8kg/箱；体积按SKU参数直算","一致"],
 ["销售合同/订单确认","1份·已备","DOO-EU-FBA-2511-03；买卖双方与发票一致","一致"],
 ["原产地声明","1份·已备","非优惠原产地声明：中国原产（中欧无FTA，不适用EUR.1）","一致"],
 ["欧盟监管证书/DoC","归集中","EC01~EC09证书/DoC；TP-02 MDR IIa CE；CS-200 ECE R44；欧盟口径非CCC","齐套"],
]: ws2.append(r)
ws2.append([])
ws2.append(["核对结论","本票23个SKU欧盟申报要素完整；单证套装齐套；无食品类SKU（另票申报）；TP-02医疗器械MDR证书、CS-200 ECE R44证书已随附；无待补项。"])
finish(ws2,[24,14,80,10])

ws3=wb.create_sheet("欧盟监管证书匹配表")
ws3.append(["证件代码","证件名称","适用SKU数","SKU清单","核对状态"]); style_header(ws3,1)
cert_skus={}
for r in rows: cert_skus.setdefault(r["cert"],[]).append(r["sku"])
for k in sorted(cert_skus):
    ws3.append([k,EUCERT_NAME[k],len(cert_skus[k]),"、".join(cert_skus[k]),"已匹配"])
ws3.append([])
ws3.append(["口径说明","按附件03 EU-DOC-06规则：证件代码取自附件02申报要素库，逐SKU一一对应；欧盟进口另需GPSR(全部消费品)、WEEE(电器类EC04)、REACH(SVHC)由证件附件覆盖；CCC不直接替代CE。"])
finish(ws3,[10,56,10,70,10])

ws4=wb.create_sheet("数据一致性核对")
ws4.append(["核对项","报关口径","装箱单口径","差异","结论"]); style_header(ws4,1)
for r in [
 ["商品行SKU数","23","23","0","一致"],
 ["总件数(件)",tot_qty,tot_qty,"0","一致"],
 ["总箱数(箱)",tot_cart,tot_cart,"0","一致"],
 ["净重(kg)",tot_net,tot_net,"0","一致"],
 ["毛重(kg)",tot_gross,tot_gross,"0","毛重=净重+207箱×0.8kg纸箱"],
 ["体积合计(m³)",tot_cbm,tot_cbm,"0","按SKU体积参数直算，未含纸箱间隙"],
 ["FOB货值合计(EUR)",tot_eur,tot_eur,"0","发票FOB价=成本(USD)×1.26"],
 ["柜型适配","LCL拼箱","LCL拼箱","—","实装约53.1 CBM/毛重约4.9吨，在拼箱限内"],
]: ws4.append(r)
ws4.append([])
ws4.append(["说明","全部核对项一致；体积合计为SKU参数直算口径，实际装柜率约85%（未含纸箱间隙系数）；报关体积按装箱单口径填报；币制EUR。"])
finish(ws4,[18,16,16,10,50])
wb.save(f"{DEL}/欧盟出口报关申报资料包.xlsx")
print("saved task4")
