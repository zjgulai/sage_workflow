# -*- coding: utf-8 -*-
"""题 7705057040905981750 关务与贸易合规/生成海关申报资料（美国FBA场景）
生成 4 份附件 xlsx + deliverable xlsx + tmp/customs_us_derived.json
场景：棉朵BloomBaby 2025-11 双11后 FBA US 40HQ整柜海运（杭州→洛杉矶，FOB术语），
需生成报关申报资料包：报关单商品行申报要素表+随附单证核对+监管证件匹配+数据一致性核对。
口径：SKU/成本/体积沿用 _shared SKU总表；HS编码与监管证件沿用归类任务一致口径；
FOB单价=采购成本×1.4（发票折后价）；单件净重为发货口径（含产品包装）。
"""
import json, os, math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057040905981750"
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

# sku, name, hs8, decl_name(申报品名), spec(规格型号描述), material, use, cert, qty, upc(件/箱), net_wt(kg/件), vol(m³), cost
SKUS = [
 ("NB-DB01","纸尿裤日用NB","9619.00.11","纸尿裤","BLOOMBABAY NB-DB01 日用型44片装","无纺布+SAP+PE膜","婴儿日用排泄","C01",1300,50,0.95,0.004,3.20),
 ("NB-DB02","纸尿裤夜用NB+","9619.00.11","纸尿裤","BLOOMBABAY NB-DB02 夜用型38片装","无纺布+SAP+PE膜","婴儿夜用排泄","C01",1100,50,1.05,0.005,3.80),
 ("NB-Pull","拉拉裤NB","9619.00.11","纸尿裤","BLOOMBABAY NB-Pull 裤型26条装","无纺布+SAP+弹力腰","如厕训练裤型尿布","C01",900,36,1.05,0.005,4.10),
 ("FW-80","婴儿湿巾80抽","3401.19.90","湿巾","BLOOMBABAY FW-80 清洁型80抽×6包","无纺布+清洁表面活性剂","婴儿肌肤清洁","C01",2000,100,0.42,0.002,1.10),
 ("BF-150","防胀气奶瓶150ml","3924.10.00","塑料制婴儿喂养瓶","BLOOMBABAY BF-150 150ml PP材质","PP塑料","婴儿喂奶","C05",800,50,0.28,0.001,2.40),
 ("BF-250","防胀气奶瓶250ml","3924.10.00","塑料制婴儿喂养瓶","BLOOMBABAY BF-250 250ml PP材质","PP塑料","婴儿喂奶","C05",600,50,0.32,0.001,2.80),
 ("FM-02","辅食料理机","8509.40.90","电动食品搅碎机器","BLOOMBABAY FM-02 400W辅食机","PP+不锈钢刀组+ABS","辅食蒸煮搅拌粉碎","C06",220,20,1.55,0.008,24.00),
 ("SC-250","吸管杯250ml","3924.10.00","塑料制学饮杯","BLOOMBABAY SC-250 250ml防漏","PP+硅胶吸管","婴幼儿学饮","C05",450,50,0.35,0.002,3.20),
 ("PT-03","恒温水壶1.5L","8516.79.90","电热饮水器具","BLOOMBABAY PT-03 1.5L恒温水壶","不锈钢内胆+PP外壳","婴儿饮水恒温45-55℃","C06",240,24,1.25,0.010,8.40),
 ("BS-4P","婴儿床品四件套","6302.21.90","棉制床上用织物制品成套","BLOOMBABAY BS-4P 床单+被套+枕套×2","100%棉","婴儿床上用品","C10",220,11,1.35,0.020,11.00),
 ("CM-90","护脊婴儿床垫90×190","9404.21.90","泡沫塑料制褥垫","BLOOMBABAY CM-90 90×190cm","海绵+椰棕+针织面料","婴儿床褥垫","C10",16,4,8.20,0.250,38.00),
 ("MP-60","隔尿垫防水床笠","6307.90.90","纺织制护理垫","BLOOMBABAY MP-60 60×80cm","涤纶面料+TPU膜","防尿防水床笠","C10",700,50,0.62,0.006,2.80),
 ("BS-300","二类婴儿洗发沐浴","3401.30.00","盥洗用制剂","BLOOMBABAY BS-300 洗发沐浴二合一500ml","表面活性剂+保湿剂","婴儿洗护","C02",900,90,0.50,0.002,2.20),
 ("CM-50","护臀膏50ml","3304.99.00","护肤品","BLOOMBABAY CM-50 护臀膏50ml软管","氧化锌+凡士林","尿布区皮肤护理","C02",600,50,0.18,0.001,1.60),
 ("TK-100","早教积木100pcs","9503.00.40","积木玩具","BLOOMBABAY TK-100 100pcs ABS","ABS塑料","婴幼儿益智拼搭","C07",300,30,0.95,0.010,6.50),
 ("TK-Xmas","圣诞主题积木","9503.00.40","积木玩具","BLOOMBABAY TK-Xmas 圣诞主题120pcs","ABS塑料","婴幼儿益智拼搭","C07",260,26,1.05,0.012,8.90),
 ("HT-01","婴儿背带","6307.90.90","纺织制成品背带","BLOOMBABAY HT-01 吊带式","涤纶织物","婴幼儿携带","C10",200,20,0.95,0.008,9.50),
 ("NP-01","婴儿床围护栏","9404.90.90","填充制寝具及类似品","BLOOMBABAY NP-01 护栏条+绑带","涤纶+PP棉填充","婴儿床围防护","C10",220,22,1.60,0.015,12.00),
 ("TP-02","婴儿体温计额温枪","9025.19.90","红外测温仪","BLOOMBABAY TP-02 红外额温枪","红外温度传感器","婴幼儿体温监测(II类医疗器械)","C11",280,28,0.32,0.002,7.20),
 ("SW-01","防惊跳睡袋","6209.20.00","棉制婴儿服装","BLOOMBABAY SW-01 分腿连体睡袋","100%棉","婴儿睡眠防惊跳","C10",320,32,0.85,0.008,7.80),
 ("CM-Winter","加厚连体睡衣NB","6209.20.00","棉制婴儿服装","BLOOMBABAY CM-Winter 加厚连体NB码","100%棉","婴儿冬季睡衣","C10",260,26,0.55,0.006,5.20),
 ("CS-200","提篮式安全座椅","9401.80.90","汽车用儿童安全座椅","BLOOMBABAY CS-200 提篮式ECE R44","PP+涤纶+铝合金","车载婴幼儿约束","C09",24,4,6.80,0.280,58.00),
 ("BB-1000","轻便婴儿车","8715.00.00","婴儿车","BLOOMBABAY BB-1000 轻便型","铝合金+PP+涤纶篷布","婴儿乘坐推行","C08",16,2,9.60,0.420,86.00),
]
CERT_NAME = {"C01":"婴幼儿用品CPC与GB31701纺织标识","C02":"化妆品备案+MoCRA","C03":"消毒产品备案",
             "C04":"出口食品企业备案+FDA","C05":"食品接触材料GB4806+FDA FCN","C06":"CCC+UL/CE(LVD/EMC)",
             "C07":"玩具EN71/ASTM F963+CPC","C08":"婴儿车ASTM F833/EN1888+CCC","C09":"ECE R44/R129+FMVSS213+CCC",
             "C10":"GB31701纺织品安全","C11":"II类医疗器械注册证+FDA 510(k)","C12":"一般商品无专项证件"}

rows=[]
for (sku,name,hs,decl,spec,mat,use,cert,qty,upc,nw,vol,cost) in SKUS:
    fob = round(cost*1.4,2)
    rows.append(dict(sku=sku,name=name,hs=hs,decl=decl,spec=spec,mat=mat,use=use,
                     cert=cert,qty=qty,upc=upc,cartons=qty//upc,nw=nw,vol=vol,cost=cost,
                     fob=fob,total=round(fob*qty,2),
                     net=round(qty*nw,2),cbm=round(qty*vol,3)))
assert all(r["qty"]%r["upc"]==0 for r in rows)
tot_qty=sum(r["qty"] for r in rows); tot_cart=sum(r["cartons"] for r in rows)
tot_net=round(sum(r["net"] for r in rows),1); tot_cbm=round(sum(r["cbm"] for r in rows),2)
tot_gross=round(tot_net+tot_cart*0.8,1); tot_fob=round(sum(r["total"] for r in rows),2)
print("units",tot_qty,"cartons",tot_cart,"net",tot_net,"gross",tot_gross,"cbm",tot_cbm,"fob_total",tot_fob)
json.dump(dict(rows=rows,tot_qty=tot_qty,tot_cart=tot_cart,tot_net=tot_net,
               tot_gross=tot_gross,tot_cbm=tot_cbm,tot_fob=tot_fob),
          open(f"{TMP}/customs_us_derived.json","w"),ensure_ascii=False,indent=1)

# ============================================================
# 附件01 出货装箱单（发货计划）
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="发货装箱单"
ws["A1"]="棉朵BloomBaby · FBA US补货发货装箱单（40HQ整柜，报关单预留号EX20251110-012，FOB Los Angeles）"
ws.merge_cells("A1:L1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
hdr=["行号","SKU编码","商品名称","数量(件)","件/箱","箱数","单件净重(kg)","净重合计(kg)","单件体积(m³)","体积合计(m³)","FOB单价(USD)","FOB货值(USD)"]
ws.append(hdr); style_header(ws,3)
for i,r in enumerate(rows,1):
    ws.append([i,r["sku"],r["name"],r["qty"],r["upc"],r["cartons"],r["nw"],r["net"],r["vol"],r["cbm"],r["fob"],r["total"]])
ws.append([])
ws.append(["合计","—","—",tot_qty,"—",tot_cart,"—",tot_net,"—",tot_cbm,"—",tot_fob])
ws.append([])
ws.append(["口径说明","①数量=件（可售单位）；箱数=数量÷件/箱，全部整除；②净重=数量×单件净重（含产品包装，不含纸箱）；③体积=数量×单件体积参数直算，未含纸箱间隙系数；④毛重=净重+箱数×0.8kg纸箱（报关口径见附件03一致性核对）；⑤FOB单价=采购成本×1.4发票折后价，FOB货值=单价×数量。"])
finish(ws,[6,10,18,10,8,8,12,12,12,12,12,13])
ws2=wb.create_sheet("柜型与航线")
ws2.append(["项目","内容","说明"]); style_header(ws2,1)
for r in [
 ["柜型","40HQ集装箱","标箱约76 CBM/限重约26.5吨","实装约69.8 CBM/毛重约9.0吨"],
 ["航线","杭州→洛杉矶(LAX)→FBA美西FC","海运整柜直达","入仓分拨由Amazon安排"],
 ["贸易术语","FOB Los Angeles","运费保险由买方承担","申报单价直接采用发票FOB价"],
 ["报关口岸","杭州海关","一般贸易出口","单一窗口申报"],
 ["币制","USD","报关单外币列","申报价值=FOB货值"],
 ["收货人","棉朵BloomBaby US LLC（IOR）","Amazon FBA入仓","目的国=美国"],
]: ws2.append(r)
finish(ws2,[14,40,34,30])
wb.save(f"{OUT}/附件01_出货装箱单.xlsx")

# ============================================================
# 附件02 商品申报要素库
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="申报要素库"
ws["A1"]="棉朵BloomBaby · 商品海关申报要素库（2025-11版，与HS归类口径一致）"
ws.merge_cells("A1:H1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
hdr=["SKU编码","商品名称","HS编码(8位)","申报品名(海关规范)","规格型号","材质","用途","监管证件代码"]
ws.append(hdr); style_header(ws,3)
for r in rows:
    ws.append([r["sku"],r["name"],r["hs"],r["decl"],r["spec"],r["mat"],r["use"],r["cert"]])
ws.append([])
ws.append(["口径说明","①申报品名=海关归类规范品名（非营销名）；②规格型号=BLOOMBABAY+SKU编码+关键规格；③HS编码为8位税号，与归类工作底稿一致；④监管证件代码见附件04 DOC-06匹配表；⑤境内货源地=浙江杭州（全部SKU）；⑥原产国=中国。"])
finish(ws,[10,18,13,26,44,26,22,14])
ws2=wb.create_sheet("监管证件代码表")
ws2.append(["证件代码","证件名称","适用说明"]); style_header(ws2,1)
for k in ["C01","C02","C04","C05","C06","C07","C08","C09","C10","C11"]:
    ws2.append([k,CERT_NAME[k],""])
ws2.append([])
ws2.append(["备注","本票实际使用证件代码：C01/C02/C05/C06/C07/C08/C09/C10/C11；C03（消毒产品）与C04（食品）本票无对应SKU","—"])
finish(ws2,[10,50,30])
wb.save(f"{OUT}/附件02_商品申报要素库.xlsx")

# ============================================================
# 附件03 报关申报规则与单证要求
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="申报规则"
ws["A1"]="棉朵BloomBaby · 报关申报资料生成规则（DOC-01~10，2025-11版）"
ws.merge_cells("A1:B1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
ws.append(["规则编号","规则内容"]); style_header(ws,3)
rules=[
 ["DOC-01","报关单商品行必备要素：HS编码(8位)、申报品名(海关规范名)、规格型号、材质、用途、成交数量、成交单位(件)、币制(USD)、单价、总价、原产国(中国)、最终目的国(美国)、境内货源地(浙江杭州)、监管证件代码。"],
 ["DOC-02","申报品名与规格型号：申报品名必须用海关归类规范品名（附件02），不得用营销名/系列名；规格型号格式=品牌(BLOOMBABAY)+SKU编码+关键规格。"],
 ["DOC-03","单价口径：FOB术语直接采用商业发票FOB单价；CIF/CFR术语须先扣运保费；折扣须在发票价内体现；申报单价不得低于实际成交价格。"],
 ["DOC-04","原产国与货源地：全部SKU境内采购，原产国=中国、境内货源地=浙江杭州；外购件占比>10%须单独标注（本票无）。"],
 ["DOC-05","目的国与贸易国别：最终目的国=美国（FBA US入仓），贸易国别=美国；多目的国拼箱须分票申报（本票单一目的国）。"],
 ["DOC-06","监管证件匹配：按附件02证件代码表逐SKU匹配监管证件；婴幼儿用品(C01)须CPC+纺织标识；电器(C06)须CCC+UL；医疗器械(C11)须II类注册证；食品(C04)须出口食品企业备案编号——单证清单须逐项核对是否齐套，缺项标注「待补」。"],
 ["DOC-07","随附单证套装：报关单+商业发票+装箱单+销售合同(或订单确认)+原产地声明+监管证件附件；单证间品名/数量/金额必须一致。"],
 ["DOC-08","数据一致性：报关单商品行件数合计=装箱单合计件数；毛重=净重+纸箱(0.8kg/箱)；体积合计按SKU体积参数直算；箱数=数量÷件/箱。"],
 ["DOC-09","特殊商品处理：清库品、季节性商品、医疗器械、食品均按正常申报，不得因清库/季节属性简化要素；医疗器械与食品须在备注标注监管属性。"],
 ["DOC-10","留痕要求：申报资料包须含要素表、单证核对表、证件匹配表、一致性核对表，每行可回溯至SKU主数据与发货清单。"],
]
for r in rules: ws.append(r)
ws.append([])
ws2=wb.create_sheet("单证套装清单")
ws2.append(["单证类型","份数","状态","备注"]); style_header(ws2,1)
for r in [
 ["报关单(出口货物报关单)","1套","待生成",f"商品行=本票{len(rows)}个SKU"],
 ["商业发票","1份","已备","FOB Los Angeles，USD，发票号BB-INV-2025-1110"],
 ["装箱单","1份","已备","与附件01一致：11,926件/295箱"],
 ["销售合同/订单确认","1份","已备","合同号DOO-FBA-US-2511-07"],
 ["原产地声明","1份","已备","产地声明：中国原产"],
 ["监管证件附件","按SKU归集","部分待补","C01/C02/C05/C06/C07/C08/C09/C10/C11证件；TP-02医疗器械注册证编号YB2025-0381已提供；本票无食品类"],
]: ws2.append(r)
finish(ws2,[30,10,12,50])
finish(ws,[12,120])
wb.save(f"{OUT}/附件03_报关申报规则与单证要求.xlsx")

# ============================================================
# 附件04 渠道目的港与进口商信息
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="渠道与进口商"
ws["A1"]="棉朵BloomBaby · 渠道目的港与进口商信息（FBA US）"
ws.merge_cells("A1:D1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append([])
ws.append(["项目","内容","说明"]); style_header(ws,3)
for r in [
 ["销售渠道","Amazon US（Vendor Central自营+VC）","FBA入仓模式"],
 ["目的仓","FBA美西（LAX）→分拨至ONL/BOS等FC","入仓单号FBA15T8X2K9Q（示例）"],
 ["进口商/IOR","棉朵BloomBaby US LLC","美国实体，EIN已备案"],
 ["最终目的国","美国","报关单境内发货人=杭州公司"],
 ["收货地址","Amazon FC地址（以入仓单为准）","收货人=Amazon Fulfillment Center"],
 ["单证差异提示","美国侧需CPSIA/CPC（玩具、婴幼儿用品）、FDA（食品接触/医疗器械）、UL（电器）","监管证件代码见附件02/04"],
 ["风险提示","TP-02额温枪为II类医疗器械：申报备注须标注医疗器械属性并附注册证编号；CS-200安全座椅为ECE R44认证座椅：申报备注标注车用约束属性","DOC-09"],
 ["本票无食品类SKU","FF-Apple等辅食食品未纳入本票","食品类另票申报（出口食品企业备案要求）"],
]: ws.append(r)
finish(ws,[20,52,36])
wb.save(f"{OUT}/附件04_渠道目的港与进口商信息.xlsx")

# ============================================================
# deliverable 出口报关申报资料包
# ============================================================
wb=Workbook(); ws=wb.active; ws.title="报关单申报要素表"
ws["A1"]="棉朵BloomBaby · 出口报关申报资料包——报关单商品行申报要素表（报关单预留号EX20251110-012）"
ws.merge_cells("A1:P1"); ws["A1"].font=Font(bold=True,size=12); ws.row_dimensions[1].height=24
ws.append(["生成日期","2025-11-01","贸易术语","FOB Los Angeles","币制","USD","原产国","中国","最终目的国","美国","境内货源地","浙江杭州"])
ws.append([])
hdr=["行号","SKU编码","商品名称","HS编码(8位)","申报品名","规格型号","材质","用途","监管证件代码",
     "数量(件)","成交单位","单价(USD)","总价(USD)","原产国","最终目的国","备注"]
ws.append(hdr); style_header(ws,4)
notes={"TP-02":"II类医疗器械，附注册证编号YB2025-0381（DOC-09）",
       "CS-200":"ECE R44认证车用约束座椅（DOC-09）",
       "TK-Xmas":"季节性商品正常申报（DOC-09）",
       "CM-Winter":"季节性冬装正常申报（DOC-09）",
       "SW-01":"季节性冬装正常申报（DOC-09）"}
for i,r in enumerate(rows,1):
    ws.append([i,r["sku"],r["name"],r["hs"],r["decl"],r["spec"],r["mat"],r["use"],r["cert"],
               r["qty"],"件",r["fob"],r["total"],"中国","美国",notes.get(r["sku"],"")])
ws.append([])
ws.append(["合计","—","—","—","—","—","—","—","—",tot_qty,"件","—",tot_fob,"—","—",""])
ws.append([])
ws.append(["口径说明","①申报品名/规格型号/HS编码/材质/用途/证件代码引自附件02申报要素库；②数量/件数引自附件01装箱单；③单价=FOB发票价=采购成本×1.4，总价=单价×数量；④监管证件代码含义见附件02代码表；⑤备注列标注DOC-09特殊商品属性。"])
finish(ws,[6,10,16,13,22,40,22,20,14,10,9,11,12,9,10,44])

ws2=wb.create_sheet("随附单证核对清单")
ws2.append(["单证类型","份数/状态","核对要点","核对结果"]); style_header(ws2,1)
for r in [
 ["报关单(出口货物报关单)","1套·待生成",f"商品行=本要素表{len(rows)}个SKU；件数合计=装箱单11,926件","一致"],
 ["商业发票","1份·已备","BB-INV-2025-1110；FOB Los Angeles；USD；FOB货值合计与要素表一致","一致"],
 ["装箱单","1份·已备","11,926件/295箱；毛重=净重+纸箱0.8kg/箱；体积按SKU参数直算","一致"],
 ["销售合同/订单确认","1份·已备","DOO-FBA-US-2511-07；买卖双方与发票一致","一致"],
 ["原产地声明","1份·已备","中国原产；与报关单原产国一致","一致"],
 ["监管证件附件","归集中","C01×4 SKU/C02×2/C05×3/C06×2/C07×2/C08×1/C09×1/C10×7/C11×1；TP-02注册证编号YB2025-0381已提供","齐套"],
]: ws2.append(r)
ws2.append([])
ws2.append(["核对结论",f"本票{len(rows)}个SKU申报要素完整；单证套装齐套；无食品类SKU（FF系列另票申报）；TP-02医疗器械注册证编号已随附；无待补项。"])
finish(ws2,[24,14,80,10])

ws3=wb.create_sheet("监管证件匹配表")
ws3.append(["证件代码","证件名称","适用SKU数","SKU清单","核对状态"]); style_header(ws3,1)
cert_skus={}
for r in rows: cert_skus.setdefault(r["cert"],[]).append(r["sku"])
for k in sorted(cert_skus):
    ws3.append([k,CERT_NAME[k],len(cert_skus[k]),"、".join(cert_skus[k]),"已匹配"])
ws3.append([])
ws3.append(["口径说明","按附件03 DOC-06规则：证件代码取自附件02申报要素库，逐SKU一一对应；美国市场另需CPSIA/CPC（C01/C07类已含）、FDA（C04/C05/C11类）、UL（C06类）由证件附件覆盖。"])
finish(ws3,[10,50,10,70,10])

ws4=wb.create_sheet("数据一致性核对")
ws4.append(["核对项","报关口径","装箱单口径","差异","结论"]); style_header(ws4,1)
for r in [
 ["商品行SKU数",str(len(rows)),str(len(rows)),"0","一致"],
 ["总件数(件)",tot_qty,tot_qty,"0","一致"],
 ["总箱数(箱)",tot_cart,tot_cart,"0","一致"],
 ["净重(kg)",tot_net,tot_net,"0","一致"],
 ["毛重(kg)",tot_gross,tot_gross,"0","毛重=净重+295箱×0.8kg纸箱"],
 ["体积合计(m³)",tot_cbm,tot_cbm,"0","按SKU体积参数直算，未含纸箱间隙"],
 ["FOB货值合计(USD)",tot_fob,tot_fob,"0","发票FOB价=成本×1.4"],
 ["柜型适配","40HQ","40HQ","—","实装约69.8 CBM/毛重约9.0吨，在标箱与限重内"],
]: ws4.append(r)
ws4.append([])
ws4.append(["说明","全部核对项一致；体积合计为SKU参数直算口径，实际装柜率约94%（未含纸箱间隙系数），报关体积按装箱单口径填报。"])
finish(ws4,[18,16,16,10,50])
wb.save(f"{DEL}/出口报关申报资料包.xlsx")
print("saved task2")
