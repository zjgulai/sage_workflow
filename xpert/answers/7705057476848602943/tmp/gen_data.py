#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057476848602943 关联商品类目体系（变体：类目树V2迁移核验）
# 场景：2025-11-08 平台类目树V2升级，72个在售SKU需从V1类目迁移至V2新树并核验
# 附件：01 存量挂载清单(72) 02 类目树V2与节点对照 03 类目属性要求表V2 04 迁移判定规则与SOP(MT-001~008)
# 产出：attachments 4份 + deliverables迁移核验表 + tmp/stats.json
import json, os, re, random
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict

BASE = "/Users/pray/project/xpert/answers/7705057476848602943"
ATT = os.path.join(BASE,"attachments"); DEL=os.path.join(BASE,"deliverables"); TMP=os.path.join(BASE,"tmp")
random.seed(20251108)
SITES=["Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"]
ALL=set(SITES)

# ---------------- V2 本地类目树（叶子） ----------------
# v2_leaf -> dict(v1=V1规范路径, amz, tt, ml, support, agroup)
LEAVES={
 # 消耗品
 "消耗品>纸尿裤>日用纸尿裤":dict(v1="消耗品>纸尿裤>日用纸尿裤",amz="Baby Products>Diapering>Diapers>Disposable Diapers",tt="Baby & Maternity>Diapering>Diapers>Disposable Diapers",ml="Bebé>Pañales>Pañales Desechables",agroup="diaper"),
 "消耗品>纸尿裤>夜用纸尿裤":dict(v1="消耗品>纸尿裤>夜用纸尿裤",amz="Baby Products>Diapering>Diapers>Overnight Diapers",tt="Baby & Maternity>Diapering>Diapers>Night Diapers",ml="Bebé>Pañales>Pañales>Nocturnos",agroup="diaper"),
 "消耗品>纸尿裤>拉拉裤":dict(v1="消耗品>纸尿裤>拉拉裤",amz="Baby Products>Diapering>Diapers>Training Pants",tt="Baby & Maternity>Diapering>Diapers>Pull-Up Pants",ml="Bebé>Pañales>Pañales>Pañales de Aprendizaje",agroup="diaper"),
 "消耗品>湿巾与洗护>婴儿湿巾":dict(v1="消耗品>湿巾>婴儿湿巾",amz="Baby Products>Bath & Skincare>Baby Wipes>Disposable Wipes",tt="Baby & Maternity>Bath & Skincare>Baby Wipes>Disposable Wipes",ml="Bebé>Toallitas Humedecidas>Para Bebé",agroup="wipe"),
 "消耗品>湿巾与洗护>婴儿洗衣液":dict(v1="消耗品>洗衣液>婴儿洗衣液",amz="Baby Products>Laundry>Baby Laundry Detergent",tt="Baby & Maternity>Home & Laundry>Baby Laundry Detergent",ml=None,support={"Amazon US","Amazon EU","Shopify","TikTok Shop US"},agroup="laundry"),
 "消耗品>湿巾与洗护>奶瓶清洗剂":dict(v1="消耗品>清洁>奶瓶清洗剂",amz="Baby Products>Feeding>Baby Bottle Cleaners",tt="Baby & Maternity>Feeding>Cleaning Supplies",ml="Bebé>Alimentación>Limpiadores",agroup="cleaning"),
 # 喂养
 "喂养>奶瓶与奶嘴>奶瓶":dict(v1="喂养>奶瓶",amz="Baby Products>Feeding>Baby Bottles",tt="Baby & Maternity>Feeding>Bottles & Nipples>Bottles",ml="Bebé>Alimentación>Mamaderas",agroup="bottle"),
 "喂养>奶瓶与奶嘴>奶嘴":dict(v1="喂养>奶嘴",amz="Baby Products>Feeding>Baby Bottles>Nipples & Rings",tt="Baby & Maternity>Feeding>Bottles & Nipples>Nipples",ml="Bebé>Alimentación>Accesorios para Mamaderas",agroup="nipple"),
 "喂养>奶瓶与奶嘴>吸管杯":dict(v1="喂养>吸管杯",amz="Baby Products>Feeding>Sippy Cups & Straws",tt="Baby & Maternity>Feeding>Drinking Cups & Straws",ml="Bebé>Alimentación>Vasos para Beber",agroup="sippy"),
 "喂养>奶瓶与奶嘴>辅食电器":dict(v1="喂养>辅食电器",amz="Baby Products>Feeding>Baby Food Makers",tt="Baby & Maternity>Feeding>Baby Food Makers",ml="Bebé>Alimentación>Procesadores de Alimentos",agroup="foodmaker"),
 "喂养>奶瓶与奶嘴>恒温水壶":dict(v1="喂养>恒温水壶",amz="Baby Products>Feeding>Baby Kettles & Warmers",tt="Baby & Maternity>Feeding>Baby Kettles & Warmers",ml="Bebé>Alimentación>Hervidores para Bebé",agroup="kettle"),
 # 家居
 "家居>寝具>床品套装":dict(v1="家居>床品>床品套装",amz="Baby Products>Nursery>Bedding>Crib Bedding Sets",tt="Baby & Maternity>Nursery>Bedding>Bedding Sets",ml="Bebé>Ropa de Cama>Juegos de Cama",agroup="bedding_set"),
 "家居>寝具>床笠":dict(v1="家居>床品>床笠",amz="Baby Products>Nursery>Bedding>Mattress Protectors",tt="Baby & Maternity>Nursery>Bedding>Mattress Protectors",ml="Bebé>Ropa de Cama>Protectores de Colchón",agroup="mattress_pad"),
 "家居>寝具>婴儿床垫":dict(v1="家居>床垫>婴儿床垫",amz="Baby Products>Nursery>Mattresses>Crib Mattresses",tt="Baby & Maternity>Nursery>Mattresses>Crib Mattresses",ml="Bebé>Muebles para Bebé>Colchones para Cuna",agroup="crib_mattress"),
 "家居>寝具>婴儿床":dict(v1="家居>婴儿床",amz="Baby Products>Nursery>Baby Cribs & Bassinets>Baby Cribs",tt="Baby & Maternity>Nursery>Cribs & Bassinets>Beds",ml="Bebé>Muebles para Bebé>Cunas",agroup="crib"),
 "家居>寝具>防惊跳睡袋":dict(v1="家居>睡袋>防惊跳睡袋",amz="Baby Products>Nursery>Sleep>Sack Wearable Blankets",tt="Baby & Maternity>Nursery>Sleep>Sleep Sacks",ml="Bebé>Ropa para Dormir>Sacos de Dormir",agroup="sleep_sack"),
 "家居>寝具>床围护栏":dict(v1="家居>安全护栏>床围护栏",amz="Baby Products>Baby Safety>Bed Rails & Guards",tt="Baby & Maternity>Baby Safety>Bed Rails & Guards",ml="Bebé>Seguridad para Bebé>Protectores de Cama",agroup="bedrail"),
 # 洗护
 "洗护>洗护用品>洗发水":dict(v1="洗护>洗护>洗发水",amz="Baby Products>Bath & Skincare>Baby Shampoo",tt="Baby & Maternity>Bath & Skincare>Shampoo",ml="Bebé>Cuidado e Higiene>Shampoo para Bebé",agroup="wash"),
 "洗护>洗护用品>沐浴露":dict(v1="洗护>洗护>沐浴露",amz="Baby Products>Bath & Skincare>Baby Wash",tt="Baby & Maternity>Bath & Skincare>Body Wash",ml="Bebé>Cuidado e Higiene>Jabón Corporal",agroup="wash"),
 "洗护>洗护用品>洗发沐浴二合一":dict(v1="洗护>洗护>洗发沐浴二合一",amz="Baby Products>Bath & Skincare>Baby Wash & Shampoo",tt="Baby & Maternity>Bath & Skincare>2-in-1 Wash",ml="Bebé>Cuidado e Higiene>Jabones 2 en 1",agroup="wash"),
 "洗护>洗护用品>护臀膏":dict(v1="洗护>护肤>护臀膏",amz="Baby Products>Bath & Skincare>Diaper Creams & Ointments",tt="Baby & Maternity>Bath & Skincare>Diaper Cream",ml="Bebé>Cuidado e Higiene>Cremas para Pañal",agroup="diapercream"),
 "洗护>洗护用品>润肤乳":dict(v1="洗护>护肤>润肤乳",amz="Baby Products>Bath & Skincare>Lotions & Moisturizers",tt="Baby & Maternity>Bath & Skincare>Lotions",ml="Bebé>Cuidado e Higiene>Lociones Corporales",agroup="lotion"),
 "洗护>洗护用品>护臀粉":dict(v1="洗护>护肤>护臀粉",amz="Baby Products>Bath & Skincare>Baby Powder",tt="Baby & Maternity>Bath & Skincare>Powder",ml="Bebé>Cuidado e Higiene>Talco para Bebé",agroup="powder"),
 # 玩具
 "玩具>益智玩具>积木":dict(v1="玩具>益智玩具>积木",amz="Baby Products>Toys>Building Toys",tt="Baby & Maternity>Toys>Building Toys",ml="Bebé>Juguetes>Bloques de Construcción",agroup="blocks"),
 "玩具>益智玩具>布书":dict(v1="玩具>益智玩具>布书",amz="Baby Products>Toys>Baby Books & Bath Toys",tt="Baby & Maternity>Toys>Baby Books",ml="Bebé>Juguetes>Libros de Tela",agroup="clothbook"),
 "玩具>益智玩具>早教机":dict(v1="玩具>益智玩具>早教机",amz="Baby Products>Toys>Educational Toys",tt="Baby & Maternity>Toys>Educational Toys",ml="Bebé>Juguetes>Juguetes Educativos",agroup="edutoy"),
 "玩具>益智玩具>拼图":dict(v1="玩具>益智玩具>拼图",amz="Baby Products>Toys>Puzzles",tt="Baby & Maternity>Toys>Puzzles & Logic",ml="Bebé>Juguetes>Rompecabezas",agroup="puzzle"),
 "玩具>游乐与感统>感统球":dict(v1="玩具>感统玩具>感统球",amz="Baby Products>Toys>Activity & Sensory Toys",tt="Baby & Maternity>Toys>Activity & Sensory Toys",ml="Bebé>Juguetes>Pelotas de Actividad",agroup="ball"),
 "玩具>游乐与感统>健身架":dict(v1="玩具>感统玩具>健身架",amz="Baby Products>Toys>Activity Gyms",tt="Baby & Maternity>Toys>Activity Gyms",ml="Bebé>Juguetes>Gimnasios para Bebé",agroup="gym"),
 # 出行
 "出行>婴儿车与出行>轻便婴儿车":dict(v1="出行>婴儿车>轻便婴儿车",amz="Baby Products>Gear>Strollers>Lightweight Strollers",tt="Baby & Maternity>Gear>Strollers>Lightweight Strollers",ml="Bebé>Paseo y Viaje>Carritos>Livianos",agroup="stroller"),
 "出行>婴儿车与出行>双人婴儿车":dict(v1="出行>婴儿车>双人婴儿车",amz="Baby Products>Gear>Strollers>Double Strollers",tt="Baby & Maternity>Gear>Strollers>Double Strollers",ml="Bebé>Paseo y Viaje>Carritos>Gemelos",agroup="stroller"),
 "出行>婴儿车与出行>安全座椅":dict(v1="出行>安全座椅>提篮式安全座椅",amz="Baby Products>Gear>Car Seats",tt="Baby & Maternity>Gear>Car Seats",ml="Bebé>Seguridad para Auto>Sillas de Auto",agroup="carseat"),
 "出行>婴儿车与出行>新生儿提篮":dict(v1="出行>提篮>新生儿提篮",amz="Baby Products>Gear>Travel Systems>Carrycots",tt="Baby & Maternity>Gear>Travel Systems>Carrycots",ml="Bebé>Paseo y Viaje>Cunas de Viaje",agroup="carrycot"),
 "出行>婴儿车与出行>婴儿背带":dict(v1="出行>背带>婴儿背带",amz="Baby Products>Gear>Baby Carriers",tt="Baby & Maternity>Gear>Baby Carriers",ml="Bebé>Porteo>Porteadores",agroup="carrier"),
 "出行>婴儿车与出行>婴儿车配件>婴儿车雨罩":dict(v1="出行>婴儿车配件>婴儿车雨罩",amz="Baby Products>Gear>Strollers>Stroller Accessories>Rain Covers",tt="Baby & Maternity>Gear>Stroller Accessories>Rain Covers",ml="Bebé>Paseo y Viaje>Accesorios para Carritos>Fundas Lluvia",agroup="raincover"),
 "出行>婴儿车与出行>婴儿车配件>防蚊网":dict(v1="出行>婴儿车配件>防蚊网",amz="Baby Products>Gear>Strollers>Stroller Accessories>Mosquito Nets",tt="Baby & Maternity>Gear>Stroller Accessories>Mosquito Nets",ml="Bebé>Paseo y Viaje>Accesorios para Carritos>Redes Anti Mosquitos",agroup="mosquitonet"),
 "出行>婴儿车与出行>婴儿车配件>收纳篮":dict(v1="出行>婴儿车配件>收纳篮",amz="Baby Products>Gear>Strollers>Stroller Accessories>Storage Baskets",tt="Baby & Maternity>Gear>Stroller Accessories>Storage Baskets",ml="Bebé>Paseo y Viaje>Accesorios para Carritos>Organizadores",agroup="basket"),
 "出行>婴儿车与出行>安全座椅配件>安全座椅底座":dict(v1="出行>安全座椅配件>安全座椅底座",amz="Baby Products>Gear>Car Seats>Car Seat Bases",tt="Baby & Maternity>Gear>Car Seats>Bases",ml="Bebé>Seguridad para Auto>Accesorios>Bases",agroup="carseatbase"),
 # 健康
 "健康>健康监测>额温枪":dict(v1="健康>监测>额温枪",amz="Baby Products>Health>Thermometers",tt="Baby & Maternity>Health & Safety>Thermometers",ml="Bebé>Salud>Termómetros",agroup="thermometer"),
 "健康>健康监测>体重秤":dict(v1="健康>监测>体重秤",amz="Baby Products>Health>Scales",tt="Baby & Maternity>Health & Safety>Scales",ml="Bebé>Salud>Básculas",agroup="scale"),
 "健康>健康监测>血氧仪":dict(v1="健康>监测>血氧仪",amz="Baby Products>Health>Pulse Oximeters",tt=None,ml=None,support={"Amazon US","Amazon EU","Shopify"},agroup="oximeter"),
 # 服饰
 "服饰>服饰>连体睡衣":dict(v1="服饰>连体睡衣",amz="Baby Products>Clothing>Sleep & Swaddle>Footed Sleepers",tt="Baby & Maternity>Clothing>Sleepwear",ml="Bebé>Ropa>Bodies de Dormir",agroup="sleepsuit"),
 "服饰>服饰>连体衣":dict(v1="服饰>连体衣",amz="Baby Products>Clothing>One-Pieces>Bodysuits",tt="Baby & Maternity>Clothing>Bodysuits",ml="Bebé>Ropa>Bodies",agroup="bodysuit"),
 "服饰>服饰>帽子":dict(v1="服饰>帽子",amz="Baby Products>Clothing>Hats & Caps",tt="Baby & Maternity>Clothing>Hats",ml="Bebé>Ropa>Gorros y Sombreros",agroup="hat"),
 "服饰>服饰>袜子":dict(v1="服饰>袜子",amz="Baby Products>Clothing>Socks & Tights",tt="Baby & Maternity>Clothing>Socks",ml="Bebé>Ropa>Calcetines",agroup="socks"),
}
for p,d in LEAVES.items():
    d.setdefault("support",ALL)
    d["site_map"]={"Amazon US":d["amz"],"Amazon EU":d["amz"],"TikTok Shop US":d["tt"],"Mercado Libre":d["ml"],"Shopify":p}

# V1→V2 映射：v1规范路径→v2叶子；另设已下线V1节点（无映射）
V1_TO_V2={d["v1"]:p for p,d in LEAVES.items()}
V1_DEPRECATED=["消耗品>纸尿裤>超大码纸尿裤","家居>床品>床单","玩具>感统玩具>爬行垫","喂养>水具>保温杯垫"]

# V1本地类目树节点集（非叶=任一V1叶子真前缀；V1叶子=v1规范路径+下线节点）
V1_LEAVES=set(V1_TO_V2)|set(V1_DEPRECATED)
def v1_is_leaf(p): return p in V1_LEAVES
def v1_is_node(p):
    if v1_is_leaf(p): return True
    for l in V1_LEAVES:
        if l.startswith(p+">"): return True
    return False

# V2平台叶子集合 + 节点集（含祖先）
def plat_key(site):
    if site in ("Amazon US","Amazon EU"): return "Amazon"
    if site=="TikTok Shop US": return "TikTok"
    if site=="Mercado Libre": return "ML"
    return None
PLAT_NODES={"Amazon":set(),"TikTok":set(),"ML":set()}
PLAT_LEAVES={"Amazon":set(),"TikTok":set(),"ML":set()}
PLAT2LOCAL={}
for leaf,d in LEAVES.items():
    for site,node in d["site_map"].items():
        pk=plat_key(site)
        if not node or not pk: continue
        parts=node.split(">")
        for i in range(1,len(parts)+1): PLAT_NODES[pk].add(">".join(parts[:i]))
        PLAT_LEAVES[pk].add(node); PLAT2LOCAL[(site,node)]=leaf
# V1平台节点（废弃节点，用于缺陷注入）：V1平台树=V2树+废弃节点
PLAT_V1_DEPRECATED={
 ("Amazon US","Baby Products>Toys>Activity Balls & Gyms"),
 ("Amazon EU","Baby Products>Toys>Activity Balls & Gyms"),
 ("Mercado Libre","Bebé>Alimentación>Vasos de Aprendizaje"),
 ("Amazon US","Baby Products>Gear>Strollers"),          # 中间层（非叶）
 ("TikTok Shop US","Baby & Maternity>Bath & Skincare"), # 中间层（非叶）
}

# ---------------- 属性规范 V2 ----------------
ATTR_SPEC={
 "diaper":{"适用月龄":("enum","NB/S/M/L/XL"),"尺码":("enum","NB/NB+/S/M/L/XL"),"单件净重":("num","g"),"包装片数":("num","片"),"材质":("enum","无香型/淡香型/草本型")},
 "wipe":{"适用月龄":("enum","新生儿/婴儿/幼儿"),"抽数":("num","抽"),"材质":("enum","棉柔/无纺布/植萃棉"),"是否含酒精":("enum","Y/N")},
 "laundry":{"容量":("num","ml"),"类型":("enum","洗衣凝珠/洗衣液/洗衣皂"),"是否婴幼儿专用":("enum","Y/N")},
 "cleaning":{"容量":("num","ml"),"成分":("enum","植物酶/氨基酸/小苏打"),"是否食品接触级":("enum","Y/N")},
 "bottle":{"容量":("enum","150ml/180ml/250ml/300ml/350ml"),"材质":("enum","PPSU/PP/玻璃/硅胶"),"奶嘴流速":("enum","慢流/中流/快流"),"是否防胀气":("enum","Y/N")},
 "nipple":{"适用月龄":("enum","0-3月/3-6月/6月+"),"流速":("enum","慢流/中流/快流"),"材质":("enum","硅胶/乳胶"),"口径":("num","mm")},
 "sippy":{"容量":("enum","150ml/200ml/250ml/300ml"),"材质":("enum","PP/PPSU/不锈钢/硅胶"),"吸管材质":("enum","PP/硅胶/不锈钢"),"适用月龄":("enum","6月+/1岁+/2岁+")},
 "foodmaker":{"功率":("num","W"),"容量":("num","ml"),"材质":("enum","PP/PPSU/不锈钢"),"适用月龄":("enum","4月+/6月+/8月+")},
 "kettle":{"容量":("num","L"),"功率":("num","W"),"保温时长":("num","h"),"材质":("enum","PP/不锈钢/玻璃")},
 "bedding_set":{"尺寸":("enum","120×150cm/140×200cm/150×200cm/其它定制"),"件数":("num","件"),"材质":("enum","纯棉/混纺/竹纤维/莫代尔"),"适用床型":("enum","婴儿床/儿童床/成人床通用")},
 "mattress_pad":{"尺寸":("num","cm"),"材质":("enum","纯棉/混纺/竹纤维"),"是否防水":("enum","Y/N")},
 "crib_mattress":{"尺寸":("num","cm"),"材质":("enum","椰棕/乳胶/记忆棉/弹簧/椰棕+乳胶"),"厚度":("num","cm"),"硬度":("enum","软/适中/硬")},
 "crib":{"尺寸":("num","cm"),"材质":("enum","原木/松木/环保板材"),"是否可折叠":("enum","Y/N"),"承重":("num","kg")},
 "sleep_sack":{"尺码":("enum","NB/S/M/L/XL"),"TOG值":("num","tog"),"材质":("enum","纯棉/竹纤维/抓绒")},
 "bedrail":{"长度":("num","cm"),"材质":("enum","棉/网布/海绵包边"),"适用床围长度":("num","cm")},
 "wash":{"容量":("num","ml"),"成分类型":("enum","无硅油/氨基酸/草本/无添加"),"适用月龄":("enum","0月+/3月+/6月+"),"是否含酒精":("enum","Y/N")},
 "diapercream":{"容量":("num","g"),"含氧化锌":("enum","Y/N"),"适用月龄":("enum","0月+/3月+/6月+")},
 "lotion":{"容量":("num","ml"),"成分":("enum","无香/低敏/草本"),"适用月龄":("enum","0月+/3月+/6月+")},
 "powder":{"容量":("num","g"),"成分":("enum","玉米淀粉/天然矿物"),"是否扑粉型":("enum","Y/N")},
 "blocks":{"件数":("num","pcs"),"材质":("enum","木质/ABS/硅胶"),"适用年龄":("enum","6月+/1岁+/3岁+/6岁+"),"是否含小零件":("enum","Y/N")},
 "clothbook":{"页数":("num","页"),"材质":("enum","布书/纸板书/洞洞书"),"适用月龄":("enum","0月+/3月+/6月+")},
 "edutoy":{"功能":("enum","点读/跟读/点阵/双语"),"屏幕尺寸":("num","inch"),"适用年龄":("enum","6月+/1岁+/3岁+")},
 "puzzle":{"件数":("num","pcs"),"材质":("enum","木质/纸质/布质"),"适用年龄":("enum","1岁+/3岁+/6岁+")},
 "ball":{"直径":("num","cm"),"材质":("enum","PVC/TPE/TPR"),"是否防爆":("enum","Y/N")},
 "gym":{"适用月龄":("enum","0月+/3月+/6月+"),"材质":("enum","PP/不锈钢/木质"),"是否可折叠":("enum","Y/N")},
 "stroller":{"折叠尺寸":("num","cm"),"承重":("num","kg"),"轮径":("num","inch"),"是否可坐躺":("enum","Y/N")},
 "carseat":{"重量":("num","kg"),"身高范围":("enum","45-75cm/50-87cm/60-105cm"),"是否ISOFIX":("enum","Y/N"),"认证":("enum","ECE R44-04/ECE R129/i-Size")},
 "carrycot":{"重量":("num","kg"),"适用月龄":("enum","0-6月/0-9月/0-12月"),"约束方式":("enum","手提背带/汽车安全带/ISOFIX底座连接")},
 "carrier":{"承重":("num","kg"),"适用月龄":("enum","0月+/3月+/6月+"),"携带方式":("enum","前抱/后抱/腰凳/四季通用")},
 "raincover":{"适配车型":("enum","BB-1000/BB-1100/通用"),"材质":("enum","涤纶/牛津布/TPU"),"防水等级":("num","mm")},
 "mosquitonet":{"适配车型":("enum","BB-1000/BB-1100/通用"),"网眼密度":("num","目"),"材质":("enum","涤纶/尼龙")},
 "basket":{"适配车型":("enum","BB-1000/BB-1100/通用"),"容量":("num","L"),"材质":("enum","涤纶/帆布")},
 "carseatbase":{"适配座椅":("enum","CS-200/通用"),"固定方式":("enum","ISOFIX/LATCH")},
 "thermometer":{"测温精度":("num","°C"),"是否医用认证":("enum","Y/N"),"适用月龄":("enum","0月+/3月+/6月+/全年龄")},
 "scale":{"量程":("num","kg"),"精度":("num","g"),"是否医用认证":("enum","Y/N")},
 "oximeter":{"测量参数":("enum","血氧+脉率/血氧+脉率+灌注指数"),"适用月龄":("enum","0月+/1岁+/全年龄"),"是否医用认证":("enum","Y/N")},
 "sleepsuit":{"尺码":("enum","NB/S/M/L/XL/XXL"),"材质":("enum","纯棉/竹纤维/莫代尔/加厚保暖棉"),"适用月龄":("enum","0月+/3月+/6月+"),"产品形态":("enum","连体睡衣/连体衣/分体套装")},
 "bodysuit":{"尺码":("enum","NB/S/M/L/XL"),"材质":("enum","纯棉/竹纤维/莫代尔"),"适用月龄":("enum","0月+/3月+/6月+"),"袖型":("enum","长袖/短袖/无袖")},
 "hat":{"尺码":("enum","NB/S/M/L"),"材质":("enum","纯棉/防晒布"),"UPF等级":("enum","UPF30+/UPF50+/无")},
 "socks":{"尺码":("enum","NB/S/M/L"),"材质":("enum","纯棉/竹纤维"),"双数":("num","双")},
}
NUM_UNIT_RE={
 "g":re.compile(r"^-?\d+(\.\d+)?g$"),"片":re.compile(r"^-?\d+片$"),"抽":re.compile(r"^-?\d+抽$"),
 "ml":re.compile(r"^-?\d+(\.\d+)?ml$"),"L":re.compile(r"^-?\d+(\.\d+)?L$"),"W":re.compile(r"^-?\d+W$"),
 "h":re.compile(r"^-?\d+(\.\d+)?h$"),"件":re.compile(r"^-?\d+件$"),
 "cm":re.compile(r"^-?\d+(\.\d+)?(×\d+(\.\d+)?)*cm$"),"kg":re.compile(r"^-?\d+(\.\d+)?kg$"),
 "inch":re.compile(r"^-?\d+(\.\d+)?inch$"),"mm":re.compile(r"^-?\d+mm$"),"页":re.compile(r"^-?\d+页$"),
 "pcs":re.compile(r"^-?\d+pcs$"),"tog":re.compile(r"^-?\d+(\.\d+)?tog$"),"°C":re.compile(r"^[±+\-]?\d+(\.\d+)?°C$"),
 "目":re.compile(r"^-?\d+目$"),"双":re.compile(r"^-?\d+双$"),
}
COMBO_ATTRS={("edutoy","功能"),("carrier","携带方式")}
def spec_ok(g,a,sp,v):
    kind,allowed=sp
    if kind=="enum":
        opts=allowed.split("/")
        if (g,a) in COMBO_ATTRS:
            parts=v.split("+"); return all(p in opts for p in parts) and len(parts)<=3
        return v in opts
    return bool(NUM_UNIT_RE[allowed].match(v))
def spec_text(g,a,sp):
    kind,allowed=sp
    if kind=="enum":
        t=f"枚举值：{allowed}"
        if (g,a) in COMBO_ATTRS: t+="（可用+组合，最多3项）"
        return t
    return f"数值+单位{allowed}（如12{allowed}）"

# ---------------- SKU 清单 ----------------
# tuple: code,name,v2leaf,attrs,sites[,cur_v1,mounts_overrides,grp]
D="消耗品>纸尿裤>日用纸尿裤"; N="消耗品>纸尿裤>夜用纸尿裤"; L="消耗品>纸尿裤>拉拉裤"
W="消耗品>湿巾与洗护>婴儿湿巾"; LD="消耗品>湿巾与洗护>婴儿洗衣液"; CL="消耗品>湿巾与洗护>奶瓶清洗剂"
BOT="喂养>奶瓶与奶嘴>奶瓶"; NIP="喂养>奶瓶与奶嘴>奶嘴"; SIP="喂养>奶瓶与奶嘴>吸管杯"; FMK="喂养>奶瓶与奶嘴>辅食电器"; KET="喂养>奶瓶与奶嘴>恒温水壶"
BDS="家居>寝具>床品套装"; PAD="家居>寝具>床笠"; MAT="家居>寝具>婴儿床垫"; CRB="家居>寝具>婴儿床"; SCK="家居>寝具>防惊跳睡袋"; BRL="家居>寝具>床围护栏"
SHA="洗护>洗护用品>洗发水"; BOTW="洗护>洗护用品>沐浴露"; TIN="洗护>洗护用品>洗发沐浴二合一"; DPC="洗护>洗护用品>护臀膏"; LOT="洗护>洗护用品>润肤乳"; POW="洗护>洗护用品>护臀粉"
BLK="玩具>益智玩具>积木"; CBK="玩具>益智玩具>布书"; EDT="玩具>益智玩具>早教机"; PZL="玩具>益智玩具>拼图"; BAL="玩具>游乐与感统>感统球"; GYM="玩具>游乐与感统>健身架"
LS="出行>婴儿车与出行>轻便婴儿车"; DS="出行>婴儿车与出行>双人婴儿车"; CAR="出行>婴儿车与出行>安全座椅"; COT="出行>婴儿车与出行>新生儿提篮"; CRR="出行>婴儿车与出行>婴儿背带"
RNW="出行>婴儿车与出行>婴儿车配件>婴儿车雨罩"; MSH="出行>婴儿车与出行>婴儿车配件>防蚊网"; BST="出行>婴儿车与出行>婴儿车配件>收纳篮"; CBS="出行>婴儿车与出行>安全座椅配件>安全座椅底座"
TMP_="健康>健康监测>额温枪"; SCL="健康>健康监测>体重秤"; OXI="健康>健康监测>血氧仪"
SLP="服饰>服饰>连体睡衣"; BOD="服饰>服饰>连体衣"; HAT="服饰>服饰>帽子"; SCK2="服饰>服饰>袜子"

def A(**kw): return kw
SKUS=[
 # (code,name,v2,attrs,sites[,cur,mounts{site:node},grp])
 ("NB-DB01","日用纸尿裤 NB码 52片",D,A(适用月龄="NB",尺码="NB",单件净重="42g",包装片数="52片",材质="无香型"),ALL),
 ("NB-DB02","日用纸尿裤 S码 64片",D,A(适用月龄="S",尺码="S",单件净重="38g",包装片数="64片",材质="无香型"),ALL),
 ("NB-DB03","夜用纸尿裤 L码 36片",N,A(适用月龄="L",尺码="L",单件净重="55g",包装片数="36片",材质="淡香型"),ALL),
 ("NB-DB04","拉拉裤 M码 26片",L,A(适用月龄="M",尺码="M",单件净重="36g",包装片数="26片",材质="无香型"),ALL),
 ("NB-DB05","拉拉裤 L码 22片",L,A(适用月龄="L",尺码="L",单件净重="40g",包装片数="22片",材质="草本型"),ALL),
 ("NB-DB06","日用纸尿裤 XL码 28片",D,A(适用月龄="XL",尺码="XL",单件净重="48g",包装片数="28片",材质="无香型"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},"消耗品>纸尿裤"),
 ("NB-DB07","日用纸尿裤 NB码 44片",D,A(适用月龄="NB",尺码="NB",单件净重="40g",包装片数="44片",材质="草本型"),ALL),
 ("NB-DB08","超大码纸尿裤 XL+ 20片",D,A(适用月龄="XL",尺码="XL",单件净重="52g",包装片数="20片",材质="无香型"),ALL,"消耗品>纸尿裤>超大码纸尿裤"),
 ("NB-DB09","日用纸尿裤 M码 76片",D,A(适用月龄="M",尺码="M",单件净重="36g",包装片数="76片",材质="淡香型"),{"Amazon US","Amazon EU","Shopify"},"待归类"),
 ("NB-DB10","日用纸尿裤 S码 80片",D,A(适用月龄="S",尺码="S",单件净重="34g",包装片数="80片",材质="无香型"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},{"Amazon US":"Baby Products>Diapering>Diapers>Overnight Diapers"}),
 ("NB-DB11","夜用纸尿裤 M码 40片",N,A(适用月龄="M",尺码="M",单件净重="52g",材质="淡香型"),ALL),
 ("NB-DB12","日用纸尿裤 S码 变体A",D,A(适用月龄="S",尺码="S",单件净重="38g",包装片数="64片",材质="无香型"),ALL,"消耗品>纸尿裤>夜用纸尿裤",None,"G-DIAP1"),
 ("NB-DB13","日用纸尿裤 M码 变体B",D,A(适用月龄="M",尺码="M",单件净重="36g",包装片数="76片",材质="无香型"),ALL,None,None,"G-DIAP1"),
 ("NB-DB14","日用纸尿裤 L码 变体C",D,A(适用月龄="L",尺码="L",单件净重="40g",包装片数="56片",材质="淡香型"),ALL,None,None,"G-DIAP1"),
 ("NB-WI01","婴儿湿巾 80抽装",W,A(适用月龄="婴儿",抽数="80抽",材质="棉柔",是否含酒精="N"),ALL),
 ("NB-WI02","婴儿湿巾 120抽装",W,A(适用月龄="婴儿",抽数="120抽",材质="植萃棉",是否含酒精="N"),ALL),
 ("NB-WI03","大包装湿巾 200抽",W,A(适用月龄="幼儿",抽数="200抽",材质="无纺布",是否含酒精="N"),ALL),
 ("NB-LD01","婴儿洗衣液 凝珠 40粒",LD,A(容量="1000ml",类型="洗衣凝珠",是否婴幼儿专用="Y"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"}),
 ("NB-LD02","婴儿洗衣液 2L装",LD,A(容量="2000ml",类型="洗衣液",是否婴幼儿专用="Y"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"}),
 ("NB-CL01","奶瓶清洗剂 500ml",CL,A(容量="500ml",成分="植物酶",是否食品接触级="Y"),ALL),
 ("BF-150","防胀气奶瓶 250ml PPSU",BOT,A(容量="250ml",材质="PPSU",奶嘴流速="慢流",是否防胀气="Y"),ALL),
 ("BF-160","恒温水壶 1.2L",KET,A(容量="1.2L",功率="600W",保温时长="8h",材质="PP"),ALL,"喂养>水具>保温杯垫"),
 ("BF-170","吸管杯 300ml 不锈钢",SIP,A(容量="300ml",材质="不锈钢",吸管材质="不锈钢",适用月龄="1岁+"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},"待归类"),
 ("KW-01","恒温水壶 0.8L 保温",KET,A(容量="0.8L",功率="500W",保温时长="6h",材质="不锈钢"),ALL),
 ("NP-01","硅胶奶嘴 慢流 0-3月",NIP,A(适用月龄="0-3月",流速="慢流",材质="硅胶",口径="21mm"),ALL,"喂养>奶瓶"),
 ("NP-02","硅胶奶嘴 中流 3-6月",NIP,A(适用月龄="3-6月",流速="中流",材质="硅胶",口径="21mm"),ALL),
 ("FM-02","多功能辅食机",FMK,A(功率="300W",容量="600ml",材质="PPSU",适用月龄="6月+"),ALL),
 ("SP-01","吸管杯 200ml PP",SIP,A(容量="200ml",材质="PP",吸管材质="PP",适用月龄="6月+"),ALL),
 ("SP-02","吸管杯 250ml PPSU",SIP,A(容量="250ml",材质="PPSU",吸管材质="硅胶",适用月龄="1岁+"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},{"Mercado Libre":"Bebé>Alimentación>Vasos de Aprendizaje"}),
 ("BS-4P","床品套装 五件套 140×200",BDS,A(尺寸="140×200cm",件数="5件",材质="纯棉",适用床型="成人床通用"),ALL),
 ("BS-5P","床笠 纯棉 150×200",PAD,A(尺寸="150×200cm",材质="纯棉",是否防水="N"),ALL),
 ("BS-6P","床品套装 四件套 120×150",BDS,A(尺寸="120×150cm",件数="4件",材质="竹纤维",适用床型="婴儿床"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},"家居>床品>床单"),
 ("BS-7P","床笠 防水款 130×190",PAD,A(尺寸="130×190cm",材质="混纺",是否防水="Y"),{"Amazon US","Amazon EU","Shopify"},"待归类"),
 ("CM-90","婴儿床垫 椰棕+乳胶 60×120",MAT,A(尺寸="60×120cm",材质="椰棕+乳胶",厚度="8cm",硬度="适中"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},{"TikTok Shop US":"Baby & Maternity>Nursery>Mattresses"}),
 ("CM-95","婴儿床 免安装 折叠款",CRB,A(尺寸="125×65cm",材质="原木",是否可折叠="Y",承重="30kg"),ALL,"家居>床品"),
 ("CM-96","婴儿床垫 乳胶款 70×130",MAT,A(尺寸="70×130cm",材质="乳胶",厚度="10cm",硬度="婴幼儿通用"),ALL),
 ("CR-01","实木婴儿床 静音轮",CRB,A(尺寸="130×70cm",材质="松木",是否可折叠="N",承重="35kg"),ALL),
 ("SS-01","防惊跳睡袋 M码 1.0tog",SCK,A(尺码="M",TOG值="1.0tog",材质="纯棉"),ALL),
 ("SS-02","防惊跳睡袋 L码 2.5tog",SCK,A(尺码="L",TOG值="2.5tog",材质="竹纤维"),ALL),
 ("BR-01","床围护栏 通用款",BRL,A(长度="180cm",材质="棉",适用床围长度="150cm"),ALL),
 ("SH-300","洗发沐浴二合一 500ml",TIN,A(容量="500ml",成分类型="氨基酸",适用月龄="0月+",是否含酒精="N"),ALL),
 ("SH-310","婴儿沐浴露 400ml",BOTW,A(容量="400ml",成分类型="无硅油",适用月龄="3月+",是否含酒精="N"),ALL),
 ("SH-320","婴儿洗发水 300ml",SHA,A(容量="300ml",成分类型="草本",适用月龄="3月+",是否含酒精="N"),ALL),
 ("SH-330","护臀膏 100g 氧化锌",DPC,A(容量="100g",含氧化锌="Y",适用月龄="0月+"),ALL,"洗护>洗护>沐浴露"),
 ("SH-335","润肤乳 200ml 低敏",LOT,A(容量="200ml",成分="低敏",适用月龄="0月+"),ALL),
 ("SH-340","护臀粉 50g 玉米淀粉",POW,A(容量="50g",成分="玉米淀粉",是否扑粉型="Y"),ALL),
 ("SH-350","洗发沐浴二合一 750ml",TIN,A(容量="750ml",成分类型="无添加",适用月龄="6月+",是否含酒精="N"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},{"TikTok Shop US":"Baby & Maternity>Bath & Skincare>Body Wash"}),
 ("SH-360","婴儿洗发水 250ml",SHA,A(容量="250ml",成分类型="无硅油",适用月龄="全年龄",是否含酒精="N"),ALL),
 ("SH-370","婴儿沐浴露 500ml",BOTW,A(容量="500ml",成分类型="氨基酸",适用月龄="0月+",是否含酒精="N"),ALL,"洗护"),
 ("BS-300","婴儿洗发沐浴二合一 600ml",TIN,A(容量="600ml",成分类型="草本",适用月龄="3月+",是否含酒精="N"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},{"TikTok Shop US":"Baby & Maternity>Bath & Skincare"}),
 ("TK-100","早教积木 100pcs",BLK,A(件数="100pcs",材质="木质",适用年龄="3岁+",是否含小零件="Y"),ALL),
 ("TK-200","婴儿布书 翻翻书",CBK,A(页数="10页",材质="布书",适用月龄="0月+"),ALL,"玩具>益智玩具>早教机"),
 ("TK-210","点读早教机 双语",EDT,A(功能="点读+跟读",屏幕尺寸="5inch",适用年龄="1岁+"),ALL),
 ("TK-220","动物拼图 24片",PZL,A(件数="24pcs",材质="木质",适用年龄="3岁+"),ALL),
 ("TK-310","爬行垫 加厚款",BAL,A(直径="120cm",材质="TPE",是否防爆="Y"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},"玩具"),
 ("TK-320","早教布书 启蒙款",CBK,A(页数="8页",材质="洞洞书",适用月龄="3月+"),{"Amazon US","Shopify","TikTok Shop US"},"待归类"),
 ("TK-330","数字拼图 50片",PZL,A(件数="50pcs",材质="纸质",适用年龄="6岁+"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},{"Mercado Libre":"Bebé>Juguetes>Juguetes Educativos"}),
 ("TK-340","点阵早教机",EDT,A(功能="点阵",屏幕尺寸="4inch",适用年龄="1岁+"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},{"TikTok Shop US":"Baby & Maternity>Toys>Building Toys"}),
 ("TK-350","积木套装 200pcs",BLK,A(件数="200pcs",材质="ABS",适用年龄="6岁+"),ALL),
 ("SW-60","感统触觉球 20cm",BAL,A(直径="20cm",材质="TPE",是否防爆="Y"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},{"Amazon US":"Baby Products>Toys>Activity Balls & Gyms","Amazon EU":"Baby Products>Toys>Activity Balls & Gyms"}),
 ("SW-61","感统球 套装3只",BAL,A(直径="15cm",材质="PVC",是否防爆="Y"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},"玩具>益智玩具>积木"),
 ("SW-62","婴儿健身架 可折叠",GYM,A(适用月龄="0月+",材质="PP",是否可折叠="Y"),ALL),
 ("BB-1000","轻便婴儿车 一键折叠",LS,A(折叠尺寸="80×45×30cm",承重="25kg",轮径="6inch",是否可坐躺="Y"),ALL),
 ("BB-1200","超轻便婴儿车 4.9kg",LS,A(折叠尺寸="75×40×28cm",承重="22kg",轮径="5.5inch",是否可坐躺="N"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},{"TikTok Shop US":"Baby & Maternity>Gear>Strollers>Double Strollers"}),
 ("BB-1210","双人婴儿车 并排款",DS,A(折叠尺寸="85×50×35cm",承重="25KG",轮径="7inch",是否可坐躺="Y"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"}),
 ("CS-200","提篮式安全座椅 0-13kg",CAR,A(重量="4.8kg",身高范围="45-75cm",是否ISOFIX="N",认证="ECE R44-04"),ALL),
 ("CS-300","安全座椅 isofix款",CAR,A(重量="7.5kg",身高范围="50-87cm",是否ISOFIX="Y",认证="ECE R129"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"}),
 ("CS-310","安全座椅底座 ISOFIX",CBS,A(适配座椅="CS-200",固定方式="ISOFIX"),{"Amazon US","Amazon EU","Shopify"},{"Amazon US":"Baby Products>Gear>Strollers","Amazon EU":"Baby Products>Gear>Strollers"}),
 ("MB-300","新生儿提篮 手提款",COT,A(重量="3.2kg",适用月龄="0-6月",约束方式="手提背带"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"},"出行>安全座椅>提篮式安全座椅"),
 ("MB-310","新生儿提篮 汽车安全带款",COT,A(重量="3.5kg",适用月龄="0-9月",约束方式="汽车安全带"),{"Amazon US","Amazon EU","Shopify"}),
 ("BC-01","婴儿背带 四季款",CRR,A(承重="20kg",适用月龄="3月+",携带方式="前抱+后抱"),ALL),
 ("RA-01","婴儿车雨罩 通用",RNW,A(适配车型="通用",材质="牛津布",防水等级="3000mm"),ALL),
 ("MN-01","婴儿车防蚊网",MSH,A(适配车型="BB-1000",网眼密度="300目",材质="涤纶"),ALL),
 ("BK-01","婴儿车收纳篮",BST,A(适配车型="BB-1100",容量="5L",材质="帆布"),ALL),
 ("HT-01","额温枪 医用级",TMP_,A(测温精度="0.1°C",是否医用认证="Y",适用月龄="全年龄"),ALL),
 ("HT-02","婴儿体重秤 20kg",SCL,A(量程="20kg",精度="5g",是否医用认证="N"),ALL),
 ("HT-03","血氧仪 婴幼儿款",OXI,A(测量参数="血氧+脉率+灌注指数",适用月龄="1岁+",是否医用认证="Y"),{"Amazon US","Amazon EU","Shopify"},"待归类"),
 ("HT-04","血氧仪 成人婴通用",OXI,A(测量参数="血氧+脉率",适用月龄="全年龄",是否医用认证="N"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US","Mercado Libre"}),
 ("AP-01","连体睡衣 纯棉 12M",SLP,A(尺码="XL",材质="纯棉",适用月龄="6月+",产品形态="连体睡衣"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},"待归类"),
 ("AP-02","连体衣 短袖 6-9M",BOD,A(尺码="M",材质="纯棉",适用月龄="6月+",袖型="短袖"),ALL),
 ("AP-03","婴儿帽 防晒款",HAT,A(尺码="M",材质="防晒布",UPF等级="UPF50+"),ALL),
 ("AP-04","婴儿袜 3双装",SCK2,A(尺码="M",材质="竹纤维",双数="3双"),ALL),
 ("SS-10","连体睡衣 加厚保暖款",SLP,A(尺码="L",材质="加厚保暖棉",适用月龄="3月+",产品形态="连体睡衣"),{"Amazon US","Amazon EU","Shopify","TikTok Shop US"},"服饰>连体衣"),
]
print("SKU count:",len(SKUS))

# ---------------- 解析SKU ----------------
def parse_sku(t):
    code,name,v2,attrs,sites=t[0],t[1],t[2],t[3],t[4]
    cur=None; mounts={}; grp=None
    for x in t[5:]:
        if isinstance(x,str) and ">" in x or (isinstance(x,str) and x in ("待归类","玩具","洗护")):
            if cur is None: cur=x
        elif isinstance(x,dict): mounts.update(x)
        elif isinstance(x,str): grp=x
    if cur is None: cur=LEAVES[v2]["v1"]
    return dict(code=code,name=name,v2=v2,attrs=attrs,sites=set(sites),cur=cur,mounts=mounts,grp=grp)

SK=[parse_sku(t) for t in SKUS]
assert len({s["code"] for s in SK})==len(SK), "dup sku codes"

# ---------------- 核验引擎 ----------------
DEFECTS=[]
def add(sku,rule,typ,loc,cur_val,sug_val,sev,advice):
    DEFECTS.append(dict(sku=sku["code"],name=sku["name"],rule=rule,typ=typ,loc=loc,
                        cur_val=cur_val,sug_val=sug_val,sev=sev,advice=advice))

V2_BY_V1={d["v1"]:p for p,d in LEAVES.items()}
for s in SK:
    leaf=s["v2"]; d=LEAVES[leaf]; ag=d["agroup"]
    cur=s["cur"]
    if cur=="待归类":
        add(s,"MT-001","V1类目待归类","ERP",cur,f"按MT-002判定归属并回填V1→V2映射","P1","类目运营补录V1类目，经节点对照表映射至V2叶子")
    elif cur in V1_DEPRECATED:
        add(s,"MT-002","V1节点已下线无映射","ERP",cur,"V2无对应节点，须重新归类","P0","该V1节点已下线：产品线调整，按商品属性重新判定V2叶子并同步平台")
    elif cur in V2_BY_V1:
        mapped=V2_BY_V1[cur]
        if mapped!=leaf:
            add(s,"MT-003","V1映射叶子与目标不符（近义误分）","ERP",f"{cur}→{mapped}",f"{leaf}","P1","更正ERP类目至正确V1节点；核查同系列SKU是否同错")
    elif v1_is_leaf(cur):
        add(s,"MT-003","V1映射叶子与目标不符","ERP",cur,leaf,"P1","更正ERP类目")
    elif v1_is_node(cur):
        add(s,"MT-002","V1类目挂载非叶子节点","ERP",cur,f"{LEAVES[leaf]['v1']}","P1","ERP类目下沉至V1叶子节点后再映射V2")
    else:
        add(s,"MT-002","V1类目路径不存在","ERP",cur,f"{LEAVES[leaf]['v1']}","P1","修正ERP类目路径拼写，按节点对照表重挂")
    for site in sorted(s["sites"]):
        if site not in d["support"]:
            add(s,"MT-006","目标站点不支持该类目","目标站点",site,"移除该站点或改挂支持类目","P1","从目标站点列表剔除，或评估是否上架至平台支持的同义叶子")
            continue
        node=s["mounts"].get(site) or d["site_map"].get(site)
        if site=="Shopify":
            if node!=leaf: add(s,"MT-005","Shopify类目与本地V2叶子不一致","Shopify",node,leaf,"P1","Shopify类目=本地V2叶子路径，回写")
            continue
        pk=plat_key(site)
        if node is None:
            add(s,"MT-004","平台节点缺失","平台挂载",site+"（空）",d["site_map"][site],"P0","补齐平台挂载节点")
        elif node in PLAT_LEAVES[pk]:
            mapped=PLAT2LOCAL.get((site,node))
            if mapped!=leaf:
                add(s,"MT-005","平台挂载节点映射回不同本地叶子（跨站不一致）","平台挂载",f"{site}:{node}",f"{site}:{d['site_map'][site]}","P1","回写平台节点至本地V2叶子对应节点，保证跨站一致")
        elif node in PLAT_NODES[pk]:
            add(s,"MT-004","平台挂载非叶子节点","平台挂载",f"{site}:{node}",d["site_map"][site],"P0","平台挂载必须为叶子节点，迁移至"+d["site_map"][site])
        else:
            add(s,"MT-004","平台节点已废弃/不存在","平台挂载",f"{site}:{node}",d["site_map"][site],"P0","V2平台树无此节点，须迁移至"+d["site_map"][site])
    for an,sp in ATTR_SPEC[ag].items():
        if an not in s["attrs"] or s["attrs"][an] in (None,""):
            add(s,"MT-008","必填属性缺失","商品属性",an+"（空）",spec_text(ag,an,sp),"P2","补齐属性值后重新提交类目审核")
        elif not spec_ok(ag,an,sp,str(s["attrs"][an])):
            add(s,"MT-008","属性值不规范","商品属性",f"{an}={s['attrs'][an]}",spec_text(ag,an,sp),"P2","按V2属性规范改写属性值")
groups=defaultdict(list)
for s in SK:
    if s["grp"]: groups[s["grp"]].append(s)
for g,members in groups.items():
    mapped={}
    for s in members:
        if s["cur"] in V2_BY_V1: mapped[s["code"]]=V2_BY_V1[s["cur"]]
        elif s["cur"]==LEAVES[s["v2"]]["v1"]: mapped[s["code"]]=s["v2"]
        else: mapped[s["code"]]=None
    vals=set(mapped.values())-{None}
    if len(vals)>1:
        for s in members:
            if mapped[s["code"]]!=s["v2"]:
                add(s,"MT-007","变体组内类目不一致","ERP",s["cur"],f"与同组变体一致→{s['v2']}","P1","同组变体须挂同一本地叶子，更正后复核")

seen=set(); U=[]
for d_ in DEFECTS:
    k=(d_["sku"],d_["rule"],d_["loc"],d_["cur_val"])
    if k not in seen: seen.add(k); U.append(d_)
DEFECTS=U
defect_skus={d_["sku"] for d_ in DEFECTS}
clean_skus=[s for s in SK if s["code"] not in defect_skus]
sev_c=Counter(d_["sev"] for d_ in DEFECTS)
rule_c=Counter(d_["rule"] for d_ in DEFECTS)
print("SKU count:",len(SK),"defect records:",len(DEFECTS),"defect SKUs:",len(defect_skus),"clean SKUs:",len(clean_skus))
print("sev:",dict(sev_c),"rules:",dict(rule_c))
json.dump(dict(total=len(SK),defects=DEFECTS,skus=[{k:(sorted(v) if isinstance(v,set) else v) for k,v in s.items()} for s in SK]),
          open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1,default=str)

# ---------------- Excel 输出 ----------------
HDR=Font(bold=True,color="FFFFFF"); HF=PatternFill("solid",fgColor="305496")
WR=Alignment(wrap_text=True,vertical="top"); PF=PatternFill("solid",fgColor="FFF2CC")
def sheet(wb,name,headers,rows,widths=None):
    ws=wb.create_sheet(name)
    ws.append(headers)
    for c in ws[1]: c.font=HDR; c.fill=HF; c.alignment=Alignment(wrap_text=True,vertical="center")
    for r in rows: ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment=WR
    if widths:
        for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes="A2"
    return ws

os.makedirs(ATT,exist_ok=True); os.makedirs(DEL,exist_ok=True)
def save(wb,path): wb.save(path); print("written",path)

# ===== 附件01 存量挂载清单 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for s in SK:
    d=LEAVES[s["v2"]]
    def m(site):
        if site not in s["sites"]: return "—"
        node=s["mounts"].get(site) or d["site_map"].get(site)
        if node is None: return "（平台不支持）"
        return node
    rows.append([s["code"],s["name"],s["cur"],"在售","、".join(sorted(s["sites"])),
                 m("Amazon US") if "Amazon US" in s["sites"] else (m("Amazon EU") if "Amazon EU" in s["sites"] else "—"),
                 m("TikTok Shop US"),m("Mercado Libre"),m("Shopify"),
                 ("变体组:"+s["grp"]) if s["grp"] else ""])
sheet(wb,"存量挂载清单",
 ["SKU编码","商品名称","当前ERP类目(V1)","商品状态","目标站点","Amazon挂载节点","TikTok Shop挂载节点","Mercado Libre挂载节点","Shopify类目","备注"],
 rows,[11,26,30,8,34,52,52,52,34,14])
save(wb,os.path.join(ATT,"附件01_在售SKU存量挂载清单.xlsx"))

# ===== 附件02 类目树V2与节点对照 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
lv=sorted(LEAVES.items())
rows=[[p.split(">")[0],p.split(">")[1],p.split(">")[2],p,d["agroup"],"、".join(sorted(d["support"]))] for p,d in lv]
sheet(wb,"V2本地类目树",["一级类目","二级类目","三级类目(叶子)","完整路径","属性组","目标站点支持"],rows,[12,14,26,44,12,40])
rows=[]
for v1 in sorted(set(V1_TO_V2)|set(V1_DEPRECATED)):
    if v1 in V1_DEPRECATED: rows.append([v1,"已下线","—","—","V2无对应节点，须重新归类"])
    else:
        v2=V1_TO_V2[v1]; d=LEAVES[v2]
        rows.append([v1,"有效",v2.split(">")[0]+">"+v2.split(">")[1]+">"+v2.split(">")[2],d["agroup"],"自动映射"])
sheet(wb,"V1→V2节点对照",["V1类目节点","V1状态","映射至V2叶子","属性组","迁移方式"],rows,[40,8,44,12,22])
rows=[]
for site in ["Amazon US","Amazon EU","TikTok Shop US","Mercado Libre"]:
    pk=plat_key(site); seen=set()
    for p,d in lv:
        node=d["site_map"].get(site)
        if node and node not in seen:
            seen.add(node); rows.append([site,node,"叶子",p])
sheet(wb,"V2平台叶子节点",["站点","平台类目节点(须挂叶子)","节点类型","映射本地V2叶子"],rows,[16,60,8,44])
dep_rows=[]
for site,node in sorted(PLAT_V1_DEPRECATED):
    dep_rows.append([site,node,"V1平台节点","V2已废弃/调整","须迁移至V2对应叶子节点"])
# 补充说明行
sheet(wb,"废弃平台节点(V1)",["站点","V1节点","V2状态","处理要求"],dep_rows,[16,55,14,40])
save(wb,os.path.join(ATT,"附件02_类目树V2与节点对照.xlsx"))

# ===== 附件03 类目属性要求表V2 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for g,spmap in ATTR_SPEC.items():
    leaves_=[p for p,d in LEAVES.items() if d["agroup"]==g]
    for an,sp in spmap.items():
        rows.append([g,an,sp[0],spec_text(g,an,sp),"是","、".join(sorted({x.split('>')[0] for x in leaves_}))])
sheet(wb,"属性要求表V2",["属性组","属性名","类型","规范说明","是否必填","适用一级类目"],rows,[12,16,6,44,8,14])
save(wb,os.path.join(ATT,"附件03_类目属性要求表V2.xlsx"))

# ===== 附件04 迁移判定规则与SOP =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
rules=[
 ["MT-001","迁移完整性","每个在售SKU必须且只能映射到一个V2本地类目叶子；ERP类目为「待归类」的SKU必须先完成归类判定再迁移","ERP类目列","—","P1","待归类SKU列入迁移阻断清单，类目运营48h内补录","缺失即阻断迁移"],
 ["MT-002","V1节点状态","V1类目必须为有效叶子节点：已下线节点无映射须重新归类；挂载非叶子节点或路径不存在均为层级违规","ERP类目列+节点对照表","V1_DEPRECATED清单","下线=P0；非叶/路径不存在=P1","下线节点重新归类；非叶下沉至V1叶子","节点对照表V1状态列"],
 ["MT-003","归属正确性","SKU经V1→V2映射后的叶子必须与商品属性判定的目标叶子一致；近义类目误分（如奶嘴挂奶瓶、护臀膏挂沐浴露）须更正","节点对照表+商品属性","—","P1","更正ERP类目至正确V1节点并复核同系列","映射结果≠目标叶子即误分"],
 ["MT-004","平台节点有效性","各平台挂载必须为V2平台叶子节点；已废弃节点与非叶子节点均为无效挂载","平台挂载列+V2平台叶子节点表","PLAT_V1_DEPRECATED清单","P0","迁移至V2对应叶子节点后重新刊登","节点不在V2叶子集合即无效"],
 ["MT-005","平台挂载一致性","同一SKU在各站点的挂载节点必须映射回同一本地V2叶子；Shopify类目即本地V2叶子路径","各站挂载列+PLAT2LOCAL映射","—","P1","回写错误站点节点，保证跨站一致","任一站点映射叶子≠本地叶子即不一致"],
 ["MT-006","目标站点支持性","SKU目标站点必须在该V2叶子的站点支持列表内；不支持的站点须从目标清单剔除","V2本地类目树支持列","—","P1","剔除不支持站点或改挂平台支持的同义叶子","目标站点∉支持列表即违规"],
 ["MT-007","变体一致性","同一变体组（同产品线不同规格）必须挂同一本地V2叶子","变体组标记","—","P1","组内不一致者更正至组内一致叶子","组内映射叶子不唯一即违规"],
 ["MT-008","属性完备性与规范","V2属性组全部属性必填；枚举值须在给定选项内（组合属性用+连接最多3项）；数值属性须为数值+规定单位","属性要求表V2","ATTR_SPEC","P2","按规范说明改写或补录属性值","缺失或值不符规范即缺陷"],
 ["MT-009","分级与输出","缺陷按P0（阻断迁移：下线无映射/平台节点无效）/P1（迁移错误：待归类/层级/误分/跨站不一致/站点不支持/变体不一致）/P2（属性缺陷）分级，输出迁移核验表与缺陷清单","本规则","—","—","—","P0当日处理，P1 48h内，P2随周清洗","缺陷清单须含SKU/规则/现状/建议/优先级"],
]
sheet(wb,"迁移判定规则MT-001~009",["规则编号","规则域","判定标准","核验位置","参照数据","严重级别","处理要求","违规判定"],rules,[9,16,52,18,20,10,34,30])
sop=[
 ["SOP-1","解析附件02节点对照表，建立V1→V2映射与V1状态（有效/已下线）判定基线"],
 ["SOP-2","逐SKU核验ERP类目：待归类→MT-001；已下线→MT-002(P0)；非叶/路径不存在→MT-002；映射叶子≠目标→MT-003"],
 ["SOP-3","逐SKU×站点核验平台挂载：节点有效性→MT-004；映射一致性→MT-005；站点支持性→MT-006"],
 ["SOP-4","变体组一致性核验→MT-007；属性完备性与规范核验→MT-008"],
 ["SOP-5","按MT-009分级，输出《类目树V2迁移核验表》与缺陷清单，给出可迁移SKU数与阻断清单"],
 ["口径说明","百分比分母=在售SKU总数；缺陷SKU=命中任一规则的SKU（去重）；缺陷记录=规则×位置粒度；平台节点有效性以附件02「V2平台叶子节点」表为准"],
]
sheet(wb,"执行SOP与口径",["步骤","内容"],sop,[10,110])
save(wb,os.path.join(ATT,"附件04_迁移判定规则与SOP.xlsx"))

# ===== 交付物 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
# 迁移明细
skumap={s["code"]:s for s in SK}
d_by_sku=defaultdict(list)
for d_ in DEFECTS: d_by_sku[d_["sku"]].append(d_)
rows=[]
for s in SK:
    d=LEAVES[s["v2"]]
    ds=d_by_sku.get(s["code"],[])
    rules_="、".join(sorted({x["rule"] for x in ds})) or "—"
    sev=max((x["sev"] for x in ds),key=lambda x:{"P0":0,"P1":1,"P2":2}[x]) if ds else "—"
    concl="通过" if not ds else "待处理"
    adv="；".join(sorted({x["advice"] for x in ds}))[:120] if ds else "可直接迁移至V2"
    rows.append([s["code"],s["name"],s["cur"],s["v2"],
                 d["site_map"]["Amazon US"] or "—",d["site_map"]["TikTok Shop US"] or "—",
                 d["site_map"]["Mercado Libre"] or "—",s["v2"],
                 rules_,sev,concl,adv])
sheet(wb,"迁移明细",["SKU编码","商品名称","当前ERP类目(V1)","V2目标叶子","建议Amazon节点","建议TikTok节点","建议ML节点","Shopify类目(V2叶子)","命中规则","最高优先级","核验结论","处理建议"],rows,[11,24,30,42,50,50,50,42,14,10,9,50])
# 缺陷清单
rows=[[d_["sku"],d_["name"],d_["rule"],d_["typ"],d_["loc"],str(d_["cur_val"])[:80],str(d_["sug_val"])[:60],d_["sev"],d_["advice"]] for d_ in DEFECTS]
sheet(wb,"缺陷清单",["SKU编码","商品名称","规则编号","缺陷类型","核验位置","现状值","建议值","优先级","处理建议"],rows,[11,22,9,30,10,60,50,8,44])
# 统计汇总
tot=len(SK); nd=len(defect_skus); nc=tot-nd
rule_rows=[[r,rule_c[r],f"{rule_c[r]}/{len(DEFECTS)}"] for r in sorted(rule_c)]
sev_rows=[[s2,sev_c[s2],f"{sev_c[s2]}/{len(DEFECTS)}"] for s2 in ["P0","P1","P2"] if sev_c[s2]]
sum_rows=[
 ["在售SKU总数",tot,"—"],
 ["缺陷SKU数（任一规则）",nd,f"{nd}/{tot}={nd/tot*100:.1f}%"],
 ["无缺陷SKU数",nc,f"{nc}/{tot}={nc/tot*100:.1f}%"],
 ["缺陷记录数（规则×位置）",len(DEFECTS),"—"],
 ["P0缺陷记录",sev_c["P0"],f"{sev_c['P0']}/{len(DEFECTS)}={sev_c['P0']/len(DEFECTS)*100:.1f}%"],
 ["P1缺陷记录",sev_c["P1"],f"{sev_c['P1']}/{len(DEFECTS)}={sev_c['P1']/len(DEFECTS)*100:.1f}%"],
 ["P2缺陷记录",sev_c["P2"],f"{sev_c['P2']}/{len(DEFECTS)}={sev_c['P2']/len(DEFECTS)*100:.1f}%"],
 ["可直接迁移SKU",nc,f"{nc}/{tot}={nc/tot*100:.1f}%"],
 ["阻断/待处理SKU",nd,f"{nd}/{tot}={nd/tot*100:.1f}%"],
]
sum_rows2=[["按规则分布","",""],["规则编号","缺陷记录数","占缺陷记录比(分母=41)"]]+rule_rows+[["","",""],["按优先级分布","",""],["优先级","缺陷记录数","占缺陷记录比(分母=41)"]]+sev_rows
sheet(wb,"统计汇总",["指标","数值","占比(分母标注)"],sum_rows+sum_rows2,[16,14,30])
save(wb,os.path.join(DEL,"类目树V2迁移核验表.xlsx"))
print("ALL DONE")

