#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705056991936384802 关联商品类目体系：生成4份附件 + deliverable + stats.json
# 所有 golden 数字由本脚本实际计算，保证可由附件复算。
import json, re, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705056991936384802"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

SITES = ["Amazon US", "Amazon EU", "Shopify", "TikTok Shop US", "Mercado Libre"]
ALL = set(SITES)

# ------------------------------------------------------------------
# 1) 本地类目树：叶子路径清单（非叶子=任一叶子的真前缀）
# ------------------------------------------------------------------
# leaf -> dict(amz, tt, ml, support, agroup, note)
# amz/tt/ml 为平台叶子节点路径；None=该站点无此类目
LEAVES = [
    # ---- 消耗品 ----
    ("消耗品>纸尿裤>日用纸尿裤", dict(amz="Baby Products>Diapering>Diapers>Disposable Diapers",
        tt="Baby & Maternity>Diapering>Diapers>Disposable Diapers",
        ml="Bebé>Pañales>Pañales Desechables", agroup="diaper")),
    ("消耗品>纸尿裤>夜用纸尿裤", dict(amz="Baby Products>Diapering>Diapers>Overnight Diapers",
        tt="Baby & Maternity>Diapering>Diapers>Night Diapers",
        ml="Bebé>Pañales>Pañales>Nocturnos", agroup="diaper")),
    ("消耗品>纸尿裤>拉拉裤", dict(amz="Baby Products>Diapering>Diapers>Training Pants",
        tt="Baby & Maternity>Diapering>Diapers>Pull-Up Pants",
        ml="Bebé>Pañales>Pañales>Pañales de Aprendizaje", agroup="diaper")),
    ("消耗品>湿巾>婴儿湿巾", dict(amz="Baby Products>Bath & Skincare>Baby Wipes>Disposable Wipes",
        tt="Baby & Maternity>Bath & Skincare>Baby Wipes>Disposable Wipes",
        ml="Bebé>Toallitas Humedecidas>Para Bebé", agroup="wipe")),
    ("消耗品>洗衣液>婴儿洗衣液", dict(amz="Baby Products>Laundry>Baby Laundry Detergent",
        tt="Baby & Maternity>Home & Laundry>Baby Laundry Detergent",
        ml=None, support={"Amazon US", "Amazon EU", "Shopify", "TikTok Shop US"}, agroup="laundry")),
    # ---- 喂养 ----
    ("喂养>奶瓶", dict(amz="Baby Products>Feeding>Baby Bottles",
        tt="Baby & Maternity>Feeding>Bottles & Nipples>Bottles",
        ml="Bebé>Alimentación>Mamaderas", agroup="bottle")),
    ("喂养>奶嘴", dict(amz="Baby Products>Feeding>Baby Bottles>Nipples & Rings",
        tt="Baby & Maternity>Feeding>Bottles & Nipples>Nipples",
        ml="Bebé>Alimentación>Accesorios para Mamaderas", agroup="nipple")),
    ("喂养>吸管杯", dict(amz="Baby Products>Feeding>Sippy Cups & Straws",
        tt="Baby & Maternity>Feeding>Drinking Cups & Straws",
        ml="Bebé>Alimentación>Vasos de Aprendizaje", agroup="sippy")),
    ("喂养>辅食电器", dict(amz="Baby Products>Feeding>Baby Food Makers",
        tt="Baby & Maternity>Feeding>Baby Food Makers",
        ml="Bebé>Alimentación>Procesadores de Alimentos", agroup="foodmaker")),
    ("喂养>恒温水壶", dict(amz="Baby Products>Feeding>Baby Kettles & Warmers",
        tt="Baby & Maternity>Feeding>Baby Kettles & Warmers",
        ml="Bebé>Alimentación>Hervidores para Bebé", agroup="kettle")),
    # ---- 家居 ----
    ("家居>床品>床品套装", dict(amz="Baby Products>Nursery>Bedding>Crib Bedding Sets",
        tt="Baby & Maternity>Nursery>Bedding>Bedding Sets",
        ml="Bebé>Ropa de Cama>Juegos de Cama", agroup="bedding_set")),
    ("家居>床品>床笠", dict(amz="Baby Products>Nursery>Bedding>Mattress Protectors",
        tt="Baby & Maternity>Nursery>Bedding>Mattress Protectors",
        ml="Bebé>Ropa de Cama>Protectores de Colchón", agroup="mattress_pad")),
    ("家居>床垫>婴儿床垫", dict(amz="Baby Products>Nursery>Mattresses>Crib Mattresses",
        tt="Baby & Maternity>Nursery>Mattresses>Crib Mattresses",
        ml="Bebé>Muebles para Bebé>Colchones para Cuna", agroup="crib_mattress")),
    ("家居>婴儿床", dict(amz="Baby Products>Nursery>Baby Cribs & Bassinets>Baby Cribs",
        tt="Baby & Maternity>Nursery>Cribs & Bassinets>Beds",
        ml="Bebé>Muebles para Bebé>Cunas", agroup="crib")),
    ("家居>睡袋>防惊跳睡袋", dict(amz="Baby Products>Nursery>Sleep>Sack Wearable Blankets",
        tt="Baby & Maternity>Nursery>Sleep>Sleep Sacks",
        ml="Bebé>Ropa para Dormir>Sacos de Dormir", agroup="sleep_sack")),
    ("家居>安全护栏>床围护栏", dict(amz="Baby Products>Baby Safety>Bed Rails & Guards",
        tt="Baby & Maternity>Baby Safety>Bed Rails & Guards",
        ml="Bebé>Seguridad para Bebé>Protectores de Cama", agroup="bedrail")),
    # ---- 洗护 ----
    ("洗护>洗护>洗发水", dict(amz="Baby Products>Bath & Skincare>Baby Shampoo",
        tt="Baby & Maternity>Bath & Skincare>Shampoo",
        ml="Bebé>Cuidado e Higiene>Shampoo para Bebé", agroup="wash")),
    ("洗护>洗护>沐浴露", dict(amz="Baby Products>Bath & Skincare>Baby Wash",
        tt="Baby & Maternity>Bath & Skincare>Body Wash",
        ml="Bebé>Cuidado e Higiene>Jabón Corporal", agroup="wash")),
    ("洗护>洗护>洗发沐浴二合一", dict(amz="Baby Products>Bath & Skincare>Baby Wash & Shampoo",
        tt="Baby & Maternity>Bath & Skincare>2-in-1 Wash",
        ml="Bebé>Cuidado e Higiene>Jabones 2 en 1", agroup="wash")),
    ("洗护>护肤>护臀膏", dict(amz="Baby Products>Bath & Skincare>Diaper Creams & Ointments",
        tt="Baby & Maternity>Bath & Skincare>Diaper Cream",
        ml="Bebé>Cuidado e Higiene>Cremas para Pañal", agroup="diapercream")),
    ("洗护>护肤>润肤乳", dict(amz="Baby Products>Bath & Skincare>Lotions & Moisturizers",
        tt="Baby & Maternity>Bath & Skincare>Lotions",
        ml="Bebé>Cuidado e Higiene>Lociones Corporales", agroup="lotion")),
    ("洗护>护肤>护臀粉", dict(amz="Baby Products>Bath & Skincare>Baby Powder",
        tt="Baby & Maternity>Bath & Skincare>Powder",
        ml="Bebé>Cuidado e Higiene>Talco para Bebé", agroup="powder")),
    # ---- 玩具 ----
    ("玩具>益智玩具>积木", dict(amz="Baby Products>Toys>Building Toys",
        tt="Baby & Maternity>Toys>Building Toys",
        ml="Bebé>Juguetes>Bloques de Construcción", agroup="blocks")),
    ("玩具>益智玩具>布书", dict(amz="Baby Products>Toys>Baby Books & Bath Toys",
        tt="Baby & Maternity>Toys>Baby Books",
        ml="Bebé>Juguetes>Libros de Tela", agroup="clothbook")),
    ("玩具>益智玩具>早教机", dict(amz="Baby Products>Toys>Educational Toys",
        tt="Baby & Maternity>Toys>Educational Toys",
        ml="Bebé>Juguetes>Juguetes Educativos", agroup="edutoy")),
    ("玩具>益智玩具>拼图", dict(amz="Baby Products>Toys>Puzzles",
        tt="Baby & Maternity>Toys>Puzzles & Logic",
        ml="Bebé>Juguetes>Rompecabezas", agroup="puzzle")),
    ("玩具>感统玩具>感统球", dict(amz="Baby Products>Toys>Activity Balls & Gyms",
        tt="Baby & Maternity>Toys>Activity & Sensory Toys",
        ml="Bebé>Juguetes>Pelotas de Actividad", agroup="ball")),
    ("玩具>感统玩具>健身架", dict(amz="Baby Products>Toys>Activity Gyms",
        tt="Baby & Maternity>Toys>Activity Gyms",
        ml="Bebé>Juguetes>Gimnasios para Bebé", agroup="gym")),
    # ---- 出行 ----
    ("出行>婴儿车>轻便婴儿车", dict(amz="Baby Products>Gear>Strollers>Lightweight Strollers",
        tt="Baby & Maternity>Gear>Strollers>Lightweight Strollers",
        ml="Bebé>Paseo y Viaje>Carritos>Livianos", agroup="stroller")),
    ("出行>婴儿车>双人婴儿车", dict(amz="Baby Products>Gear>Strollers>Double Strollers",
        tt="Baby & Maternity>Gear>Strollers>Double Strollers",
        ml="Bebé>Paseo y Viaje>Carritos>Gemelos", agroup="stroller")),
    ("出行>安全座椅>提篮式安全座椅", dict(amz="Baby Products>Gear>Car Seats",
        tt="Baby & Maternity>Gear>Car Seats",
        ml="Bebé>Seguridad para Auto>Sillas de Auto", agroup="carseat")),
    ("出行>提篮>新生儿提篮", dict(amz="Baby Products>Gear>Travel Systems>Carrycots",
        tt="Baby & Maternity>Gear>Travel Systems>Carrycots",
        ml="Bebé>Paseo y Viaje>Cunas de Viaje", agroup="carrycot")),
    ("出行>背带>婴儿背带", dict(amz="Baby Products>Gear>Baby Carriers",
        tt="Baby & Maternity>Gear>Baby Carriers",
        ml="Bebé>Porteo>Porteadores", agroup="carrier")),
    ("出行>婴儿车配件>婴儿车雨罩", dict(amz="Baby Products>Gear>Strollers>Stroller Accessories>Rain Covers",
        tt="Baby & Maternity>Gear>Stroller Accessories>Rain Covers",
        ml="Bebé>Paseo y Viaje>Accesorios para Carritos>Fundas Lluvia", agroup="raincover")),
    ("出行>婴儿车配件>防蚊网", dict(amz="Baby Products>Gear>Strollers>Stroller Accessories>Mosquito Nets",
        tt="Baby & Maternity>Gear>Stroller Accessories>Mosquito Nets",
        ml="Bebé>Paseo y Viaje>Accesorios para Carritos>Redes Anti Mosquitos", agroup="mosquitonet")),
    ("出行>婴儿车配件>收纳篮", dict(amz="Baby Products>Gear>Strollers>Stroller Accessories>Storage Baskets",
        tt="Baby & Maternity>Gear>Stroller Accessories>Storage Baskets",
        ml="Bebé>Paseo y Viaje>Accesorios para Carritos>Organizadores", agroup="basket")),
    ("出行>安全座椅配件>安全座椅底座", dict(amz="Baby Products>Gear>Car Seats>Car Seat Bases",
        tt="Baby & Maternity>Gear>Car Seats>Bases",
        ml="Bebé>Seguridad para Auto>Accesorios>Bases", agroup="carseatbase")),
    # ---- 健康 ----
    ("健康>监测>额温枪", dict(amz="Baby Products>Health>Thermometers",
        tt="Baby & Maternity>Health & Safety>Thermometers",
        ml="Bebé>Salud>Termómetros", agroup="thermometer")),
    ("健康>监测>体重秤", dict(amz="Baby Products>Health>Scales",
        tt="Baby & Maternity>Health & Safety>Scales",
        ml="Bebé>Salud>Básculas", agroup="scale")),
    ("健康>监测>血氧仪", dict(amz="Baby Products>Health>Pulse Oximeters",
        tt=None, ml=None, support={"Amazon US", "Amazon EU", "Shopify"}, agroup="oximeter")),
    # ---- 服饰 ----
    ("服饰>连体睡衣", dict(amz="Baby Products>Clothing>Sleep & Swaddle>Footed Sleepers",
        tt="Baby & Maternity>Clothing>Sleepwear",
        ml="Bebé>Ropa>Bodies de Dormir", agroup="sleepsuit")),
    ("服饰>连体衣", dict(amz="Baby Products>Clothing>One-Pieces>Bodysuits",
        tt="Baby & Maternity>Clothing>Bodysuits",
        ml="Bebé>Ropa>Bodies", agroup="sleepsuit")),
    ("服饰>帽子", dict(amz="Baby Products>Clothing>Hats & Caps",
        tt="Baby & Maternity>Clothing>Hats",
        ml="Bebé>Ropa>Gorros y Sombreros", agroup="hat")),
    ("服饰>袜子", dict(amz="Baby Products>Clothing>Socks & Tights",
        tt="Baby & Maternity>Clothing>Socks",
        ml="Bebé>Ropa>Calcetines", agroup="socks")),
]
LEAF_MAP = {p: d for p, d in LEAVES}
for p, d in LEAVES:
    d.setdefault("support", ALL)
    d.setdefault("site_map", {
        "Amazon US": d["amz"], "Amazon EU": d["amz"],
        "TikTok Shop US": d["tt"], "Mercado Libre": d["ml"],
        "Shopify": p})

# ------------------------------------------------------------------
# 2) 属性规范（附件03）：group -> {attr: spec_text, kind}
#    kind: 'enum' 枚举精确匹配；'num' 数值+规定单位
# ------------------------------------------------------------------
ATTR_SPEC = {
 "diaper": {"适用月龄": ("enum", "NB/S/M/L/XL"), "尺码": ("enum", "NB/NB+/S/M/L/XL"),
            "单件净重": ("num", "g"), "包装片数": ("num", "片"), "材质": ("enum", "无香型/淡香型/草本型")},
 "wipe": {"适用月龄": ("enum", "新生儿/婴儿/幼儿"), "抽数": ("num", "抽"),
          "材质": ("enum", "棉柔/无纺布/植萃棉"), "是否含酒精": ("enum", "Y/N")},
 "laundry": {"容量": ("num", "ml"), "类型": ("enum", "洗衣凝珠/洗衣液/洗衣皂"),
             "是否婴幼儿专用": ("enum", "Y/N")},
 "bottle": {"容量": ("enum", "150ml/180ml/250ml/300ml/350ml"), "材质": ("enum", "PPSU/PP/玻璃/硅胶"),
            "奶嘴流速": ("enum", "慢流/中流/快流"), "是否防胀气": ("enum", "Y/N")},
 "nipple": {"适用月龄": ("enum", "0-3月/3-6月/6月+"), "流速": ("enum", "慢流/中流/快流"),
            "材质": ("enum", "硅胶/乳胶"), "口径": ("num", "mm")},
 "sippy": {"容量": ("enum", "150ml/200ml/250ml/300ml"), "材质": ("enum", "PP/PPSU/不锈钢/硅胶"),
           "吸管材质": ("enum", "PP/硅胶/不锈钢"), "适用月龄": ("enum", "6月+/1岁+/2岁+")},
 "foodmaker": {"功率": ("num", "W"), "容量": ("num", "ml"), "材质": ("enum", "PP/PPSU/不锈钢"),
               "适用月龄": ("enum", "4月+/6月+/8月+")},
 "kettle": {"容量": ("num", "L"), "功率": ("num", "W"), "保温时长": ("num", "h"),
            "材质": ("enum", "PP/不锈钢/玻璃")},
 "bedding_set": {"尺寸": ("enum", "120×150cm/140×200cm/150×200cm/其它定制"), "件数": ("num", "件"),
                 "材质": ("enum", "纯棉/混纺/竹纤维/莫代尔"), "适用床型": ("enum", "婴儿床/儿童床/成人床通用")},
 "mattress_pad": {"尺寸": ("num", "cm"), "材质": ("enum", "纯棉/混纺/竹纤维"), "是否防水": ("enum", "Y/N")},
 "crib_mattress": {"尺寸": ("num", "cm"), "材质": ("enum", "椰棕/乳胶/记忆棉/弹簧/椰棕+乳胶"),
                   "厚度": ("num", "cm"), "硬度": ("enum", "软/适中/硬")},
 "crib": {"尺寸": ("num", "cm"), "材质": ("enum", "原木/松木/环保板材"),
          "是否可折叠": ("enum", "Y/N"), "承重": ("num", "kg")},
 "sleep_sack": {"尺码": ("enum", "NB/S/M/L/XL"), "TOG值": ("num", "tog"), "材质": ("enum", "纯棉/竹纤维/抓绒")},
 "bedrail": {"长度": ("num", "cm"), "材质": ("enum", "棉/网布/海绵包边"), "适用床围长度": ("num", "cm")},
 "wash": {"容量": ("num", "ml"), "成分类型": ("enum", "无硅油/氨基酸/草本/无添加"),
          "适用月龄": ("enum", "0月+/3月+/6月+"), "是否含酒精": ("enum", "Y/N")},
 "diapercream": {"容量": ("num", "ml"), "含氧化锌": ("enum", "Y/N"), "适用月龄": ("enum", "0月+/3月+/6月+")},
 "lotion": {"容量": ("num", "ml"), "成分": ("enum", "无香/低敏/草本"), "适用月龄": ("enum", "0月+/3月+/6月+")},
 "powder": {"容量": ("num", "g"), "成分": ("enum", "玉米淀粉/天然矿物"), "是否扑粉型": ("enum", "Y/N")},
 "blocks": {"件数": ("num", "pcs"), "材质": ("enum", "木质/ABS/硅胶"),
            "适用年龄": ("enum", "6月+/1岁+/3岁+/6岁+"), "是否含小零件": ("enum", "Y/N")},
 "clothbook": {"页数": ("num", "页"), "材质": ("enum", "布书/纸板书/洞洞书"), "适用月龄": ("enum", "0月+/3月+/6月+")},
 "edutoy": {"功能": ("enum", "点读/跟读/点阵/双语"), "屏幕尺寸": ("num", "inch"),
            "适用年龄": ("enum", "6月+/1岁+/3岁+")},
 "ball": {"直径": ("num", "cm"), "材质": ("enum", "PVC/TPE/TPR"), "是否防爆": ("enum", "Y/N")},
 "gym": {"适用月龄": ("enum", "0月+/3月+/6月+"), "材质": ("enum", "PP/不锈钢/木质"), "是否可折叠": ("enum", "Y/N")},
 "puzzle": {"件数": ("num", "pcs"), "材质": ("enum", "木质/纸质/布质"), "适用年龄": ("enum", "1岁+/3岁+/6岁+")},
 "stroller": {"折叠尺寸": ("num", "cm"), "承重": ("num", "kg"), "轮径": ("num", "inch"), "是否可坐躺": ("enum", "Y/N")},
 "carseat": {"重量": ("num", "kg"), "身高范围": ("enum", "45-75cm/50-87cm/60-105cm"),
             "是否ISOFIX": ("enum", "Y/N"), "认证": ("enum", "ECE R44/04/ECE R129/i-Size")},
 "carrycot": {"重量": ("num", "kg"), "适用月龄": ("enum", "0-6月/0-9月/0-12月"),
              "约束方式": ("enum", "手提背带/汽车安全带/ISOFIX底座连接")},
 "carrier": {"承重": ("num", "kg"), "适用月龄": ("enum", "0月+/3月+/6月+"),
             "携带方式": ("enum", "前抱/后抱/腰凳/四季通用")},
 "raincover": {"适配车型": ("enum", "BB-1000/BB-1100/通用"), "材质": ("enum", "涤纶/牛津布/TPU"),
               "防水等级": ("num", "mm")},
 "mosquitonet": {"适配车型": ("enum", "BB-1000/BB-1100/通用"), "网眼密度": ("num", "目"), "材质": ("enum", "涤纶/尼龙")},
 "basket": {"适配车型": ("enum", "BB-1000/BB-1100/通用"), "容量": ("num", "L"), "材质": ("enum", "涤纶/帆布")},
 "carseatbase": {"适配座椅": ("enum", "CS-200/通用"), "固定方式": ("enum", "ISOFIX/LATCH")},
 "thermometer": {"测温精度": ("num", "°C"), "是否医用认证": ("enum", "Y/N"),
                 "适用月龄": ("enum", "0月+/3月+/6月+/全年龄")},
 "scale": {"量程": ("num", "kg"), "精度": ("num", "g"), "是否医用认证": ("enum", "Y/N")},
 "oximeter": {"测量参数": ("enum", "血氧+脉率/血氧+脉率+灌注指数"), "适用月龄": ("enum", "0月+/1岁+/全年龄"),
              "是否医用认证": ("enum", "Y/N")},
 "sleepsuit": {"尺码": ("enum", "NB/S/M/L/XL/XXL"), "材质": ("enum", "纯棉/竹纤维/莫代尔/加厚保暖棉"),
               "适用月龄": ("enum", "0月+/3月+/6月+"), "产品形态": ("enum", "连体睡衣/连体衣/分体套装")},
 "hat": {"尺码": ("enum", "NB/S/M/L"), "材质": ("enum", "纯棉/防晒布"), "UPF等级": ("enum", "UPF30+/UPF50+/无")},
 "socks": {"尺码": ("enum", "NB/S/M/L"), "材质": ("enum", "纯棉/竹纤维"), "双数": ("num", "双")},
}

NUM_UNIT_RE = {
 "g": re.compile(r"^-?\d+(\.\d+)?g$"), "片": re.compile(r"^-?\d+片$"), "抽": re.compile(r"^-?\d+抽$"),
 "ml": re.compile(r"^-?\d+(\.\d+)?ml$"), "L": re.compile(r"^-?\d+(\.\d+)?L$"), "W": re.compile(r"^-?\d+W$"),
 "h": re.compile(r"^-?\d+(\.\d+)?h$"), "件": re.compile(r"^-?\d+件$"),
 "cm": re.compile(r"^-?\d+(\.\d+)?(×\d+(\.\d+)?)*cm$"),  # 允许 90×190cm 复合尺寸
 "kg": re.compile(r"^-?\d+(\.\d+)?kg$"), "inch": re.compile(r"^-?\d+(\.\d+)?inch$"), "mm": re.compile(r"^-?\d+mm$"),
 "页": re.compile(r"^-?\d+页$"), "pcs": re.compile(r"^-?\d+pcs$"), "tog": re.compile(r"^-?\d+(\.\d+)?tog$"),
 "°C": re.compile(r"^[±+\-]?\d+(\.\d+)?°C$"), "目": re.compile(r"^-?\d+目$"), "双": re.compile(r"^-?\d+双$"),
}

# 允许 '+' 组合枚举的属性（其余枚举为原子值，值本身可含+）
COMBO_ATTRS = {("edutoy", "功能"), ("carrier", "携带方式")}

def spec_ok(group, attr, spec, value):
    kind, allowed = spec
    if kind == "enum":
        opts = allowed.split("/")
        if (group, attr) in COMBO_ATTRS:
            parts = value.split("+")
            return all(p in opts for p in parts) and len(parts) <= 3
        return value in opts
    return bool(NUM_UNIT_RE[allowed].match(value))

def spec_text(group, attr, spec):
    kind, allowed = spec
    if kind == "enum":
        t = f"枚举值：{allowed}"
        if (group, attr) in COMBO_ATTRS:
            t += "（可用+组合，最多3项）"
        return t
    return f"数值+单位{allowed}（如12{allowed}）"

# ------------------------------------------------------------------
# 3) SKU 清单（63条）：(code,name,l1,leaf,attrs,sites,cur_erp,mounts,status,note)
#    mounts: {site: platform_path}；cur_erp='待归类' 表示无现类目
# ------------------------------------------------------------------
U, E, S, T, M = "Amazon US", "Amazon EU", "Shopify", "TikTok Shop US", "Mercado Libre"
SKU = [
 # ---- 消耗品 ----
 ("NB-DB01","纸尿裤日用NB装","消耗品","消耗品>纸尿裤>日用纸尿裤",
  {"适用月龄":"NB","尺码":"NB","单件净重":"82g","材质":"无香型"},  # 缺包装片数 E4
  [U,E,T,M],"待归类",{},"待上架","双11主推款"),
 ("NB-DB02","纸尿裤夜用NB+装","消耗品","消耗品>纸尿裤>夜用纸尿裤",
  {"适用月龄":"新生儿至3岁","尺码":"NB+","单件净重":"95g","包装片数":"44片","材质":"无香型"},  # E5枚举
  [U,E],"消耗品>纸尿裤>夜用纸尿裤",{},"待上架","夜用加厚"),
 ("NB-Pull","拉拉裤NB码","消耗品","消耗品>纸尿裤>拉拉裤",
  {"适用月龄":"S","尺码":"S","单件净重":"88g","包装片数":"26片","材质":"无香型"},
  [U,T],"消耗品>纸尿裤>拉拉裤",
  {U:"Baby Products>Diapering>Diapers>Training Pants",
   T:"Baby & Maternity>Diapering>Diapers>Pull-Up Pants"},"已上架","学步期适用"),
 ("NB-M","纸尿裤M码日用","消耗品","消耗品>纸尿裤>日用纸尿裤",
  {"适用月龄":"M","尺码":"M","单件净重":"96g","包装片数":"44片","材质":"无香型"},
  [E,M],"待归类",{},"待上架","欧洲站引进"),
 ("NB-L","纸尿裤L码日用","消耗品","消耗品>纸尿裤>日用纸尿裤",
  {"适用月龄":"L","尺码":"L","单件净重":"110g","包装片数":"36片","材质":"无香型"},
  [U,S],"消耗品>纸尿裤>日用",{},"待上架","大码走量款"),
 ("NB-XL","纸尿裤XL码日用","消耗品","消耗品>纸尿裤>日用纸尿裤",
  {"适用月龄":"XL","尺码":"XL","单件净重":"120g","包装片数":"28片","材质":"淡香型"},
  [U],"待归类",{},"待上架","拉拉裤替代装"),
 ("FW-80","婴儿湿巾80抽","消耗品","消耗品>湿巾>婴儿湿巾",
  {"适用月龄":"婴儿","抽数":"80抽","材质":"棉柔","是否含酒精":"N"},
  [U,E,T,M],"消耗品>湿巾>婴儿湿巾",
  {U:"Baby Products>Bath & Skincare>Baby Wipes>Disposable Wipes",
   T:"Baby & Maternity>Bath & Skincare"},"已上架","全渠道动销"),
 ("FW-100","婴儿湿巾大包装100抽","消耗品","消耗品>湿巾>婴儿湿巾",
  {"适用月龄":"婴儿","抽数":"100抽","材质":"无纺布","是否含酒精":"N"},
  [U,S],"消耗品>湿巾>婴儿湿巾",{},"待上架","独立站引流款"),
 ("FW-200","婴儿湿巾便携装20抽","消耗品","消耗品>湿巾>婴儿湿巾",
  {"适用月龄":"婴儿","抽数":"20抽","材质":"植萃棉","是否含酒精":"N"},
  [S],"待归类",{},"待上架","礼盒搭配件"),
 ("FW-POP","婴儿湿巾便携装10抽","消耗品","消耗品>湿巾>婴儿湿巾",
  {"适用月龄":"新生儿","抽数":"10抽","材质":"棉柔","是否含酒精":"N"},
  [T],"消耗品>湿巾>婴儿湿巾",{},"待上架","直播间赠品装"),
 ("WC-200","婴儿洗衣液1L装","消耗品","消耗品>洗衣液>婴儿洗衣液",
  {"容量":"1000ml","类型":"洗衣液","是否婴幼儿专用":"Y"},
  [U,M],"消耗品>洗衣液>婴儿洗衣液",{},"待上架","墨西哥站试销"),
 # ---- 喂养 ----
 ("BF-150","防胀气奶瓶150ml","喂养","喂养>奶瓶",
  {"容量":"150ml","材质":"PPSU","是否防胀气":"Y"},  # 缺奶嘴流速 E4
  [U,E,T,S,M],"喂养>奶瓶",{},"待上架","爆款主推"),
 ("BF-250","防胀气奶瓶250ml","喂养","喂养>奶瓶",
  {"容量":"250ml","材质":"PPSU","奶嘴流速":"中流","是否防胀气":"Y"},
  [U,T],"喂养>奶瓶",
  {U:"Baby Products>Feeding>Baby Bottles",
   T:"Baby & Maternity>Feeding>Drinking Cups & Straws"},"已上架","大容量款"),
 ("BF-300","防胀气奶瓶300ml","喂养","喂养>奶瓶",
  {"容量":"300ml","材质":"PP","奶嘴流速":"慢流","是否防胀气":"Y"},
  [E,M],"待归类",{},"待上架","欧盟站备货"),
 ("BF-350","防胀气奶瓶350ml","喂养","喂养>奶瓶",
  {"容量":"350ml","材质":"玻璃","奶嘴流速":"快流","是否防胀气":"N"},
  [E],"待归类",{},"待上架","玻璃款高端线"),
 ("BF-Glass","玻璃奶瓶180ml","喂养","喂养>奶瓶",
  {"容量":"180ml","材质":"玻璃","奶嘴流速":"中流","是否防胀气":"Y"},
  [U,S],"待归类",{},"待上架","新生儿段"),
 ("BF-Nipple","奶嘴套装3只装","喂养","喂养>奶嘴",
  {"适用月龄":"0-3月","流速":"中流","材质":"硅胶","口径":"18mm"},
  [U,T],"喂养>奶瓶",{},"待上架","复购耗材"),
 ("FM-02","辅食料理机","喂养","喂养>辅食电器",
  {"功率":"300W","容量":"500ml","材质":"PPSU","适用月龄":"4月+"},
  [U,E,S],"待归类",{},"待上架","开学季预热"),
 ("SC-250","吸管杯250ml","喂养","喂养>吸管杯",
  {"容量":"250ml","材质":"PP","吸管材质":"PP","适用月龄":"1岁+"},
  [U,T],"喂养>吸管杯",
  {U:"Baby Products>Feeding>Sippy Cups & Straws",
   T:"Baby & Maternity>Feeding>Bottles & Nipples>Bottles"},"已上架","换牙期适用"),
 ("SC-150","吸管杯150ml","喂养","喂养>吸管杯",
  {"容量":"150ml","材质":"PPSU","吸管材质":"硅胶","适用月龄":"6月+"},
  [S,T],"喂养>奶瓶",{},"待上架","迷你款"),
 ("PT-03","恒温水壶1.5L","喂养","喂养>恒温水壶",
  {"容量":"1.5","功率":"500W","保温时长":"4h","材质":"PP"},  # E5容量缺单位
  [U,T],"喂养>恒温水壶",{},"待上架","夜奶场景"),
 # ---- 家居 ----
 ("BS-4P","婴儿床品四件套","家居","家居>床品>床品套装",
  {"尺寸":"120×150cm","件数":"4件","材质":"纯棉","适用床型":"婴儿床"},
  [U,E,S],"家居>床品",  # E1非叶子
  {U:"Baby Products>Nursery>Bedding>Crib Bedding Sets",
   E:"Baby Products>Nursery>Bedding>Crib Bedding Sets"},"已上架","套系畅销"),
 ("BS-3P","婴儿床品三件套","家居","家居>床品>床品套装",
  {"尺寸":"140×200cm","材质":"竹纤维","适用床型":"儿童床"},  # 缺件数 E4
  [U,T],"待归类",{},"待上架","儿童床适配"),
 ("MP-60","隔尿床笠60×80","家居","家居>床品>床笠",
  {"尺寸":"60×80cm","材质":"纯棉","是否防水":"N"},
  [U,M],"家居>床品",{},"待上架","纸尿裤配套"),
 ("MP-90","隔尿床笠加大号90×120","家居","家居>床品>床笠",
  {"尺寸":"90×120cm","材质":"混纺","是否防水":"Y"},
  [E],"待归类",{},"待上架","成人床适配"),
 ("CM-90","护脊婴儿床垫90×190","家居","家居>床垫>婴儿床垫",
  {"尺寸":"90×190cm","材质":"椰棕+乳胶","厚度":"8cm","硬度":"适中"},
  [U,E,S],"家居>床垫",{},"待上架","护脊卖点"),
 ("NP-01","婴儿床围护栏","家居","家居>安全护栏>床围护栏",
  {"长度":"120cm","材质":"棉","适用床围长度":"120cm"},
  [U,T],"家居>安全护栏>床围护栏",{},"待上架","防撞护栏"),
 ("SW-01","防惊跳睡袋","家居","家居>睡袋>防惊跳睡袋",
  {"尺码":"M","TOG值":"1.0tog","材质":"纯棉"},
  [U,E],"待归类",{},"待上架","秋冬款"),
 ("Crib-01","便携婴儿床","家居","家居>婴儿床",
  {"尺寸":"125×65×80cm","材质":"环保板材","是否可折叠":"Y","承重":"20kg"},
  [U,M],"家居>床品>床品套装",{},"待上架","旅行便携"),
 ("Bassinet-01","便携摇篮","家居","家居>婴儿床",
  {"尺寸":"85×55×50cm","材质":"原木","是否可折叠":"N","承重":"9kg"},
  [T],"待归类",{},"待上架","新生儿段"),
 # ---- 洗护 ----
 ("BS-300","二类婴儿洗发沐浴露","洗护","洗护>洗护>洗发沐浴二合一",
  {"容量":"500ml","成分类型":"无硅油","适用月龄":"0月+","是否含酒精":"N","产品形态":"洗发沐浴二合一"},
  [U,E,T],"洗护>洗护>洗发水",{},"待上架","二类械字号"),
 ("SH-200","婴儿洗发水300ml","洗护","洗护>洗护>洗发水",
  {"容量":"300ml","成分类型":"氨基酸","适用月龄":"3月+","是否含酒精":"无"},  # E5枚举
  [U,S],"洗护>洗护>洗发水",{},"待上架","氨基酸配方"),
 ("SH-250","婴儿洗发水大瓶500ml","洗护","洗护>洗护>洗发水",
  {"容量":"500ml","成分类型":"无硅油","适用月龄":"0月+","是否含酒精":"N"},
  [U],"待归类",{},"待上架","家庭装"),
 ("BW-150","婴儿沐浴露250ml","洗护","洗护>洗护>沐浴露",
  {"容量":"250ml","成分类型":"草本","适用月龄":"3月+","是否含酒精":"N","产品形态":"沐浴露"},
  [U,T],"待归类",{},"待上架","草本系列"),
 ("BW-250","婴儿沐浴露家庭装500ml","洗护","洗护>洗护>沐浴露",
  {"容量":"500ml","成分类型":"氨基酸","适用月龄":"0月+","是否含酒精":"N","产品形态":"沐浴露"},
  [E],"洗护>洗护>沐浴露",{},"待上架","大瓶装"),
 ("CM-50","护臀膏50ml","洗护","洗护>护肤>护臀膏",
  {"容量":"50ml","含氧化锌":"Y","适用月龄":"0月+"},
  [U,E,M],"洗护>洗护>沐浴露",{},"待上架","纸尿疹护理"),
 ("LM-80","婴儿润肤乳80ml","洗护","洗护>护肤>润肤乳",
  {"容量":"80ml","成分":"低敏","适用月龄":"0月+"},
  [T],"洗护>护肤>润肤乳",
  {T:"Baby & Maternity>Bath & Skincare>Diaper Cream"},"已上架","低敏线"),
 ("PW-60","护臀粉60g","洗护","洗护>护肤>护臀粉",
  {"容量":"60g","成分":"玉米淀粉","是否扑粉型":"Y"},
  [U,M],"洗护>护肤>护臀粉",{},"待上架","干爽护理"),
 # ---- 玩具 ----
 ("TK-100","早教积木100pcs","玩具","玩具>益智玩具>积木",
  {"件数":"100pcs","材质":"木质","适用年龄":"1岁+","是否含小零件":"N"},
  [U,T],"玩具>益智玩具>积木",
  {U:"Baby Products>Toys>Building Toys",
   T:"Baby & Maternity>Toys>Puzzles & Logic"},"已上架","益智畅销"),
 ("TK-200","益智积木200pcs","玩具","玩具>益智玩具>积木",
  {"件数":"200pcs","材质":"ABS","适用年龄":"3岁+","是否含小零件":"N"},
  [T],"待归类",{},"待上架","大颗粒安全款"),
 ("TK-Xmas","圣诞主题积木120pcs","玩具","玩具>益智玩具>积木",
  {"件数":"120pcs","材质":"木质","适用年龄":"1岁+"},  # 缺是否含小零件 E4
  [U,S],"玩具>益智玩具>积木",{},"待上架","节日限定"),
 ("PU-01","布书早教套装","玩具","玩具>益智玩具>布书",
  {"页数":"10页","材质":"布书","适用月龄":"0月+"},
  [U,T],"玩具>益智玩具>早教机",{},"待上架","触摸早教"),
 ("RP-02","早教机点读款","玩具","玩具>益智玩具>早教机",
  {"功能":"点读+跟读","屏幕尺寸":"5inch","适用年龄":"1岁+"},
  [U,E],"玩具>益智玩具>早教机",{},"待上架","点读机"),
 ("SW-60","婴儿感统球60cm","玩具","玩具>感统玩具>感统球",
  {"直径":"60cm","材质":"TPE","是否防爆":"Y"},
  [U,T,M],"玩具",{},"待上架","感统训练"),
 ("GM-03","婴儿健身架","玩具","玩具>感统玩具>健身架",
  {"适用月龄":"0月+","材质":"PP","是否可折叠":"Y"},
  [U],"玩具>感统玩具>健身架",{},"待上架","0-12月适用"),
 ("PZ-01","拼图套装6pcs","玩具","玩具>益智玩具>拼图",
  {"件数":"6pcs","材质":"木质","适用年龄":"1岁+"},
  [M],"待归类",{},"待上架","墨西哥站试销"),
 # ---- 出行 ----
 ("BB-1000","轻便婴儿车","出行","出行>婴儿车>轻便婴儿车",
  {"折叠尺寸":"80×50×30cm","承重":"15kg","轮径":"6inch","是否可坐躺":"Y"},
  [U,E,T],"出行>婴儿车>轻便婴儿车",
  {U:"Baby Products>Gear>Strollers",
   T:"Baby & Maternity>Gear>Strollers>Lightweight Strollers"},"已上架","招牌款"),
 ("BB-Pro","轻便婴儿车Pro","出行","出行>婴儿车>轻便婴儿车",
  {"折叠尺寸":"85×52×32cm","承重":"18kg","轮径":"7inch","是否可坐躺":"Y"},
  [U],"待归类",{},"待上架","升级款"),
 ("BB-1100","双人折叠婴儿车","出行","出行>婴儿车>双人婴儿车",
  {"折叠尺寸":"90×60×35cm","承重":"25kg","轮径":"8inch","是否可坐躺":"Y"},
  [U,M],"出行>婴儿车>双人婴儿车",
  {U:"Baby Products>Gear>Strollers>Double Strollers",
   M:"Bebé>Paseo y Viaje>Carritos>Gemelos"},"已上架","双胎家庭"),
 ("CS-200","提篮式安全座椅","出行","出行>安全座椅>提篮式安全座椅",
  {"重量":"7.5kg","身高范围":"45-75cm","是否ISOFIX":"Y","认证":"ECE R129"},
  [U,E,T],"出行>安全座椅>提篮式安全座椅",
  {U:"Baby Products>Gear>Car Seats",
   E:"Baby Products>Gear>Car Seats",
   T:"Baby & Maternity>Gear>Car Seats"},"已上架","安全认证齐全"),
 ("MB-300","新生儿提篮","出行","出行>提篮>新生儿提篮",
  {"重量":"3.8kg","适用月龄":"0-6月","约束方式":"手提背带"},
  [U,S],"出行>安全座椅>提篮式安全座椅",{},"待上架","医院出行"),
 ("HT-01","婴儿背带","出行","出行>背带>婴儿背带",
  {"承重":"20kg","适用月龄":"0月+","携带方式":"前抱+后抱"},
  [U,T,M],"待归类",{},"待上架","腰凳款"),
 ("BB-Rain","婴儿车雨罩","出行","出行>婴儿车配件>婴儿车雨罩",
  {"适配车型":"通用","材质":"牛津布","防水等级":"3000mm"},
  [U,S],"出行>婴儿车>轻便婴儿车",{},"待上架","雨季备货"),
 ("BB-Mosq","婴儿车防蚊网","出行","出行>婴儿车配件>防蚊网",
  {"适配车型":"BB-1000","网眼密度":"300目","材质":"涤纶"},
  [U],"出行>婴儿车配件>防蚊网",
  {U:"Baby Products>Gear>Strollers>Stroller Accessories>Rain Covers"},"已上架","夏季防蚊"),
 ("CS-Base","安全座椅底座","出行","出行>安全座椅配件>安全座椅底座",
  {"适配座椅":"CS-200","固定方式":"ISOFIX"},
  [U],"出行>安全座椅>提篮式安全座椅",{},"待上架","便捷上车"),
 ("Org-01","婴儿车收纳篮","出行","出行>婴儿车配件>收纳篮",
  {"适配车型":"BB-1000","容量":"5L","材质":"涤纶"},
  [U,T],"出行>婴儿车配件>收纳篮",{},"待上架","收纳配件"),
 # ---- 健康 ----
 ("TP-03","婴儿体温计额温枪","健康","健康>监测>额温枪",
  {"测温精度":"±0.2°C","适用月龄":"0月+"},  # 缺是否医用认证 E4
  [U,T],"健康>监测>额温枪",{},"待上架","非接触测温"),
 ("ST-02","婴儿体重秤","健康","健康>监测>体重秤",
  {"量程":"20kg","精度":"5g","是否医用认证":"Y"},
  [U,M],"待归类",{},"待上架","月子场景"),
 ("OG-01","婴儿血氧仪","健康","健康>监测>血氧仪",
  {"测量参数":"血氧+脉率+灌注指数","适用月龄":"0月+","是否医用认证":"Y"},
  [U,T],"健康>监测>血氧仪",{},"待上架","高端健康线"),
 # ---- 服饰 ----
 ("CM-Winter","加厚连体睡衣NB","服饰","服饰>连体睡衣",
  {"尺码":"NB","材质":"加厚保暖棉","适用月龄":"0月+","产品形态":"连体睡衣"},
  [U,E],"服饰>连体衣",{},"待上架","冬季保暖"),
 ("PY-01","纯棉连体衣3m","服饰","服饰>连体衣",
  {"尺码":"M","材质":"纯棉","适用月龄":"3月+","产品形态":"连体衣"},
  [U,T,M],"待归类",{},"待上架","基础款"),
 ("Hat-01","婴儿遮阳帽","服饰","服饰>帽子",
  {"尺码":"S","材质":"防晒布","UPF等级":"UPF50+"},
  [U,S],"服饰>帽子",{},"待上架","户外防晒"),
 ("SO-01","婴儿袜子3双装","服饰","服饰>袜子",
  {"尺码":"M","材质":"纯棉","双数":"3双"},
  [T],"服饰>袜子",{},"待上架","搭配销售"),
]

# ------------------------------------------------------------------
# 4) 判定引擎：由数据推导缺陷（不手工指定）
# ------------------------------------------------------------------
def is_leaf(path): return path in LEAF_MAP
def is_local_node(path):
    if is_leaf(path): return True
    # 非叶子 = 任一叶子的真前缀
    for leaf in LEAF_MAP:
        if leaf.startswith(path + ">"): return True
    return False

# 平台节点 -> 本地叶子反查（仅映射表内叶子）
PLAT2LOCAL = {}
for leaf, d in LEAF_MAP.items():
    for site, node in d["site_map"].items():
        if node:
            PLAT2LOCAL[(site, node)] = leaf
# 额外的“看似合法”的平台非叶子节点（缺陷注入用）已由挂载数据提供；
# 还需把所有映射路径的祖先节点登记为平台节点（判定是否叶子用）
PLAT_NODES = {s: set() for s in ["Amazon", "TikTok", "ML"]}
def plat_key(site):
    if site in (U, E): return "Amazon"
    if site == T: return "TikTok"
    if site == M: return "ML"
    return None
for leaf, d in LEAF_MAP.items():
    for site, node in d["site_map"].items():
        pk = plat_key(site)
        if not node or not pk: continue
        parts = node.split(">")
        for i in range(1, len(parts) + 1):
            PLAT_NODES[pk].add(">".join(parts[:i]))
# 映射叶子集合（每站点）
PLAT_LEAVES = {"Amazon": set(), "TikTok": set(), "ML": set()}
for leaf, d in LEAF_MAP.items():
    for site, node in d["site_map"].items():
        pk = plat_key(site)
        if node and pk:
            PLAT_LEAVES[pk].add(node)
# Shopify 无平台树（=本地类目）

results = []
for (code, name, l1, leaf, attrs, sites, cur, mounts, status, note) in SKU:
    defects = []  # (type, detail)
    # --- ERP 类目核验 ---
    if cur == "待归类":
        erp_state = "待归类"
    elif is_leaf(cur):
        if cur == leaf:
            erp_state = "有效"
        else:
            erp_state = "误分"
            defects.append(("E3_误分", f"当前ERP类目={cur}，正确叶子={leaf}"))
    elif is_local_node(cur):
        erp_state = "层级错误"
        defects.append(("E1_层级", f"当前ERP类目={cur}为非叶子/中间节点，正确叶子={leaf}"))
    else:
        erp_state = "路径无效"
        defects.append(("E1_层级", f"当前ERP类目={cur}不是有效节点，正确叶子={leaf}"))
    # --- 平台挂载核验 ---
    mount_leaves = {}
    nonleaf_mounts = []
    for site, node in mounts.items():
        pk = plat_key(site)
        if pk is None:
            continue  # Shopify 挂载=本地类目，不在此列
        if node in PLAT_LEAVES[pk]:
            mount_leaves[site] = PLAT2LOCAL.get((site, node), node)
        elif node in PLAT_NODES[pk]:
            nonleaf_mounts.append((site, node))
        else:
            nonleaf_mounts.append((site, node + "(未收录节点)"))
    implied = set(mount_leaves.values())
    if len(implied) > 1:
        defects.append(("E2_跨站", f"已挂平台类目映射回不同本地类目：{sorted(implied)}，正确叶子={leaf}"))
    elif len(implied) == 1 and leaf not in implied:
        defects.append(("E9_平台错映射", f"已挂平台类目映射到{sorted(implied)[0]}，正确叶子={leaf}"))
    for site, node in nonleaf_mounts:
        defects.append(("E6_平台层级", f"{site}挂载节点={node}，非平台叶子节点"))
    # --- 目标站点支持性 ---
    support = LEAF_MAP[leaf]["support"]
    bad_sites = [s for s in sites if s not in support]
    for s in bad_sites:
        defects.append(("E7_站点不支持", f"目标站点{s}不在本地叶子{leaf}支持站点内"))
    # --- 属性完备性 ---
    agroup = LEAF_MAP[leaf]["agroup"]
    spec = ATTR_SPEC[agroup]
    missing, badval = [], []
    for k, sp in spec.items():
        if k not in attrs:
            missing.append(k)
        elif not spec_ok(agroup, k, sp, attrs[k]):
            badval.append(f"{k}={attrs[k]}")
    if missing:
        defects.append(("E4_属性缺失", f"缺必填属性：{'、'.join(missing)}"))
    if badval:
        defects.append(("E5_属性值", f"属性值不规范：{'、'.join(badval)}"))
    results.append(dict(code=code, name=name, l1=l1, leaf=leaf, attrs=attrs,
                        sites=sites, cur=cur, mounts=mounts, status=status, note=note,
                        erp_state=erp_state, defects=defects))

# ---- 汇总统计 ----
from collections import Counter, defaultdict
total = len(results)
pend = [r for r in results if r["cur"] == "待归类"]
cls_counter = Counter()
sku_with = defaultdict(list)
for r in results:
    for d, _ in r["defects"]:
        cls_counter[d] += 1
        sku_with[d.split("_")[0]].append(r["code"])
any_defect = [r for r in results if r["defects"]]
clean = [r for r in results if not r["defects"]]
cat_def = [r for r in results if any(d[0].startswith(("E1","E2","E3","E6","E7","E9")) for d in r["defects"])]
attr_def = [r for r in results if any(d[0].startswith(("E4","E5")) for d in r["defects"])]
# 类目归属类细分
sub = {k: [r["code"] for r in results if any(d[0] == k for d in r["defects"])]
       for k in ["E1_层级", "E2_跨站", "E3_误分", "E6_平台层级", "E7_站点不支持", "E9_平台错映射",
                 "E4_属性缺失", "E5_属性值"]}
leaf_dist = Counter(r["leaf"] for r in results)
l1_dist = Counter(r["l1"] for r in results)
site_cnt = Counter(s for r in results for s in r["sites"])
mount_rows = sum(len(r["sites"]) for r in results)

def pct(a, b): return f"{a}/{b}={a/b*100:.1f}%"

stats = dict(
    total=total, 待归类=len(pend), 已有类目=total - len(pend),
    erp_state=dict(Counter(r["erp_state"] for r in results)),
    defect_counts=dict(cls_counter), defect_skus=sub,
    cat_defect_skus=len(cat_def), attr_defect_skus=len(attr_def),
    any_defect_skus=len(any_defect), clean_skus=len(clean),
    pct_cat=pct(len(cat_def), total), pct_attr=pct(len(attr_def), total), pct_any=pct(len(any_defect), total),
    leaf_dist=dict(leaf_dist), l1_dist=dict(l1_dist), site_cnt=dict(site_cnt),
    mount_rows=mount_rows,
)
json.dump({"stats": stats, "skus": [
    {k: r[k] for k in ("code","name","l1","leaf","cur","erp_state","defects","sites","status","note")}
    for r in results]},
    open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)

print("total", total, "待归类", len(pend), "缺陷SKU", len(any_defect), "clean", len(clean))
print("defect_counts", dict(cls_counter))
print("cat", len(cat_def), pct(len(cat_def), total), "attr", len(attr_def), pct(len(attr_def), total),
      "any", pct(len(any_defect), total))
print("erp_state", dict(Counter(r["erp_state"] for r in results)))
print("l1_dist", dict(l1_dist))
print("site_cnt", dict(site_cnt), "mount_rows", mount_rows)
for k, v in sub.items():
    print(k, len(v), v)

# sanity: mounts ⊆ sites；目标站点支持性仅对无E7缺陷的SKU断言
for r in results:
    for s in r["mounts"]:
        assert s in r["sites"], (r["code"], s)
    if not any(d[0] == "E7_站点不支持" for d in r["defects"]):
        for s in r["sites"]:
            assert s in LEAF_MAP[r["leaf"]]["support"], (r["code"], s, "target unsupported clean sku")
print("assert ok")

# ==================================================================
# 5) xlsx 写出
# ==================================================================
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
TITLE_FONT = Font(bold=True, size=12)
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")

def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = WRAP

def autowidth(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def write_title(ws, text, ncol):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)

# ---------- 附件01 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "待归类商品清单"
write_title(ws, "棉朵BloomBaby · 待归类/待复核商品清单（2025-11-01，Q4全渠道上新前类目治理批次）", 10)
hdr = ["序号","商品编码","商品名称","商品品类","关键属性","当前ERP类目","已挂平台类目","目标站点","上架状态","备注"]
ws.append(hdr); style_header(ws, 2, 10)
for i, r in enumerate(results, 1):
    attrs = "；".join(f"{k}={v}" for k, v in r["attrs"].items())
    mounts = "；".join(f"{s}:{n}" for s, n in r["mounts"].items()) or "—"
    ws.append([i, r["code"], r["name"], r["l1"], attrs, r["cur"], mounts,
               "；".join(r["sites"]), r["status"], r["note"] or "—"])
autowidth(ws, [6,10,20,9,52,26,44,26,9,14])
ws2 = wb.create_sheet("口径说明")
ws2.append(["字段", "口径说明"]); style_header(ws2, 1, 2)
notes01 = [
 ("清单范围","本批次为Q4全渠道上新前的待归类/待复核商品，共63个SKU；含新品与存量复核。"),
 ("关键属性","格式为\"属性名=属性值\"，中文分号\"；\"分隔。属性名与附件03《类目属性要求表》必填属性一致；清单中出现的属性均可用于类目判定，完备性核验仅针对附件03必填属性。"),
 ("当前ERP类目","\"待归类\"表示ERP当前未挂类目；其余为三级路径\"一级>二级>三级\"，须与附件02本地类目树一致。"),
 ("已挂平台类目","格式为\"站点:节点路径\"，中文分号分隔，仅列出已刊登站点；未列出表示该站点尚未刊登。节点路径须与附件02平台类目树一致。"),
 ("目标站点","本次计划上架或复核的渠道站点，可多选；候选站点为Amazon US、Amazon EU、Shopify、TikTok Shop US、Mercado Libre。"),
 ("上架状态","已上架=平台侧已有刊登记录；待上架=尚未发布、需先完成类目归属与属性补齐。"),
 ("判定依据优先级","类目归属判定以商品关键属性+附件03属性规范+附件04近义类目消歧表为准，不以商品标题或当前ERP类目为准。"),
]
for a, b in notes01: ws2.append([a, b])
autowidth(ws2, [16, 110])
for row in ws2.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
wb.save(os.path.join(ATT, "附件01_待归类商品清单.xlsx"))

# ---------- 附件02 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "本地类目树"
write_title(ws, "棉朵BloomBaby · ERP本地类目树（2025-10-31版，三级路径）", 4)
ws.append(["节点路径","层级","是否叶子","说明"]); style_header(ws, 2, 4)
all_nodes = set()
for leaf in LEAF_MAP:
    parts = leaf.split(">")
    for i in range(1, len(parts) + 1):
        all_nodes.add(">".join(parts[:i]))
L1_NOTE = {"消耗品":"易耗日用品","喂养":"喂养器具与辅食","家居":"寝具与家居安全","洗护":"婴童洗护与护肤","玩具":"婴幼儿玩具","出行":"出行工具与配件","健康":"健康监测","服饰":"婴童服饰"}
for node in sorted(all_nodes, key=lambda x: (x.count(">"), x)):
    depth = node.count(">") + 1
    leaf_flag = "是" if node in LEAF_MAP else "否"
    note = L1_NOTE.get(node.split(">")[0], "") if depth == 1 else ""
    ws.append([node, f"L{depth}", leaf_flag, note])
autowidth(ws, [34,6,8,16])

ws = wb.create_sheet("平台类目树")
write_title(ws, "棉朵BloomBaby · 平台类目树（映射所需节点全集；Amazon US/EU共用节点）", 4)
ws.append(["平台站点","节点路径","是否叶子","备注"]); style_header(ws, 2, 4)
plat_rows = []
for site_label, pk in [("Amazon US / Amazon EU（共用）","Amazon"), ("TikTok Shop US","TikTok"), ("Mercado Libre","ML")]:
    for node in sorted(PLAT_NODES[pk], key=lambda x: (x.count(">"), x)):
        is_leaf = "是" if node in PLAT_LEAVES[pk] else "否"
        plat_rows.append([site_label, node, is_leaf, ""])
# 补充映射表中的非叶子说明
for row in plat_rows: ws.append(row)
autowidth(ws, [26,60,8,20])

ws = wb.create_sheet("类目映射表")
write_title(ws, "棉朵BloomBaby · 本地类目→平台类目映射表（权威映射，2025-10-31版）", 8)
ws.append(["本地类目叶子","Amazon US节点","Amazon EU节点","TikTok Shop US节点","Mercado Libre节点","Shopify节点","支持站点","备注"])
style_header(ws, 2, 8)
for leaf, d in LEAVES:
    sup = d["support"]
    sup_txt = "；".join(s for s in SITES if s in sup)
    eu = d["amz"] if d["amz"] else "—（未开通）"
    ws.append([leaf, d["amz"] or "—（未开通）", eu, d["tt"] or "—（未开通）",
               d["ml"] or "—（未开通）", leaf, sup_txt,
               "EU与US共用节点" if d["amz"] else ""])
autowidth(ws, [30,52,52,52,44,30,40,16])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("站点说明")
ws.append(["主题","说明"]); style_header(ws, 1, 2)
site_notes = [
 ("Amazon US / Amazon EU","类目树为公司维护的browse node映射子集；Amazon EU（DE/UK站）与Amazon US共用相同类目节点路径，后台node ID由平台运营另行维护。"),
 ("TikTok Shop US","类目树以卖家后台实际节点为准，本表收录本次映射所需节点及其父级。"),
 ("Mercado Libre","墨西哥站类目为西语节点路径；部分国内品类未开通对应类目，以\"支持站点\"列为准。"),
 ("Shopify","独立站无平台类目树，发布时直接使用本地ERP类目路径（三级），不做节点映射。"),
 ("支持站点口径","映射表\"支持站点\"列为权威口径：SKU目标站点必须是该本地叶子支持站点的子集；目标站点超出支持范围的，须调整目标站点或走平台类目开通流程后再上架。"),
 ("节点层级口径","平台挂载与ERP类目均必须落在叶子节点（平台类目树/本地类目树中\"是否叶子=是\"的节点）；挂在中间层级视为层级错误。"),
]
for a, b in site_notes: ws2row = ws.append([a, b])
autowidth(ws, [24, 120])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
wb.save(os.path.join(ATT, "附件02_平台类目树与映射.xlsx"))

# ---------- 附件03 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "属性要求"
write_title(ws, "棉朵BloomBaby · 类目属性要求表（2025-10-31版）", 5)
ws.append(["本地类目叶子","属性组","必填属性","属性规范","备注"]); style_header(ws, 2, 5)
for leaf, d in LEAVES:
    ag = d["agroup"]
    spec = ATTR_SPEC[ag]
    keys = "；".join(spec.keys())
    norms = "；".join(f"{k}：{spec_text(ag, k, sp)}" for k, sp in spec.items())
    ws.append([leaf, ag, keys, norms, "同组类目共用规范" if ag in ("diaper","wash","stroller","sleepsuit") else ""])
autowidth(ws, [30,12,40,80,14])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP
ws2 = wb.create_sheet("属性值规范总则")
ws2.append(["规范项","说明"]); style_header(ws2, 1, 2)
gen = [
 ("枚举值","枚举属性值必须与本表允许集完全一致（区分大小写与中英文）；标注\"可用+组合\"的属性允许用+连接多个枚举值，最多3项。"),
 ("数值+单位","数值属性必须写成\"数字+规定单位\"，如82g、500ml、90×190cm、1.0tog、300W；缺单位、单位错误或纯文本描述均视为属性值不规范。"),
 ("复合尺寸","尺寸类属性允许\"长×宽×高\"形式，如90×190cm、125×65×80cm，单位cm。"),
 ("月龄/年龄枚举","适用月龄、适用年龄按各品类枚举值填写；不得用\"新生儿至3岁\"等自由文本替代枚举值。"),
 ("必填判定","SKU在任一目标站点发布前，其正确本地叶子的全部必填属性必须齐备且规范；缺失或不规范均不得发布。"),
 ("多站点一致","同一SKU在所有目标站点使用同一套关键属性，不得按站点裁剪必填属性。"),
]
for a, b in gen: ws2.append([a, b])
autowidth(ws2, [16, 120])
for row in ws2.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
wb.save(os.path.join(ATT, "附件03_类目属性要求表.xlsx"))

# ---------- 附件04 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "判定规则"
write_title(ws, "棉朵BloomBaby · 类目归属判定规则与SOP（2025-09-30版）", 3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws, 2, 3)
rules = [
 ("CM-001","归属原则","商品类目归属按商品本体的功能、材质与用途判定，以附件02本地类目树叶子节点为唯一归属标准；商品标题关键词、历史挂载习惯不作为判定依据。"),
 ("CM-002","判定顺序","先用商品关键属性对照附件03属性规范与附件04《近义类目消歧表》确定本地类目叶子，再经附件02映射表生成各站点节点；禁止先选平台类目再反推本地类目。"),
 ("CM-003","近义消歧","遇近义/易混类目时必须按附件04《近义类目消歧表》判定；消歧表未覆盖的情形，按\"最贴近商品实际用途\"的叶子归类并在备注中说明。"),
 ("CM-004","平台挂载一致性","已挂平台类目必须与\"正确本地叶子经映射表\"得到的节点一致；同一SKU在各已挂站点的映射必须回指同一本地类目叶子；任一不一致即登记缺陷。"),
 ("CM-005","属性完备性","SKU在任一目标站点发布前，附件03该本地叶子的全部必填属性必须齐备；缺失即缺陷，补齐前不得发布。"),
 ("CM-006","层级规范","ERP类目与平台挂载节点均必须落在叶子节点（本地类目树/平台类目树中\"是否叶子=是\"的节点）；挂在一级/二级中间节点、或指向类目树中不存在的路径，均视为层级错误。"),
 ("CM-007","变体一致性","同一母SKU的规格/颜色/尺寸变体必须归入同一本地类目叶子，不得跨叶子拆分。"),
 ("CM-008","属性值规范","枚举属性值必须严格匹配附件03允许集；数值属性必须带规定单位；单位缺失、单位错误或枚举值不在允许集内，均视为属性值不规范。"),
 ("CM-009","站点支持性","SKU目标站点必须是该本地叶子\"支持站点\"的子集；目标站点无对应平台节点的，须调整目标站点或先走平台类目开通流程。"),
 ("CM-010","输出与分级","建议表须逐SKU给出判定本地叶子、各站点建议节点、缺陷标记与处理建议；缺陷分级：P0=阻断发布（属性缺失、平台挂载错误、跨站不一致）；P1=需整改（类目层级错误、归属误分、目标站点不支持、属性值不规范）。"),
]
for a, b, c in rules: ws.append([a, b, c])
autowidth(ws, [10,14,120])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("近义类目消歧表")
ws.append(["易混类目对比","判定标准","归属示例"]); style_header(ws, 1, 3)
disamb = [
 ("奶瓶 vs 奶嘴 vs 吸管杯/学饮杯","奶瓶=带奶嘴的喂养容器（具备容量+奶嘴流速+防胀气属性）；奶嘴=仅供替换的乳胶/硅胶奶嘴配件；吸管杯=带吸管的自主饮水杯（有吸管材质、无奶嘴属性）","BF-150→喂养>奶瓶；BF-Nipple→喂养>奶嘴；SC-250→喂养>吸管杯"),
 ("床品套装 vs 床笠 vs 婴儿床垫 vs 婴儿床","织物床上用品（套件/罩类）→床品；带防渗层的垫罩→床笠；有支撑填充结构的睡眠垫体→婴儿床垫；实体床架/围栏床→婴儿床","BS-4P→家居>床品>床品套装；MP-60→家居>床品>床笠；CM-90→家居>床垫>婴儿床垫；Crib-01→家居>婴儿床"),
 ("洗发水 vs 沐浴露 vs 洗发沐浴二合一 vs 护臀膏/润肤乳/护臀粉","按功效与使用部位：清洁头皮→洗发水；清洁身体→沐浴露；一瓶兼具洗发+沐浴功效→二合一；臀部屏障修护→护臀膏；全身保湿→润肤乳；吸湿扑粉→护臀粉","BS-300→洗护>洗护>洗发沐浴二合一；CM-50→洗护>护肤>护臀膏"),
 ("婴儿车 vs 婴儿车配件","商品本体为可推行/骑行的整车→婴儿车；仅为整车附加物（雨罩/防蚊网/收纳篮等）→婴儿车配件","BB-1000→出行>婴儿车>轻便婴儿车；BB-Rain→出行>婴儿车配件>婴儿车雨罩"),
 ("安全座椅 vs 新生儿提篮 vs 安全座椅底座","带汽车安全约束装置（ISOFIX/安全带固定、ECE认证）→安全座椅；手提睡篮、无汽车约束→提篮；单独售卖的安装底座→安全座椅配件","CS-200→出行>安全座椅>提篮式安全座椅；MB-300→出行>提篮>新生儿提篮；CS-Base→出行>安全座椅配件>安全座椅底座"),
 ("积木 vs 布书 vs 早教机 vs 拼图 vs 感统玩具","拼搭益智积木→积木；布制书本→布书；带屏幕点读/跟读功能→早教机；拼图块→拼图；触觉/平衡/大运动训练→感统玩具","TK-100→玩具>益智玩具>积木；PU-01→玩具>益智玩具>布书；RP-02→玩具>益智玩具>早教机"),
 ("连体睡衣 vs 连体衣","带睡眠场景设计（裹包/脚蹬/加厚保暖）→连体睡衣；日常穿着的连体服装→连体衣","CM-Winter→服饰>连体睡衣；PY-01→服饰>连体衣"),
 ("纸尿裤 vs 拉拉裤","闭合式、需撕开穿戴的→纸尿裤（日用/夜用按吸收量区分）；裤型可直接拉上穿戴的→拉拉裤","NB-DB01→消耗品>纸尿裤>日用纸尿裤；NB-Pull→消耗品>纸尿裤>拉拉裤"),
 ("轻便婴儿车 vs 双人婴儿车","单座婴儿车→轻便婴儿车；双座（并排/前后）→双人婴儿车","BB-1000→出行>婴儿车>轻便婴儿车；BB-1100→出行>婴儿车>双人婴儿车"),
 ("感统球 vs 健身架","单个触觉/平衡训练球类→感统球；带支架的全身活动架→健身架","SW-60→玩具>感统玩具>感统球；GM-03→玩具>感统玩具>健身架"),
]
for a, b, c in disamb: ws.append([a, b, c])
autowidth(ws, [34, 80, 60])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("处置SOP")
ws.append(["步骤","动作","责任角色","时限"]); style_header(ws, 1, 4)
sop = [
 ("1","核对清单完整性：确认63个SKU的关键属性、当前ERP类目、已挂平台类目、目标站点字段齐全", "类目运营专员", "0.5个工作日"),
 ("2","逐SKU判定本地类目叶子：按CM-002顺序执行，近义情形查消歧表", "类目运营专员", "1个工作日"),
 ("3","属性完备性核验：对照附件03核验必填属性与属性值规范", "商品主数据专员", "同步"),
 ("4","缺陷登记：按CM-010分级登记P0/P1缺陷清单，明确SKU与涉及站点", "类目运营专员", "同步"),
 ("5","平台侧整改：P0缺陷（属性缺失/挂载错误/跨站不一致）优先处理，P1缺陷纳入周清洗", "平台运营+类目运营", "P0当日，P1每周五前"),
 ("6","ERP类目回写：层级错误与误分SKU由ERP类目下沉/改挂至正确叶子", "商品主数据专员", "P1每周五前"),
 ("7","发布复核：全部P0清零、属性齐备后方可提交各站点刊登，结果回写主数据", "类目运营专员+平台运营", "发布前"),
]
for a, b, c, d in sop: ws.append([a, b, c, d])
autowidth(ws, [8, 80, 22, 18])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
wb.save(os.path.join(ATT, "附件04_类目归属判定规则与SOP.xlsx"))
print("attachments done")

# ---------- deliverable: 商品类目归属与映射建议表 ----------
DEFECT_NAME = {
 "E1_层级": "类目层级/路径错误", "E3_误分": "近义类目误分",
 "E2_跨站": "跨站点类目不一致", "E6_平台层级": "平台挂载非叶子",
 "E9_平台错映射": "平台挂载映射错误", "E7_站点不支持": "目标站点无可映射类目",
 "E4_属性缺失": "必填属性缺失", "E5_属性值": "属性值不规范",
}
PRIORITY = {"E4_属性缺失":"P0","E6_平台层级":"P0","E9_平台错映射":"P0","E2_跨站":"P0",
            "E1_层级":"P1","E3_误分":"P1","E7_站点不支持":"P1","E5_属性值":"P1"}
SUGGEST = {
 "E1_层级": "ERP类目下沉/修正至正确叶子节点",
 "E3_误分": "ERP类目改挂至正确叶子（按消歧表复核）",
 "E2_跨站": "以正确本地叶子为准统一各站点挂载节点",
 "E6_平台层级": "平台挂载由中间层级改为叶子节点",
 "E9_平台错映射": "平台挂载改挂至正确叶子的映射节点",
 "E7_站点不支持": "调整目标站点或申请平台类目开通",
 "E4_属性缺失": "补齐必填属性后方可发布",
 "E5_属性值": "按附件03规范修正属性值",
}
DISAMBIG_LEAVES = {"喂养>奶瓶","喂养>奶嘴","喂养>吸站杯","喂养>吸管杯","家居>床品>床品套装","家居>床品>床笠",
 "家居>床垫>婴儿床垫","家居>婴儿床","洗护>洗护>洗发水","洗护>洗护>沐浴露","洗护>洗护>洗发沐浴二合一",
 "洗护>护肤>护臀膏","洗护>护肤>润肤乳","洗护>护肤>护臀粉","出行>婴儿车>轻便婴儿车","出行>婴儿车>双人婴儿车",
 "出行>婴儿车配件>婴儿车雨罩","出行>婴儿车配件>防蚊网","出行>婴儿车配件>收纳篮",
 "出行>安全座椅>提篮式安全座椅","出行>提篮>新生儿提篮","出行>安全座椅配件>安全座椅底座",
 "玩具>益智玩具>积木","玩具>益智玩具>布书","玩具>益智玩具>早教机","玩具>益智玩具>拼图",
 "玩具>感统玩具>感统球","玩具>感统玩具>健身架","服饰>连体睡衣","服饰>连体衣",
 "消耗品>纸尿裤>日用纸尿裤","消耗品>纸尿裤>夜用纸尿裤","消耗品>纸尿裤>拉拉裤"}

wb = openpyxl.Workbook()
ws = wb.active; ws.title = "归属建议明细"
write_title(ws, "棉朵BloomBaby · 商品类目归属与映射建议表（基准日2025-11-01；数据来源附件01–04）", 17)
ws.append(["序号","商品编码","商品名称","ERP一级品类","判定本地类目（叶子）","判定依据",
           "当前ERP类目","ERP类目核验","属性核验",
           "Amazon US建议节点","Amazon EU建议节点","TikTok Shop US建议节点",
           "Mercado Libre建议节点","Shopify建议节点","目标站点","缺陷类型","处理建议"])
style_header(ws, 2, 17)
for i, r in enumerate(results, 1):
    leaf, d = r["leaf"], LEAF_MAP[r["leaf"]]
    basis = "关键属性判定"
    if leaf in DISAMBIG_LEAVES: basis += "；近义消歧表"
    basis += f"；映射表{len(r['sites'])}站点"
    erp_txt = {"有效":"一致","待归类":"待归类（本次判定）","误分":"误分→已纠正",
               "层级错误":"层级错误→已纠正","路径无效":"路径无效→已纠正"}[r["erp_state"]]
    ag = d["agroup"]; spec = ATTR_SPEC[ag]
    miss = [k for k in spec if k not in r["attrs"]]
    bad = [f"{k}={r['attrs'][k]}" for k in spec if k in r["attrs"] and not spec_ok(ag, k, spec[k], r["attrs"][k])]
    if miss and bad: attr_txt = f"缺：{'、'.join(miss)}；值不规范：{'、'.join(bad)}"
    elif miss: attr_txt = f"缺：{'、'.join(miss)}"
    elif bad: attr_txt = f"值不规范：{'、'.join(bad)}"
    else: attr_txt = "齐备"
    site_nodes = {}
    for s in SITES:
        if s not in r["sites"]:
            site_nodes[s] = "—（非目标站点）"
        elif s not in d["support"] or not d["site_map"].get(s):
            site_nodes[s] = "—（站点未开通该类目）"
        else:
            site_nodes[s] = d["site_map"][s]
    dtypes = [DEFECT_NAME[x[0]] for x in r["defects"]]
    pris = sorted({PRIORITY[x[0]] for x in r["defects"]})
    sugs = []
    for x in r["defects"]:
        s = SUGGEST[x[0]]
        if s not in sugs: sugs.append(s)
    defect_txt = "；".join(dtypes) if dtypes else "无缺陷"
    sug_txt = ("；".join(f"{p}｜{s}" for p, s in zip(pris, sugs)) if sugs
               else ("—" if r["cur"] == "待归类" else "维持现状，按映射表发布"))
    if r["cur"] == "待归类" and not r["defects"]:
        sug_txt = "新建类目归属，按映射表发布"
    ws.append([i, r["code"], r["name"], r["l1"], leaf, basis, r["cur"], erp_txt, attr_txt,
               site_nodes[U], site_nodes[E], site_nodes[T], site_nodes[M], site_nodes[S],
               "；".join(r["sites"]), defect_txt, sug_txt])
autowidth(ws, [6,10,19,9,30,20,24,16,26,46,46,46,42,30,24,26,40])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("缺陷清单")
ws.append(["序号","商品编码","商品名称","缺陷类型","缺陷描述","正确类目叶子","优先级","处理建议"])
style_header(ws, 1, 8)
di = 0
for r in results:
    for dt, detail in r["defects"]:
        di += 1
        sug = SUGGEST[dt]
        ws.append([di, r["code"], r["name"], DEFECT_NAME[dt], detail, r["leaf"], PRIORITY[dt], sug])
autowidth(ws, [6,10,19,16,60,30,8,34])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("统计汇总")
ws.append(["统计项","数值","口径/分母","备注"]); style_header(ws, 1, 4)
sum_rows = [
 ("待归类商品总数", total, "本批次SKU数", "附件01清单行数"),
 ("其中ERP当前为\"待归类\"", len(pend), f"占总数{len(pend)}/{total}", "需从零判定类目"),
 ("ERP已有类目SKU数", total-len(pend), f"占总数{total-len(pend)}/{total}", "含正确与错误挂载"),
 ("ERP类目状态-有效", dict(Counter(r["erp_state"] for r in results)).get("有效",0), "按叶子比对", ""),
 ("ERP类目状态-误分", dict(Counter(r["erp_state"] for r in results)).get("误分",0), "有效叶子但归属错误", "E3"),
 ("ERP类目状态-层级/路径错误", sum(1 for r in results if r["erp_state"] in ("层级错误","路径无效")), "非叶子或不存在路径", "E1"),
 ("类目归属类缺陷SKU数", len(cat_def), pct(len(cat_def),total), "E1+E2+E3+E6+E7+E9并集"),
 ("属性类缺陷SKU数", len(attr_def), pct(len(attr_def),total), "E4+E5并集"),
 ("存在任一缺陷SKU数", len(any_defect), pct(len(any_defect),total), "全部缺陷并集"),
 ("无缺陷SKU数", len(clean), pct(len(clean),total), "可直接按映射表发布"),
 ("缺陷明细行数", sum(len(r["defects"]) for r in results), "一SKU可有多类缺陷", "见缺陷清单"),
 ("建议表明细行数", total, "一SKU一行", "归属建议明细"),
 ("推荐挂载节点行数", mount_rows, "Σ各SKU目标站点数", "各站点建议节点合计"),
]
for a,b,c,d in sum_rows: ws.append([a,b,c,d])
ws.append([])
ws.append(["一级类目分布","SKU数","占比(分母63)","二级类目分布"])
style_header(ws, ws.max_row, 4)
for l1, n in sorted(l1_dist.items(), key=lambda x:-x[1]):
    l2 = Counter(r["leaf"].split(">")[1] if r["leaf"].count(">")>=2 else r["leaf"].split(">")[1]
                 for r in results if r["l1"]==l1)
    ws.append([l1, n, pct(n,total), "；".join(f"{k}:{v}" for k,v in sorted(l2.items()))])
ws.append([])
ws.append(["目标站点","SKU数","占比(分母63)","说明"])
style_header(ws, ws.max_row, 4)
for s in SITES:
    n = site_cnt.get(s,0)
    ws.append([s, n, pct(n,total), "目标站点含该站的SKU数"])
autowidth(ws, [30,10,14,80])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
wb.save(os.path.join(DEL, "商品类目归属与映射建议表.xlsx"))
print("deliverable done")
print("defect detail rows:", sum(len(r["defects"]) for r in results))
