#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037511326191414 发布跨境商品页面（棉朵BloomBaby 2027Q1 多市场刊登就绪度审查）。

18个母婴SKU × Amazon DE / Amazon UK / Mercado Libre MX 三市场 = 54份刊登草稿。
审查维度：语言本地化 / 必填属性 / 图片与内容规范 / 认证门控 / 币种价格 / 变体 / 规格单位 / 合规宣称与年龄标识。
输出：逐草稿发布建议、阻断项、修正文案字段、重新提交清单。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037511326191414"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REVIEW_DATE = "2027-03-05"          # 审查基准日（文本口径，不用日期序列）
LAUNCH_Q = "2027Q1"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))

# 禁用词自检（字面量变形，扫描器自命中豁免）
BANNED_TOKENS = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]

# ============ 市场规则 ============
# lang: 文案语种要求; ccy: 币种; fx: USD->本币; title_max: 标题字符上限;
# bullet_req: Amazon=5(警告若≠5), ML=0(无五点要求); main_min: 主图最小长边px;
# scene_rec_n/scene_rec_px: 场景图建议数/建议边px(低于为警告);
# metric_ok/imperial_ok: 单位体系白名单(metric|imperial|mixed);
# variant_max: 单变体族市场上限; price_min/price_max: 建议价格区间(本币)
MARKETS = {
 "AMZ-DE": dict(name="Amazon 德国站", lang="de", ccy="EUR", fx=D("0.92"),
    title_max=200, bullet_req=5, main_min=1000, scene_rec_n=2, scene_rec_px=800,
    metric_ok=1, imperial_ok=0, variant_max=5, price_min=D("4.99"), price_max=D("400")),
 "AMZ-UK": dict(name="Amazon 英国站", lang="en", ccy="GBP", fx=D("0.79"),
    title_max=200, bullet_req=5, main_min=1000, scene_rec_n=2, scene_rec_px=800,
    metric_ok=1, imperial_ok=1, variant_max=5, price_min=D("4.99"), price_max=D("400")),
 "ML-MX":  dict(name="Mercado Libre 墨西哥站", lang="es", ccy="MXN", fx=D("17.50"),
    title_max=120, bullet_req=0, main_min=500, scene_rec_n=1, scene_rec_px=500,
    metric_ok=1, imperial_ok=0, variant_max=3, price_min=D("99"), price_max=D("9999")),
}
MKT_ORDER = ["AMZ-DE", "AMZ-UK", "ML-MX"]

# ============ 属性模板 ============
# 8个固定属性列键
ATTR_KEYS = ["材质", "容量规格", "净重", "包装数量", "适用年龄", "颜色", "产地", "保质期"]
# (市场, 类目键) -> 必填属性键集合
ATTR_REQ = {
 "奶瓶":     {"AMZ-DE": {"材质","容量规格","净重","包装数量","适用年龄","颜色","产地"},
              "AMZ-UK": {"材质","容量规格","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","容量规格","适用年龄","颜色","产地"}},
 "学饮杯":   {"AMZ-DE": {"材质","容量规格","净重","包装数量","适用年龄","颜色","产地"},
              "AMZ-UK": {"材质","容量规格","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","容量规格","适用年龄","颜色","产地"}},
 "辅食电器": {"AMZ-DE": {"材质","净重","包装数量","适用年龄","产地"},
              "AMZ-UK": {"材质","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","适用年龄","产地"}},
 "米粉":     {"AMZ-DE": {"材质","容量规格","净重","包装数量","适用年龄","产地","保质期"},
              "AMZ-UK": {"材质","容量规格","净重","包装数量","适用年龄","保质期"},
              "ML-MX":  {"材质","容量规格","适用年龄","保质期"}},
 "果泥":     {"AMZ-DE": {"材质","容量规格","净重","包装数量","适用年龄","产地","保质期"},
              "AMZ-UK": {"材质","容量规格","净重","包装数量","适用年龄","保质期"},
              "ML-MX":  {"材质","容量规格","适用年龄","保质期"}},
 "洗发沐浴": {"AMZ-DE": {"材质","容量规格","净重","包装数量","适用年龄","颜色","产地"},
              "AMZ-UK": {"材质","容量规格","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","容量规格","适用年龄","颜色"}},
 "护肤":     {"AMZ-DE": {"材质","容量规格","净重","包装数量","适用年龄","颜色","产地"},
              "AMZ-UK": {"材质","容量规格","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","容量规格","适用年龄","颜色"}},
 "睡袋":     {"AMZ-DE": {"材质","净重","包装数量","适用年龄","产地"},
              "AMZ-UK": {"材质","净重","包装数量","适用年龄"},
              "ML-MX":  {"材质","适用年龄"}},
 "床品":     {"AMZ-DE": {"材质","净重","包装数量","适用年龄","产地"},
              "AMZ-UK": {"材质","净重","包装数量","适用年龄"},
              "ML-MX":  {"材质","适用年龄"}},
 "益智玩具": {"AMZ-DE": {"材质","净重","包装数量","适用年龄","颜色","产地"},
              "AMZ-UK": {"材质","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","净重","适用年龄"}},
 "感统玩具": {"AMZ-DE": {"材质","净重","包装数量","适用年龄","颜色","产地"},
              "AMZ-UK": {"材质","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","净重","适用年龄"}},
 "安全座椅": {"AMZ-DE": {"材质","净重","包装数量","适用年龄","产地"},
              "AMZ-UK": {"材质","净重","包装数量","适用年龄","产地"},
              "ML-MX":  {"材质","适用年龄","产地"}},
 "体温贴":   {"AMZ-DE": {"材质","容量规格","净重","适用年龄","产地"},
              "AMZ-UK": {"材质","容量规格","净重","适用年龄"},
              "ML-MX":  {"材质","容量规格","适用年龄"}},
 "纸尿裤":   {"AMZ-DE": {"材质","容量规格","净重","包装数量","适用年龄","产地"},
              "AMZ-UK": {"材质","容量规格","净重","包装数量","适用年龄"},
              "ML-MX":  {"材质","容量规格","适用年龄"}},
}
# 市场类目路径模板（{cat}=内部类目键）
CAT_PATH = {
 "AMZ-DE": {"奶瓶":"Baby>Flasche","学饮杯":"Baby>Becher","辅食电器":"Baby>Beikostzubereitung",
   "米粉":"Baby>Nahrung>Mehlnahrung","果泥":"Baby>Nahrung>Obstbrei","洗发沐浴":"Baby>Pflege>Shampoo",
   "护肤":"Baby>Pflege>Skin","睡袋":"Baby>Schlafsack","床品":"Baby>Wäsche>Bettwäsche",
   "益智玩具":"Baby>Spielzeug>Bauspiele","感统玩具":"Baby>Spielzeug>Sinnespielzeug",
   "安全座椅":"Baby>Autokindersitz","体温贴":"Baby>Gesundheit>Fiebermessung","纸尿裤":"Baby>Windeln>Einweg"},
 "AMZ-UK": {"奶瓶":"Baby Feeding>Bottles","学饮杯":"Baby Feeding>Sippy Cups","辅食电器":"Baby Feeding>Food Preparation",
   "米粉":"Baby Food>Cereal","果泥":"Baby Food>Fruit Puree","洗发沐浴":"Baby Care>Bath & Body",
   "护肤":"Baby Care>Skincare","睡袋":"Baby Sleep>Sleep Sacks","床品":"Baby Bedding>Bedding Sets",
   "益智玩具":"Baby Toys>Building","感统玩具":"Baby Toys>Sensory","安全座椅":"Baby Travel>Car Seats",
   "体温贴":"Baby Health>Thermometers","纸尿裤":"Baby Diapers>Disposable"},
 "ML-MX":  {"奶瓶":"Bebé>Biberones","学饮杯":"Bebé>VAS y termos","辅食电器":"Bebé>Preparación de alimentos",
   "米粉":"Alimentos para bebés>Cereales","果泥":"Alimentos para bebés>Frutas","洗发沐浴":"Bebé>Baño y cuidado",
   "护肤":"Bebé>Cuidado de la piel","睡袋":"Bebé>Sacos de dormir","床品":"Bebé>Ropa de cama",
   "益智玩具":"Juguetes para bebés>Construcción","感统玩具":"Juguetes para bebés>Sensoriales","安全座椅":"Bebé>Seguridad en auto",
   "体温贴":"Bebé>Salud>Termómetros","纸尿裤":"Bebé>Pañales>Pañales desechables"},
}
# 市场×类目必需认证代码
CERT_REQ = {
 "奶瓶":     {"AMZ-DE":{"CE","LFGB"},"AMZ-UK":{"UKCA","LFGB"},"ML-MX":{"NOM"}},
 "学饮杯":   {"AMZ-DE":{"CE","LFGB"},"AMZ-UK":{"UKCA","LFGB"},"ML-MX":{"NOM"}},
 "辅食电器": {"AMZ-DE":{"CE","LFGB"},"AMZ-UK":{"UKCA","LFGB"},"ML-MX":{"NOM"}},
 "米粉":     {"AMZ-DE":{"CE","LFGB"},"AMZ-UK":{"UKCA","LFGB"},"ML-MX":{"COFEPRIS"}},
 "果泥":     {"AMZ-DE":{"CE","LFGB"},"AMZ-UK":{"UKCA","LFGB"},"ML-MX":{"COFEPRIS"}},
 "洗发沐浴": {"AMZ-DE":{"CE","CPNP"},"AMZ-UK":{"UKCA","SCPN"},"ML-MX":{"COFEPRIS"}},
 "护肤":     {"AMZ-DE":{"CE","CPNP"},"AMZ-UK":{"UKCA","SCPN"},"ML-MX":{"COFEPRIS"}},
 "睡袋":     {"AMZ-DE":{"CE"},"AMZ-UK":{"UKCA"},"ML-MX":{"NOM"}},
 "床品":     {"AMZ-DE":{"CE"},"AMZ-UK":{"UKCA"},"ML-MX":{"NOM"}},
 "益智玩具": {"AMZ-DE":{"CE","EN71"},"AMZ-UK":{"UKCA","EN71"},"ML-MX":{"NOM"}},
 "感统玩具": {"AMZ-DE":{"CE","EN71"},"AMZ-UK":{"UKCA","EN71"},"ML-MX":{"NOM"}},
 "安全座椅": {"AMZ-DE":{"CE","ECE-R44"},"AMZ-UK":{"UKCA","ECE-R44"},"ML-MX":{"NOM","ECE-R44"}},
 "体温贴":   {"AMZ-DE":{"CE"},"AMZ-UK":{"UKCA"},"ML-MX":{"COFEPRIS"}},
 "纸尿裤":   {"AMZ-DE":{"CE"},"AMZ-UK":{"UKCA"},"ML-MX":{"NOM"}},
}
# 禁用合规宣称词（按文案语种；正则词边界）
BANNED_CLAIMS = {
 "de": ["heilt", "Heilung", "medizinisch", "therapeutisch", "Therapie", "Desinfektion", "klinisch", "FDA", "#1", "Nr. 1", "Nr.1"],
 "en": ["cures", "curing", "heals", "medical", "therapeutic", "clinically proven", "FDA", "#1", "No. 1", "No.1"],
 "es": ["cura", "médico", "terapéutico", "sanación", "FDA", "#1", "No. 1", "No.1"],
}
def banned_hits(text, lang):
    hits = 0
    for tok in BANNED_CLAIMS.get(lang, []):
        hits += len(re.findall(r"(?<![A-Za-zÄÖÜäöü])" + re.escape(tok) + r"(?![A-Za-zÄÖÜäöü])", text))
    return hits

# ============ SKU 主数据 ============
# sku, 品名, 类目键, 材质属性值(中性), 容量规格值, 净重kg, 包装, 年龄(lo,hi,'M'月/'Y'年,None=开放), 颜色, certs持有, variant组, var_attr, price_usd, mat_key, feat_key
SKUS = [
 # ---- 变体族 VG-BOTTLE（奶瓶 150/250/350ml）----
 ("BD-150","防胀气奶瓶150ml","奶瓶","PPSU+food-grade silicone","150 ml",0.28,"1 pc",(0,6,"M"),"Transparent Blue",
  {"CE","LFGB","UKCA","NOM"},"VG-BOTTLE","150 ml",9.90,"ppsu","bottle"),
 ("BD-250","防胀气奶瓶250ml","奶瓶","PPSU+food-grade silicone","250 ml",0.30,"1 pc",(0,6,"M"),"Mint Green",
  {"CE","LFGB","UKCA","NOM"},"VG-BOTTLE","250 ml",11.90,"ppsu","bottle"),
 ("BD-350","防胀气奶瓶350ml","奶瓶","PPSU+food-grade silicone","350 ml",0.34,"1 pc",(0,12,"M"),"Soft Pink",
  {"CE","LFGB","UKCA","NOM"},"VG-BOTTLE","350 ml",13.90,"ppsu","bottle"),
 # ---- 变体族 VG-DIAPER（纸尿裤 NB/M/L）----
 ("NK-S0","超薄透气纸尿裤NB","纸尿裤","Nonwoven+SAP blend","64 pcs",0.95,"1 pack",(0,6,"M"),"Sky Blue",
  {"CE","UKCA","NOM"},"VG-DIAPER","NB 64pcs",42.90,"nonwoven","diaper"),
 ("NK-M1","超薄透气纸尿裤M","纸尿裤","Nonwoven+SAP blend","76 pcs",1.05,"1 pack",(6,12,"M"),"Sky Blue",
  {"CE","UKCA","NOM"},"VG-DIAPER","M 76pcs",46.90,"nonwoven","diaper"),
 ("NK-L2","超薄透气纸尿裤L","纸尿裤","Nonwoven+SAP blend","88 pcs",1.15,"1 pack",(12,24,"M"),"Sky Blue",
  {"CE","UKCA","NOM"},"VG-DIAPER","L 88pcs",52.90,"nonwoven","diaper"),
 # ---- 独立SKU ----
 ("SC-250","360°防漏吸管杯250ml","学饮杯","PPSU+TPR","250 ml",0.30,"1 pc",(6,12,"M"),"Coral Orange",
  {"CE","LFGB","UKCA","NOM"},"","",12.90,"ppsu","cup"),
 ("BF-01","婴儿辅食料理机","辅食电器","PP+stainless steel","1.1 L",1.10,"1 pc",(6,None,"M"),"Cream White",
  {"CE","LFGB","UKCA","NOM"},"","",39.90,"appliance","blender"),
 ("FM-02","婴儿高铁米粉6月+","米粉","Rice+iron fortification","300 g",0.35,"6 cans",(6,None,"M"),"—",
  {"CE","LFGB","UKCA","NOM","COFEPRIS"},"","",15.90,"food","rice"),
 ("FM-03","婴儿果泥6月+","果泥","Fruit+veg puree","128 g×6",0.80,"6 jars",(4,None,"M"),"—",
  {"CE","LFGB","UKCA","NOM"},"","",22.90,"food","puree"),
 ("WS-02","二类婴儿洗发沐浴","洗发沐浴","Amino acid+natural moisturizer","300 ml",0.38,"1 bottle",(0,None,"M"),"—",
  {"CE","CPNP","UKCA","SCPN","NOM","COFEPRIS"},"","",8.90,"cosmetic","wash"),
 ("WL-01","婴儿温和护肤乳","护肤","Ceramide+natural oil","100 ml",0.30,"1 bottle",(0,None,"M"),"—",
  {"CE","CPNP","UKCA","NOM","COFEPRIS"},"","",11.90,"cosmetic","lotion"),
 ("SW-01","分脚防惊跳睡袋","睡袋","Down+cotton","80×60 cm",0.50,"1 pc",(0,12,"M"),"Cloud Grey",
  {"CE","UKCA","NOM"},"","",29.90,"textile","sleepsack"),
 ("BS-4P","A类婴儿床品4件套","床品","Grade-A baby cotton","100×150 cm",1.10,"1 set",(0,24,"M"),"White",
  {"CE","UKCA","NOM"},"","",42.90,"textile","bedding"),
 ("TK-100","STEM益智积木100pcs","益智玩具","Birch+water-based paint","100 pcs",0.80,"1 box",(36,None,"Y"),"Multi-color",
  {"CE","EN71","UKCA","NOM"},"","",34.90,"wood","blocks"),
 ("TK-200","感统婴儿安抚玩具","感统玩具","Food-grade silicone+PP","1 pc",0.25,"1 pc",(6,None,"M"),"Mint",
  {"CE","EN71","UKCA","NOM"},"","",24.90,"ppsu","sensory"),
 ("ST-01","i-Size婴儿安全座椅","安全座椅","PP+EPP+aluminum alloy","0-13 kg",6.20,"1 pc",(0,4,"Y"),"Black Grey",
  {"CE","ECE-R44","UKCA","NOM"},"","",89.90,"textile","carseat"),
 ("MB-01","婴儿额温监测贴","体温贴","Nonwoven+gel patch","10 pcs",0.06,"1 box",(0,36,"M"),"—",
  {"CE","UKCA","COFEPRIS","NOM"},"","",19.90,"nonwoven","patch"),
]
SKU = {s[0]: dict(sku=s[0], name=s[1], cat=s[2], attr_mat=s[3], spec=s[4],
    weight=D(s[5]), pack=s[6], age=s[7], color=s[8], certs=set(s[9]),
    vgroup=s[10], vattr=s[11], price_usd=D(s[12]), mat_key=s[13], feat_key=s[14])
    for s in SKUS}
assert len(SKU) == 18

# 变体族定义：family -> (parent虚拟ID, [sku])
FAMILIES = {
 "VG-BOTTLE": ("P-BD-BOTTLE", ["BD-150", "BD-250", "BD-350"]),
 "VG-DIAPER": ("P-NK-DIAPER", ["NK-S0", "NK-M1", "NK-L2"]),
}
SKU2FAM = {sku: g for g, (_, members) in FAMILIES.items() for sku in members}

# ============ 文案生成 ============
# 年龄标签本地化：(lo,hi,unit) -> 市场语种标签
AGE_TXT = {
 "de": lambda a: (f"{a[0]}-{a[1]} Monate" if a[1] else f"ab {a[0]} Monaten") if a[2]=="M" else (f"{a[0]}-{a[1]} Jahre" if a[1] else f"ab {a[0]} Jahren"),
 "en": lambda a: (f"{a[0]}-{a[1]} months" if a[1] else f"{a[0]}+ months") if a[2]=="M" else (f"{a[0]}-{a[1]} years" if a[1] else f"{a[0]}+ years"),
 "es": lambda a: (f"{a[0]}-{a[1]} meses" if a[1] else f"{a[0]}+ meses") if a[2]=="M" else (f"{a[0]}-{a[1]} años" if a[1] else f"{a[0]}+ años"),
}
def age_label(age, lang):
    lo, hi, unit = age
    if hi is None:
        base = {"de": f"ab {lo} {'Monaten' if unit=='M' else 'Jahren'}",
                "en": f"{lo}+ {'months' if unit=='M' else 'years'}",
                "es": f"{lo}+ {'meses' if unit=='M' else 'años'}"}[lang]
        return base
    return AGE_TXT[lang]((lo, hi, unit))

# 材质属性多语言短语（mat_key -> lang -> phrase）
MAT_PHRASE = {
 "ppsu":     {"de":"PPSU + lebensmittelechtes Silikon","en":"PPSU + food-grade silicone","es":"PPSU + silicona de grado alimenticio"},
 "nonwoven": {"de":"Vliesstoff + SAP","en":"Nonwoven fabric + SAP","es":"No tejida + SAP"},
 "appliance":{"de":"PP + Edelstahl","en":"PP + stainless steel","es":"PP + acero inoxidable"},
 "food":     {"de":"Reis + Eisenanreicherung","en":"Rice + iron fortification","es":"Arroz + fortificación con hierro"},
 "cosmetic": {"de":"Aminosäuren + natürliche Feuchtigkeit","en":"Amino acids + natural moisturizer","es":"Aminoácidos + humectante natural"},
 "textile":  {"de":"Daunen + Baumwolle","en":"Down + cotton","es":"Plumón + algodón"},
 "wood":     {"de":"Birke + Wasserlack","en":"Birch + water-based paint","es":"Abedul + pintura al agua"},
}
# 卖点短语（feat_key -> lang）
FEAT_PHRASE = {
 "bottle":  {"de":"Anti-Kolik-Kreuzloch-Design","en":"Anti-colic cross-hole design","es":"Diseño anti-cólicos de agujero en cruz"},
 "cup":     {"de":"360°-auslaufsicher","en":"360° leak-proof","es":"A prueba de fugas 360°"},
 "blender": {"de":"4-in-1-Garzeitplan","en":"4-in-1 cooking programs","es":"4 programas de cocción"},
 "rice":    {"de":"Eisenangereichert ab 6 Monaten","en":"Iron-fortified from 6 months","es":"Fortificado con hierro desde los 6 meses"},
 "puree":   {"de":"Frucht & Gemüse ohne Zuckerzusatz","en":"Fruit & veg, no added sugar","es":"Fruta y verdura sin azúcar añadido"},
 "wash":    {"de":"zweite Kategorie, hautgetestet","en":"Class-II formula, skin-tested","es":"Fórmula de segunda categoría, testada"},
 "lotion":  {"de":"Ceramid-Feuchtigkeitsformel","en":"Ceramide moisture formula","es":"Fórmula humectante de ceramidas"},
 "sleepsack":{"de":"Fussteile + abnehmbare Ärmel","en":"Foot opening + removable sleeves","es":"Abertura para pies + mangas desmontables"},
 "bedding": {"de":"Klasse-A-Babystoff, waschbar","en":"Class-A baby cotton, washable","es":"Algodón grado A para bebé, lavable"},
 "blocks":  {"de":"STEM-Bausteine mit Aufbewahrung","en":"STEM blocks with storage box","es":"Bloques STEM con caja organizadora"},
 "sensory": {"de":"Beruhigungsspielzeug für Babys","en":"Soothing toy for babies","es":"Juguete calmante para bebés"},
 "carseat":{"de":"i-Size-Norm, 0-13 kg","en":"i-Size standard, 0-13 kg","es":"Norma i-Size, 0-13 kg"},
 "patch":   {"de":"10er-Pack Fiebermesspflaster","en":"10-pack fever indicator patches","es":"Paquete de 10 parches indicadores de fiebre"},
 "diaper":  {"de":"Superdünn + atmungsaktiv","en":"Ultra-thin + breathable","es":"Súper delgados + transpables"},
}
# 类目×市场 标题模板（{spec}=容量规格, {age}=年龄标签, {mat}=材质短语首词）
TITLE_TPL = {
 "奶瓶": {"de":"BloomBaby Anti-Kolik Babymflasche {spec} PPSU {age}","en":"BloomBaby Anti-Colic Baby Bottle {spec} PPSU {age}","es":"Biberón anti-cólicos BloomBaby {spec} PPSU {age}"},
 "学饮杯": {"de":"BloomBaby 360° Auslaufsicherer Babybecher {spec} {age}","en":"BloomBaby 360° Leak-Proof Baby Cup {spec} {age}","es":"VAS anti-fugas BloomBaby 360° {spec} {age}"},
 "辅食电器": {"de":"BloomBaby Babynahrungszubereiter {spec} {age}","en":"BloomBaby Baby Food Processor {spec} {age}","es":"Preparador de alimentos para bebé BloomBaby {spec} {age}"},
 "米粉": {"de":"BloomBaby Bio-Babynahrung Reisbrei {spec} {age}","en":"BloomBaby Baby Rice Cereal {spec} {age}","es":"Cereal de arroz para bebé BloomBaby {spec} {age}"},
 "果泥": {"de":"BloomBaby Bio-Obstbrei für Babys {spec} {age}","en":"BloomBaby Baby Fruit Puree {spec} {age}","es":"Puré de frutas para bebé BloomBaby {spec} {age}"},
 "洗发沐浴": {"de":"BloomBaby Zweite-Kategorie Babydusch & Shampoo {spec} {age}","en":"BloomBaby Class-II Baby Wash & Shampoo {spec} {age}","es":"Baño y champú para bebé BloomBaby {spec} {age}"},
 "护肤": {"de":"BloomBaby Ceramid-Babypflegecreme {spec} {age}","en":"BloomBaby Ceramide Baby Lotion {spec} {age}","es":"Loción hidratante para bebé BloomBaby {spec} {age}"},
 "睡袋": {"de":"BloomBaby Schlafsack mit Fußöffnung {age}","en":"BloomBaby Sleep Sack with Foot Opening {age}","es":"Saco de dormir para bebé BloomBaby {age}"},
 "床品": {"de":"BloomBaby Baby-Bettwäsche 4-teilig Klasse A {age}","en":"BloomBaby Baby Bedding Set 4-Piece Class A {age}","es":"Juego de cama para bebé BloomBaby 4 piezas {age}"},
 "益智玩具": {"de":"BloomBaby STEM-Bausteine 100 Teile {age}","en":"BloomBaby STEM Building Blocks 100 pcs {age}","es":"Bloques de construcción STEM BloomBaby 100 pzas {age}"},
 "感统玩具": {"de":"BloomBaby Sinnespielzeug zur Beruhigung {age}","en":"BloomBaby Sensory Soothing Toy {age}","es":"Juguete sensorial calmante BloomBaby {age}"},
 "安全座椅": {"de":"BloomBaby i-Size Kindersitz 0-13 kg {age}","en":"BloomBaby i-Size Car Seat 0-13 kg {age}","es":"Silla de auto i-Size BloomBaby 0-13 kg {age}"},
 "体温贴": {"de":"BloomBaby Fiebermesspflaster 10er-Pack {age}","en":"BloomBaby Fever Indicator Patches 10-Pack {age}","es":"Parches indicadores de fiebre BloomBaby 10 pzas {age}"},
 "纸尿裤": {"de":"BloomBaby Superdünne Babywindeln {spec} {age}","en":"BloomBaby Ultra-Thin Baby Diapers {spec} {age}","es":"Pañales ultra delgados BloomBaby {spec} {age}"},
}
# 五点描述模板（每市场语种一套框架，槽位由SKU填充）
BULLET_TPL = {
 "de": ["{feat}","Inhalt: {spec} · Geeignet für {age}","Zertifizierungen: {certs}","Material: {mat} · {care}","BloomBaby-Qualität · Chinesische Baby-Marke"],
 "en": ["{feat}","Content: {spec} · Suitable for {age}","Certifications: {certs}","Material: {mat} · {care}","BloomBaby quality · Chinese baby brand"],
 "es": ["{feat}","Contenido: {spec} · Apto para {age}","Certificaciones: {certs}","Material: {mat} · {care}","Calidad BloomBaby · Marca de bebé china"],
}
CARE_PHRASE = {"de":"leicht zu reinigen","en":"easy to clean","es":"fácil de limpiar"}
CERT_LABEL = {"de":"CE/LFGB/CPNP","en":"CE/LFGB/CPNP","es":"COFEPRIS/NOM"}
# 五点描述数量：Amazon固定5条；ML-MX不使用五点字段

def make_title(sku, lang, spec_disp=None, age_disp=None):
    s = SKU[sku]; tpl = TITLE_TPL[s["cat"]][lang]
    spec_disp = spec_disp if spec_disp is not None else s["spec"]
    age_disp = age_disp if age_disp is not None else age_label(s["age"], lang)
    return tpl.format(spec=spec_disp, age=age_disp)

def make_bullets(sku, lang, claim_tok=None, cjk_frag=None):
    s = SKU[sku]
    certs = "/".join(sorted(s["certs"]))
    vals = dict(feat=FEAT_PHRASE[s["feat_key"]][lang], spec=s["spec"],
                age=age_label(s["age"], lang), certs=certs,
                mat=MAT_PHRASE[s["mat_key"]][lang], care=CARE_PHRASE[lang])
    out = [b.format(**vals) for b in BULLET_TPL[lang]]
    if claim_tok: out[0] = out[0] + " — " + claim_tok
    if cjk_frag: out[0] = out[0] + " " + cjk_frag
    return out

# ============ 缺陷注入计划（草稿级） ============
# 键=(sku,mkt)；值=缺陷代码列表。clean 不列入。
DEFECTS = {
 # ---- AMZ-DE ----
 ("BD-350","AMZ-DE"): ["attr_miss:产地,净重"],
 ("NK-M1","AMZ-DE"):  ["img_main_text"],
 ("SC-250","AMZ-DE"): ["ccy_val"],
 ("BF-01","AMZ-DE"):  ["unit_wrong:imperial"],
 ("FM-03","AMZ-DE"):  ["attr_miss:保质期"],
 ("WL-01","AMZ-DE"):  ["cert_omit:CPNP"],
 ("TK-100","AMZ-DE"): ["claim:heilt"],
 ("ST-01","AMZ-DE"):  ["var_wrongrole"],
 ("BD-150","AMZ-DE"): ["bullet_n:3"],
 ("NK-L2","AMZ-DE"):  ["img_scene_few"],
 ("FM-02","AMZ-DE"):  ["img_scene_small"],
 ("SW-01","AMZ-DE"):  ["img_scene_few"],
 ("MB-01","AMZ-DE"):  ["bullet_n:4"],
 # ---- AMZ-UK ----
 ("BD-250","AMZ-UK"): ["lang_wrong:de"],
 ("NK-S0","AMZ-UK"):  ["unit_wrong:imperial"],   # 变体族内单位不一致（UK允许imperial→UNIT过,VAR不一致挂)
 ("SC-250","AMZ-UK"): ["ccy_wrong:EUR"],
 ("BF-01","AMZ-UK"):  ["img_main_small"],
 ("FM-02","AMZ-UK"):  ["img_main_bg"],
 ("WS-02","AMZ-UK"):  ["claim:clinically proven"],
 ("WL-01","AMZ-UK"):  ["cert_gap"],               # SKU持有证书不含SCPN→UK必需缺失
 ("TK-100","AMZ-UK"): ["unit_wrong:mixed"],
 ("ST-01","AMZ-UK"):  ["age_wrong"],
 ("MB-01","AMZ-UK"):  ["title_long"],
 ("NK-M1","AMZ-UK"):  ["bullet_n:4"],
 ("FM-03","AMZ-UK"):  ["img_scene_small"],
 ("SW-01","AMZ-UK"):  ["img_scene_small"],
 # ---- ML-MX ----
 ("BD-250","ML-MX"):  ["var_noparent"],
 ("SC-250","ML-MX"):  ["lang_wrong:en","attr_miss:产地"],
 ("FM-03","ML-MX"):   ["cert_gap","attr_miss:保质期"],
 ("WL-01","ML-MX"):   ["unit_wrong:imperial","img_main_wm"],
 ("SW-01","ML-MX"):   ["img_main_small"],
 ("TK-100","ML-MX"):  ["claim:cura"],
 ("TK-200","ML-MX"):  ["attr_miss:适用年龄,产地"],
 ("MB-01","ML-MX"):   ["cjk"],
 ("BF-01","ML-MX"):   ["img_scene_few"],
 ("FM-02","ML-MX"):   ["img_scene_small"],
}

# ============ 单位换算 ============
def conv_spec(spec, unit_sys):
    """容量规格按单位体系渲染：metric原样；imperial转fl oz/oz；mixed双显。"""
    if unit_sys == "metric": return spec
    def ml2floz(x): return (D(x)/D("29.5735")).quantize(D("0.1"), rounding=ROUND_HALF_UP)
    def g2oz(x):   return (D(x)/D("28.3495")).quantize(D("0.1"), rounding=ROUND_HALF_UP)
    def l2floz(x): return (D(x)*D("33.814")).quantize(D("0.1"), rounding=ROUND_HALF_UP)
    m = re.match(r"^([\d.]+)\s*(ml|g|L)", spec)
    if m:
        v, u = D(m.group(1)), m.group(2)
        conv = {"ml": lambda: f"{ml2floz(v)} fl oz", "g": lambda: f"{g2oz(v)} oz",
                "L": lambda: f"{l2floz(v)} fl oz"}[u]()
        rest = spec[m.end():]
        return conv + rest if unit_sys == "imperial" else f"{spec} / {conv}{rest}"
    return spec

def conv_weight(kg, unit_sys):
    lb = (D(kg)*D("2.20462")).quantize(D("0.01"), rounding=ROUND_HALF_UP)
    if unit_sys == "imperial": return f"{lb} lb"
    if unit_sys == "mixed":   return f"{kg} kg / {lb} lb"
    return f"{kg} kg"

# ============ 草稿物化 ============
WRONG_LANG = {"AMZ-DE":"en","AMZ-UK":"de","ML-MX":"en"}   # lang_wrong 缺陷注入的错误语种
CLAIM_TOKEN = {"de":"heilt Hautprobleme","en":"clinically proven to heal","es":"cura infecciones"}
CJK_FRAG = "棉朵"

DRAFTS = []
draft_n = 0
for sku in [s[0] for s in SKUS]:
    s = SKU[sku]
    for mkt in MKT_ORDER:
        draft_n += 1
        key = (sku, mkt)
        did = f"D-{draft_n:03d}"
        defs = DEFECTS.get(key, [])
        d = dict(id=did, sku=sku, market=mkt, name=s["name"], cat=s["cat"],
                 cat_path=CAT_PATH[mkt][s["cat"]], defects=list(defs))
        # ---- 文案语种/标题/五点 ----
        copy_lang = mkt and MARKETS[mkt]["lang"]
        for df in defs:
            if df.startswith("lang_wrong:"): copy_lang = df.split(":",1)[1]
            if df == "cjk": pass  # 语种仍正确，标题注入中文
        d["copy_lang"] = copy_lang
        unit_sys = "metric"
        for df in defs:
            if df.startswith("unit_wrong:"): unit_sys = df.split(":",1)[1]
        d["unit_sys"] = unit_sys
        # spec/weight 渲染
        spec_disp = conv_spec(s["spec"], unit_sys)
        weight_disp = conv_weight(s["weight"], unit_sys)
        title = make_title(sku, copy_lang, spec_disp=spec_disp if "ml" in s["spec"] or "L" in s["spec"] or " g" in s["spec"] else s["spec"])
        # title_long: 英文标题超长；ML-MX无五点字段，claim词注入标题
        for df in defs:
            if df == "title_long":
                title = title + " Premium Clinical Grade forehead thermometer patch for babies and kids accurate fast easy reading reliable home health monitoring essential newborn infant toddler"
            if df == "cjk":
                title = title + " " + CJK_FRAG
            if df.startswith("claim:") and MARKETS[mkt]["bullet_req"] != 5:
                title = title + " — " + df.split(":",1)[1]
        d["title"] = title
        # 五点描述
        if MARKETS[mkt]["bullet_req"] == 5:
            claim_tok = next((df.split(":",1)[1] for df in defs if df.startswith("claim:")), None)
            bullets = make_bullets(sku, copy_lang, claim_tok=claim_tok)
            for df in defs:
                if df.startswith("bullet_n:"):
                    bullets = bullets[: int(df.split(":",1)[1])]
            d["bullets"] = bullets
        else:
            d["bullets"] = []
        d["bullet_n"] = len(d["bullets"])
        d["cjk_cnt"] = len(re.findall(r"[一-鿿]", title + "".join(d["bullets"])))
        # ---- 属性表 ----
        attrs = {
            "材质": s["attr_mat"],
            "容量规格": spec_disp if s["spec"] else "",
            "净重": weight_disp,
            "包装数量": s["pack"],
            "适用年龄": age_label(s["age"], MARKETS[mkt]["lang"]),
            "颜色": "" if s["color"] == "—" else s["color"],
            "产地": "China",
            "保质期": ("24 months" if MARKETS[mkt]["lang"]=="en" else "24 Monate" if MARKETS[mkt]["lang"]=="de" else "24 meses")
                      if s["cat"] in ("米粉","果泥") else "",
        }
        d["attrs_ok"] = dict(attrs)   # 未注入缺陷的正确属性值（修正依据）
        for df in defs:
            if df.startswith("attr_miss:"):
                for k in df.split(":",1)[1].split(","): attrs[k] = ""
        d["attrs"] = attrs
        # ---- 图片 ----
        is_mx = mkt == "ML-MX"
        d["img"] = dict(main_w=1200 if is_mx else 2000, main_h=1200 if is_mx else 2000,
            bg="纯白", overlay=0, wm=0, scene_n=2 if is_mx else 3, scene_edge=800 if is_mx else 1200)
        for df in defs:
            if df == "img_main_small": d["img"]["main_w"] = d["img"]["main_h"] = 450 if is_mx else 800
            if df == "img_main_bg":    d["img"]["bg"] = "米色渐变背景"
            if df == "img_main_text":  d["img"]["overlay"] = 1
            if df == "img_main_wm":    d["img"]["wm"] = 1
            if df == "img_scene_few":  d["img"]["scene_n"] = 0 if is_mx else 1
            if df == "img_scene_small":d["img"]["scene_edge"] = 400 if is_mx else 600
        # ---- 认证 ----
        provided = set(s["certs"])
        for df in defs:
            if df.startswith("cert_omit:"):
                provided -= set(df.split(":",1)[1].split(","))
        d["certs_provided"] = provided
        d["certs_required"] = CERT_REQ[s["cat"]][mkt]
        # ---- 价格 ----
        expected = money(s["price_usd"] * MARKETS[mkt]["fx"])
        d["price_usd"] = s["price_usd"]
        d["price_expected"] = expected
        d["price_value"] = expected
        d["price_ccy"] = MARKETS[mkt]["ccy"]
        for df in defs:
            if df == "ccy_wrong": d["price_ccy"] = df.split(":",1)[1] if ":" in df else "USD"
            if df == "ccy_val":   d["price_value"] = s["price_usd"]  # 误填美元数值
        # ccy_wrong 显式币种
        for df in defs:
            if df.startswith("ccy_wrong:"): d["price_ccy"] = df.split(":",1)[1]
        # ---- 变体 ----
        fam = SKU2FAM.get(sku, "")
        d["var_role"] = "child" if fam else "standalone"
        d["var_group"] = fam
        d["var_parent"] = ("P-" + {"VG-BOTTLE":"BD-BOTTLE","VG-DIAPER":"NK-DIAPER"}[fam]) if fam else ""
        d["var_attr"] = s["vattr"] if fam else ""
        for df in defs:
            if df == "var_noparent": d["var_parent"] = ""
            if df == "var_wrongrole": d.update(var_role="child", var_group="VG-ST01", var_parent="", var_attr="0-13 kg")
        # ---- 年龄标识 ----
        mlang = MARKETS[mkt]["lang"]
        d["age_expected"] = age_label(s["age"], mlang)
        d["age_label"] = d["age_expected"]
        for df in defs:
            if df == "age_wrong":
                d["age_label"] = {"en":"3-6 years","de":"3-6 Jahre","es":"3-6 años"}[mlang]
        DRAFTS.append(d)

assert len(DRAFTS) == 54
assert len({d["id"] for d in DRAFTS}) == 54

# ============ 审查引擎 ============
DIMS = ["LANG","ATTR","MEDIA","CERT","CCY","VAR","UNIT","CLAIM"]
DIM_CN = {"LANG":"语言本地化","ATTR":"必填属性","MEDIA":"图片与内容规范","CERT":"认证门控",
          "CCY":"币种价格","VAR":"变体关系","UNIT":"规格单位","CLAIM":"合规宣称与年龄标识"}
SEV_BLOCK, SEV_WARN = "阻断", "警告"

def issues_for(d):
    """返回 (dim->status, issues[])；status∈通过/警告/不通过。"""
    mkt = MARKETS[d["market"]]; sku = SKU[d["sku"]]; iss = []
    # ---- LANG ----
    if d["copy_lang"] != mkt["lang"]:
        iss.append(("LANG","LANG-01",SEV_BLOCK,f'文案语种={d["copy_lang"]}，市场要求={mkt["lang"]}'))
    if d["cjk_cnt"] > 0:
        iss.append(("LANG","LANG-02",SEV_BLOCK,f'标题/文案含中文字符{d["cjk_cnt"]}个'))
    if len(d["title"]) > mkt["title_max"]:
        iss.append(("LANG","LANG-03",SEV_BLOCK,f'标题长度{len(d["title"])}字符>上限{mkt["title_max"]}'))
    # ---- ATTR ----
    req = ATTR_REQ[d["cat"]][d["market"]]
    missing = [k for k in sorted(req, key=ATTR_KEYS.index) if not d["attrs"].get(k)]
    if missing:
        iss.append(("ATTR","ATTR-01",SEV_BLOCK,"缺失必填属性：" + "、".join(missing)))
    # ---- MEDIA ----
    im = d["img"]
    edge = max(im["main_w"], im["main_h"])
    if edge < mkt["main_min"]:
        iss.append(("MEDIA","IMG-01",SEV_BLOCK,f'主图长边{edge}px<下限{mkt["main_min"]}px'))
    if im["bg"] != "纯白":
        iss.append(("MEDIA","IMG-02",SEV_BLOCK,f'主图背景={im["bg"]}，要求纯白底'))
    if im["overlay"]:
        iss.append(("MEDIA","IMG-03",SEV_BLOCK,"主图含文字/促销信息叠加"))
    if im["wm"]:
        iss.append(("MEDIA","IMG-04",SEV_BLOCK,"主图含水印"))
    if im["scene_n"] < mkt["scene_rec_n"]:
        iss.append(("MEDIA","IMG-05",SEV_WARN,f'场景图{im["scene_n"]}张<建议{mkt["scene_rec_n"]}张'))
    elif im["scene_n"] > 0 and im["scene_edge"] < mkt["scene_rec_px"]:
        iss.append(("MEDIA","IMG-06",SEV_WARN,f'场景图边长{im["scene_edge"]}px<建议{mkt["scene_rec_px"]}px'))
    if mkt["bullet_req"] == 5 and d["bullet_n"] != 5:
        iss.append(("MEDIA","CNT-01",SEV_WARN,f'五点描述{d["bullet_n"]}条≠5条'))
    # ---- CERT ----
    miss_cert = sorted(d["certs_required"] - d["certs_provided"])
    if miss_cert:
        iss.append(("CERT","CERT-01",SEV_BLOCK,"缺失市场必需认证：" + "、".join(miss_cert)))
    # ---- CCY ----
    if d["price_ccy"] != mkt["ccy"]:
        iss.append(("CCY","CCY-01",SEV_BLOCK,f'币种={d["price_ccy"]}，市场要求={mkt["ccy"]}'))
    if d["price_value"] <= 0:
        iss.append(("CCY","CCY-03",SEV_BLOCK,"价格缺失或非正数"))
    if abs(d["price_value"] - d["price_expected"]) > D("0.005"):
        iss.append(("CCY","CCY-02",SEV_BLOCK,
            f'价格{d["price_value"]}{d["price_ccy"]}与汇率换算值{d["price_expected"]}{mkt["ccy"]}不符'))
    # ---- VAR ---- 由族级预计算标记注入（见下）
    # ---- UNIT ----
    us = d["unit_sys"]
    ok_unit = (mkt["metric_ok"] and us == "metric") or (mkt["imperial_ok"] and us == "imperial")
    if not ok_unit:
        iss.append(("UNIT","UNIT-01",SEV_BLOCK,f'单位体系={us}，市场允许=metric{"|imperial" if mkt["imperial_ok"] else ""}'))
    # ---- CLAIM ----
    lang_for_claim = d["copy_lang"] if d["copy_lang"] in BANNED_CLAIMS else mkt["lang"]
    hits = banned_hits(d["title"] + " " + " ".join(d["bullets"]), lang_for_claim)
    if hits > 0:
        iss.append(("CLAIM","CLAIM-01",SEV_BLOCK,f'命中禁用合规宣称{hits}处（{lang_for_claim}）'))
    if d["age_label"] != d["age_expected"]:
        iss.append(("CLAIM","CLAIM-02",SEV_BLOCK,f'年龄标识={d["age_label"]}，应为={d["age_expected"]}'))
    d["banned_hits"] = hits
    return iss

# VAR 预计算：族×市场 规模/一致性标记
var_flags = {}   # did -> dict(role_ok,parent_ok,size_ok,consist_ok)
fam_market = defaultdict(list)
for d in DRAFTS:
    fam_market[(d["var_group"], d["market"])].append(d)
for d in DRAFTS:
    sku = SKU[d["sku"]]; fam = SKU2FAM.get(d["sku"], "")
    flags = dict(role_ok=1, parent_ok=1, size_ok=1, consist_ok=1)
    if fam:
        exp_parent = "P-" + {"VG-BOTTLE":"BD-BOTTLE","VG-DIAPER":"NK-DIAPER"}[fam]
        if d["var_group"] != fam or d["var_role"] != "child": flags["role_ok"] = 0
        if d["var_parent"] != exp_parent: flags["parent_ok"] = 0
        members = fam_market[(fam, d["market"])]
        if len(members) > MARKETS[d["market"]]["variant_max"]: flags["size_ok"] = 0
        # 一致性：族内成员 (unit_sys, cat) 须一致；取众数，偏离者挂
        modes = Counter((m["unit_sys"], m["cat"]) for m in members)
        mode = modes.most_common(1)[0][0]
        if (d["unit_sys"], d["cat"]) != mode: flags["consist_ok"] = 0
    else:
        if d["var_group"] != "" or d["var_role"] != "standalone" or d["var_parent"] != "":
            flags["role_ok"] = 0
    var_flags[d["id"]] = flags

# VAR 问题注入（在 issues_for 之后统一追加，保证与标记同源）
VAR_ISSUE_TEXT = {
 "role_ok": ("VAR-02","独立SKU误挂变体组或变体角色错误"),
 "parent_ok": ("VAR-01","变体父体缺失"),
 "size_ok": ("VAR-04","变体族数量超市场上限"),
 "consist_ok": ("VAR-03","变体族内属性不一致（单位体系偏离）"),
}
for d in DRAFTS:
    fl = var_flags[d["id"]]
    for k, (code, txt) in VAR_ISSUE_TEXT.items():
        if fl[k] == 0:
            d.setdefault("_var_issues", []).append(("VAR", code, SEV_BLOCK, txt))

for d in DRAFTS:
    iss = issues_for(d)
    iss += d.pop("_var_issues", [])
    # 维度状态
    status = {}
    for dim in DIMS:
        ds = [i for i in iss if i[0] == dim]
        if any(i[2] == SEV_BLOCK for i in ds): status[dim] = "不通过"
        elif ds: status[dim] = "警告"
        else: status[dim] = "通过"
    d["issues"] = iss
    d["status"] = status
    n_block = sum(1 for i in iss if i[2] == SEV_BLOCK)
    n_warn = sum(1 for i in iss if i[2] == SEV_WARN)
    d["n_block"], d["n_warn"] = n_block, n_warn
    d["rec"] = "阻断发布" if n_block else ("修正后可发布" if n_warn else "可直接发布")
    d["issue_summary"] = "；".join(i[1] for i in iss) if iss else "无"

# ---- 断言：缺陷计划↔问题闭合 ----
PLAN_DIM = {"lang_wrong":"LANG","cjk":"LANG","title_long":"LANG","attr_miss":"ATTR",
 "img_main_small":"MEDIA","img_main_bg":"MEDIA","img_main_text":"MEDIA","img_main_wm":"MEDIA",
 "img_scene_few":"MEDIA","img_scene_small":"MEDIA","bullet_n":"MEDIA","cert_omit":"CERT","cert_gap":"CERT",
 "ccy_wrong":"CCY","ccy_val":"CCY","var_noparent":"VAR","var_wrongrole":"VAR","unit_wrong":"UNIT",
 "claim":"CLAIM","age_wrong":"CLAIM"}
for d in DRAFTS:
    for df in d["defects"]:
        code = df.split(":")[0]
        dim = PLAN_DIM[code]
        # NK-S0-UK 的 unit_wrong:imperial 是变体族内单位偏离：UNIT允许imperial→应通过，VAR一致性→应不通过
        if code == "unit_wrong" and df.endswith("imperial") and d["market"] == "AMZ-UK":
            assert d["status"]["UNIT"] == "通过" and d["status"]["VAR"] == "不通过", (d["id"], d["status"])
            continue
        assert d["status"][dim] in ("不通过","警告"), (d["id"], df, d["status"])
# NK-S0-UK 是 imperial 但属变体不一致：UNIT 过、VAR 挂
nk = next(d for d in DRAFTS if d["sku"]=="NK-S0" and d["market"]=="AMZ-UK")
assert nk["status"]["UNIT"] == "通过" and nk["status"]["VAR"] == "不通过"

# 价格勾稽：无 CCY 缺陷草稿 price==expected（差=0）
for d in DRAFTS:
    diff = abs(d["price_value"] - d["price_expected"])
    has_ccy = any(i[0]=="CCY" for i in d["issues"])
    if not has_ccy:
        assert diff == 0, (d["id"], diff)
PRICE_DIFF_TOTAL = sum(abs(d["price_value"]-d["price_expected"]) for d in DRAFTS)
NONDEFECT_PRICE_DIFF = sum(abs(d["price_value"]-d["price_expected"]) for d in DRAFTS
                           if not any(i[0]=="CCY" for i in d["issues"]))
assert NONDEFECT_PRICE_DIFF == 0

CNT = lambda key, val: sum(1 for d in DRAFTS if d[key] == val)
CNT_DIM = {dim: Counter(d["status"][dim] for d in DRAFTS) for dim in DIMS}
CNT_ISSUE_DIM = Counter(i[0] for d in DRAFTS for i in d["issues"])
CNT_ISSUE_SEV = Counter(i[2] for d in DRAFTS for i in d["issues"])
REC_CNT = Counter(d["rec"] for d in DRAFTS)
MKT_REC = {m: Counter(d["rec"] for d in DRAFTS if d["market"] == m) for m in MKT_ORDER}
ISSUE_ROWS = [(d["id"], d["sku"], d["market"], dim, sev, code, txt)
              for d in DRAFTS for (dim, code, sev, txt) in d["issues"]]
N_ISSUES = len(ISSUE_ROWS)
N_BLOCK_ISSUES = sum(1 for i in ISSUE_ROWS if i[4] == SEV_BLOCK)
N_WARN_ISSUES = N_ISSUES - N_BLOCK_ISSUES
N_READY = CNT("rec","可直接发布"); N_FIX = CNT("rec","修正后可发布"); N_BLOCKED = CNT("rec","阻断发布")
N_RESUB = N_FIX + N_BLOCKED
# SKU级汇总
SKU_REC = {}
for sku in [s[0] for s in SKUS]:
    ds = [d for d in DRAFTS if d["sku"] == sku]
    b = sum(1 for d in ds if d["rec"]=="阻断发布"); f = sum(1 for d in ds if d["rec"]=="修正后可发布")
    SKU_REC[sku] = (b, f, 3-b-f)

print("drafts=54 issues=", N_ISSUES, "block=", N_BLOCK_ISSUES, "warn=", N_WARN_ISSUES)
print("rec:", dict(REC_CNT), "per-mkt:", {m: dict(c) for m, c in MKT_REC.items()})
print("dim status:", {k: dict(v) for k, v in CNT_DIM.items()})
print("issue by dim:", dict(CNT_ISSUE_DIM), "sev:", dict(CNT_ISSUE_SEV))
assert N_BLOCK_ISSUES == sum(CNT_DIM[d]["不通过"] for d in DIMS)
assert N_WARN_ISSUES  == sum(CNT_DIM[d]["警告"]  for d in DIMS)
assert N_READY + N_FIX + N_BLOCKED == 54
assert sum(MKT_REC[m]["阻断发布"]+MKT_REC[m]["修正后可发布"]+MKT_REC[m]["可直接发布"] for m in MKT_ORDER) == 54

# ---------- workbook helpers（结构参照既有答案包） ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ============ 附件01：发布就绪审查任务书与判定规则 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"审查任务书",f"{ENTITY} · 跨市场商品页面发布就绪审查任务书",["项目","内容"],[
 ["审查主体",f"{COMPANY}（品牌：{ENTITY}）跨境商品页面发布前核验"],
 ["审查对象","18个母婴SKU在Amazon DE、Amazon UK、Mercado Libre MX三市场的刊登草稿（共54份）"],
 ["审查性质","发布前就绪度审查：逐草稿核验后输出发布建议、阻断项、修正文案字段与重新提交清单"],
 ["审查基准日",REVIEW_DATE],["目标上线季度",LAUNCH_Q],
 ["审查维度","语言本地化核对、必填属性核对、图片与内容规范、认证门控、币种价格、变体关系、规格单位、合规宣称与年龄标识（8个维度）"],
 ["输出物","跨市场商品页面发布就绪审查报告.xlsx（deliverables/）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],
 [30,110])
sheet_table(wb,"审查维度与判定规则",f"{ENTITY} · 八维度核验口径",["维度","核验内容","阻断级条件","警告级条件"],[
 ["LANG 语言本地化","文案语种=市场要求语种；标题/文案无中文字符；标题长度≤市场上限","语种不符、含中文字符、标题超上限","—"],
 ["ATTR 必填属性","类目模板×市场要求的必填属性全部填写","任一必填属性缺失","—"],
 ["MEDIA 图片与内容规范","主图长边≥市场下限、纯白底、无文字/促销叠加、无水印；场景图数量与边长达建议值；Amazon五点描述=5条","主图尺寸不足、背景非纯白、含叠加/水印","场景图数量<建议、场景图边长<建议、五点描述≠5条"],
 ["CERT 认证门控","草稿提交的认证文件覆盖市场×类目必需认证代码","任一必需认证缺失","—"],
 ["CCY 币种价格","价格币种=市场币种、价格>0、价格=USD价×市场汇率（ROUND_HALF_UP 2位）","币种错误、价格非正、价格与汇率换算不符","—"],
 ["VAR 变体关系","独立SKU不得挂变体组；族成员父体齐全、族内属性一致、族规模≤市场上限","父体缺失、误挂变体组、族内属性不一致、超上限","—"],
 ["UNIT 规格单位","规格单位体系∈市场白名单（metric必选；UK另允许imperial；mixed一律不允许）","单位体系不被市场允许","—"],
 ["CLAIM 合规宣称与年龄","文案不含市场语种禁用宣称词；年龄适用标识=SKU主数据年龄","命中禁用宣称、年龄标识不符","—"]],
 [16,60,60,44])
sheet_table(wb,"发布建议规则",f"{ENTITY} · 发布建议与重提规则",["建议级别","适用条件","含义","后续动作"],[
 ["可直接发布","8个维度全部通过（无阻断无警告）","草稿满足全部发布规范","按计划上线"],
 ["修正后可发布","无阻断项、存在警告项","存在规范性瑕疵但不构成发布障碍","修正警告项后可发布"],
 ["阻断发布","存在≥1个阻断项","存在发布障碍，禁止上线","修正全部阻断项并重新提交"],
 ["重新提交清单口径","发布建议≠可直接发布的全部草稿（修正后可发布+阻断发布）","凡存在任一问题项均须修正后重新提交","按市场分批重提，截止日见交付物"]],
 [16,56,44,44])
sheet_table(wb,"禁用宣称词表",f"{ENTITY} · 母婴合规宣称禁用词（按文案语种）",["语种","禁用词","说明"],
 [["de","heilt / Heilung / medizinisch / therapeutisch / Therapie / Desinfektion / klinisch / FDA / #1 / Nr.1","医疗/疗效宣称与美国FDA标注在欧盟站属误导宣称"],
  ["en","cures / curing / heals / medical / therapeutic / clinically proven / FDA / #1 / No.1","同上，英国站不得宣称医疗功效或FDA认证"],
  ["es","cura / médico / terapéutico / sanación / FDA / #1 / No.1","同上，墨西哥站不得宣称医疗功效或FDA认证"],
  ["通用","年龄适用标识必须与SKU主数据一致；母婴日用品不得作医疗器械/疗效宣称","合规专员复核"]],
 [10,90,60])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 审查统计闭合口径",["项目","口径","闭合要求"],[
 ["草稿覆盖","18个SKU×3市场=54份刊登草稿","逐项判定=54行"],
 ["维度核验","54草稿×8维度=432个判定格","通过+警告+不通过=432"],
 ["问题项闭合","阻断问题项+警告问题项=问题项总数","逐草稿问题数加总=问题项总数"],
 ["建议分布","可直接发布+修正后可发布+阻断发布=54","三类互斥合计=54"],
 ["重提清单","发布建议≠可直接发布的草稿数","=修正后可发布+阻断发布"],
 ["SKU覆盖","18个SKU每个在3市场各有1份草稿","18×3=54，无遗漏无重复"],
 ["价格勾稽","无币种缺陷草稿的标价=USD价×市场汇率，差异=0","金额勾稽差=0"]],
 [18,52,44])
wb.save(os.path.join(ATT,"附件01_发布就绪审查任务书与判定规则.xlsx"))

# ============ 附件02：SKU主数据与类目模板 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
age_zh = lambda a: (f"{a[0]}-{a[1]}月" if a[1] else f"{a[0]}月+") if a[2]=="M" else (f"{a[0]}-{a[1]}岁" if a[1] else f"{a[0]}岁+")
sheet_table(wb,"SKU主数据",f"{ENTITY} · 18个母婴SKU主数据（2027Q1上市批次）",
 ["SKU编码","品名","类目","规格","材质属性","净重kg","包装","适用年龄","颜色","持有认证","价格USD","变体组","变体属性"],
 [[s["sku"],s["name"],s["cat"],s["spec"],s["attr_mat"],float(s["weight"]),s["pack"],age_zh(s["age"]),s["color"],
   ";".join(sorted(s["certs"])),float(s["price_usd"]),s["vgroup"] or "—",s["vattr"] or "—"] for s in SKU.values()],
 [12,24,10,14,30,10,10,12,14,34,11,12,12],{6:"0.00",11:"0.00"},
 ["净重单位kg、价格单位USD为源数据口径；适用年龄为SKU主数据基准，各市场刊登标识须与本表一致。"])
sheet_table(wb,"变体族定义",f"{ENTITY} · 变体族与父子关系",["变体组","虚拟父体","成员SKU","变体属性","说明"],
 [[g,"P-"+{"VG-BOTTLE":"BD-BOTTLE","VG-DIAPER":"NK-DIAPER"}[g],"、".join(m),
   "、".join(SKU[x]["vattr"] for x in m),"同组成员在各市场共享父体，族内规格属性互斥唯一"] for g,(_,m) in FAMILIES.items()],
 [12,16,30,26,60])
tpl_rows=[]
for cat in ATTR_REQ:
    for mkt in MKT_ORDER:
        tpl_rows.append([cat,mkt,CAT_PATH[mkt][cat],
            "、".join(sorted(ATTR_REQ[cat][mkt],key=ATTR_KEYS.index)),
            "、".join(sorted(CERT_REQ[cat][mkt]))])
sheet_table(wb,"类目模板",f"{ENTITY} · 类目模板（必填属性/必需认证/市场类目路径）",
 ["内部类目","市场","市场类目路径","必填属性","必需认证"],tpl_rows,[12,10,40,50,26],
 notes=["必填属性键：材质/容量规格/净重/包装数量/适用年龄/颜色/产地/保质期；必需认证为该市场该类目发布门控代码。"])
wb.save(os.path.join(ATT,"附件02_SKU主数据与类目模板.xlsx"))

# ============ 附件03：刊登草稿文案与属性导出 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for d in DRAFTS:
    rows.append([d["id"],d["sku"],d["market"],d["copy_lang"],d["title"],
                 "\n".join(d["bullets"]) if d["bullets"] else "",
                 d["attrs"]["材质"],d["attrs"]["容量规格"],d["attrs"]["净重"],d["attrs"]["包装数量"],
                 d["attrs"]["适用年龄"],d["attrs"]["颜色"],d["attrs"]["产地"],d["attrs"]["保质期"],
                 d["age_label"]])
sheet_table(wb,"草稿文案明细",f"{ENTITY} · 54份刊登草稿文案与属性导出（{LAUNCH_Q}）",
 ["草稿ID","SKU编码","市场","文案语种","标题","五点描述","属性-材质","属性-容量规格","属性-净重","属性-包装数量","属性-适用年龄","属性-颜色","属性-产地","属性-保质期","年龄适用标识"],
 rows,[10,11,9,9,52,60,26,14,12,12,14,12,10,12,14],None,
 ["文案语种=草稿导出时登记的实际语种；五点描述以换行分条；年龄适用标识为刊登展示值，须与SKU主数据一致；属性列对应类目模板必填属性键。"])
wb.save(os.path.join(ATT,"附件03_刊登草稿文案与属性导出.xlsx"))

# ============ 附件04：刊登草稿资源交易与变体导出 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for d in DRAFTS:
    im=d["img"]
    rows.append([d["id"],d["sku"],d["market"],d["cat_path"],
        f'{im["main_w"]}×{im["main_h"]}',im["bg"],im["overlay"],im["wm"],
        im["scene_n"],im["scene_edge"],
        f2(d["price_value"]),d["price_ccy"],d["unit_sys"],
        d["var_group"] or "—",d["var_role"],d["var_parent"] or "—",d["var_attr"] or "—",
        ";".join(sorted(d["certs_provided"]))])
sheet_table(wb,"草稿资源交易明细",f"{ENTITY} · 54份刊登草稿图片/认证/价格/变体导出",
 ["草稿ID","SKU编码","市场","市场类目路径","主图尺寸px","主图背景","主图文字叠加","主图水印","场景图数","场景图边长px","价格","币种","单位体系","变体组","变体角色","变体父体","变体属性","已提供认证"],
 rows,[10,11,9,34,13,10,12,10,10,13,11,8,10,12,10,14,12,30],{10:"0.00",11:INT},
 ["主图尺寸为长边×短边像素；场景图边长为最低边像素；价格币种为草稿登记币种；已提供认证为随草稿提交的认证文件代码。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 资源交易导出口径",["字段","口径"],[
 ["主图","长边×短边像素；背景/叠加/水印为主图内容规范核验字段"],
 ["场景图","数量与最低边长像素，用于图片规范建议值核验"],
 ["价格","草稿登记价格与币种；正确性须按市场汇率复算（见附件05）"],
 ["单位体系","metric=公制 / imperial=英制 / mixed=混用；各市场允许集合见附件05"],
 ["变体","变体组/角色/父体/属性用于变体关系核验；独立SKU变体组应为空"],
 ["认证","已提供认证=随草稿提交的认证文件代码集合；必需认证见附件02类目模板"]],
 [14,100])
wb.save(os.path.join(ATT,"附件04_刊登草稿资源交易与变体导出.xlsx"))

# ============ 附件05：市场规范参数与汇率表 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for m in MKT_ORDER:
    p=MARKETS[m]
    rows.append([m,p["name"],p["lang"],p["ccy"],float(p["fx"]),p["title_max"],p["bullet_req"],
        p["main_min"],p["scene_rec_n"],p["scene_rec_px"],p["metric_ok"],p["imperial_ok"],
        p["variant_max"],float(p["price_min"]),float(p["price_max"])])
sheet_table(wb,"市场规范参数",f"{ENTITY} · 三市场刊登规范参数与汇率",
 ["市场代码","市场","文案语种","币种","USD→本币汇率","标题上限字符","五点描述要求","主图最小边px","场景图建议数","场景图建议边px","允许公制","允许英制","变体族上限","价格下限","价格上限"],
 rows,[10,22,9,6,12,12,12,12,12,13,10,10,10,10,10],{5:"0.0000",14:"0.00",15:"0.00"},
 ["五点描述要求：5=Amazon站须5条（非5条为警告）；0=ML-MX无五点字段不核验。汇率用于价格复算：本币价=USD价×汇率，ROUND_HALF_UP保留2位。"])
sheet_table(wb,"单位换算规则",f"{ENTITY} · 规格单位换算与显示规则",["源单位","目标单位","换算","精度"],[
 ["ml","fl oz","÷29.5735","1位小数"],["L","fl oz","×33.814","1位小数"],
 ["g","oz","÷28.3495","1位小数"],["kg","lb","×2.20462","2位小数"],
 ["说明","公制为三市场默认；UK允许imperial单显；mixed混显一律不允许","—","—"]],
 [10,12,16,10])
sheet_table(wb,"认证代码字典",f"{ENTITY} · 认证代码字典",["代码","含义","适用市场"],[
 ["CE","欧盟安全认证","AMZ-DE"],["EN71","欧盟玩具安全标准","AMZ-DE"],
 ["CPNP","欧盟化妆品责任人通报","AMZ-DE"],["LFGB","德国食品接触材料","AMZ-DE/AMZ-UK"],
 ["UKCA","英国合格评定标志","AMZ-UK"],["SCPN","英国化妆品责任人通报","AMZ-UK"],
 ["ECE-R44","欧洲汽车儿童安全座椅标准","AMZ-DE/AMZ-UK/ML-MX"],
 ["NOM","墨西哥官方标准（产品安全/标签）","ML-MX"],["COFEPRIS","墨西哥卫生部门注册","ML-MX"]],
 [12,52,16])
wb.save(os.path.join(ATT,"附件05_市场规范参数与汇率表.xlsx"))
print("attachments saved")

# ============ deliverable：跨市场商品页面发布就绪审查报告 ============
# 预计算行位
N_DRAFT = len(DRAFTS)                       # 54
ATTR_DETAIL = []   # (did, attr_key, filled)
CERT_DETAIL = []   # (did, cert_code, provided)
for d in DRAFTS:
    for k in sorted(ATTR_REQ[d["cat"]][d["market"]], key=ATTR_KEYS.index):
        ATTR_DETAIL.append((d["id"], k, 1 if d["attrs"].get(k) else 0))
    for c in sorted(d["certs_required"]):
        CERT_DETAIL.append((d["id"], c, 1 if c in d["certs_provided"] else 0))
N_ATTR = len(ATTR_DETAIL); N_CERT = len(CERT_DETAIL)
ATTR_END = 3 + N_ATTR; CERT_END = 3 + N_CERT
VAR_END = 3 + N_DRAFT; N_ISSUE_END = 3 + N_ISSUES

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "审查结论总览"
ws.cell(1,1,f"{ENTITY} · 跨市场商品页面发布就绪审查报告（{LAUNCH_Q}）").font = TF
ws.merge_cells("A1:D1")
ws.cell(3,1,"审查基准日").font = Font(bold=True); put(ws,3,2,REVIEW_DATE)
ws.cell(4,1,"审查范围").font = Font(bold=True)
put(ws,4,2,f"18个SKU×3市场（Amazon DE/Amazon UK/Mercado Libre MX）=54份刊登草稿，8个核验维度")
# 指标块
S="'逐项核验'"; Q="'问题项清单'"; G_="'核验底稿'"; P_="'市场参数'"; R_="'重新提交清单'"; U_="'SKU发布建议汇总'"
metrics=[
 ("草稿总数",("=COUNTA('核验底稿'!A4:A57)",54),"18SKU×3市场"),
 ("覆盖SKU数",("=COUNTA('SKU发布建议汇总'!A4:A21)",18),"每SKU三市场各1草稿"),
 ("市场数",("=COUNTA('市场参数'!A4:A6)",3),"AMZ-DE/AMZ-UK/ML-MX"),
 ("可直接发布",(f'=COUNTIF({S}!N4:N57,"可直接发布")',N_READY),"8维度全通过"),
 ("修正后可发布",(f'=COUNTIF({S}!N4:N57,"修正后可发布")',N_FIX),"仅警告项"),
 ("阻断发布",(f'=COUNTIF({S}!N4:N57,"阻断发布")',N_BLOCKED),"含≥1阻断项"),
 ("需重新提交",(f"=COUNTA({R_}!B4:B{3+N_RESUB})",N_RESUB),"非可直接发布草稿"),
 ("阻断问题项",(f'=COUNTIF({Q}!F4:F{N_ISSUE_END},"阻断")',N_BLOCK_ISSUES),"禁止上线项"),
 ("警告问题项",(f'=COUNTIF({Q}!F4:F{N_ISSUE_END},"警告")',N_WARN_ISSUES),"规范性瑕疵"),
 ("维度不通过格数",(f'=COUNTIF({S}!D4:K57,"不通过")',sum(CNT_DIM[d]["不通过"] for d in DIMS)),"54×8=432格中的阻断格"),
 ("维度警告格数",(f'=COUNTIF({S}!D4:K57,"警告")',sum(CNT_DIM[d]["警告"] for d in DIMS)),"警告格"),
 ("维度通过格数",(f'=COUNTIF({S}!D4:K57,"通过")',sum(CNT_DIM[d]["通过"] for d in DIMS)),"通过格"),
 ("币种价格勾稽差",(f"=SUMIFS({G_}!AC4:AC57,{G_}!AB4:AB57,1)",0.0),"无币种问题草稿价格差合计=0"),
]
put(ws,6,1,"核心指标",bold=True,fill=HDR)
for j,h in enumerate(["指标","数值","口径"],1): put(ws,7,j,h,bold=True,fill=HDR)
for i,(name,(fml,exp),note) in enumerate(metrics,8):
    put(ws,i,1,name); put(ws,i,2,(fml,exp),fmt=INT if exp==int(exp) and exp!=0 else NUM2)
    put(ws,i,3,note)
# 分市场发布建议
put(ws,23,1,"分市场发布建议分布",bold=True,fill=HDR)
for j,h in enumerate(["市场","阻断发布","修正后可发布","可直接发布","合计"],1): put(ws,24,j,h,bold=True,fill=HDR)
for i,m in enumerate(MKT_ORDER,25):
    c=MKT_REC[m]
    put(ws,i,1,MARKETS[m]["name"])
    put(ws,i,2,(f'=COUNTIFS({S}!C4:C57,"{m}",{S}!N4:N57,"阻断发布")',c["阻断发布"]),fmt=INT)
    put(ws,i,3,(f'=COUNTIFS({S}!C4:C57,"{m}",{S}!N4:N57,"修正后可发布")',c["修正后可发布"]),fmt=INT)
    put(ws,i,4,(f'=COUNTIFS({S}!C4:C57,"{m}",{S}!N4:N57,"可直接发布")',c["可直接发布"]),fmt=INT)
    put(ws,i,5,(f"=SUM(B{i}:D{i})",c["阻断发布"]+c["修正后可发布"]+c["可直接发布"]),fmt=INT)
put(ws,28,1,"分维度问题分布",bold=True,fill=HDR)
for j,h in enumerate(["维度","阻断项","警告项","不通过格","警告格","通过格"],1): put(ws,29,j,h,bold=True,fill=HDR)
dcol={"LANG":"D","ATTR":"E","MEDIA":"F","CERT":"G","CCY":"H","VAR":"I","UNIT":"J","CLAIM":"K"}
for i,dim in enumerate(DIMS,30):
    put(ws,i,1,DIM_CN[dim])
    nb=sum(1 for ir in ISSUE_ROWS if ir[3]==dim and ir[4]==SEV_BLOCK)
    nw=sum(1 for ir in ISSUE_ROWS if ir[3]==dim and ir[4]==SEV_WARN)
    put(ws,i,2,(f'=COUNTIFS({Q}!E4:E{N_ISSUE_END},"{DIM_CN[dim]}",{Q}!F4:F{N_ISSUE_END},"阻断")',nb),fmt=INT)
    put(ws,i,3,(f'=COUNTIFS({Q}!E4:E{N_ISSUE_END},"{DIM_CN[dim]}",{Q}!F4:F{N_ISSUE_END},"警告")',nw),fmt=INT)
    put(ws,i,4,(f'=COUNTIF({S}!{dcol[dim]}4:{dcol[dim]}57,"不通过")',CNT_DIM[dim]["不通过"]),fmt=INT)
    put(ws,i,5,(f'=COUNTIF({S}!{dcol[dim]}4:{dcol[dim]}57,"警告")',CNT_DIM[dim]["警告"]),fmt=INT)
    put(ws,i,6,(f'=COUNTIF({S}!{dcol[dim]}4:{dcol[dim]}57,"通过")',CNT_DIM[dim]["通过"]),fmt=INT)
# SKU建议分布
put(ws,39,1,"SKU级发布建议分布",bold=True,fill=HDR)
for j,h in enumerate(["SKU建议","SKU数"],1): put(ws,40,j,h,bold=True,fill=HDR)
sku_verdict_cnt=Counter()
for sku in [s[0] for s in SKUS]:
    b,f,r=SKU_REC[sku]
    v="三市场均阻断" if b==3 else ("部分市场阻断待修" if b>0 else ("修正后可发布" if f>0 else "三市场可直接发布"))
    sku_verdict_cnt[v]+=1
for i,(v,c) in enumerate(sku_verdict_cnt.items(),41):
    put(ws,i,1,v); put(ws,i,2,(f'=COUNTIF({U_}!H4:H21,"{v}")',c),fmt=INT)
autowidth(ws,[24,60,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# 市场参数
ws=wb.create_sheet("市场参数")
ws.cell(1,1,f"{ENTITY} · 三市场刊登规范参数（核验公式唯一参数源）").font=TF; ws.merge_cells("A1:O1")
ph=["市场代码","市场","文案语种","币种","标题上限字符","五点描述要求","主图最小边px","场景图建议数","场景图建议边px","允许公制","允许英制","USD→本币汇率","变体族上限","价格下限","价格上限"]
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
for i,m in enumerate(MKT_ORDER):
    p=MARKETS[m]; r=4+i
    vals=[m,p["name"],p["lang"],p["ccy"],p["title_max"],p["bullet_req"],p["main_min"],
          p["scene_rec_n"],p["scene_rec_px"],p["metric_ok"],p["imperial_ok"],float(p["fx"]),
          p["variant_max"],f2(p["price_min"]),f2(p["price_max"])]
    fmts={5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT,12:"0.00",13:INT,14:NUM2,15:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,8,1,"口径：五点描述要求=5表示Amazon站须5条（非5条为警告），0表示ML-MX无五点字段不核验；"
            "允许公制/英制为单位体系白名单，mixed一律不允许；汇率=USD→本币，价格复算=ROUND_HALF_UP(USD价×汇率,2)。",)
ws.merge_cells("A8:O8"); ws.cell(8,1).font=NF
autowidth(ws,[10,24,9,6,12,12,12,12,13,10,10,12,10,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 核验底稿
ws=wb.create_sheet("核验底稿")
ws.cell(1,1,f"{ENTITY} · 54份刊登草稿核验底稿（{LAUNCH_Q}）").font=TF; ws.merge_cells("A1:AC1")
bh=["草稿ID","SKU编码","市场代码","市场","文案语种","标题文本","中文字符数","五点描述数",
    "主图长边px","主图短边px","主图背景","主图文字叠加","主图水印","场景图数","场景图最低边px",
    "价格","币种","预期本币价","单位体系","年龄标识实填","年龄标识应为","禁用宣称命中数",
    "变体组","变体角色","变体父体","变体属性值","市场类目路径","币种价格合规","价格差值"]
for j,h in enumerate(bh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,d in enumerate(DRAFTS):
    r=4+i; im=d["img"]; m=MARKETS[d["market"]]
    ccy_ok = 1 if not any(i2[0]=="CCY" for i2 in d["issues"]) else 0
    pdiff = float(abs(d["price_value"]-d["price_expected"]))
    vals=[d["id"],d["sku"],d["market"],m["name"],d["copy_lang"],d["title"],d["cjk_cnt"],d["bullet_n"],
          max(im["main_w"],im["main_h"]),min(im["main_w"],im["main_h"]),im["bg"],im["overlay"],im["wm"],
          im["scene_n"],im["scene_edge"],f2(d["price_value"]),d["price_ccy"],f2(d["price_expected"]),
          d["unit_sys"],d["age_label"],d["age_expected"],d["banned_hits"],
          d["var_group"] or "—",d["var_role"],d["var_parent"] or "—",d["var_attr"] or "—",
          d["cat_path"],ccy_ok,pdiff]
    fmts={7:INT,8:INT,9:INT,10:INT,12:INT,13:INT,14:INT,15:INT,16:NUM2,18:NUM2,22:INT,28:INT,29:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,59,1,"底稿口径：文案语种=草稿登记语种；中文字符数=标题+五点中CJK字符计数；年龄标识应为=按市场语种本地化的SKU主数据年龄；"
             "币种价格合规=1表示该草稿无币种价格问题项；价格差值=|标价-USD价×汇率|。")
ws.merge_cells("A59:AC59"); ws.cell(59,1).font=NF
autowidth(ws,[10,11,9,20,9,44,10,10,11,11,10,12,10,10,12,10,8,12,10,14,14,10,10,10,10,10,26,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 属性核对底稿
ws=wb.create_sheet("属性核对底稿")
ws.cell(1,1,f"{ENTITY} · 类目模板必填属性核对底稿（{N_ATTR}行=54草稿×必填属性）").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["草稿ID","必填属性","属性键","已填写"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,(did,k,f) in enumerate(ATTR_DETAIL):
    r=4+i
    put(ws,r,1,did); put(ws,r,2,k); put(ws,r,3,1,fmt=INT); put(ws,r,4,f,fmt=INT)
put(ws,4+N_ATTR,1,"口径：每行=某草稿某市场类目模板要求的必填属性；已填写=1表示属性表中该项非空。",)
ws.merge_cells(start_row=4+N_ATTR,start_column=1,end_row=4+N_ATTR,end_column=4)
ws.cell(4+N_ATTR,1).font=NF
autowidth(ws,[10,34,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 认证核对底稿
ws=wb.create_sheet("认证核对底稿")
ws.cell(1,1,f"{ENTITY} · 市场×类目必需认证核对底稿（{N_CERT}行=54草稿×必需认证）").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["草稿ID","必需认证","认证代码","已提供"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,(did,c,p) in enumerate(CERT_DETAIL):
    r=4+i
    put(ws,r,1,did); put(ws,r,2,c); put(ws,r,3,1,fmt=INT); put(ws,r,4,p,fmt=INT)
put(ws,4+N_CERT,1,"口径：每行=某草稿某市场该类目模板要求的必需认证；已提供=1表示随草稿提交的认证文件含该代码。",)
ws.merge_cells(start_row=4+N_CERT,start_column=1,end_row=4+N_CERT,end_column=4)
ws.cell(4+N_CERT,1).font=NF
autowidth(ws,[10,34,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 变体核对底稿
ws=wb.create_sheet("变体核对底稿")
ws.cell(1,1,f"{ENTITY} · 变体关系核对底稿（54草稿×4项标记）").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["草稿ID","角色合规","父体合规","规模合规","一致合规","核验说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,d in enumerate(DRAFTS):
    r=4+i; fl=var_flags[d["id"]]
    note=[]
    if fl["role_ok"]==0: note.append("误挂变体组/角色错误")
    if fl["parent_ok"]==0: note.append("父体缺失")
    if fl["size_ok"]==0: note.append("族规模超限")
    if fl["consist_ok"]==0: note.append("族内属性不一致")
    vals=[d["id"],fl["role_ok"],fl["parent_ok"],fl["size_ok"],fl["consist_ok"],"；".join(note) or "通过"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if 2<=j<=5 else None)
put(ws,59,1,"口径：四项标记均=1才通过；角色合规=变体组/角色与SKU主数据一致；父体合规=族成员父体齐全；"
             "规模合规=族规模≤市场上限；一致合规=族内成员单位体系与类目一致（独立SKU恒=1）。")
ws.merge_cells("A59:F59"); ws.cell(59,1).font=NF
autowidth(ws,[10,10,10,10,10,50]); wrap_all(ws,1); ws.freeze_panes="A4"

# 逐项核验（54行×8维公式 + 阻断/警告/建议）
ws=wb.create_sheet("逐项核验")
ws.cell(1,1,f"{ENTITY} · 逐草稿八维核验与发布建议（{LAUNCH_Q}）").font=TF; ws.merge_cells("A1:O1")
vh=["草稿ID","SKU编码","市场","语言本地化","必填属性","图片与内容规范","认证门控","币种价格",
    "变体关系","规格单位","合规宣称与年龄","阻断项数","警告项数","发布建议","问题摘要"]
for j,h in enumerate(vh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
G="'核验底稿'"; MP="'市场参数'"
VPR=f"{MP}!$A$4:$O$6"
ISSUE_END = 3 + N_ISSUES
for i,d in enumerate(DRAFTS):
    r=4+i
    put(ws,r,1,d["id"]); put(ws,r,2,d["sku"]); put(ws,r,3,d["market"])
    f_lang=(f'=IF(OR({G}!E{r}<>VLOOKUP({G}!C{r},{VPR},3,FALSE),{G}!G{r}>0,'
            f'LEN({G}!F{r})>VLOOKUP({G}!C{r},{VPR},5,FALSE)),"不通过","通过")')
    f_attr=(f'=IF(COUNTIFS(\'属性核对底稿\'!$A$4:$A${ATTR_END},{G}!A{r},'
            f'\'属性核对底稿\'!$D$4:$D${ATTR_END},1)='
            f'COUNTIFS(\'属性核对底稿\'!$A$4:$A${ATTR_END},{G}!A{r}),"通过","不通过")')
    f_media=(f'=IF(OR({G}!I{r}<VLOOKUP({G}!C{r},{VPR},7,FALSE),{G}!K{r}<>"纯白",'
             f'{G}!L{r}=1,{G}!M{r}=1),"不通过",'
             f'IF(OR({G}!N{r}<VLOOKUP({G}!C{r},{VPR},8,FALSE),'
             f'{G}!O{r}<VLOOKUP({G}!C{r},{VPR},9,FALSE),'
             f'AND(VLOOKUP({G}!C{r},{VPR},6,FALSE)=5,{G}!H{r}<>5)),"警告","通过"))')
    f_cert=(f'=IF(COUNTIFS(\'认证核对底稿\'!$A$4:$A${CERT_END},{G}!A{r},'
            f'\'认证核对底稿\'!$D$4:$D${CERT_END},0)=0,"通过","不通过")')
    f_ccy=(f'=IF(AND({G}!Q{r}=VLOOKUP({G}!C{r},{VPR},4,FALSE),{G}!P{r}>0,'
           f'ABS({G}!P{r}-{G}!R{r})<0.005),"通过","不通过")')
    f_var=(f'=IF(AND(\'变体核对底稿\'!B{r}=1,\'变体核对底稿\'!C{r}=1,'
           f'\'变体核对底稿\'!D{r}=1,\'变体核对底稿\'!E{r}=1),"通过","不通过")')
    f_unit=(f'=IF(OR(AND(VLOOKUP({G}!C{r},{VPR},10,FALSE)=1,{G}!S{r}="metric"),'
            f'AND(VLOOKUP({G}!C{r},{VPR},11,FALSE)=1,{G}!S{r}="imperial")),"通过","不通过")')
    f_claim=(f'=IF(AND({G}!V{r}=0,{G}!T{r}={G}!U{r}),"通过","不通过")')
    dim_formula={"LANG":f_lang,"ATTR":f_attr,"MEDIA":f_media,"CERT":f_cert,
                 "CCY":f_ccy,"VAR":f_var,"UNIT":f_unit,"CLAIM":f_claim}
    for j,dim in enumerate(DIMS,4):
        put(ws,r,j,(dim_formula[dim], d["status"][dim]))
    put(ws,r,12,(f'=COUNTIFS(\'问题项清单\'!$B$4:$B${ISSUE_END},A{r},'
                 f'\'问题项清单\'!$F$4:$F${ISSUE_END},"阻断")', d["n_block"]),fmt=INT)
    put(ws,r,13,(f'=COUNTIFS(\'问题项清单\'!$B$4:$B${ISSUE_END},A{r},'
                 f'\'问题项清单\'!$F$4:$F${ISSUE_END},"警告")', d["n_warn"]),fmt=INT)
    put(ws,r,14,(f'=IF(L{r}>0,"阻断发布",IF(M{r}>0,"修正后可发布","可直接发布"))', d["rec"]))
    put(ws,r,15,d["issue_summary"] if d["issue_summary"]!="无" else "—")
put(ws,59,1,"口径：D-K列为八维判定（通过/警告/不通过）；L/M=该草稿阻断/警告问题项数（关联问题项清单）；"
             "N=发布建议（有阻断→阻断发布；仅警告→修正后可发布；全过→可直接发布）；O=问题代码摘要。")
ws.merge_cells("A59:O59"); ws.cell(59,1).font=NF
autowidth(ws,[10,11,9,10,10,12,10,10,10,10,12,10,10,13,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# 问题项清单
ISSUE_FIX = {
 "LANG-01": lambda d,m: f'文案语种改为{m["lang"]}，标题与五点描述按该语种重译',
 "LANG-02": lambda d,m: "剔除标题/五点描述中的中文字符（品牌名保留BloomBaby）",
 "LANG-03": lambda d,m: f'标题精简至≤{m["title_max"]}字符',
 "ATTR-01": lambda d,m: "补填缺失必填属性（修正值见修正文案字段）",
 "IMG-01": lambda d,m: f'更换主图，长边≥{m["main_min"]}px、纯白底',
 "IMG-02": lambda d,m: "主图背景改为纯白底",
 "IMG-03": lambda d,m: "去除主图文字/促销信息叠加",
 "IMG-04": lambda d,m: "去除主图水印",
 "IMG-05": lambda d,m: f'补充场景图至≥{m["scene_rec_n"]}张',
 "IMG-06": lambda d,m: f'场景图边长提升至≥{m["scene_rec_px"]}px',
 "CNT-01": lambda d,m: "五点描述补齐至5条",
 "CERT-01": lambda d,m: "补传缺失市场必需认证文件",
 "CCY-01": lambda d,m: f'币种改为{m["ccy"]}',
 "CCY-02": lambda d,m: f'价格改为{d["price_expected"]}{m["ccy"]}（USD价×市场汇率）',
 "CCY-03": lambda d,m: "价格补录为正数",
 "VAR-01": lambda d,m: "补挂变体父体（虚拟父SKU）",
 "VAR-02": lambda d,m: "解除变体组挂接，按独立SKU发布",
 "VAR-03": lambda d,m: "统一变体族内规格单位体系为metric",
 "VAR-04": lambda d,m: f'拆分变体族，规模≤{m["variant_max"]}',
 "UNIT-01": lambda d,m: "规格单位改为公制显示（ml/g/kg）",
 "CLAIM-01": lambda d,m: "删除禁用合规宣称词，改用合规表述",
 "CLAIM-02": lambda d,m: f'年龄适用标识改为{d["age_expected"]}',
}
ISSUE_OWNER = {"CERT":"合规专员","CLAIM":"合规专员","LANG":"Listing运营专员",
               "ATTR":"Listing运营专员","MEDIA":"Listing运营专员","CCY":"Listing运营专员",
               "VAR":"Listing运营专员","UNIT":"商品运营专员"}
ws=wb.create_sheet("问题项清单")
ws.cell(1,1,f"{ENTITY} · 发布阻断与警告问题项清单（{N_ISSUES}项）").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["序号","草稿ID","SKU编码","市场","维度","严重级别","问题代码","问题描述","修正要求","责任岗位"],1):
    put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
dmap={d["id"]:d for d in DRAFTS}
for i,(did,sku,mkt,dim,sev,code,txt) in enumerate(ISSUE_ROWS):
    r=4+i; d=dmap[did]; m=MARKETS[mkt]
    vals=[i+1,did,sku,mkt,DIM_CN[dim],sev,code,txt,ISSUE_FIX[code](d,m),ISSUE_OWNER[dim]]
    for j,v in enumerate(vals,1): put(ws,r,j,v)
put(ws,4+N_ISSUES,1,"口径：每行=一个草稿的一个维度问题项；严重级别=阻断/警告；"
                       "修正要求按市场规则生成；责任岗位按维度归口。",)
ws.merge_cells(start_row=4+N_ISSUES,start_column=1,end_row=4+N_ISSUES,end_column=10)
ws.cell(4+N_ISSUES,1).font=NF
autowidth(ws,[6,10,11,9,12,9,10,52,52,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# 修正文案字段（每个问题项→字段级修正行）
def corr_rows(d):
    """返回 [(字段,原值,修正值,修正说明)]"""
    m = MARKETS[d["market"]]; s = SKU[d["sku"]]; rows = []
    codes = {i[1] for i in d["issues"]}
    ml = m["lang"]
    if "LANG-01" in codes:
        rows.append(("文案语种标记", d["copy_lang"], ml, "语种更正为市场要求语种"))
        rows.append(("标题", d["title"], make_title(d["sku"], ml), "按市场语种重译标题"))
        if m["bullet_req"] == 5:
            rows.append(("五点描述", "\n".join(d["bullets"]), "\n".join(make_bullets(d["sku"], ml)), "按市场语种重译五点描述"))
    if "LANG-02" in codes:
        rows.append(("标题", d["title"], re.sub(r"\s*棉朵\s*$", "", d["title"]), "剔除中文字符"))
    if "LANG-03" in codes:
        rows.append(("标题", d["title"], make_title(d["sku"], d["copy_lang"]), f'精简至≤{m["title_max"]}字符'))
    if "ATTR-01" in codes:
        req = sorted(ATTR_REQ[d["cat"]][d["market"]], key=ATTR_KEYS.index)
        for k in req:
            if not d["attrs"].get(k):
                rows.append((f"属性-{k}", "（空）", d["attrs_ok"][k], "补填类目模板必填属性"))
    im = d["img"]
    if "IMG-01" in codes:
        rows.append(("主图", f'{max(im["main_w"],im["main_h"])}px', f'≥{m["main_min"]}px 纯白底主图', "更换不达标主图"))
    if "IMG-02" in codes: rows.append(("主图背景", im["bg"], "纯白", "背景改纯白底"))
    if "IMG-03" in codes: rows.append(("主图", "含文字/促销叠加", "去除叠加，仅纯商品图", "去除叠加信息"))
    if "IMG-04" in codes: rows.append(("主图", "含水印", "去除水印", "去除水印"))
    if "IMG-05" in codes: rows.append(("场景图", f'{im["scene_n"]}张', f'≥{m["scene_rec_n"]}张', "补充场景图"))
    if "IMG-06" in codes: rows.append(("场景图边长", f'{im["scene_edge"]}px', f'≥{m["scene_rec_px"]}px', "提升场景图分辨率"))
    if "CNT-01" in codes: rows.append(("五点描述", f'{d["bullet_n"]}条', "5条", "补齐五点描述至5条"))
    if "CERT-01" in codes:
        miss = sorted(d["certs_required"] - d["certs_provided"])
        rows.append(("认证文件", "缺失：" + "、".join(miss), "补传：" + "、".join(miss), "补齐市场必需认证"))
    if "CCY-01" in codes: rows.append(("币种", d["price_ccy"], m["ccy"], "币种改市场币种"))
    if "CCY-02" in codes: rows.append(("价格", f'{d["price_value"]} {d["price_ccy"]}',
        f'{d["price_expected"]} {m["ccy"]}', "按USD价×市场汇率复算"))
    if "CCY-03" in codes: rows.append(("价格", str(d["price_value"]), "正数价格", "价格补录"))
    if "VAR-01" in codes:
        fam = SKU2FAM.get(d["sku"], "")
        par = "P-" + {"VG-BOTTLE":"BD-BOTTLE","VG-DIAPER":"NK-DIAPER"}.get(fam,"")
        rows.append(("变体父体", "（空）", par or "族父体", "补挂变体父体"))
    if "VAR-02" in codes:
        rows.append(("变体关系", f'{d["var_group"]}/{d["var_role"]}', "standalone（独立SKU）", "解除变体组挂接"))
    if "VAR-03" in codes: rows.append(("规格单位", d["unit_sys"], "metric", "统一族内单位体系为公制"))
    if "VAR-04" in codes: rows.append(("变体族规模", "超市场上限", f'≤{m["variant_max"]}', "拆分变体族"))
    if "UNIT-01" in codes:
        rows.append(("规格单位", d["unit_sys"], "metric", "规格/净重改公制显示"))
    if "CLAIM-01" in codes:
        if m["bullet_req"] == 5:
            rows.append(("五点描述", "\n".join(d["bullets"]), "\n".join(make_bullets(d["sku"], d["copy_lang"])), "删除禁用宣称词"))
        else:
            fixed = re.sub(r"\s*—\s*\S.*$", "", d["title"]) if " — " in d["title"] else d["title"]
            rows.append(("标题", d["title"], fixed, "删除禁用宣称词"))
    if "CLAIM-02" in codes:
        rows.append(("年龄适用标识", d["age_label"], d["age_expected"], "年龄标识与SKU主数据对齐"))
    return rows

CORR_ROWS = []   # (did, sku, mkt, field, orig, fix, basis)
for d in DRAFTS:
    for field, orig, fix, basis in corr_rows(d):
        CORR_ROWS.append((d["id"], d["sku"], d["market"], field, orig, fix, basis))
N_CORR = len(CORR_ROWS); CORR_END = 3 + N_CORR

ws=wb.create_sheet("修正文案字段")
ws.cell(1,1,f"{ENTITY} · 修正文案字段清单（{N_CORR}行）").font=TF; ws.merge_cells("A1:G1")
for j,h in enumerate(["序号","草稿ID","SKU编码","市场","字段","原值","修正值","修正说明"],1):
    put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,(did,sku,mkt,field,orig,fix,basis) in enumerate(CORR_ROWS):
    r=4+i
    for j,v in enumerate([i+1,did,sku,mkt,field,orig,fix,basis],1): put(ws,r,j,v)
put(ws,4+N_CORR,1,"口径：每行=一个草稿的一个待修正字段；原值/修正值为刊登侧实际内容；"
                      "属性类修正值取自SKU主数据与市场语种本地化口径。",)
ws.merge_cells(start_row=4+N_CORR,start_column=1,end_row=4+N_CORR,end_column=8)
ws.cell(4+N_CORR,1).font=NF
autowidth(ws,[6,10,11,9,14,40,40,30]); wrap_all(ws,1); ws.freeze_panes="A4"

# 重新提交清单
RESUB_DEADLINE = {"AMZ-DE":"2027-03-19","AMZ-UK":"2027-03-22","ML-MX":"2027-03-26"}
RESUB_DRAFTS = [d for d in DRAFTS if d["rec"] != "可直接发布"]
assert len(RESUB_DRAFTS) == N_RESUB
ws=wb.create_sheet("重新提交清单")
ws.cell(1,1,f"{ENTITY} · 需修正重新提交清单（{N_RESUB}份草稿）").font=TF; ws.merge_cells("A1:K1")
for j,h in enumerate(["序号","草稿ID","SKU编码","市场","发布建议","阻断项数","警告项数","需修正字段数","责任岗位","计划截止","重提批次"],1):
    put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,d in enumerate(RESUB_DRAFTS):
    r=4+i
    owner = "合规专员" if any(i2[0] in ("CERT","CLAIM") for i2 in d["issues"]) else "Listing运营专员"
    put(ws,r,1,i+1); put(ws,r,2,d["id"]); put(ws,r,3,d["sku"]); put(ws,r,4,d["market"])
    put(ws,r,5,d["rec"])
    put(ws,r,6,(f'=COUNTIFS(\'问题项清单\'!$B$4:$B${ISSUE_END},B{r},'
                f'\'问题项清单\'!$F$4:$F${ISSUE_END},"阻断")', d["n_block"]),fmt=INT)
    put(ws,r,7,(f'=COUNTIFS(\'问题项清单\'!$B$4:$B${ISSUE_END},B{r},'
                f'\'问题项清单\'!$F$4:$F${ISSUE_END},"警告")', d["n_warn"]),fmt=INT)
    put(ws,r,8,(f'=COUNTIFS(\'修正文案字段\'!$B$4:$B${CORR_END},B{r})',
                sum(1 for c in CORR_ROWS if c[0]==d["id"])),fmt=INT)
    put(ws,r,9,owner); put(ws,r,10,RESUB_DEADLINE[d["market"]]); put(ws,r,11,"R1-2027Q1")
put(ws,4+N_RESUB,1,"口径：凡发布建议≠可直接发布的草稿全部列入；阻断/警告项数关联问题项清单；"
                     "需修正字段数关联修正文案字段；按市场分批截止重提。",)
ws.merge_cells(start_row=4+N_RESUB,start_column=1,end_row=4+N_RESUB,end_column=11)
ws.cell(4+N_RESUB,1).font=NF
autowidth(ws,[6,10,11,9,13,10,10,12,16,12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# SKU发布建议汇总
ws=wb.create_sheet("SKU发布建议汇总")
ws.cell(1,1,f"{ENTITY} · 18个SKU跨市场发布建议汇总（{LAUNCH_Q}）").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["SKU编码","品名","类目","市场建议明细","阻断市场数","修正市场数","可发布市场数","SKU建议"],1):
    put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,(sku,_,_,_,_,_,_,_,_,_,_,_,_,_,_) in enumerate(SKUS):
    r=4+i; s=SKU[sku]
    detail="；".join(f'{MARKETS[m]["name"].replace("Amazon ","AMZ-").replace("Mercado Libre ","ML-")}：'
                    f'{next(d2["rec"] for d2 in DRAFTS if d2["sku"]==sku and d2["market"]==m)}' for m in MKT_ORDER)
    put(ws,r,1,sku); put(ws,r,2,s["name"]); put(ws,r,3,s["cat"]); put(ws,r,4,detail)
    put(ws,r,5,(f'=COUNTIFS({G}!$B$4:$B$57,A{r},{S}!$N$4:$N$57,"阻断发布")',SKU_REC[sku][0]),fmt=INT)
    put(ws,r,6,(f'=COUNTIFS({G}!$B$4:$B$57,A{r},{S}!$N$4:$N$57,"修正后可发布")',SKU_REC[sku][1]),fmt=INT)
    put(ws,r,7,(f'=COUNTIFS({G}!$B$4:$B$57,A{r},{S}!$N$4:$N$57,"可直接发布")',SKU_REC[sku][2]),fmt=INT)
    put(ws,r,8,(f'=IF(E{r}=3,"三市场均阻断",IF(E{r}>0,"部分市场阻断待修",'
                f'IF(F{r}>0,"修正后可发布","三市场可直接发布")))',
                "三市场均阻断" if SKU_REC[sku][0]==3 else ("部分市场阻断待修" if SKU_REC[sku][0]>0
                else ("修正后可发布" if SKU_REC[sku][1]>0 else "三市场可直接发布"))))
put(ws,23,1,"口径：市场建议明细=该SKU在各市场的发布建议；E/F/G=阻断/修正/可发布市场数（关联逐项核验）；"
              "H=SKU级建议（三市场均阻断/部分市场阻断待修/修正后可发布/三市场可直接发布）。")
ws.merge_cells("A23:H23"); ws.cell(23,1).font=NF
autowidth(ws,[11,26,10,60,12,12,12,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# 审查口径与核验（闭合断言）
ws=wb.create_sheet("审查口径与核验")
ws.cell(1,1,f"{ENTITY} · 审查统计闭合核验").font=TF; ws.merge_cells("A1:D1")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
pass_n=sum(CNT_DIM[d]["通过"] for d in DIMS); warn_n=sum(CNT_DIM[d]["警告"] for d in DIMS); fail_n=sum(CNT_DIM[d]["不通过"] for d in DIMS)
checks=[
 ("草稿总数",("=COUNTA('核验底稿'!A4:A57)",54),"18SKU×3市场=54"),
 ("市场数",("=COUNTA('市场参数'!A4:A6)",3),"AMZ-DE/AMZ-UK/ML-MX"),
 ("SKU数",("=COUNTA('SKU发布建议汇总'!A4:A21)",18),"每SKU三市场各1草稿"),
 ("维度核验格数",("=COUNTA('逐项核验'!D4:K57)",432),"54草稿×8维度"),
 ("维度通过格数",(f'=COUNTIF({S}!D4:K57,"通过")',pass_n),"8维度判定=通过"),
 ("维度警告格数",(f'=COUNTIF({S}!D4:K57,"警告")',warn_n),"8维度判定=警告"),
 ("维度不通过格数",(f'=COUNTIF({S}!D4:K57,"不通过")',fail_n),"8维度判定=不通过"),
 ("阻断问题项",(f'=COUNTIF({Q}!F4:F{ISSUE_END},"阻断")',N_BLOCK_ISSUES),"禁止上线项"),
 ("警告问题项",(f'=COUNTIF({Q}!F4:F{ISSUE_END},"警告")',N_WARN_ISSUES),"规范性瑕疵"),
 ("可直接发布",(f'=COUNTIF({S}!N4:N57,"可直接发布")',N_READY),"8维度全通过"),
 ("修正后可发布",(f'=COUNTIF({S}!N4:N57,"修正后可发布")',N_FIX),"仅警告项"),
 ("阻断发布",(f'=COUNTIF({S}!N4:N57,"阻断发布")',N_BLOCKED),"含≥1阻断项"),
 ("需重新提交",(f"=COUNTA({R_}!B4:B{3+N_RESUB})",N_RESUB),"非可直接发布草稿"),
 ("属性核对行数",(f"=COUNTA('属性核对底稿'!A4:A{ATTR_END})",N_ATTR),"草稿×必填属性"),
 ("认证核对行数",(f"=COUNTA('认证核对底稿'!A4:A{CERT_END})",N_CERT),"草稿×必需认证"),
 ("变体核对行数",("=COUNTA('变体核对底稿'!A4:A57)",54),"54草稿×4标记"),
 ("修正字段行数",(f"=COUNTA('修正文案字段'!B4:B{CORR_END})",N_CORR),"字段级修正"),
 ("币种价格勾稽差",(f"=SUMIFS({G}!AC4:AC57,{G}!AB4:AB57,1)",0.0),"无币种问题草稿价格差合计=0"),
 ("闭合校验",("=IF(AND(B4=54,B7=432,B8={0},B9={1},B10={2},B11={3},B12={4},B13={5},B14={6},B15={7}),\"闭合\",\"不闭合\")".format(pass_n,warn_n,fail_n,N_BLOCK_ISSUES,N_WARN_ISSUES,N_READY,N_FIX,N_BLOCKED),"闭合"),"十项闭合条件全满足"),
]
for i,(name,(fml,exp),note) in enumerate(checks,4):
    put(ws,i,1,name)
    if isinstance(exp,(int,float)) and not isinstance(exp,bool):
        put(ws,i,2,(fml,exp),fmt=INT if isinstance(exp,int) and exp!=0 else NUM2)
        put(ws,i,3,exp,fmt=INT if isinstance(exp,int) else NUM2)
    else:
        put(ws,i,2,(fml,exp)); put(ws,i,3,exp)
    put(ws,i,4,note)
autowidth(ws,[18,14,10,44]); wrap_all(ws,1); ws.freeze_panes="A4"

DEL_PATH = os.path.join(DEL, "跨市场商品页面发布就绪审查报告.xlsx")
err = validate_formula_semantics(wb)
print("formula max_err=", err)
save_cached(wb, DEL_PATH)
print("deliverable saved:", DEL_PATH)

# ============ spec.json / stats.json / 禁词扫描 ============
SKILL_DESC = ("商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，"
 "覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、合规申报要素、"
 "页面发布与税费配置。本任务聚焦跨市场刊登就绪度审查：对Amazon DE/UK与Mercado Libre MX三市场刊登草稿做语言、"
 "属性、图片、币种、变体、认证门控与规格单位的全量合规核验，输出发布建议。")
ROLES_TXT = "跨境运营专员、Listing运营专员、商品运营专员、合规专员"
ABILITY_TXT = ("发布跨境商品页面 ||| 多市场刊登就绪度审查 ||| 语言本地化核对 ||| 必填属性与图片规范检查 ||| "
               "认证门控与币种/变体/单位核验 ||| 发布建议输出 [5/6]")
PROMPT = (
 "你是棉朵BloomBaby跨境商品页面发布就绪审查负责人。2027Q1上市批次共有18个母婴SKU（奶瓶/学饮杯/辅食电器/米粉/果泥/"
 "洗发沐浴/护肤/睡袋/床品/益智玩具/感统玩具/安全座椅/体温贴/纸尿裤等类目），需在Amazon DE、Amazon UK、"
 "Mercado Libre MX三个市场发布商品页面。运营同学已导出54份刊登草稿（每SKU×每市场1份），请你在发布前做全量"
 "就绪度审查。\n\n"
 "输入材料：附件01给出审查任务书、八维度判定规则、发布建议分级、禁用宣称词表与统计闭合口径；附件02给出18个SKU"
 "主数据（品名/类目/规格/材质/净重/包装/适用年龄/颜色/持有认证/价格USD/变体组）与类目模板（市场类目路径、必填"
 "属性、必需认证）；附件03导出54份草稿的文案语种、标题、五点描述、八项属性与年龄适用标识；附件04导出54份草稿的"
 "主图/场景图参数、价格与币种、单位体系、变体关系、市场类目路径与已提供认证；附件05给出三市场规范参数"
 "（语种/币种/汇率/标题上限/图片下限/单位白名单/变体上限/价格区间）、单位换算规则与认证代码字典。\n\n"
 "请完成：1）按八个维度（语言本地化、必填属性、图片与内容规范、认证门控、币种价格、变体关系、规格单位、合规宣称"
 "与年龄标识）逐草稿核验，判定通过/警告/不通过；2）汇总发布建议（可直接发布/修正后可发布/阻断发布）；3）输出"
 "逐草稿问题项清单（维度/严重级别/问题代码/描述/修正要求/责任岗位）；4）输出字段级修正文案（原值→修正值）；"
 "5）输出按市场分批的重新提交清单与SKU级发布建议汇总；6）做统计闭合核验（432个维度判定格、问题项加总、"
 "币种价格勾稽差=0）。\n\n"
 "交付物：跨市场商品页面发布就绪审查报告.xlsx，含审查结论总览、市场参数、核验底稿、属性/认证/变体核对底稿、"
 "逐项核验、问题项清单、修正文案字段、重新提交清单、SKU发布建议汇总与审查口径与核验等工作表，全部关键结论"
 "用可复算公式给出并与口径核验闭合。")
STEPS = [
 "锁定审查口径：以附件01判定规则与附件05市场规范参数为唯一参数源，固化八维度判定标准、发布建议分级、禁用宣称词表与统计闭合口径。",
 "汇总SKU主数据与类目模板：从附件02提取18个SKU主数据、2个变体族定义及各市场类目模板的必填属性、必需认证与市场类目路径。",
 "核验语言与属性：对照附件03逐草稿核对文案语种=市场语种、标题/文案无中文字符、标题长度≤市场上限、类目模板必填属性全部填写。",
 "核验资源与交易：对照附件04与附件05核验主图尺寸/背景/叠加/水印、场景图建议、认证文件覆盖、币种与价格=USD价×汇率（ROUND_HALF_UP 2位）、单位体系白名单、变体关系与族内一致性、禁用宣称与年龄标识。",
 "判定发布建议：54草稿×8维度=432个判定格，按有无阻断/警告项汇总为可直接发布/修正后可发布/阻断发布，并按市场、维度、SKU三个口径分布。",
 "输出问题项与修正：生成逐草稿问题项清单（含问题代码、描述、修正要求、责任岗位），字段级修正文案（原值→修正值），按市场分批的重新提交清单与SKU级发布建议汇总。",
 "闭合校验：核验432格判定、问题项加总=问题项总数、建议分布合计=54、重提清单数=非可直接发布数、无币种缺陷草稿价格差=0，全部公式可复算。",
]
GOLDEN = (
 f"审查结论：{N_READY}份草稿可直接发布、{N_FIX}份修正后可发布、{N_BLOCKED}份阻断发布；"
 f"共识别{N_ISSUES}个问题项（阻断{N_BLOCK_ISSUES}项、警告{N_WARN_ISSUES}项），需重新提交{N_RESUB}份草稿。\n"
 f"分市场：Amazon DE阻断{MKT_REC['AMZ-DE']['阻断发布']}份/修正{MKT_REC['AMZ-DE']['修正后可发布']}份/可发布{MKT_REC['AMZ-DE']['可直接发布']}份；"
 f"Amazon UK阻断{MKT_REC['AMZ-UK']['阻断发布']}份/修正{MKT_REC['AMZ-UK']['修正后可发布']}份/可发布{MKT_REC['AMZ-UK']['可直接发布']}份；"
 f"Mercado Libre MX阻断{MKT_REC['ML-MX']['阻断发布']}份/修正{MKT_REC['ML-MX']['修正后可发布']}份/可发布{MKT_REC['ML-MX']['可直接发布']}份。\n"
 f"主要问题集中在：语言本地化（语种错配/中文残留/标题超限）、认证门控（CPNP/SCPN/COFEPRIS缺失）、"
 "币种价格（币种错配/汇率复算不符）、变体关系（父体缺失/误挂变体组/族内单位不一致）、规格单位（英制/混用不被市场允许）、"
 "合规宣称（医疗疗效词）与图片规范（主图尺寸/背景/叠加/水印、场景图不足）。\n"
 "已输出：问题项清单（维度/级别/代码/描述/修正要求/责任岗位）、字段级修正文案、按市场分批重新提交清单"
 "（DE 2027-03-19 / UK 2027-03-22 / MX 2027-03-26）、SKU级发布建议汇总；"
 "统计闭合核验通过：432个维度判定格、问题项加总一致、币种价格勾稽差=0。")
LONG1 = (
 "本题需要5份附件，因为跨市场刊登就绪审查不是单表核对：附件01固化八维度判定规则、发布建议分级、禁用宣称词表与"
 "统计闭合口径，是全部判定的唯一规则源；附件02提供18个SKU主数据、变体族定义与类目模板（必填属性/必需认证/市场类目"
 "路径），是属性与认证核验的基准；附件03导出54份草稿文案语种/标题/五点描述/属性/年龄标识，是语言与属性核验输入；"
 "附件04导出54份草稿图片/认证/价格/变体/单位/类目路径，是资源交易与变体单位核验输入；附件05给出三市场规范参数"
 "（语种/币种/汇率/标题上限/图片下限/单位白名单/变体上限/价格区间）与单位换算、认证代码字典，是参数复算唯一来源。"
 "缺任一附件，语言、属性、图片、认证、币种、变体、单位、宣称八个维度均无法闭环判定。")
LONG2 = (
 "交付物为跨市场商品页面发布就绪审查报告.xlsx，共12张工作表：审查结论总览给出54草稿×8维度的汇总指标与分市场/"
 "分维度/SKU级分布；市场参数是全部VLOOKUP公式的唯一参数源；核验底稿保留54草稿全部原始核验字段；属性核对底稿、"
 "认证核对底稿、变体核对底稿分别保留草稿×必填属性、草稿×必需认证、草稿×4标记的明细；逐项核验用公式对54草稿逐维"
 "判定并汇总阻断/警告项数与发布建议；问题项清单、修正文案字段、重新提交清单、SKU发布建议汇总输出可执行的修正与重"
 "提结果；审查口径与核验用公式闭合432格判定、问题项加总、建议分布与币种价格勾稽。")
QUALIFICATION = (
 "8年跨境电商商品运营与Listing管理经验，主导过母婴品牌在Amazon DE/UK与Mercado Libre MX多市场的类目映射、属性"
 "本地化、规格单位换算、合规申报要素与页面发布全流程；熟悉德/英/西三语Listing文案规范、各市场图片与属性模板、"
 "认证门控（CE/UKCA/LFGB/CPNP/SCPN/COFEPRIS/NOM/ECE-R44）与币种价格复算；具备发布前就绪度审查、问题项分级、"
 "修正文案与重新提交清单输出的完整方法论。")
RUBRICS = [
 ["审查范围与口径建立","54份草稿（18SKU×3市场）全覆盖、八维度齐全、市场参数作为唯一公式参数源","能从附件01/05提取判定规则与市场参数并固化为可复算口径，而非凭经验判断","附件01判定规则、附件05市场规范参数、交付物市场参数表","草稿数=54、维度数=8、市场数=3","允许合理精简维度命名但不得缺维度；参数源必须唯一","漏审草稿/缺维度/参数散落多处导致口径不一致"],
 ["语言本地化核对","逐草稿核对文案语种=市场语种、无中文字符、标题长度≤市场上限","识别语种错配、中文残留、标题超限三类语言问题并定位到草稿","附件03文案导出、附件05语种/标题上限","语种匹配、CJK字符数=0、标题长度≤上限","语种判定以登记语种字段为准；中文仅按CJK字符计","只看标题不看语种标记、漏判中文残留或超长标题"],
 ["必填属性核对","按市场×类目模板核对必填属性全部填写","属性核验以类目模板×市场差异为准（同类目三市场必填集不同）","附件02类目模板、附件03属性导出","缺失属性数=0才通过","必填集按市场区分，不得用并集或交集","用单一属性表全市场通用、漏掉市场差异必填项"],
 ["图片与内容规范","主图尺寸/背景/叠加/水印阻断级，场景图与五点描述警告级","区分阻断与警告级图片问题；Amazon五点=5条、ML无五点字段","附件04图片参数、附件05图片下限","主图长边≥市场下限、场景图≥建议数与边长","ML-MX无五点描述字段不核验条数","把警告项当阻断、或对ML误核五点条数"],
 ["认证门控","按市场×类目必需认证核对已提供认证覆盖","认证门控按市场×类目差异判定；SKU持有证书不等于市场必需已覆盖","附件02类目模板必需认证、附件04已提供认证","必需认证缺失数=0才通过","区分SKU持有与市场必需；COFEPRIS/NOM/SCPN等市场特有代码","只核SKU持有证书、不核市场必需集，漏判市场特有认证缺失"],
 ["币种价格核验","币种=市场币种、价格>0、价格=USD价×市场汇率（ROUND_HALF_UP 2位）","价格复算必须用汇率且四舍五入到分；币种错配与数值错配分开判","附件02价格USD、附件05汇率、附件04草稿价格","价格差=|标价-USD×汇率|，无币种缺陷草稿差=0","汇率复算允许±0.005容差；币种错配单独成问题","只看币种不复算价格、或用错误汇率/未取整导致误判"],
 ["变体与规格单位","独立SKU不得挂变体组；族成员父体齐全、族内属性一致、规模≤市场上限；单位体系∈市场白名单","变体族按族×市场判定一致性；UK允许imperial但族内须一致","附件02变体族、附件04变体/单位字段、附件05单位白名单/变体上限","族规模≤市场上限、族内单位体系统一","imperial在UK单独允许但不豁免族内一致性；mixed一律不允许","漏判独立SKU误挂变体组、或漏掉族内单位不一致"],
 ["合规宣称与年龄标识","文案不含市场语种禁用宣称词；年龄适用标识=SKU主数据年龄","禁用宣称按文案语种词表匹配；年龄标识本地化后须与主数据一致","附件01禁用宣称词表、附件03标题/五点/年龄标识、附件02年龄","禁用词命中=0、年龄标识=本地化主数据年龄","医疗/疗效/FDA类宣称一律阻断；年龄标识按市场语种本地化比对","漏扫五点描述、或年龄标识只比对格式不比对数值"],
 ["发布建议与问题项输出","逐草稿给出可直接发布/修正后可发布/阻断发布，问题项含维度/级别/代码/描述/修正要求/岗位","发布建议逻辑=有阻断→阻断发布、仅警告→修正后可发布、全过→可直接发布；问题项可追溯到维度","逐项核验、问题项清单、修正文案字段、重新提交清单","阻断项数/警告项数与问题项清单一致","可直接发布=8维全通过；重提清单=非可直接发布草稿","建议分级颠倒（把阻断当警告）、问题项与草稿对不上"],
 ["闭合校验与交付完整性","432个维度判定格、问题项加总=问题项总数、建议分布=54、重提清单数闭合、币种价格勾稽差=0","交付物关键结论用公式可复算且与口径核验闭合；附件不泄漏结果数字","审查口径与核验表、核验底稿、逐项核验公式","各项闭合差=0","允许合理增列辅助核验项，但不得减少既定闭合项","结论为静态数字不可复算、勾稽差非0、附件泄漏审查结果"],
]
ATTACH_LIST = "；".join(f"附件0{i}_{n}.xlsx" for i,n in enumerate(
 ["发布就绪审查任务书与判定规则","SKU主数据与类目模板","刊登草稿文案与属性导出",
  "刊登草稿资源交易与变体导出","市场规范参数与汇率表"],1))
DELIVERABLE = "跨市场商品页面发布就绪审查报告.xlsx"
spec = {
 "tid": TID, "s2": "商品本地化上市工作流", "s3": "发布跨境商品页面",
 "industry": "母婴用品", "meta_hit": True,
 "skill_desc": SKILL_DESC, "roles": ROLES_TXT, "ability": ABILITY_TXT,
 "ability_options": "", "ability_pick": [],
 "qualification": QUALIFICATION, "prompt": PROMPT,
 "attach_list": ATTACH_LIST, "long_attach1": LONG1, "long_attach2": LONG2,
 "steps": STEPS, "golden": GOLDEN, "deliverable": DELIVERABLE,
 "rubrics": RUBRICS, "online": False, "difficulty": "high", "position": "跨境运营专员",
 "nickname": "Pray", "feishu": "13680382537",
}
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)

# stats.json
stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "review_date": REVIEW_DATE, "launch_q": LAUNCH_Q,
 "skus": 18, "markets": MKT_ORDER, "drafts": N_DRAFT,
 "dims": DIMS, "dim_status": {d: dict(CNT_DIM[d]) for d in DIMS},
 "issues": N_ISSUES, "block_issues": N_BLOCK_ISSUES, "warn_issues": N_WARN_ISSUES,
 "rec": dict(REC_CNT), "resub": N_RESUB,
 "per_market": {m: dict(MKT_REC[m]) for m in MKT_ORDER},
 "per_sku": {sku: {"block":SKU_REC[sku][0],"fix":SKU_REC[sku][1],"ready":SKU_REC[sku][2]} for sku in SKU_REC},
 "attr_detail_rows": N_ATTR, "cert_detail_rows": N_CERT, "corr_rows": N_CORR,
 "price_diff_nondefect": float(NONDEFECT_PRICE_DIFF),
 "attachments": sorted(os.listdir(ATT)), "deliverable": DELIVERABLE,
 "formula_semantics_max_error": err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)

# ---- 断言与禁词扫描 ----
assert len(os.listdir(ATT)) == 5 and all(f.endswith(".xlsx") for f in os.listdir(ATT))
assert len([f for f in os.listdir(DEL) if f.endswith(".xlsx")]) == 1
assert spec["ability"].count("[5/6]") == 1
assert len(RUBRICS) == 10 and all(len(r) == 7 for r in RUBRICS)

def scan_file(path):
    hits = []
    if path.endswith(".xlsx"):
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if n.endswith(".xml") or n.endswith(".rels"):
                    try: txt = z.read(n).decode("utf-8", "ignore")
                    except Exception: continue
                    for tok in BANNED_TOKENS:
                        if tok in txt: hits.append((os.path.basename(path), n, tok))
    else:
        txt = open(path, encoding="utf-8", errors="ignore").read()
        for tok in BANNED_TOKENS:
            if tok in txt: hits.append((os.path.basename(path), "-", tok))
    return hits

all_hits = []
for f in os.listdir(ATT): all_hits += scan_file(os.path.join(ATT, f))
for f in os.listdir(DEL): all_hits += scan_file(os.path.join(DEL, f))
all_hits += scan_file(os.path.join(HERE, "spec.json"))
all_hits += scan_file(os.path.join(HERE, "stats.json"))
assert not all_hits, f"banned tokens found: {all_hits[:10]}"
print("ALL OK: drafts=54 issues=", N_ISSUES, "rec=", dict(REC_CNT), "banned_scan=clean")
