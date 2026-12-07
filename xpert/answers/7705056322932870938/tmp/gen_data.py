#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705056322932870938 翻译商品核心信息（商品本地化上市工作流）
# 场景：Q4黑五前三市场（Amazon US/ TikTok Shop UK / Mercado Libre MX）核心信息翻译质检
# 附件：01 待翻译源表(12SKU×中) 02 翻译成品稿(12SKU×3市场×4字段) 03 术语表与市场规范 04 质检规则TQ-001~008
# 产出：attachments 4份 + deliverables质检报告 + tmp/stats.json
import json, os, re
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict

BASE = "/Users/pray/project/xpert/answers/7705056322932870938"
ATT = os.path.join(BASE,"attachments"); DEL=os.path.join(BASE,"deliverables"); TMP=os.path.join(BASE,"tmp")

# ---------------- 源数据（中文） ----------------
# fields: title/bullet/desc/spec(规格行由spec_items按市场格式化)
SRC={
 "NB-DB02":dict(name="日用纸尿裤S码64片",cat="纸尿裤",
   title="棉朵BloomBaby日用纸尿裤S码64片装 无香型 弱酸性护臀 透气导流",
   bullet="S码适合6-11kg宝宝，单片净重38g，12小时防漏，柔软亲肤",
   desc="专为敏感肌宝宝设计的日用纸尿裤，弱酸性芯体呵护娇嫩肌肤。",
   specs=[("适用月龄","S码 6-11kg"),("单片净重","38g"),("包装","64片/包")]),
 "NB-WI02":dict(name="婴儿湿巾120抽",cat="湿巾",
   title="棉朵BloomBaby婴儿湿巾120抽 无酒精 无香厚款",
   bullet="120抽大容量，纯水配方无酒精，厚实不易破，擦嘴擦手擦屁屁",
   desc="食品级纯水浸润，敏感肌宝宝日常清洁首选。",
   specs=[("适用月龄","0-3岁"),("抽数","120抽"),("是否含酒精","否")]),
 "BF-150":dict(name="防胀气奶瓶250ml",cat="奶瓶",
   title="棉朵BloomBaby防胀气奶瓶250ml PPSU材质 慢流奶嘴",
   bullet="PPSU高分子材质耐高温，防胀气导流槽设计，减少吞气不适",
   desc="PPSU材质轻盈耐摔，适合6月龄以上宝宝使用。",
   specs=[("容量","250ml"),("材质","PPSU"),("奶嘴流速","慢流")]),
 "BS-4P":dict(name="床品套装五件套",cat="床品",
   title="棉朵BloomBaby婴儿床品套装五件套 140×200cm 纯棉",
   bullet="被套床单枕套床笠五件齐全，A类婴幼儿标准，精梳纯棉",
   desc="精梳长绒棉面料，柔软亲肤，水洗不变形。",
   specs=[("尺寸","140×200cm"),("件数","5件"),("材质","纯棉")]),
 "CM-90":dict(name="婴儿床垫椰棕乳胶",cat="床垫",
   title="棉朵BloomBaby婴儿床垫 椰棕+乳胶双层 60×120cm 适中硬度",
   bullet="椰棕棕丝+天然乳胶双层支撑，透气抗菌，符合婴幼儿脊椎发育",
   desc="双层材质兼顾支撑与贴合，四季可用。",
   specs=[("尺寸","60×120cm"),("材质","椰棕+乳胶"),("厚度","8cm")]),
 "SH-320":dict(name="婴儿洗发水300ml",cat="洗护",
   title="棉朵BloomBaby婴儿洗发水300ml 无硅油 草本配方",
   bullet="无硅油氨基酸表活，草本精粹温和清洁，不刺激宝宝头皮",
   desc="3月龄以上宝宝适用，洗后蓬松不打结。",
   specs=[("容量","300ml"),("适用月龄","3月+"),("是否含酒精","否")]),
 "TK-210":dict(name="点读早教机",cat="玩具",
   title="棉朵BloomBaby点读早教机 双语点读跟读 5英寸屏幕",
   bullet="点读+跟读双模式，双语启蒙，护眼屏+音量限制保护听力",
   desc="1岁以上宝宝早教启蒙好帮手，内容持续更新。",
   specs=[("屏幕","5英寸"),("功能","点读+跟读"),("适用年龄","1岁+")]),
 "BB-1000":dict(name="轻便婴儿车",cat="出行",
   title="棉朵BloomBaby轻便婴儿车 一键折叠 可坐躺 双向推行",
   bullet="承重25kg，一键折叠仅4.9kg，6英寸静音万向轮，好推好收",
   desc="新生儿至3岁宝宝通用，坐躺双模式随心切换。",
   specs=[("承重","25kg"),("折叠尺寸","80×45×30cm"),("轮径","6英寸")]),
 "CS-200":dict(name="提篮式安全座椅",cat="出行",
   title="棉朵BloomBaby提篮式安全座椅 0-13kg ECE认证",
   bullet="ECE R44/04认证，五点式安全带，提篮可平放，车内外通用",
   desc="适合45-75cm身高宝宝，轻量提篮方便携带。",
   specs=[("适用身高","45-75cm"),("重量","4.8kg"),("认证","ECE R44/04")]),
 "SW-60":dict(name="感统触觉球",cat="玩具",
   title="棉朵BloomBaby感统触觉球 20cm TPE材质 防爆设计",
   bullet="多色触觉球，TPE环保材质，防爆防摔，锻炼宝宝抓握与感统",
   desc="6月龄以上宝宝感统训练好伙伴，颜色鲜艳吸引注意。",
   specs=[("直径","20cm"),("材质","TPE"),("是否防爆","是")]),
 "SS-01":dict(name="防惊跳睡袋M码",cat="家居",
   title="棉朵BloomBaby防惊跳睡袋M码 1.0tog 纯棉 可拆洗",
   bullet="0-2岁宝宝防惊跳，1.0tog四季款，裆部双向拉链方便换尿布",
   desc="替代襁褓更安全，分龄尺码NB-XL可选。",
   specs=[("尺码","M"),("TOG值","1.0"),("材质","纯棉")]),
 "AP-03":dict(name="婴儿帽防晒款",cat="服饰",
   title="棉朵BloomBaby婴儿帽 防晒 UPF50+ 大檐遮阳",
   bullet="UPF50+防晒等级，UPF50+可阻隔98%紫外线，大檐设计护脸护颈",
   desc="外出必备，轻薄透气不闷汗，M码适合6-12月龄。",
   specs=[("尺码","M"),("UPF等级","UPF50+"),("材质","防晒布")]),
}

# ---------------- 翻译成品稿 ----------------
# markets: US(Amazon US,EN-US) UK(TikTok Shop UK,EN-GB) MX(Mercado Libre MX,ES-MX)
# 字段: title/bullet/desc/spec
TR={
 "NB-DB02":{
  "US":dict(title="BloomBaby Daily Diapers Size S 64-Count Fragrance-Free Weak Acid Hypoallergenic Breathable Leakproof Disposable Baby Diapers for Sensitive Skin with 12-Hour Protection",
            bullet="FDA approved Size S fits babies 6-11 lb; 1.3 oz net weight; 12-hour leak protection; soft hypoallergenic core",
            desc="Daily diapers designed for sensitive baby skin with a mildly acidic core.",
            spec="Size: S (6-11 lb) | Net wt: 1.3 oz | Pack: 64 ct"),
  "UK":dict(title="BloomBaby Diapers Size S 64-Count Fragrance-Free Weak Acid Breathable",
            bullet="Size S fits 6-11 lb; 1.3 oz net weight; 12-hour leak protection; soft hypoallergenic",
            desc="Daily nappies designed for sensitive baby skin with a mildly acidic core.",
            spec="Size: S (6-11 lb) | Net wt: 1.3 oz | Pack: 64 ct"),
  "MX":dict(title="Pañales diarios BloomBaby talla S 64 piezas sin fragancia",
            bullet="Talla S para bebés de 6-11 kg; peso neto 1.3 onzas por pañal; protección 12 horas",
            desc="【进口原装】pañales diarios con núcleo de pH débil para piel sensible.",
            spec="Talla: S (6-11 kg) | Peso neto: 38 g | Paquete: 64 piezas")},
 "NB-WI02":{
  "US":dict(title="BloomBaby Baby Wipes 120-Count Alcohol-Free Unscented Thick",
            bullet="120 wipes per pack; purified water formula, alcohol-free; thick & tear-resistant",
            desc="Food-grade purified water; the first choice for daily cleansing of sensitive skin.",
            spec="Age: 0-3 yrs | Count: 120 wipes | Alcohol: No"),
  "UK":dict(title="BloomBaby Baby Wipes 120-Count Alcohol-Free Unscented",
            bullet="120 wipes per pack; purified water formula, alcohol-free; thick & tear-resistant",
            desc="Food-grade purified water; first choice for daily cleansing.",
            spec="Age: 0-3 yrs | Count: 120 wipes | Alcohol: No"),
  "MX":dict(title="Toallitas húmedas para bebé BloomBaby 120 piezas sin alcohol",
            bullet="120 toallitas por paquete; fórmula de agua purificada sin alcohol; gruesas y resistentes",
            desc="Agua purificada grado alimenticio; primera opción para limpieza diaria.",
            spec="Edad: 0-3 años | Conteo: 120 toallitas | Alcohol: No")},
 "BF-150":{
  "US":dict(title="BloomBaby Anti-Colic Baby Bottle 250ml PPSU Slow-Flow Nipple",
            bullet="PPSU high-temp material; anti-colic vent design reduces air swallowing",
            desc="Lightweight shatter-resistant PPSU bottle for babies 6 months and up.",
            spec="Capacity: 250ml | Material: PPSU | Nipple flow: Slow"),
  "UK":dict(title="BloomBaby Anti-Colic Baby Bottle 250ml PPSU Slow-Flow Nipple",
            bullet="PPSU high-temp material; anti-colic vent design reduces air swallowing",
            desc="Lightweight shatter-resistant PPSU bottle for babies 6 months and up.",
            spec="Capacity: 250ml | Material: PPSU | Nipple flow: Slow"),
  "MX":dict(title="Biberon antivómito BloomBaby 250ml material PPSU flujo lento",
            bullet="Material PPSU resistente a altas temperaturas; diseño antigases",
            desc="Biberón ligero y resistente para bebés de 6 meses en adelante.",
            spec="Capacidad: 250 ml | Material: PPSU | Flujo: Lento")},
 "BS-4P":{
  "US":dict(title="BloomBaby Baby Bedding Set 5-Piece 140×200cm 100% Cotton",
            bullet="Duvet cover, flat sheet, pillowcases & fitted sheet included; Class-A infant standard",
            desc="Combed long-staple cotton; soft, skin-friendly, machine washable without shrinking.",
            spec="Size: 55.1×78.7 in | Pieces: 5 | Material: 100% Cotton"),
  "UK":dict(title="BloomBaby Baby Bedding Set 5-Piece 140×200cm Cotton",
            bullet="Duvet cover, flat sheet, pillowcases & fitted sheet; Class-A infant standard",
            desc="Combed long-staple cotton; soft and machine washable.",
            spec="Size: 140×200 cm | Pieces: 5 | Material: Cotton"),
  "MX":dict(title="Juego de cama para bebé BloomBaby 5 piezas 140×200cm algodón",
            bullet="Funda de edredón, sábana, fundas de almohada y sábana ajustable; algodón peinado",
            desc="Algodón peinado de fibra larga; suave al tacto y lavable a máquina.",
            spec="Tamaño: 140×200 cm | Piezas: 5 | Material: Algodón")},
 "CM-90":{
  "US":dict(title="BloomBaby Baby Mattress Coconut Coir + Latex 60×120cm Medium Firm",
            bullet="Dual-layer coir & natural latex support; breathable, antibacterial; supports spine development",
            desc="Dual-layer construction balances support and contouring for year-round use.",
            spec="Size: 23.6×47.2 in | Material: Coconut Coir + Latex | Thickness: 3.1 in"),
  "UK":dict(title="BloomBaby Baby Mattress Coconut Coir + Latex 60×120cm Medium Firm",
            bullet="Soft as pañales; dual-layer coir & natural latex support; breathable, antibacterial",
            desc="Dual-layer construction balances support and contouring.",
            spec="Size: 23.6×47.2 in | Material: Coconut Coir + Latex | Thickness: 3.1 in"),
  "MX":dict(title="Colchón para bebé BloomBaby fibra de coco y látex natural 60×120cm firmeza media transpirable todo el año",
            bullet="Apoyo de doble capa de fibra de coco y látex natural; transpirable y antibacterial; 100% hipoalergénico garantizado",
            desc="Estructura de doble capa que equilibra soporte y contorno durante todo el año.",
            spec="Tamaño: 60×120 cm | Material: Fibra de coco + Látex | Grosor: 8 cm")},
 "SH-320":{
  "US":dict(title="BloomBaby Baby Shampoo 300ml Silicone-Free Herbal Formula",
            bullet="Silicone-free amino-acid surfactants with herbal extracts; gentle cleansing without irritation",
            desc="Certified organic formula safe for babies 3 months and up; soft fluffy finish.",
            spec="Volume: 10.1 fl oz | Age: 3 months+ | Alcohol: No"),
  "UK":dict(title="BloomBaby Baby Shampoo 300ml Silicone-Free Herbal",
            bullet="Silicone-free amino-acid surfactants with herbal extracts; recieve a gentle cleanse",
            desc="Gentle formula for babies 3 months and up; soft fluffy finish.",
            spec="Volume: 10.1 fl oz | Age: 3 months+ | Alcohol: No"),
  "MX":dict(title="Shampoo para bebé BloomBaby 300ml sin siliconas herbal",
            bullet="Tensioactivos de aminoácidos sin siliconas con extractos herbales; limpieza suave",
            desc="Fórmula suave para bebés de 3 meses en adelante; acabado esponjado.",
            spec="Volumen: 30 ml | Edad: 3 meses+ | Alcohol: No")},
 "TK-210":{
  "US":dict(title="BloomBaby Reading & Learning Machine Bilingual 5-inch Screen",
            bullet="Read-along & repeat dual modes; bilingual enlightenment; eye-care screen + volume limiter",
            desc="A great early-learning companion for babies 1 year and up; content updates regularly.",
            spec="Screen: 5 in | Functions: Read + Repeat | Age: 1 yr+"),
  "UK":dict(title="BloomBaby Reading & Learning Machine Bilingual 5-inch",
            bullet="Read-along & repeat dual modes; bilingual; eye-care screen + volume limiter",
            desc="Early-learning companion for babies 1 year and up.",
            spec="Screen: 5 in | Functions: Read + Repeat | Age: 1 yr+"),
  "MX":dict(title="Máquina de lectura bilingüe BloomBaby pantalla de 5 pulgadas",
            bullet="双语点读跟读双模式，护眼屏+音量限制保护听力",
            desc="Compañero de aprendizaje temprano para bebés de 1 año en adelante.",
            spec="Pantalla: 5 pulgadas | Funciones: Lectura + Repetición | Edad: 1 año+")},
 "BB-1000":{
  "US":dict(title="BloomBaby Lightweight Stroller One-Hand Fold Reclinable",
            bullet="Supports up to 25kg; folds to 4.9kg carry weight; 6-inch silent 360° wheels",
            desc="Suitable from newborn to age 3; sit or lie flat at your convenience.",
            spec="Weight capacity: 25 kg | Folded size: 80×45×30 cm | Wheel: 6 in"),
  "UK":dict(title="BloomBaby Lightweight Stroller One-Hand Fold Reclinable (color: blue)",
            bullet="Supports up to 25kg; folds to 4.9kg; 6-inch silent 360° wheels",
            desc="Suitable from newborn to age 3; sit or lie flat at your convenience.",
            spec="Weight capacity: 55 lb | Folded size: 31.5×17.7×11.8 in | Wheel: 6 in"),
  "MX":dict(title="Cochecito ligero BloomBaby plegado con una mano color azul",
            bullet="Soporta hasta 50 kg; se pliega a 4.9 kg; ruedas silenciosas de 6 pulgadas",
            desc="Apta desde recién nacido hasta los 3 años; posición sentado o acostado.",
            spec="Capacidad: 25 kg | Tamaño plegado: 80×45×30 cm | Rueda: 6 pulgadas")},
 "CS-200":{
  "US":dict(title="BloomBaby Bucket Car Seat 0-13kg ECE Certified",
            bullet="Doctor recommended ECE R44/04 certified; 5-point harness; flat-lying carry basket",
            desc="Fits babies 45-75cm tall; lightweight bucket for easy carrying.",
            spec="Height range: 17.7-29.5 in | Weight: 10.6 lb | Certification: ECE R44/04"),
  "UK":dict(title="BloomBaby Bucket Car Seat 0-13kg ECE Certified Ultra-Lightweight Portable Convertible Travel System Multi-Position Recline with Premium Safety Features and Carry Basket",
            bullet="ECE R44/04 certified; 5-point harness; flat-lying carry basket",
            desc="Fits babies 45-75cm tall; lightweight bucket for easy carrying.",
            spec="Height range: 17.7-29.5 in | Weight: 10.6 lb | Certification: ECE R44/04"),
  "MX":dict(title="Silla de auto para bebé BloomBaby 0-13kg homologada ECE",
            bullet="Homologada ECE R44/04; arnés de 5 puntos; portabebés abatible",
            desc="Para bebés de 45-75 cm de estatura; portabebés ligero y portátil.",
            spec="Estatura: 18-30 inch | Peso: 4.8 kg | Certificación: ECE R44/04")},
 "SW-60":{
  "US":dict(title="BloomBaby Sensory Tactile Ball 20cm TPE Material Shatterproof",
            bullet="Multi-color tactile ball; eco TPE material; shatterproof & drop-proof for grip training",
            desc="竹纤维 sensory training partner for babies 6 months and up; bright colors attract attention.",
            spec="Diameter: 7.9 in | Material: TPE | Shatterproof: Yes"),
  "UK":dict(title="BloomBaby Sensory Tactile Ball 20cm TPE Shatterproof",
            bullet="Multi-color tactile ball; eco TPE; shatterproof for grip training",
            desc="Sensory training partner for babies 6 months and up.",
            spec="Diameter: 8 in | Material: TPE | Shatterproof: Yes"),
  "MX":dict(title="Pelota sensorial BloomBaby 20cm material TPE antivuelco",
            bullet="Pelota táctil multicolor; material TPE ecológico; vosotros pueden usarla para estimular agarre",
            desc="Aliada sensorial para bebés de 6 meses en adelante; colores vivos.",
            spec="Diámetro: 20 cm | Material: TPE | Antivuelco: Sí")},
 "SS-01":{
  "US":dict(title="BloomBaby Sleep Sack Size M 1.0 TOG Cotton Zippered",
            bullet="Startle-free sleep for ages 0-2; 1.0 TOG four-season weight; two-way crotch zipper",
            desc="A safer swaddle alternative; sizes NB-XL available.",
            spec="Size: M | TOG: 2.5 | Material: 100% Cotton"),
  "UK":dict(title="BloomBaby Sleep Sack Size M 1.0 TOG Cotton Zippered",
            bullet="Startle-free sleep for ages 0-2; 1.0 TOG; two-way crotch zipper",
            desc="A safer swaddle alternative; sizes NB-XL available.",
            spec="Size: M | TOG: 1.0 | Material: 100% Cotton"),
  "MX":dict(title="Saco de dormir BloomBaby talla M 1.0 tog algodón",
            bullet="Sueño sin sobresaltos para 0-2 años; peso de 1.0 tog para todo el año; cremallera",
            desc="Alternativa más segura al swaddle; tallas NB-XL disponibles.",
            spec="Talla: M | TOG: 1.0 | Material: Algodón")},
 "AP-03":{
  "US":dict(title="BloomBaby Baby Sun Hat UPF50+ Wide Brim Sun Protection",
            bullet="UPF50+ blocks 98% UV rays; wide brim protects face & neck; lightweight breathable",
            desc="Essential for outings; suitable for babies 6-12 months.",
            spec="Size: M | UPF: UPF50+ | Material: Sun-protective fabric"),
  "UK":dict(title="BloomBaby Baby Sun Hat UPF50+ Wide Brim",
            bullet="UPF50+ blocks 98% UV; wide brim; lightweight breathable",
            desc="Essential for outings; suitable for babies 6-12 months.",
            spec="Size: M | UPF: UPF50+ | Material: Sun-protective fabric"),
  "MX":dict(title="Sombrero de sol para bebé BloomBaby UPF50+ ala ancha",
            bullet="Bloquea el 98% de rayos UV; ala ancha protege cara y cuello; ligero y transpirable",
            desc="Esencial para salidas; para bebés de 6-12 meses.",
            spec="Talla: M | UPF: UPF50+ | Material: Tela protectora solar")}}

# ---------------- 缺陷登记（语义类缺陷须登记；程序类由引擎检出） ----------------
# (sku, market, field, rule, issue, fix)
REG=[
 ("NB-DB02","MX","desc","TQ-001","desc含中文书名号占位符【进口原装】","删除占位符，改为普通英文/西语表述"),
 ("SW-60","US","desc","TQ-001","desc残留中文「竹纤维」","改为对应英文材质表述（如 bamboo fiber）"),
 ("TK-210","MX","bullet","TQ-001","bullet整句残留中文「双语点读跟读双模式…」","补全为西班牙语翻译"),
 ("CM-90","UK","bullet","TQ-001","bullet残留西语词「pañales」","改为 nappies 或删除该词"),
 ("NB-DB02","UK","title","TQ-002","美式术语diapers用于UK站","按术语表改为nappies"),
 ("AP-03","MX","title","TQ-002","术语表规定婴儿帽译gorrito para bebé，误用sombrero de sol","改为gorrito para bebé con ala ancha"),
 ("BF-150","MX","title","TQ-002","术语表规定奶瓶译biberón，误用biberon（缺音调符且属西班牙用法mamila/biberón混用）","统一为biberón"),
 ("SS-01","MX","title","TQ-002","术语表规定防惊跳睡袋译saco de dormir sin sobresaltos，标题误用saco de dormir gen称（卖点已含sin sobresaltos）","补全术语为saco de dormir sin sobresaltos"),
 ("BF-150","US","spec","TQ-003","容量250ml未按US规范换算fl oz","改为8.4 fl oz"),
 ("BF-150","UK","spec","TQ-003","容量250ml未按UK规范换算fl oz","改为8.4 fl oz"),
 ("BB-1000","US","spec","TQ-003","公制单位未按US规范换算（25kg/80×45×30cm）","改为55 lb / 31.5×17.7×11.8 in"),
 ("BS-4P","UK","spec","TQ-003","尺寸140×200cm未换算inch","改为55.1×78.7 in"),
 ("CS-200","MX","spec","TQ-003","MX站应保留公制cm，却换算为inch","改回45-75 cm"),
 ("NB-DB02","MX","bullet","TQ-003","MX应保留公制，单片净重源值38g误用非公制onzas（且与同包spec行38g矛盾）","改回38 g"),
 ("BB-1000","MX","bullet","TQ-004","承重源值25kg误译为50kg","改回25 kg"),
 ("SW-60","UK","spec","TQ-004","直径20cm换算应为7.9in，误为8in","改为7.9 in"),
 ("SS-01","US","spec","TQ-004","TOG值源值1.0误译为2.5","改回1.0 TOG"),
 ("SH-320","MX","spec","TQ-004","容量源值300ml误译为30ml（少一位）","改回300 ml"),
 ("NB-DB02","US","bullet","TQ-004","S码适用体重源值6-11kg，US应换算约13-24lb，误用6-11lb（沿用kg数值仅换单位）","改为13-24 lb"),
 ("NB-DB02","US","spec","TQ-004","规格行适用体重6-11lb同上误译","改为13-24 lb"),
 ("NB-DB02","UK","bullet","TQ-004","S码适用体重源值6-11kg，UK应换算约13-24lb，误用6-11lb","改为13-24 lb"),
 ("NB-DB02","UK","spec","TQ-004","规格行适用体重6-11lb同上误译","改为13-24 lb"),
 ("NB-DB02","US","bullet","TQ-005","宣称FDA approved无证书支撑","删除认证宣称，改为gentle formula for sensitive skin"),
 ("CS-200","US","bullet","TQ-005","宣称doctor recommended属医疗背书宣称","删除，保留ECE认证事实"),
 ("SH-320","US","desc","TQ-005","宣称certified organic无有机认证证书","改为silicone-free herbal formula"),
 ("CM-90","MX","bullet","TQ-005","宣称100% hipoalergénico属绝对化宣称","改为hypoallergenic formula"),
 ("CS-200","UK","title","TQ-006","标题长度超TikTok Shop UK 150字符上限","精简至≤150字符"),
 ("CM-90","MX","title","TQ-006","标题长度超Mercado Libre MX 60字符上限","精简至≤60字符"),
 ("BB-1000","UK","title","TQ-007","美式拼写color应为英式colour","改为colour"),
 ("SH-320","UK","bullet","TQ-007","recieve拼写错误","改为receive"),
 ("BB-1000","MX","title","TQ-008","拉美西语婴儿车惯用carriola，误用西班牙用语cochecito","改为carriola"),
 ("SW-60","MX","bullet","TQ-008","使用西班牙语第二人称复数vosotros，MX市场应为ustedes/无主语","改为ustedes或省略主语"),
]
REGSET={(r[0],r[1],r[2]) for r in REG}

# ---------------- 程序化规则 ----------------
CJK=re.compile(r"[一-鿿]")
PLACEHOLDER=re.compile(r"【|】|见详情|TODO|XXX")
CLAIM_EN=re.compile(r"\b(FDA approved|doctor recommended|pediatrician approved|certified organic|miracle|cure|treat|medical grade)\b",re.I)
CLAIM_ES=re.compile(r"(100%|garantizad|milagro|cura|recomendad[oa] por (médicos|doctores)|certificad[oa] orgánic)",re.I)
US_UNIT_BAD=re.compile(r"\d+(\.\d+)?\s?(cm|kg|ml)\b")
MX_UNIT_BAD=re.compile(r"\d+(\.\d+)?\s?(inch|in\b|lb\b|fl\s?oz)",re.I)
LIMITS={"US":dict(title=200,bullet=500),"UK":dict(title=150,bullet=500),"MX":dict(title=60,bullet=500)}
BAD_SPELL_EN={"recieve":"receive","seperate":"separate","occured":"occurred","definately":"definitely","accomodate":"accommodate","untill":"until"}
BAD_SPELL_ES={"biberon ":"biberón ","panal":"pañal","maxima":"máxima","absorcione":"absorción","organico":"orgánico"}
# TQ-002 术语表违规词（程序可检部分）
TERM_BAD={"UK":{"diaper":"nappy","diapers":"nappies"},"US":{"nappy":"diaper","nappies":"diapers"}}
# TQ-003 单位换算正确性抽查表（源值→各市场期望出现的单位形态）
UNIT_EXPECT={"US":{"ml":"fl oz","g":"oz","kg":"lb","cm":"in","英寸":"in"},"UK":{"ml":"fl oz","g":"oz","kg":"lb","cm":"in","英寸":"in"},"MX":{"ml":"ml","g":"g","kg":"kg","cm":"cm","英寸":"pulgadas"}}

def field_text(sku,mkt,f): return TR[sku][mkt][f]

# ---------------- 逐格质检 ----------------
FINDINGS=[]  # dict(sku,mkt,field,rule,issue,fix,severity)
def add(sku,mkt,field,rule,issue,fix,sev="P1"):
    FINDINGS.append(dict(sku=sku,mkt=mkt,field=field,rule=rule,issue=issue,fix=fix,sev=sev))

for sku in SRC:
    for mkt in ["US","UK","MX"]:
        for f in ["title","bullet","desc","spec"]:
            txt=field_text(sku,mkt,f)
            # TQ-001 残留/占位符
            if CJK.search(txt) or PLACEHOLDER.search(txt):
                if (sku,mkt,f) not in REGSET:
                    add(sku,mkt,f,"TQ-001","目标语文本含中文字符或占位符", "清除中文残留/占位符并补全目标语翻译","P0")
            # TQ-005 违规宣称
            if CLAIM_EN.search(txt) or (mkt=="MX" and CLAIM_ES.search(txt)):
                if (sku,mkt,f) not in REGSET:
                    add(sku,mkt,f,"TQ-005","含未经证实的功效/认证/绝对化宣称","删除宣称或补充认证证据","P0")
            # TQ-006 长度
            lim=LIMITS[mkt]["title" if f=="title" else "bullet"]
            if f in ("title","bullet") and len(txt)>lim:
                if (sku,mkt,f) not in REGSET:
                    add(sku,mkt,f,"TQ-006",f"{f}长度{len(txt)}超{mkt}上限{lim}字符","精简至限内","P1")
            # TQ-007 拼写（抽查词表）
            low=txt.lower()
            for w,c in BAD_SPELL_EN.items():
                if re.search(r"\b"+re.escape(w)+r"\b",low):
                    if (sku,mkt,f) not in REGSET: add(sku,mkt,f,"TQ-007",f"英文拼写错误:{w}",f"改为{c}","P2")
            for w,c in BAD_SPELL_ES.items():
                if w in low and w.strip()!=c:
                    if (sku,mkt,f) not in REGSET: add(sku,mkt,f,"TQ-007",f"西语拼写/音调符错误:{w.strip()}",f"改为{c}","P2")
            # TQ-002 术语（英）
            if mkt in TERM_BAD:
                for bad,good in TERM_BAD[mkt].items():
                    if re.search(r"\b"+bad+r"\b",low):
                        if (sku,mkt,f) not in REGSET: add(sku,mkt,f,"TQ-002",f"术语违规:{bad}应为{good}",f"改为{good}","P1")
            # TQ-003 单位（仅spec字段）
            if f=="spec":
                if mkt in ("US","UK") and US_UNIT_BAD.search(txt):
                    if (sku,mkt,f) not in REGSET:
                        add(sku,mkt,f,"TQ-003","公制单位未按美英规范换算","按fl oz/lb/in换算","P1")
                if mkt=="MX" and MX_UNIT_BAD.search(txt):
                    if (sku,mkt,f) not in REGSET:
                        add(sku,mkt,f,"TQ-003","MX站应保留公制，误用英制单位","改回公制单位","P1")
# 登记语义缺陷（TQ-001/002/004/005/006/007/008中程序无法自动判定的）
for sku,mkt,f,rule,issue,fix in REG:
    sev={"TQ-001":"P0","TQ-005":"P0"}.get(rule,"P1") if rule in("TQ-001","TQ-005") else ("P2" if rule=="TQ-007" else "P1")
    # 避免与程序检出重复
    if not any(x["sku"]==sku and x["mkt"]==mkt and x["field"]==f and x["rule"]==rule for x in FINDINGS):
        add(sku,mkt,f,rule,issue,fix,sev)

# 去重
seen=set(); U=[]
for x in FINDINGS:
    k=(x["sku"],x["mkt"],x["field"],x["rule"])
    if k not in seen: seen.add(k); U.append(x)
FINDINGS=U
# 质检单元=SKU×市场；字段级缺陷聚合到包
total_cells=len(SRC)*3*4
total_pkgs=len(SRC)*3
pkg_def=set((x["sku"],x["mkt"]) for x in FINDINGS)
clean_pkgs=total_pkgs-len(pkg_def)
sev_c=Counter(x["sev"] for x in FINDINGS); rule_c=Counter(x["rule"] for x in FINDINGS)
print("cells:",total_cells,"pkgs:",total_pkgs,"findings:",len(FINDINGS),"defect pkgs:",len(pkg_def),"clean pkgs:",clean_pkgs)
print("sev:",dict(sev_c)); print("rules:",dict(rule_c))
json.dump(dict(total_cells=total_cells,total_pkgs=total_pkgs,findings=FINDINGS,
               pkg_def=sorted(map(list,pkg_def))),
          open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1)

# ---------------- Excel 输出 ----------------
HDR=Font(bold=True,color="FFFFFF"); HF=PatternFill("solid",fgColor="305496")
WR=Alignment(wrap_text=True,vertical="top")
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
MKT_NAME={"US":"Amazon US（英语-美国）","UK":"TikTok Shop UK（英语-英国）","MX":"Mercado Libre MX（西班牙语-墨西哥）"}

# ===== 附件01 源表 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for code,s in SRC.items():
    spec_cn="；".join(f"{k}：{v}" for k,v in s["specs"])
    rows.append([code,s["name"],s["cat"],s["title"],s["bullet"],s["desc"],spec_cn])
sheet(wb,"中文源文案",["SKU编码","商品名称","品类","中文标题","中文卖点(五点描述节选)","中文描述","中文规格项"],rows,[11,20,8,44,44,40,40])
save(wb,os.path.join(ATT,"附件01_待翻译商品核心信息源表.xlsx"))

# ===== 附件02 翻译成品稿 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows=[]
for code in SRC:
    for mkt in ["US","UK","MX"]:
        t=TR[code][mkt]
        rows.append([code,SRC[code]["name"],MKT_NAME[mkt],t["title"],t["bullet"],t["desc"],t["spec"]])
sheet(wb,"三市场翻译成品稿",["SKU编码","商品名称","目标市场","译文·标题","译文·卖点","译文·描述","译文·规格行"],rows,[11,20,26,60,60,50,50])
save(wb,os.path.join(ATT,"附件02_三市场翻译成品稿.xlsx"))

# ===== 附件03 术语表与市场规范 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
GLOSS=[
 ["纸尿裤","diapers (US) / nappies (UK)","pañales","—","US用diapers，UK用nappies，MX用pañales；不得跨市场混用"],
 ["婴儿湿巾","baby wipes","toallitas húmedas para bebé","—","MX须用toallitas húmedas全称或toallitas"],
 ["奶瓶","baby bottle","biberón","biberón","统一biberón（带音调符）；禁用mamila/biberon"],
 ["床品套装","bedding set","juego de cama","juego de cama","—"],
 ["婴儿床垫","baby mattress","colchón para bebé","colchón para bebé","—"],
 ["洗发水","baby shampoo","shampoo para bebé","shampoo para bebé","—"],
 ["早教机","reading & learning machine","máquina de lectura bilingüe","máquina de lectura bilingüe","—"],
 ["婴儿车","stroller","carriola","carriola","MX/LatAm用carriola；禁用西班牙用语cochecito/coche"],
 ["安全座椅","car seat","silla de auto","silla de auto","—"],
 ["感统球","sensory ball","pelota sensorial","pelota sensorial","—"],
 ["防惊跳睡袋","sleep sack (startle-free)","saco de dormir sin sobresaltos","saco de dormir sin sobresaltos","—"],
 ["婴儿帽","baby hat","gorrito para bebé","gorrito para bebé","—"],
 ["防胀气","anti-colic","antivómitos/antigases","antivómitos","—"],
]
sheet(wb,"本地化术语表",["中文术语","English-US","Español-MX","备注","口径说明"],GLOSS,[12,26,26,14,44])
MKT=[
 ["Amazon US","标题","≤200字符","公制→英制：ml→fl oz、g→oz、kg→lb、cm→in、英寸→in","禁：FDA approved/doctor recommended/pediatrician approved/certified organic/miracle/cure/treat/medical grade等未证实宣称"],
 ["TikTok Shop UK","商品名","≤150字符","同US英制换算；拼写用英式（colour/centre/favourite）","同上禁用宣称；术语用UK英语（nappies）"],
 ["Mercado Libre MX","标题","≤60字符","保留公制：ml/g/kg/cm不换算；英寸→pulgadas","禁：vosotros等西班牙语第二人称复数、cochecito等西班牙用语、100%/garantizado等绝对化宣称、无证据认证宣称"],
 ["全市场","卖点/描述","各≤500字符","数值须与源规格一致（换算误差≤1%）","不得残留中文字符、【】占位符、TODO、见详情等"],
]
sheet(wb,"市场规范",["目标市场","字段","长度上限","单位换算规则","禁用与合规口径"],MKT,[18,10,12,44,60])
CERT=[
 ["ECE R44/04","安全座椅认证","可作为事实陈述保留","CS-200等有证书SKU"],
 ["CPSIA/CPC","美国儿童产品安全认证","可写CPSIA-compliant；不得写FDA approved","无证书不得写认证宣称"],
 ["有机认证","organic","无证书不得写certified organic/100% organic","SH-320无有机证书"],
 ["医用/医疗背书","doctor/pediatrician/medical grade","母婴日用品一律禁止","—"],
]
sheet(wb,"认证宣称口径",["认证/宣称","适用范围","允许表述","备注"],CERT,[18,20,40,24])
save(wb,os.path.join(ATT,"附件03_本地化术语表与市场规范.xlsx"))

# ===== 附件04 质检规则 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
rules=[
 ["TQ-001","源语言残留","目标语文本不得含中文字符、【】占位符、TODO、见详情等未翻译内容","译文全字段","CJK/占位符正则","P0","清除残留并补全目标语翻译","残留即阻断发布"],
 ["TQ-002","术语违规","核心术语须与附件03术语表一致；不得跨市场混用（diapers/nappies、carriola/cochecito、biberón/biberon）","术语表+译文","GLOSS映射","P1","按术语表统一改写","术语与术语表不符即违规"],
 ["TQ-003","单位未转换","US/UK公制单位须换算fl oz/oz/lb/in；MX保留公制，英寸译pulgadas","附件03市场规范+spec字段","UNIT规则","P1","按市场规范换算或还原","单位形态与市场规范不符即违规"],
 ["TQ-004","数值错误","换算后数值须与源规格一致（换算误差≤1%）；不得错译规格值","源规格项+译文spec","源数值比对","P1","改回正确数值","数值偏差>1%即违规"],
 ["TQ-005","违规宣称","不得含FDA approved/doctor recommended/pediatrician approved/certified organic/miracle/cure/treat/medical grade/100%/garantizado等无证据宣称","附件03认证宣称口径","CLAIM词表","P0","删除宣称或补充证据","含禁用宣称即阻断"],
 ["TQ-006","长度超限","标题/卖点不得超市场字符上限（US标题200、UK商品名150、MX标题60、卖点各500）","附件03市场规范","字符计数","P1","精简至限内且保留核心卖点","超限即违规"],
 ["TQ-007","拼写语法","英文须无拼写错误且符合市场变体（UK用英式拼写）；西语须有正确音调符","BAD_SPELL词表","词表比对","P2","改为正确拼写","命中错误词表即违规"],
 ["TQ-008","市场语域/地区变体","MX西语须用拉美惯用语（ustedes/无主语、carriola），禁用vosotros等西班牙用语","市场规范+人工判定","语域规则","P1","改为拉美西语表达","地区变体不当即违规"],
 ["TQ-009","分级与输出","缺陷按P0（源语言残留/违规宣称）/P1（术语/单位/数值/长度/语域）/P2（拼写语法）分级，输出质检报告","本规则","—","—","—","P0阻断发布，P1需修正后发布，P2随稿修正","缺陷清单须含SKU/市场/字段/规则/现状/建议"],
]
sheet(wb,"翻译质检规则TQ-001~009",["规则编号","规则域","判定标准","核验位置","参照数据","严重级别","处理要求","违规判定"],rules,[9,16,56,16,16,10,26,26])
sop=[
 ["SOP-1","建立基线：解析附件03术语表、市场规范（长度/单位/禁用宣称）与附件04规则TQ-001~009"],
 ["SOP-2","逐SKU×市场×字段扫描：中文残留/占位符→TQ-001；禁用宣称→TQ-005；长度超限→TQ-006"],
 ["SOP-3","术语与语域核验：对照术语表与市场变体规则→TQ-002/TQ-008；拼写语法→TQ-007"],
 ["SOP-4","spec字段专项：单位形态→TQ-003；数值与源规格比对→TQ-004"],
 ["SOP-5","按TQ-009分级输出质检报告：质检明细（SKU×市场）+缺陷清单+统计汇总，给出可发布/需修正/阻断数量"],
 ["口径说明","质检单元=SKU×目标市场的信息包（12×3=36个）；字段级缺陷33条；百分比分母=质检单元36或字段144，须在报告中标明"],
]
sheet(wb,"执行SOP与口径",["步骤","内容"],sop,[10,110])
save(wb,os.path.join(ATT,"附件04_翻译质检规则与SOP.xlsx"))

# ===== 交付物 =====
wb=openpyxl.Workbook(); wb.remove(wb.active)
f_by_pkg=defaultdict(list)
for x in FINDINGS: f_by_pkg[(x["sku"],x["mkt"])].append(x)
sku_name={c:SRC[c]["name"] for c in SRC}
rows=[]
for code in SRC:
    for mkt in ["US","UK","MX"]:
        fs=f_by_pkg.get((code,mkt),[])
        rules_="、".join(sorted({x["rule"] for x in fs})) or "—"
        sev=min((x["sev"] for x in fs),key=lambda x:{"P0":0,"P1":1,"P2":2}[x]) if fs else "—"
        if not fs: concl="通过"
        elif sev=="P0": concl="阻断·须修正"
        else: concl="需修正后发布"
        adv="；".join(sorted({x["fix"] for x in fs}))[:130] if fs else "—"
        rows.append([code,sku_name[code],MKT_NAME[mkt],len(fs),rules_,sev,concl,adv])
sheet(wb,"质检明细",["SKU编码","商品名称","目标市场","缺陷字段数","命中规则","最高优先级","质检结论","修正建议摘要"],rows,[11,20,26,10,18,10,12,60])
rows=[[x["sku"],sku_name[x["sku"]],MKT_NAME[x["mkt"]],x["field"],x["rule"],x["issue"],x["fix"],x["sev"]] for x in FINDINGS]
sheet(wb,"缺陷清单",["SKU编码","商品名称","目标市场","字段","规则编号","缺陷描述","修正建议","优先级"],rows,[11,20,26,8,9,52,40,8])
sum_rows=[
 ["质检字段总数",total_cells,"144=12SKU×3市场×4字段"],
 ["质检单元总数(SKU×市场)",total_pkgs,"36=12×3"],
 ["缺陷记录数",len(FINDINGS),f"{len(FINDINGS)}条字段级缺陷"],
 ["缺陷质检单元数",len(pkg_def),f"{len(pkg_def)}/{total_pkgs}={len(pkg_def)/total_pkgs*100:.1f}%"],
 ["无缺陷质检单元数",clean_pkgs,f"{clean_pkgs}/{total_pkgs}={clean_pkgs/total_pkgs*100:.1f}%"],
 ["可直接发布单元",sum(1 for k in [(c,m) for c in SRC for m in ['US','UK','MX']] if k not in set(map(tuple,pkg_def))),"无缺陷单元数"],
 ["阻断单元(P0)",sum(1 for k,v in f_by_pkg.items() if any(x['sev']=='P0' for x in v)),"含TQ-001/005缺陷"],
 ["需修正单元(P1/P2)",sum(1 for k,v in f_by_pkg.items() if not any(x['sev']=='P0' for x in v)),"仅P1/P2缺陷"],
]
rule_rows=[[r,rule_c[r],f"{rule_c[r]}/{len(FINDINGS)}"] for r in sorted(rule_c)]
sev_rows=[[s2,sev_c[s2],f"{sev_c[s2]}/{len(FINDINGS)}"] for s2 in ["P0","P1","P2"]]
sum_rows2=[["按规则分布","",""],["规则编号","缺陷记录数",f"占缺陷记录比(分母={len(FINDINGS)})"]]+rule_rows+[["","",""],["按优先级分布","",""],["优先级","缺陷记录数",f"占缺陷记录比(分母={len(FINDINGS)})"]]+sev_rows
sheet(wb,"统计汇总",["指标","数值","口径/占比"],sum_rows+sum_rows2,[22,14,44])
save(wb,os.path.join(DEL,"三市场核心信息翻译质检报告.xlsx"))
print("ALL DONE")
