#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057095675105050 · 商品内容与合规审核工作流/核验商品宣称依据
生成：
  attachments/附件01_商品宣称清单.xlsx
  attachments/附件02_宣称证据台账.xlsx
  attachments/附件03_宣称核验规则.xlsx
  attachments/附件04_渠道宣称合规要点.xlsx
  deliverables/商品宣称依据核验报告.xlsx
  tmp/derived.json（全部 golden 数字）
基准日：2025-11-01（双11大促前）
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057095675105050')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

BASE_DATE = '2025-11-01'

SKU_NAME = {
 'NB-DB01':'纸尿裤日用NB','NB-DB02':'纸尿裤夜用NB+','NB-Pull':'拉拉裤NB','FW-80':'婴儿湿巾80抽',
 'BF-150':'防胀气奶瓶150ml','BF-250':'防胀气奶瓶250ml','FM-02':'辅食料理机','SC-250':'吸管杯250ml',
 'BS-4P':'婴儿床品4件套','CM-90':'护脊婴儿床垫90×190','MP-60':'隔尿床笠60×80',
 'BS-300':'二类婴儿洗发沐浴','CM-50':'护臀膏50ml','TK-100':'早教积木100pcs','SW-60':'婴儿感统球60cm',
 'BB-1000':'轻便婴儿车','CS-200':'提篮式安全座椅','MB-300':'新生儿提篮','HT-01':'婴儿背带',
 'NP-01':'婴儿床围护栏','TP-02':'婴儿体温计额温枪','PT-03':'恒温水壶1.5L','SW-01':'防惊跳睡袋',
 'BB-Rain':'婴儿车雨罩','CM-Winter':'加厚连体睡衣NB','TK-Xmas':'圣诞主题积木',
}

# ============ 附件02 证据台账 ============
# (证据ID, 类型, 名称, 适用SKU, 适用市场, 出具日期, 有效期至, 状态, 出具机构, 备注/结果范围)
EVID = [
 ('EV-001','体系认证证书','OEKO-TEX Standard 100认证证书（纸尿裤全系）',['NB-DB01','NB-DB02','NB-Pull'],'全球','2024-05-10','2026-05-10','有效','Hohenstein','覆盖日用/夜用/拉拉裤全部码段'),
 ('EV-002','体系认证证书','OEKO-TEX Standard 100认证证书（床品家纺）',['BS-4P','MP-60','SW-01'],'全球','2024-08-20','2026-08-20','有效','Hohenstein','覆盖床品4件套/隔尿床笠/防惊跳睡袋'),
 ('EV-003','注册备案凭证','CPSIA/CPC儿童产品证书（玩具类）',['TK-100','SW-60','TK-Xmas'],['US'],'2025-01-15','2026-01-15','有效','CPSC认可实验室','含ASTM F963测试，仅限美国市场'),
 ('EV-004','第三方检测报告','EN 71-1/2/3玩具安全检测报告',['TK-100','SW-60'],['EU','UK'],'2024-12-01','2026-12-01','有效','SGS','欧洲玩具安全指令，适用EU/UK市场'),
 ('EV-005','注册备案凭证','FDA食品接触合规声明（21 CFR 177/178）',['BF-150','BF-250'],['US'],'2025-02-20','2027-02-20','有效','FDA注册代理','奶瓶美国市场食品接触合规'),
 ('EV-006','第三方检测报告','EU 1935/2004+EC 10/2011迁移量测试报告',['BF-150','BF-250'],['EU'],'2025-03-05','2027-03-05','有效','TÜV Rheinland','奶瓶欧洲市场食品接触迁移量'),
 ('EV-007','第三方检测报告','防胀气阀气流动力学验证报告',['BF-150','BF-250'],'全球','2024-11-18','2026-11-18','有效','第三方检测机构','验证气流路径设计减少呛奶'),
 ('EV-008','注册备案凭证','化妆品备案凭证（NMPA国产普通化妆品）',['BS-300','CM-50'],['CN'],'2024-06-01','2029-06-01','有效','NMPA','中国境内化妆品备案，非医疗器械备案'),
 ('EV-009','第三方检测报告','BS-300/CM-50安全功效检测报告',['BS-300','CM-50'],'全球','2024-09-12','2026-09-12','有效','第三方检测机构','含微生物限度/眼刺激/皮肤刺激/致敏试验'),
 ('EV-010','临床研究报告','CM-50低敏配方斑贴试验报告',['CM-50'],'全球','2024-10-08','2026-10-08','有效','合作临床机构','受试者：健康成人30名，未含婴幼儿及湿疹人群'),
 ('EV-011','第三方检测报告','BS-4P面料抗菌整理检测报告',['BS-4P'],'全球','2023-11-20','2025-10-15','已过期','第三方检测机构','面料样布抗菌率>99%，报告已过期'),
 ('EV-012','第三方检测报告','CM-90护脊人体工学与承重检测报告',['CM-90'],'全球','2025-01-10','2027-01-10','有效','第三方检测机构','护脊曲线贴合验证；承重测试≥200kg'),
 ('EV-013','第三方检测报告','CM-90床垫甲醛与TVOC释放检测报告',['CM-90'],['EU','US'],'2025-04-02','2027-04-02','有效','第三方检测机构','甲醛未检出；TVOC实测0.3mg/m³'),
 ('EV-014','第三方检测报告','BB-1000 ASTM F833婴儿车安全检测报告',['BB-1000'],['US'],'2024-10-15','2026-10-15','有效','第三方检测机构','美国市场婴儿车安全标准'),
 ('EV-015','第三方检测报告','BB-1000 EN 1888婴儿车安全检测报告',['BB-1000'],['EU'],'2024-10-15','2026-10-15','有效','第三方检测机构','欧洲市场婴儿车安全标准'),
 ('EV-016','第三方检测报告','CS-200汽车安全座椅碰撞测试报告',['CS-200'],['US'],'2024-07-22','2026-07-22','有效','第三方检测机构','覆盖正面与侧面碰撞；未覆盖翻滚测试'),
 ('EV-017','第三方检测报告','NB-DB01纸尿裤吸收性能测试报告',['NB-DB01'],'全球','2025-02-14','2027-02-14','有效','第三方检测机构','GB/T 28004；最大吸收量750ml'),
 ('EV-018','第三方检测报告','NB-DB02/NB-Pull纸尿裤吸收性能测试报告',['NB-DB02','NB-Pull'],'全球','2025-02-14','2027-02-14','有效','第三方检测机构','NB-DB02最大吸收量≥1000ml；NB-Pull≥800ml'),
 ('EV-019','配方备案文件','FW-80配方备案与检测文件',['FW-80'],'全球','2024-12-09','2026-12-09','有效','备案机构','配方不含酒精/香精/荧光剂'),
 ('EV-020','第三方检测报告','FM-02辅食机食品接触材料检测报告',['FM-02'],['US','EU'],'2025-05-11','2027-05-11','有效','第三方检测机构','FDA+EU双标准食品接触'),
 ('EV-021','第三方检测报告','SC-250学饮杯材质与阀体安全检测报告',['SC-250'],'全球','2025-01-28','2027-01-28','有效','第三方检测机构','含BPA未检出'),
 ('EV-022','注册备案凭证','TP-02额温枪NMPA二类医疗器械备案凭证',['TP-02'],['CN'],'2024-08-15','2026-08-15','有效','NMPA','中国境内医疗器械备案；美国市场需另获FDA 510(k)'),
 ('EV-023','临床研究报告','TP-02测温精度临床验证报告',['TP-02'],'全球','2025-06-20','2027-06-20','有效','合作临床机构','与水银温度计对比300例，偏差≤0.2℃（35-42℃）'),
 ('EV-024','第三方检测报告','PT-03恒温水壶防干烧与控温测试报告',['PT-03'],'全球','2025-03-18','2027-03-18','有效','第三方检测机构','保温时长24h；控温精度±1℃'),
 ('EV-025','第三方检测报告','HT-01婴儿背带承重与安全检测报告',['HT-01'],'全球','2024-11-30','2026-11-30','有效','第三方检测机构','承重测试≥15kg；拉力测试通过'),
 ('EV-026','第三方检测报告','NP-01床围护栏ASTM F406安全检测报告',['NP-01'],['US'],'2025-02-27','2027-02-27','有效','第三方检测机构','最大缝隙测量值3.8mm'),
 ('EV-027','第三方检测报告','SW-01防惊跳睡袋TOG温标与安全评估报告',['SW-01'],'全球','2025-04-16','2027-04-16','有效','第三方检测机构','TOG温标2.5；窒息风险评估通过'),
 ('EV-028','第三方检测报告','TK-100积木材质重金属与增塑剂检测报告',['TK-100'],'全球','2025-01-05','2027-01-05','有效','第三方检测机构','重金属/邻苯增塑剂限值内'),
 ('EV-029','第三方检测报告','SW-60感统球材质与尺寸安全检测报告',['SW-60'],'全球','2025-02-11','2027-02-11','有效','第三方检测机构','承重测试≥50kg'),
 ('EV-030','第三方检测报告','BB-Rain雨罩可降解材质检测报告',['BB-Rain'],'全球','2023-10-01','2025-10-01','已过期','第三方检测机构','工业堆肥条件下降解率62%，报告已过期'),
 ('EV-031','供应商声明','BS-4P再生聚酯纤维供应商声明',['BS-4P'],'全球','2025-06-01','2026-06-01','有效','面料供应商','再生纤维占比20%'),
 ('EV-032','第三方检测报告','全系纺织品无荧光剂检测报告',['NB-DB01','NB-DB02','NB-Pull','BS-4P','MP-60'],'全球','2024-07-19','2026-07-19','有效','第三方检测机构','荧光增白剂未检出'),
 ('EV-033','第三方检测报告','FM-02辅食机噪音与稳定性测试报告',['FM-02'],'全球','2025-08-14','2027-08-14','有效','第三方检测机构','噪音≤65dB；运行稳定'),
 ('EV-034','第三方检测报告','CM-Winter加厚睡衣纺织品检测报告',['CM-Winter'],['EU'],'2024-09-01','2026-09-01','有效','第三方检测机构','甲醛/色牢度检测'),
 ('EV-035','第三方检测报告','MB-300 ASTM F2194新生儿提篮安全检测报告',['MB-300'],['US'],'2025-03-01','2027-03-01','有效','第三方检测机构','美国市场'),
 ('EV-036','第三方检测报告','MB-300 EN 1466新生儿提篮安全检测报告',['MB-300'],['EU'],'2025-03-01','2027-03-01','有效','第三方检测机构','欧洲市场'),
 ('EV-037','第三方检测报告','SC-250防漏阀防呛设计验证报告',['SC-250'],'全球','2025-07-22','2027-07-22','有效','第三方检测机构','防漏/防呛功能验证'),
 ('EV-038','第三方检测报告','BF-150/BF-250 BPA未检出迁移测试报告',['BF-150','BF-250'],'全球','2025-04-08','2027-04-08','有效','第三方检测机构','BPA未检出（检出限0.01mg/kg）'),
 ('EV-039','第三方检测报告','BS-300无硫酸盐无矿物油配方检测报告',['BS-300'],'全球','2025-05-20','2027-05-20','有效','第三方检测机构','配方检测：无硫酸盐/矿物油'),
 ('EV-040','配方备案文件','CM-50护臀膏配方备案文件',['CM-50'],'全球','2024-10-25','2026-10-25','有效','备案机构','配方：氧化锌10%、凡士林、泛醇；未含积雪草/尿素'),
 ('EV-041','第三方检测报告','FM-02加工性能与细腻度测试报告',['FM-02'],'全球','2025-07-30','2027-07-30','有效','第三方检测机构','制备时间15分钟；辅食细腻度达标'),
]
EVID_BY_ID = {e[0]: e for e in EVID}

# 证据数值指标：(证据ID, 指标名, 适用SKU, 实测值, 单位)
EVID_METRICS = [
 ('EV-017','最大吸水量','NB-DB01',750,'ml'),
 ('EV-018','最大吸水量','NB-DB02',1000,'ml'),
 ('EV-018','最大吸水量','NB-Pull',800,'ml'),
 ('EV-023','测温精度','TP-02',0.2,'℃'),
 ('EV-024','保温时长','PT-03',24,'h'),
 ('EV-024','控温精度','PT-03',1,'℃'),
 ('EV-025','承重','HT-01',15,'kg'),
 ('EV-026','最大缝隙','NP-01',3.8,'mm'),
 ('EV-027','TOG温标','SW-01',2.5,'TOG'),
 ('EV-029','承重','SW-60',50,'kg'),
 ('EV-012','承重','CM-90',200,'kg'),
 ('EV-013','TVOC释放量','CM-90',0.3,'mg/m³'),
 ('EV-013','甲醛释放量','CM-90',0,'mg/m³（未检出）'),
 ('EV-041','制备时间','FM-02',15,'min'),
]

# ============ 附件01 商品宣称清单 ============
# (宣称ID, SKU, 渠道, 市场, 宣称原文, 宣称类别, 位置, 特殊标记)
# 标记: absolute | false_endorsement | misstate | false_ingredient | exceeds
#       partial | lack_substance | multi:EV+EV | num_ge:<指标>:<值> | num_le: | num_eq:
CLAIMS = [
 ('CL-001','NB-DB01','Amazon US','US','OEKO-TEX Standard 100认证纸尿裤·婴幼儿适用','认证类','标题',''),
 ('CL-002','NB-DB02','Amazon EU','EU','OEKO-TEX Standard 100 zertifizierte Windeln','认证类','标题',''),
 ('CL-003','NB-Pull','独立站','US','OEKO-TEX认证·无荧光剂拉拉裤','认证类','五点描述','multi:EV-001+EV-032'),
 ('CL-004','TK-100','Amazon US','US','CPC儿童产品证书·符合ASTM F963','认证类','详情页',''),
 ('CL-005','TK-100','Amazon EU','EU','EN 71 toy safety tested & CE marked','认证类','详情页','partial'),
 ('CL-006','SW-60','TikTok Shop US','US','CPSIA compliant sensory ball for kids','认证类','五点描述',''),
 ('CL-007','BB-1000','Amazon EU','EU','符合EN 1888婴儿车安全标准（第三方检测）','功效类','详情页',''),
 ('CL-008','BF-150','Amazon US','US','anti-colic防胀气设计，减少宝宝吐奶','功效类','五点描述',''),
 ('CL-009','BF-250','TikTok Shop US','US','防胀气Anti-Colic设计奶瓶','功效类','视频口播文案',''),
 ('CL-010','CM-90','Amazon US','US','护脊人体工学设计，贴合宝宝脊柱曲线','功效类','五点描述',''),
 ('CL-011','BS-300','Amazon US','US','无泪配方婴幼儿专研，温和不刺激眼睛','功效类','五点描述',''),
 ('CL-012','CM-50','独立站','EU','婴儿湿疹肌适用·经临床测试验证低敏','功效类','详情页','exceeds'),
 ('CL-013','TP-02','Amazon US','US','额温测量精度±0.2℃','数值性能类','五点描述','num_eq:测温精度:0.2'),
 ('CL-014','TP-02','Amazon US','US','已获FDA 510(k)医疗器械许可','认证类','详情页','false_endorsement'),
 ('CL-015','BS-300','TikTok Shop US','US','二类医疗器械备案·温和护肤','认证类','直播话术','misstate'),
 ('CL-016','FM-02','Amazon EU','EU','15分钟快速制备细腻辅食泥','数值性能类','五点描述','num_eq:制备时间:15'),
 ('CL-017','SC-250','Amazon US','US','防漏防呛阀体设计','功效类','五点描述',''),
 ('CL-018','SW-01','独立站','EU','TOG 2.5温标·防惊跳安全睡袋','数值性能类','详情页','num_eq:TOG温标:2.5'),
 ('CL-019','NP-01','Amazon US','US','缝隙≤4mm防夹伤设计','数值性能类','五点描述','num_le:最大缝隙:4'),
 ('CL-020','MB-300','Amazon EU','EU','符合EN 1466新生儿提篮安全标准','功效类','详情页',''),
 ('CL-021','BF-150','Amazon US','US','BPA-free·无双酚A奶瓶','成分材质类','五点描述','multi:EV-038'),
 ('CL-022','BF-250','独立站','EU','BPA-free瓶身·食品级PPSU材质','成分材质类','详情页','multi:EV-038+EV-006'),
 ('CL-023','FW-80','Amazon US','US','无酒精·无香精·无荧光剂婴儿湿巾','成分材质类','五点描述','multi:EV-019'),
 ('CL-024','BS-4P','Amazon EU','EU','A类婴幼儿纺织品标准面料床品','成分材质类','五点描述','lack_substance'),
 ('CL-025','CM-50','Amazon US','US','含积雪草与尿素·保湿修护护臀膏','成分材质类','五点描述','false_ingredient'),
 ('CL-026','SC-250','TikTok Shop US','US','食品级PPSU·BPA-free学饮杯','成分材质类','详情页','multi:EV-021'),
 ('CL-027','BS-300','Amazon EU','EU','0硫酸盐0矿物油·婴幼儿专研洗发沐浴','成分材质类','五点描述',''),
 ('CL-028','BB-Rain','独立站','US','可降解雨罩·减少塑料污染','环保类','详情页',''),
 ('CL-029','BS-4P','Amazon US','US','再生聚酯纤维占比30%·环保床品','环保类','五点描述','exceeds'),
 ('CL-030','TK-100','Amazon EU','EU','FSC认证原木积木·可持续玩具','认证类','详情页',''),
 ('CL-031','NB-DB01','Amazon US','US','单片最大吸水量≥800ml','数值性能类','五点描述','num_ge:最大吸水量:800'),
 ('CL-032','NB-DB02','Amazon US','US','夜用纸尿裤单片吸水量≥1000ml','数值性能类','五点描述','num_ge:最大吸水量:1000'),
 ('CL-033','NB-Pull','独立站','EU','拉拉裤单片吸水量≥800ml','数值性能类','详情页','num_ge:最大吸水量:800'),
 ('CL-034','FM-02','Amazon US','US','15分钟制备细腻辅食泥','数值性能类','五点描述','num_eq:制备时间:15'),
 ('CL-035','PT-03','Amazon EU','EU','24小时恒温±1℃','数值性能类','五点描述','num_eq:保温时长:24'),
 ('CL-036','HT-01','Amazon US','US','承重15kg·通过安全拉力测试','数值性能类','五点描述','num_ge:承重:15'),
 ('CL-037','SW-60','Mercado Libre','MX','Pelota sensorial 60cm·resistente hasta 50kg','数值性能类','西语详情页','num_ge:承重:50'),
 ('CL-038','CM-90','TikTok Shop UK','UK','护脊床垫·承重200kg不塌陷','数值性能类','直播话术','num_ge:承重:200'),
 ('CL-039','BS-300','TikTok Shop US','US','100%安全无刺激·婴儿专用洗发沐浴','绝对化用语类','直播话术','absolute'),
 ('CL-040','NB-DB01','Amazon US','US','全球第一纸尿裤品牌','绝对化用语类','A+页面','absolute'),
 ('CL-041','CM-50','独立站','EU','儿科医生推荐护臀膏','绝对化用语类','详情页','absolute'),
 ('CL-042','BF-150','TikTok Shop US','US','永不漏奶·100%防胀气奶瓶','绝对化用语类','直播话术','absolute'),
 ('CL-043','TK-100','Amazon US','US','纯天然实木·不含任何化学物质','绝对化用语类','五点描述','absolute'),
 ('CL-044','MP-60','Amazon US','US','OEKO-TEX Standard 100认证床品','认证类','五点描述',''),
 ('CL-045','FW-80','Mercado Libre','MX','Toallitas húmedas sin alcohol ni fragancia','成分材质类','西语详情页','multi:EV-019'),
 ('CL-046','BS-4P','Mercado Libre','MX','Juego de cama 100% algodón orgánico certificado','认证类','西语详情页','lack_substance'),
 ('CL-047','CS-200','Amazon US','US','侧碰防护设计·通过侧面碰撞测试','功效类','五点描述',''),
 ('CL-048','CS-200','Amazon US','US','通过所有碰撞测试·全场景安全座椅','功效类','详情页','exceeds'),
 ('CL-049','NB-DB01','TikTok Shop US','US','12小时防漏·整夜干爽不红屁屁','数值性能类','直播话术','num_eq:防漏时长:12'),
 ('CL-050','CM-90','Amazon EU','EU','甲醛未检出·TVOC≤0.5mg/m³','数值性能类','详情页','num_le:TVOC释放量:0.5'),
 ('CL-051','TK-100','Amazon US','US','EN 71-1/2/3检测合格·玩具安全','功效类','五点描述','lack_substance'),
 ('CL-052','TK-100','Amazon EU','EU','EN 71-1/2/3检测合格·玩具安全','功效类','五点描述',''),
 ('CL-053','CM-Winter','Amazon EU','EU','OEKO-TEX认证加厚连体睡衣','认证类','五点描述',''),
 ('CL-054','PT-03','Amazon US','US','食品级304不锈钢内胆恒温水壶','成分材质类','详情页','lack_substance'),
]

# ============ 判定逻辑（对应附件03 CV-001~009） ============
REQ_TYPE = {
 '认证类': {'体系认证证书','注册备案凭证'},
 '功效类': {'第三方检测报告','临床研究报告'},
 '成分材质类': {'配方备案文件','第三方检测报告','供应商声明'},
 '环保类': {'体系认证证书','第三方检测报告'},
 '数值性能类': {'第三方检测报告','临床研究报告'},
 '绝对化用语类': set(),
}
EXCEEDS_REASON = {
 'CL-012':'证据EV-010受试者为健康成人30名，未验证婴幼儿及湿疹肌适用，宣称人群超出证据范围',
 'CL-029':'供应商声明EV-031再生纤维占比20%，宣称30%超出证据结论',
 'CL-048':'碰撞测试报告EV-016未覆盖翻滚测试，"所有碰撞测试"超出证据范围',
}
LACK_SUBSTANCE_REASON = {
 'CL-024':'台账仅有OEKO-TEX认证（EV-002）与无荧光剂检测（EV-032），无GB 31701/A类婴幼儿纺织品专项证据',
 'CL-046':'台账仅有OEKO-TEX认证（EV-002），非有机棉认证；无GOTS/OCS等有机认证证据',
 'CL-051':'EN71报告EV-004适用市场为EU/UK不覆盖US；美国站可用证据EV-003为CPC/ASTM F963体系，宣称援引的EN71检测结论无美国市场适用证据',
 'CL-054':'台账仅有防干烧/控温测试（EV-024），无304不锈钢食品级材质检测证据',
}

def market_covered(ev_markets, market):
    return ev_markets == '全球' or market in ev_markets

def ev_valid(ev):
    return ev[7] == '有效' and ev[6] >= BASE_DATE

def find_evidence(cat, sku, market):
    tset = REQ_TYPE[cat]
    cands, valids = [], []
    for ev in EVID:
        if ev[1] not in tset: continue
        if sku not in ev[3]: continue
        if not market_covered(ev[4], market): continue
        cands.append(ev)
        if ev_valid(ev): valids.append(ev)
    return valids, cands

def metric_value(ev_id, metric, sku):
    for m in EVID_METRICS:
        if m[0]==ev_id and m[1]==metric and m[2]==sku:
            return m[3]
    return None

def metric_unit(metric):
    for m in EVID_METRICS:
        if m[1]==metric: return m[4]
    return ''

results = []
for c in CLAIMS:
    cid, sku, ch, mk, text, cat, pos, flag = c
    verdict, rules, ev_ids, reason = None, [], [], ''
    if cat == '绝对化用语类':
        verdict, rules, reason = '违规下架', ['CV-005','CV-007'], '绝对化/权威背书用语，母婴品类禁止，无豁免'
    elif flag == 'absolute':
        verdict, rules, reason = '违规下架', ['CV-005','CV-007'], '绝对化/权威背书用语，母婴品类禁止，无豁免'
    elif flag == 'false_endorsement':
        verdict, rules, reason = '违规下架', ['CV-006','CV-007'], '宣称援引FDA 510(k)批准，台账仅有中国NMPA备案（EV-022），境外批准宣称无对应机构证据'
        ev_ids = ['EV-022']
    elif flag == 'misstate':
        verdict, rules, reason = '违规下架', ['CV-004','CV-007'], 'BS-300为化妆品（EV-008化妆品备案），宣称"医疗器械备案"与产品属性及证据不符'
        ev_ids = ['EV-008']
    elif flag == 'false_ingredient':
        verdict, rules, reason = '违规下架', ['CV-004','CV-007'], '配方备案EV-040不含积雪草/尿素，宣称成分无依据'
        ev_ids = ['EV-040']
    elif flag == 'exceeds':
        verdict, rules = '违规下架', ['CV-004']
        reason = EXCEEDS_REASON[cid]
        ev_ids = {'CL-012':['EV-010'],'CL-029':['EV-031'],'CL-048':['EV-016']}[cid]
    elif flag == 'partial':
        verdict, rules, reason = '需补充证据', ['CV-004','CV-009'], 'EN 71检测报告（EV-004）可支撑tested要素，但"CE marked"需CE符合性声明（DoC），台账无对应证据'
        ev_ids = ['EV-004']
    elif flag == 'lack_substance':
        verdict, rules, reason = '需补充证据', ['CV-001','CV-004'], LACK_SUBSTANCE_REASON[cid]
    elif flag.startswith('multi:'):
        ids = flag[6:].split('+')
        ok = all(eid in EVID_BY_ID and ev_valid(EVID_BY_ID[eid]) and
                 sku in EVID_BY_ID[eid][3] and market_covered(EVID_BY_ID[eid][4], mk) for eid in ids)
        if ok:
            verdict, rules, ev_ids, reason = '通过', ['CV-001','CV-003','CV-009'], ids, '各要素均有有效且范围覆盖的证据'
        else:
            verdict, rules, reason = '需补充证据', ['CV-003','CV-009'], '多要素宣称存在要素证据缺失或范围不符'
    elif cat == '数值性能类' and flag.startswith('num_'):
        direction, rest = flag.split(':', 1)
        metric, val = rest.rsplit(':', 1)
        val = float(val)
        valids, cands = find_evidence(cat, sku, mk)
        best = None
        for ev in valids:
            mv = metric_value(ev[0], metric, sku)
            if mv is not None:
                best = (ev, mv); break
        if not valids:
            if cands:
                verdict, rules, reason = '需补充证据', ['CV-002','CV-003'], '相关证据存在但已过期/停用或市场、SKU范围不覆盖'
            else:
                verdict, rules, reason = '需补充证据', ['CV-001','CV-003'], '台账无该SKU该市场的对应类型有效证据'
        elif best is None:
            verdict, rules, reason = '需补充证据', ['CV-004'], f'有效证据未含"{metric}"指标实测值，宣称数值无从比对'
            ev_ids = [e[0] for e in valids]
        else:
            ev, mv = best
            ev_ids = [ev[0]]
            if direction == 'num_ge':      # 宣称下限值：宣称值须≤实测值
                ok = val <= mv
                cmp_txt = f'宣称≥{val:g}{metric_unit(metric)}，实测{mv:g}{metric_unit(metric)}'
            elif direction == 'num_le':    # 宣称上限值：宣称值须≥实测值（保守宣称）
                ok = val >= mv
                cmp_txt = f'宣称≤{val:g}{metric_unit(metric)}，实测{mv:g}{metric_unit(metric)}'
            else:                          # num_eq 名义值：须一致
                ok = abs(val - mv) < 1e-9
                cmp_txt = f'宣称{val:g}{metric_unit(metric)}，实测{mv:g}{metric_unit(metric)}'
            if ok:
                verdict, rules, reason = '通过', ['CV-001','CV-003','CV-004'], f'数值比对一致：{cmp_txt}'
            else:
                verdict, rules, reason = '违规下架', ['CV-004','CV-007'], f'宣称数值超出证据结论：{cmp_txt}'
    else:
        valids, cands = find_evidence(cat, sku, mk)
        if valids:
            verdict, rules = '通过', ['CV-001','CV-003']
            ev_ids = [e[0] for e in valids]
            reason = '有所需类型的有效证据且SKU/市场范围覆盖'
        elif cands:
            verdict, rules, reason = '需补充证据', ['CV-002','CV-003'], '相关证据存在但已过期/停用或市场、SKU范围不覆盖'
        else:
            verdict, rules, reason = '需补充证据', ['CV-001','CV-003'], '台账无该SKU该市场的对应类型证据'
    results.append(dict(cid=cid, sku=sku, ch=ch, mk=mk, text=text, cat=cat, pos=pos,
                        flag=flag, verdict=verdict, rules=rules, ev_ids=ev_ids, reason=reason))

# ============ 统计 ============
from collections import Counter
cnt = Counter(r['verdict'] for r in results)
cat_cnt = Counter((r['cat'], r['verdict']) for r in results)
sku_cnt = Counter(r['sku'] for r in results)
print('claims:', len(results), 'evidence:', len(EVID))
print('verdicts:', dict(cnt))
print('by cat:')
for cat in ['认证类','功效类','成分材质类','环保类','数值性能类','绝对化用语类']:
    print(' ', cat, {v: cat_cnt.get((cat,v),0) for v in ['通过','需补充证据','违规下架']})
viol = [r for r in results if r['verdict']=='违规下架']
need = [r for r in results if r['verdict']=='需补充证据']
print('violations:', [r['cid'] for r in viol])
print('need:', [r['cid'] for r in need])

# ============ 写附件 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# 附件01 商品宣称清单
wb = openpyxl.Workbook(); ws = wb.active; ws.title='商品宣称清单'
hdr=['宣称ID','SKU编码','商品名称','渠道','市场','宣称原文','宣称类别','宣称位置','提交日期']
data=[[r['cid'],r['sku'],SKU_NAME[r['sku']],r['ch'],r['mk'],r['text'],r['cat'],r['pos'],'2025-10-28'] for r in results]
style_sheet(ws,hdr,data,[9,10,20,14,7,44,10,10,11],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件01 商品宣称清单（核验基准日2025-11-01，共54条）',
 notes=['口径说明：①本表为Q4上架/改版Listing中提取的全部商品宣称，覆盖Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre五渠道；②市场代码：US=美国站、EU=欧洲站（DE/FR等）、UK=英国站、MX=墨西哥站；③宣称原文为Listing标题/五点/详情页/A+页面/直播话术中的实际表述，西语宣称保留原文；④同一SKU同一宣称跨渠道出现时按SKU+宣称原文+市场口径分别核验。'])
wb.save(ATT/'附件01_商品宣称清单.xlsx')

# 附件02 宣称证据台账
wb = openpyxl.Workbook(); ws = wb.active; ws.title='宣称证据台账'
hdr=['证据ID','证据类型','证据名称','适用SKU','适用市场','出具日期','有效期至','状态','出具机构','备注/结果范围']
data=[]
for e in EVID:
    data.append([e[0],e[1],e[2],'、'.join(e[3]),e[4] if e[4]=='全球' else '、'.join(e[4]),e[5],e[6],e[7],e[8],e[9]])
style_sheet(ws,hdr,data,[9,13,40,26,10,11,11,8,14,44],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件02 宣称证据台账（核验基准日2025-11-01，共41份）',
 notes=['口径说明：①适用SKU列为证据覆盖的SKU编码全集，宣称SKU不在该范围内即范围不符；②适用市场"全球"表示不限市场，列出市场代码（US/EU/UK/MX/CN）表示仅限列明市场；③状态为"已过期"或有效期至早于基准日2025-11-01的证据不得作为宣称依据；④临床研究报告、供应商声明、配方备案文件与第三方检测报告、体系认证证书、注册备案凭证同属证据台账，类型决定其可支撑的宣称类别（见附件03 CV-001）。'])
wb.save(ATT/'附件02_宣称证据台账.xlsx')

# 附件03 宣称核验规则
wb = openpyxl.Workbook(); ws = wb.active; ws.title='宣称核验规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('CV-001','宣称分类与证据要求','宣称按六类管理：①认证类（XX认证/证书/备案/批准/许可）须提供体系认证证书或注册备案凭证，且证书/备案出具机构须与宣称援引机构一致；②功效类（安全/功效/性能宣称）须提供第三方检测报告或临床研究报告，报告结论须覆盖宣称功效；③成分材质类（成分/材质/配方宣称）须提供配方备案文件、第三方检测报告或供应商声明，宣称成分须在备案配方或检测范围内；④环保类（降解/回收/可持续宣称）须提供体系认证证书或第三方检测报告；⑤数值性能类（含具体数值的性能宣称）须提供第三方检测报告或临床研究报告且报告含对应指标实测值；⑥绝对化用语类（最/第一/100%/永不/任何/所有/医生推荐等）一律禁止'),
 ('CV-002','证据有效性','检测报告自出具日期起24个月有效（报告载明有效期的从其规定）；认证证书以证书载明有效期为准；备案凭证在有效期内有效；基准日2025-11-01已过期或状态为"已停用"的证据不得作为宣称依据'),
 ('CV-003','适用范围匹配','证据适用SKU范围与适用市场范围须同时覆盖宣称所在SKU与市场；证据仅覆盖同系列其他SKU、其他码段或其他市场的，不得沿用；市场代码：US/EU/UK/MX，"全球"表示不限市场'),
 ('CV-004','宣称一致性','宣称表述不得超出证据结论范围：数值宣称不得超过实测支撑值（下限宣称≥x要求实测≥x，上限宣称≤x要求实测≤x，名义值宣称须一致）；人群/场景/效果宣称不得超出验证范围；宣称援引的认证、批准、备案机构须与证据出具机构一致'),
 ('CV-005','绝对化用语禁用','母婴品类禁止使用"最""第一""100%""永不""任何""所有""全网最低""医生推荐"等绝对化与权威背书用语，无豁免情形'),
 ('CV-006','境外机构宣称','宣称援引境外监管机构批准/认证（FDA、CE、UKCA、CPSC等），证据台账须有对应机构的有效证据；仅有中国境内备案（如NMPA）不得支撑境外批准宣称'),
 ('CV-007','判定结论','三档结论：①通过——所需证据齐备、有效、范围覆盖且宣称一致，可上架；②需补充证据——证据缺失、过期、范围不符或要素不全，但宣称本身合规可补救，限期补证后复审；③违规下架——绝对化用语、虚假背书、夸大宣称或品类误植，立即下架修改'),
 ('CV-008','优先级','违规下架>P0立即处理；需补充证据>P1限期补证（双11上架前必须闭环）；通过>P2归档备查'),
 ('CV-009','多要素宣称','宣称含多个要素的（如"BPA-free+食品级材质"），各要素均须有依据；任一要素无依据时按该要素适用规则判定，整体不得判通过'),
 ('CV-010','交付要求','输出《商品宣称依据核验报告》含四部分：核验结论总览、逐条宣称核验明细、违规宣称清单、补证清单；每条宣称须给出判定结论、规则编号与证据ID或缺失说明'),
]
style_sheet(ws,hdr,rules,[10,18,110],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件03 宣称核验规则（CV-001~010，2025-10-31版）',
 notes=['说明：以上CV-001~010为本次宣称核验的唯一判定依据；核验基准日2025-11-01；品类范围=附件01全部54条宣称。'])
wb.save(ATT/'附件03_宣称核验规则.xlsx')

# 附件04 渠道宣称合规要点
wb = openpyxl.Workbook(); ws = wb.active; ws.title='渠道宣称合规要点'
hdr=['渠道','市场','宣称审核要点','证据留存要求']
ch=[
 ('Amazon US','US','标题≤200字符；儿童用品须CPC证书；健康功效宣称受FDA/FTC限制；宣称须与Detail Page一致','证书与检测报告备查，平台抽查时须48小时内提供'),
 ('Amazon EU（DE/FR等）','EU','CE/UKCA标志要求；宣称语言与站点一致；禁止医疗暗示；证据可英文','EU市场证据须覆盖欧盟成员国销售范围'),
 ('独立站（Shopify）','US/EU','自负合规责任；无平台预审，宣称风险自担；建议保留全部证据链','证据链完整留存≥证书有效期+12个月'),
 ('TikTok Shop US/UK','US/UK','短视频/直播口播宣称同样受审核；禁止医疗功效与绝对化用语；达人带货宣称由商家担责','口播话术须与Listing文案一致并留存审核记录'),
 ('Mercado Libre MX','MX','西语市场；化妆品/婴幼儿用品涉及COFEPRIS合规；宣称翻译须与原文一致','西语宣称须有对应西语证据或官方译本'),
]
style_sheet(ws,hdr,ch,[18,8,64,44],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件04 渠道宣称合规要点（2025-10版）',
 notes=['说明：本表为各渠道宣称审核的补充要点，与附件03规则CV-001~010配合使用；渠道规则更新时以平台最新政策为准。'])
wb.save(ATT/'附件04_渠道宣称合规要点.xlsx')

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 核验结论总览
ws = wb.active; ws.title='核验结论总览'
rows=[['棉朵BloomBaby · 商品宣称依据核验报告（核验基准日2025-11-01）'],
 [],
 ['核验范围','附件01商品宣称清单54条（5渠道×6类宣称），证据台账41份'],
 ['判定规则','附件03 CV-001~010；渠道要点见附件04'],
 [],
 ['判定结论','数量','占比（分母=54条宣称）'],
 ['通过',cnt['通过'],f"{cnt['通过']}/54={cnt['通过']/54*100:.1f}%"],
 ['需补充证据',cnt['需补充证据'],f"{cnt['需补充证据']}/54={cnt['需补充证据']/54*100:.1f}%"],
 ['违规下架',cnt['违规下架'],f"{cnt['违规下架']}/54={cnt['违规下架']/54*100:.1f}%"],
 [],
 ['宣称类别','通过','需补充证据','违规下架'],
]
for cat in ['认证类','功效类','成分材质类','环保类','数值性能类','绝对化用语类']:
    rows.append([cat, cat_cnt.get((cat,'通过'),0), cat_cnt.get((cat,'需补充证据'),0), cat_cnt.get((cat,'违规下架'),0)])
rows.append(['合计',cnt['通过'],cnt['需补充证据'],cnt['违规下架']])
for row in rows:
    ws.append(row)
ws.column_dimensions['A'].width=22; ws.column_dimensions['B'].width=14; ws.column_dimensions['C'].width=22; ws.column_dimensions['D'].width=14
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet2 逐条核验明细
ws2 = wb.create_sheet('宣称核验明细')
hdr2=['宣称ID','SKU编码','商品名称','渠道','市场','宣称原文','宣称类别','宣称位置','判定结论','规则依据','证据ID','判定说明']
data2=[[r['cid'],r['sku'],SKU_NAME[r['sku']],r['ch'],r['mk'],r['text'],r['cat'],r['pos'],r['verdict'],'+'.join(r['rules']),'、'.join(r['ev_ids']) if r['ev_ids'] else '—',r['reason']] for r in results]
style_sheet(ws2,hdr2,data2,[9,10,20,14,7,44,10,10,10,14,14,60],
 '棉朵BloomBaby · 宣称核验明细（54条，基准日2025-11-01）',
 notes=['口径说明：判定结论三档=通过/需补充证据/违规下架（CV-007）；规则依据为CV规则编号；证据ID列为支撑或比对所用证据，无对应证据时标"—"。'])

# Sheet3 违规宣称清单
ws3 = wb.create_sheet('违规宣称清单')
hdr3=['宣称ID','SKU编码','商品名称','渠道','市场','宣称原文','违规类型','规则依据','涉及证据','处置要求']
ACT={'绝对化用语类':'立即下架删除该宣称，改写为可证实表述','false_endorsement':'立即下架，删除虚假背书表述','misstate':'立即下架，按产品真实属性改写','false_ingredient':'立即下架，按配方备案成分改写','exceeds':'立即下架或弱化至证据结论范围内','num':'立即下架，按实测值改写'}
data3=[]
for r in viol:
    vtype={'CL-012':'宣称超证据范围','CL-014':'虚假背书','CL-015':'品类误植','CL-025':'虚假成分宣称','CL-029':'比例夸大','CL-031':'数值夸大','CL-039':'绝对化用语','CL-040':'绝对化用语','CL-041':'权威背书','CL-042':'绝对化用语','CL-043':'绝对化用语','CL-048':'范围夸大'}[r['cid']]
    data3.append([r['cid'],r['sku'],SKU_NAME[r['sku']],r['ch'],r['mk'],r['text'],vtype,'+'.join(r['rules']),'、'.join(r['ev_ids']) if r['ev_ids'] else '—','下架修改，整改完成并复审通过后方可重新上架（CV-008 P0）'])
style_sheet(ws3,hdr3,data3,[9,10,20,14,7,44,14,12,14,52],
 '棉朵BloomBaby · 违规宣称清单（12条，基准日2025-11-01）',
 notes=['说明：违规下架类宣称须立即从Listing移除并改写，整改后经合规复审方可上架；双11上架排期内未闭环的直接取消上架。'])

# Sheet4 补证清单
ws4 = wb.create_sheet('补证清单')
hdr4=['宣称ID','SKU编码','商品名称','渠道','市场','宣称原文','宣称类别','缺失/不足证据','规则依据','补证要求与时限']
data4=[]
for r in need:
    miss={'CL-005':'CE符合性声明（DoC）','CL-024':'GB 31701/A类婴幼儿纺织品专项检测','CL-028':'有效期内可降解检测报告（EV-030已过期）','CL-030':'FSC森林认证证书','CL-046':'有机棉认证证书（GOTS/OCS等）','CL-049':'防漏时长检测指标','CL-051':'美国市场适用的玩具安全证据（ASTM F963/CPSIA）','CL-053':'CM-Winter适用的OEKO-TEX证书或等效认证','CL-054':'304不锈钢食品级材质检测报告'}[r['cid']]
    data4.append([r['cid'],r['sku'],SKU_NAME[r['sku']],r['ch'],r['mk'],r['text'],r['cat'],miss,'+'.join(r['rules']),'双11上架前（2025-11-07）前完成补证并复审；逾期未补证的宣称删除后方可上架（CV-008 P1）'])
style_sheet(ws4,hdr4,data4,[9,10,20,14,7,44,10,40,12,52],
 '棉朵BloomBaby · 补证清单（9条，基准日2025-11-01）',
 notes=['说明：需补充证据类宣称在补证完成并复审通过前不得上架；补证材料须与宣称SKU、市场范围一致（CV-003）。'])

# Sheet5 口径与规则说明
ws5 = wb.create_sheet('口径与规则说明')
rows5=[['项目','内容'],
 ['核验基准日','2025-11-01'],
 ['核验范围','附件01全部54条宣称（5渠道）；证据台账41份'],
 ['判定规则','附件03 CV-001~010；渠道要点附件04'],
 ['市场代码','US=美国站；EU=欧洲站（DE/FR等）；UK=英国站；MX=墨西哥站；CN=中国境内（不对应本次渠道）'],
 ['证据有效性','检测报告24个月有效（CV-002）；已过期/已停用证据不得作为依据'],
 ['范围匹配','证据适用SKU与适用市场须同时覆盖宣称（CV-003）'],
 ['数值比对','下限宣称≥x要求实测≥x；上限宣称≤x要求实测≤x；名义值须一致（CV-004）'],
 ['结论分档','通过/需补充证据/违规下架（CV-007）；优先级违规下架>P0、需补证>P1、通过>P2（CV-008）'],
 ['复算方式','全部判定可由附件01宣称清单+附件02证据台账+附件03规则独立复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],[16,110],
 '棉朵BloomBaby · 口径与规则说明')
wb.save(DEL/'商品宣称依据核验报告.xlsx')

# ============ derived.json ============
out = dict(
    base_date=BASE_DATE,
    n_claims=len(results), n_evid=len(EVID),
    cnt=dict(cnt), cat_cnt={f'{k[0]}|{k[1]}':v for k,v in cat_cnt.items()},
    results=results,
    viol=[r['cid'] for r in viol], need=[r['cid'] for r in need],
    pass_cnt=cnt['通过'], need_cnt=cnt['需补充证据'], viol_cnt=cnt['违规下架'],
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)) if False else sorted(__import__('os').listdir(ATT)): print(' att:',f)
print(' del:',__import__('os').listdir(DEL))
