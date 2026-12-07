#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056412347338550 · 零售产品需求与发布工作流/分析零售业务需求
场景：棉朵BloomBaby 商品中心，2026-01-05 春季新品线「萌芽计划」立项需求分析。
从客户声音+类目经营+竞品情报+候选池，按附件05评估模型筛选立项SKU。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave84_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = W.ASOF
ANALYSIS_DATE = '2026-01-05'
COMPANY = '棉朵BloomBaby'

# ============ 附件01 客户声音数据（90天：工单量+差评评数） ============
# (主题编号, 二级类目, 主题, 工单量, 差评评数, 主要渠道, 典型原文摘要)
TOPICS = [
    ('T01','纸尿裤','尺码偏小/码数不足',312,208,'Amazon US/独立站','"NB码穿到大腿根就漏，NB+太小"'),
    ('T02','纸尿裤','吸水量与夜用漏尿',98,76,'Amazon US/EU','"夜用12小时后尿垫鼓包"'),
    ('T03','纸尿裤','包装破损与密封性',76,54,'TikTok Shop/ML-MX','"到货外箱破损、内袋封口开"'),
    ('T04','纸尿裤','价格敏感与促销依赖',45,112,'全渠道','"等打折才囤，日常价偏高"'),
    ('T05','纸尿裤','拉拉裤腰围松紧',32,28,'Amazon US','"拉拉裤腰口勒红印"'),
    ('T06','湿巾','抽取量与厚度',28,19,'独立站/TikTok','"80抽不经用，建议加量装"'),
    ('T07','湿巾','便携装/旅行装需求',15,22,'独立站','"需要分装小包便于外出"'),
    ('T08','奶瓶','奶嘴流速与月龄匹配',45,38,'Amazon US','"流速档位标注不清，买错闹肚子"'),
    ('T09','奶瓶','防胀气效果一般',28,24,'Amazon EU','"喝完还是胀气，和宣传有差距"'),
    ('T10','奶瓶','清洗与奶垢',19,15,'全渠道','"奶嘴缝隙难刷"'),
    ('T11','辅食电器','辅食机缺蒸煮/一体功能',62,55,'Amazon US/TikTok','"只会打泥，想要蒸煮一体"'),
    ('T12','辅食电器','刀片不够锋利/不耐用',38,41,'Amazon US','"打硬胡萝卜费劲，刀片钝"'),
    ('T13','辅食电器','料理容量偏小',25,18,'独立站','"一次只能做半碗辅食"'),
    ('T14','学饮杯','杯盖漏水/密封性',33,29,'Amazon US/TikTok','"倒置包里漏水"'),
    ('T15','学饮杯','吸管耐咬性与安全',22,17,'全渠道','"吸管一周就被咬扁"'),
    ('T16','学饮杯','杯身刻度不清晰',22,18,'Amazon EU','"刻度看不清，冲泡比例靠猜"'),
    ('T17','学饮杯','防滑底座与倾倒',25,19,'独立站','"放桌上容易推倒"'),
    ('T18','水具','水壶保温不持久',24,19,'Amazon US','"保温6小时后就凉了"'),
    ('T19','水具','烫嘴风险设计',15,12,'Amazon EU','"出水口太烫，孩子喝到被烫"'),
    ('T20','床品','面料起球与缩水',34,41,'Amazon EU/独立站','"洗三次就起球，尺寸缩水"'),
    ('T21','床品','5件套组合套装需求',18,24,'Amazon US','"想要被套+床单+枕套一套配齐"'),
    ('T22','床品','床笠固定与防滑',14,10,'全渠道','"床笠老是滑走"'),
    ('T23','床垫','床垫偏硬/支撑',29,22,'Amazon US','"床垫偏硬，宝宝睡不安稳"'),
    ('T24','睡袋','防惊跳睡袋尺码偏小',17,13,'Amazon EU','"睡袋偏小，腿伸不直"'),
    ('T25','护栏','床围护栏安装复杂',12,9,'独立站','"说明书看不懂，装了两小时"'),
    ('T26','洗护','洗发水香味争议',24,31,'TikTok Shop','"味道太重，宝宝不喜欢"'),
    ('T27','护肤','护臀膏管口设计',15,11,'全渠道','"管口挤不出，浪费"'),
    ('T28','益智玩具','积木数量偏少',38,44,'Amazon US/TikTok','"100块太少，孩子很快拼完"'),
    ('T29','益智玩具','积木收纳盒与配件缺失',26,21,'独立站','"没有收纳盒，满地都是"'),
    ('T30','益智玩具','适龄标识不清',21,19,'全渠道','"不知道适合几岁，买错"'),
    ('T31','感统玩具','感统球充气口漏气',16,14,'Amazon US','"充气口一周就漏"'),
    ('T32','婴儿车','整车偏重不易推',51,47,'Amazon US/EU','"单手推不动，出门累"'),
    ('T33','婴儿车','雨罩通用性差',18,15,'Amazon US','"雨罩尺寸不匹配自家车"'),
    ('T34','安全座椅','安全感与安装便捷',42,38,'Amazon US','"安装步骤复杂，怕装错"'),
    ('T35','服饰','连体睡衣尺码偏小',22,17,'TikTok Shop','"尺码偏小一号"'),
]
TID = {t[0]: t for t in TOPICS}
N_TOPICS = len(TOPICS)                     # 35

# ============ 附件02 类目经营数据（90天，截至2025-10-31） ============
# (二级类目, 90天GMV(USD), 退货率%, 环比增长%, 主要渠道)
CAT_DATA = [
    ('纸尿裤', 2940000, 3.8, 6.2, 'Amazon US/EU、天猫国际'),
    ('湿巾', 1260000, 4.5, 5.1, 'Amazon US、独立站'),
    ('奶瓶', 1890000, 5.6, 4.8, 'Amazon US/EU、独立站'),
    ('辅食电器', 620000, 6.2, 11.5, 'Amazon US、TikTok Shop'),
    ('学饮杯', 450000, 7.8, 9.6, 'Amazon US、独立站'),
    ('水具', 150000, 9.1, 3.2, 'Amazon US'),
    ('床品', 950000, 8.5, 7.4, 'Amazon EU、独立站'),
    ('床垫', 410000, 10.2, 5.8, 'Amazon US'),
    ('睡袋', 180000, 9.8, 12.1, 'Amazon EU'),
    ('护栏', 220000, 8.9, 4.3, '独立站'),
    ('洗护', 780000, 5.2, 4.1, 'Amazon US/EU、TikTok'),
    ('护肤', 390000, 4.8, 3.6, '全渠道'),
    ('益智玩具', 880000, 5.4, 8.9, 'Amazon US、TikTok Shop'),
    ('感统玩具', 80000, 10.2, 2.1, 'Amazon US'),
    ('婴儿车', 1500000, 13.5, 4.6, 'Amazon US/EU'),
    ('安全座椅', 980000, 11.8, 3.9, 'Amazon US'),
    ('提篮', 420000, 10.6, 5.2, 'Amazon US'),
    ('背带', 260000, 7.2, 6.8, '独立站、TikTok'),
    ('服饰', 340000, 12.4, 15.3, 'TikTok Shop、天猫国际'),
]
CAT_GMV = {c[0]: c[1] for c in CAT_DATA}
CAT_RET = {c[0]: c[2] for c in CAT_DATA}
CAT_GROWTH = {c[0]: c[3] for c in CAT_DATA}

# ============ 附件03 竞品与趋势简报 ============
# (二级类目, 主要竞品, 竞品在售SKU数, 价格带中位USD, 竞争强度指数1-5, 趋势信号)
COMP = [
    ('纸尿裤','Pampers/帮宝适,Huggies/好奇',28,'$9-14',5,'成熟期价格战，促销依赖强'),
    ('湿巾','WaterWipes,好奇',14,'$4-8',4,'便携装与厚度升级中'),
    ('奶瓶','Dr.Brown,Pigeon/贝亲',22,'$7-15',4,'防胀气概念同质化'),
    ('辅食电器','BEABA,Cuisinart',9,'$45-89',3,'蒸煮一体机型增长快'),
    ('学饮杯','Munchkin,Nuby',11,'$10-18',3,'防漏+耐咬为主流诉求'),
    ('水具','Philips Avent',6,'$25-45',4,'保温时长是差异点'),
    ('床品','Carter\'s,Just Home',18,'$30-70',2,'套装化与抗起球是趋势'),
    ('床垫','Dream On Me,Delta Children',12,'$60-130',3,'分区支撑为卖点'),
    ('睡袋','Halo,Woombie',8,'$20-45',3,'尺码细分需求上升'),
    ('护栏','Safety 1st,Regalo',15,'$30-90',4,'安装便捷性是痛点'),
    ('洗护','Johnson\'s,Mustela',16,'$6-14',4,'温和低敏是趋势'),
    ('护肤','Burt\'s Bees,CeraVe',10,'$6-15',3,'管口与质地改进空间'),
    ('益智玩具','LEGO DUPLO,Montessori',21,'$15-60',4,'大颗粒+收纳是趋势'),
    ('感统玩具','Hape,Edushape',7,'$15-40',2,'细分空间，增长平稳'),
    ('婴儿车','Uppababy,BOB',19,'$200-450',5,'大件高退货，价格带上移'),
    ('安全座椅','Graco,Chicco',24,'$100-300',5,'认证壁垒高，竞争激烈'),
    ('提篮','Chicco,Maxi-Cosi',10,'$80-180',3,'医院出院场景需求稳定'),
    ('背带','Ergobaby,Tula',12,'$25-120',3,'透气面料是趋势'),
    ('服饰','Carter\'s,PajamaBirdie',16,'$10-30',4,'尺码偏小投诉普遍'),
]
COMP_IDX = {c[0]: c[4] for c in COMP}

# ============ 附件04 新品候选池（8个） ============
# (编码,名称,一级类目,二级类目,成本USD,建议售价USD,毛利率目标,重量kg,生命周期,关联诉求主题,存量延伸,合规可行,备注)
CANDS = [
    ('FM-03','辅食机二代蒸煮一体','喂养','辅食电器',26.0,79.0,0.52,1.6,'导入期',['T11','T12','T13'],'否','是','FM-02迭代：新增蒸煮+加宽刀片+大容量'),
    ('SC-300','吸管杯Pro 300ml','喂养','学饮杯',3.6,16.9,0.54,0.35,'导入期',['T14','T15','T16','T17'],'否','是','SC-250迭代：防漏杯盖+耐咬吸管+防滑底座'),
    ('BS-5P','秋冬床品5件套','家居','床品',14.0,49.9,0.51,1.3,'导入期',['T20','T21','T22'],'否','是','新款5件套：抗起球面料+防滑床笠'),
    ('TK-200','蒙氏早教积木360pcs','玩具','益智玩具',9.8,39.9,0.50,1.1,'导入期',['T28','T29','T30'],'否','是','TK-100升级：360pcs+收纳盒+适龄分级'),
    ('BB-2000','轻量婴儿车Lite','出行','婴儿车',78.0,169.0,0.47,8.2,'导入期',['T32','T33'],'否','是','轻量化方向，但类目退货率13.5%超阈值'),
    ('NB-DB04','纸尿裤日用加量装128片','消耗品','纸尿裤',4.6,14.9,0.42,1.1,'成熟期',['T01','T02','T03','T04'],'是','是','NB-DB01规格延伸（片数变体），存量满足'),
    ('PT-04','恒温水壶1.8L二代','喂养','水具',9.2,36.9,0.48,1.1,'导入期',['T18','T19'],'否','是','PT-03迭代，但类目盘子小增长弱'),
    ('SW-70','室内感统游乐套装','玩具','感统玩具',12.5,44.9,0.44,2.8,'导入期',['T31'],'否','是','感统细分新品，需求证据薄'),
]
CAND = {c[0]: c for c in CANDS}

# ============ 附件05 需求评估模型 ============
WEIGHTS = {'S1': 0.35, 'S2': 0.25, 'S3': 0.20, 'S4': 0.20}
S1_CAP = 400          # 诉求量封顶
S2_CAP_WAN = 60       # 类目GMV封顶（万美元）
SCORE_GATE = 60       # 综合分门槛
MARGIN_GATE = 0.45    # 毛利率门槛
RET_GATE = 12.0       # 类目退货率门槛%
QUOTA = 4             # 春季线名额

def s1_score(vol):
    return round(min(vol / S1_CAP, 1.0) * 100, 2)
def s2_score(gmv_usd):
    return round(min(gmv_usd / 10000 / S2_CAP_WAN, 1.0) * 100, 2)
def s3_score(idx):
    return round((6 - idx) / 5 * 100, 2)
def s4_score(margin):
    if margin >= 0.50: return 100.0
    if margin >= 0.45: return 80.0
    if margin >= 0.40: return 50.0
    return 20.0

# 计算每个候选
EVAL = []
for c in CANDS:
    code, name, cat1, cat2, cost, price, margin, wt, life, topics, ext, feasible, note = c
    vol = sum(TID[t][3] + TID[t][4] for t in topics)          # 诉求量=工单+差评
    if ext == '是':
        EVAL.append(dict(code=code, name=name, cat2=cat2, vol=vol, ext=True, score=None,
                         s1=None, s2=None, s3=None, s4=None, margin=margin, life=life,
                         ret=CAT_RET[cat2], gmv=CAT_GMV[cat2], note='存量延伸，R5排除不评分'))
        continue
    s1 = s1_score(vol); s2 = s2_score(CAT_GMV[cat2]); s3 = s3_score(COMP_IDX[cat2]); s4 = s4_score(margin)
    score = round(WEIGHTS['S1']*s1 + WEIGHTS['S2']*s2 + WEIGHTS['S3']*s3 + WEIGHTS['S4']*s4, 2)
    # 门槛判定
    fails = []
    if score < SCORE_GATE: fails.append(f'综合分{score}<{SCORE_GATE}')
    if margin < MARGIN_GATE: fails.append(f'毛利率{margin}<{MARGIN_GATE}')
    if life == '衰退期': fails.append('生命周期=衰退期')
    if CAT_RET[cat2] > RET_GATE: fails.append(f'类目退货率{CAT_RET[cat2]}%>{RET_GATE}%')
    if feasible != '是': fails.append('合规不可行')
    EVAL.append(dict(code=code, name=name, cat2=cat2, vol=vol, ext=False,
                     s1=s1, s2=s2, s3=s3, s4=s4, score=score, margin=margin, life=life,
                     ret=CAT_RET[cat2], gmv=CAT_GMV[cat2], fails=fails, note=note))

# 门槛通过者按分降序取前4
passed = sorted([e for e in EVAL if not e['ext'] and not e['fails']], key=lambda x: -x['score'])
SELECTED = [e['code'] for e in passed[:QUOTA]]
RANKED = sorted([e for e in EVAL if not e['ext']], key=lambda x: -(x['score'] or 0))
TOP4 = [e['code'] for e in RANKED[:4]]
assert set(SELECTED) == set(TOP4) == set(W.SPRING_CODES), (SELECTED, TOP4, W.SPRING_CODES)

# ============ 需求声明（诉求→产品需求翻译） ============
REQS_DECL = {
    'FM-03': [('RD-01','增加蒸煮一体功能','T11：62工单+55差评=117条诉求"只会打泥想要蒸煮"'),
              ('RD-02','刀片升级加宽加厚','T12：38+41=79条"刀片钝/不耐用"'),
              ('RD-03','料理容量≥800ml','T13：25+18=43条"一次只能做半碗"')],
    'SC-300': [('RD-04','杯盖密封性升级防漏','T14：33+29=62条"倒置漏水"'),
               ('RD-05','吸管耐咬性升级','T15：22+17=39条"吸管一周咬扁"'),
               ('RD-06','杯身刻度清晰化+300ml','T16：22+18=40条刻度不清'),
               ('RD-07','防滑底座','T17：25+19=44条"容易推倒"')],
    'BS-5P': [('RD-08','面料抗起球抗缩水预处理','T20：34+41=75条"洗三次起球缩水"'),
              ('RD-09','5件套组合套装','T21：18+24=42条"想要一套配齐"'),
              ('RD-10','床笠防滑固定设计','T22：14+10=24条"床笠滑走"')],
    'TK-200': [('RD-11','积木数量360pcs','T28：38+44=82条"100块太少"'),
               ('RD-12','标配收纳盒','T29：26+21=47条"没有收纳盒"'),
               ('RD-13','适龄标识分级标注','T30：21+19=40条"不知道适合几岁"')],
}

derived = dict(
    analysis_date=ANALYSIS_DATE, n_topics=N_TOPICS, n_cats=len(CAT_DATA), n_comp=len(COMP),
    n_cands=len(CANDS), eval=[{k: v for k, v in e.items()} for e in EVAL],
    selected=SELECTED, top4=TOP4, passed=[e['code'] for e in passed],
    topic_vols={t[0]: t[3] + t[4] for t in TOPICS},
    cand_topics={c[0]: c[9] for c in CANDS},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 客户声音数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户声音明细'
hdr = ['主题编号', '二级类目', '主题', '工单量(90天)', '差评评数(90天)', '诉求量合计', '主要渠道', '典型原文摘要']
data = [[t[0], t[1], t[2], t[3], t[4], t[3] + t[4], t[5], t[6]] for t in TOPICS]
style_sheet(ws, hdr, data, [9, 10, 24, 13, 14, 11, 18, 52],
 f'{COMPANY} · 附件01 客户声音数据（{N_TOPICS}个主题，90天工单+差评，统计至2025-10-31）',
 notes=['口径说明：①工单量=客服系统90天内归入该主题的工单数；②差评评数=分站点评论90天内1~2星且含该主题关键词的评论数；③诉求量合计=工单+差评，供附件05模型汇总；④同一条反馈可能被计入多个主题，不去重。'])
wb.save(os.path.join(ATT, '附件01_客户声音数据.xlsx'))

# ============ 附件02 类目经营数据 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目经营数据'
hdr = ['二级类目', '90天GMV(USD)', '90天GMV(万美元)', '退货率%', '环比增长%', '主要渠道']
data = [[c[0], c[1], round(c[1] / 10000, 1), c[2], c[3], c[4]] for c in CAT_DATA]
style_sheet(ws, hdr, data, [10, 15, 16, 10, 11, 30],
 f'{COMPANY} · 附件02 类目经营数据（{len(CAT_DATA)}个二级类目，90天截至2025-10-31）',
 notes=['口径说明：①GMV=渠道实付GMV（不含退款），已由原币按2025-10均值汇率折算USD；②退货率=退货件数/出库件数（90天）；③环比=对比上一90天；④本表为类目级汇总，渠道结构见Sheet2。'])
ws2 = wb.create_sheet('分渠道结构')
hdr2 = ['渠道', '一级类目', '90天GMV(USD)', '占比%']
CH_GMV = {
    ('AMZ-US','消耗品'): 5200000, ('AMZ-US','喂养'): 3100000, ('AMZ-US','家居'): 2400000,
    ('AMZ-US','洗护'): 1500000, ('AMZ-US','玩具'): 1900000, ('AMZ-US','出行'): 2100000,
    ('AMZ-EU','消耗品'): 3800000, ('AMZ-EU','喂养'): 2200000, ('AMZ-EU','家居'): 1800000,
    ('AMZ-EU','洗护'): 1100000, ('AMZ-EU','玩具'): 1200000, ('AMZ-EU','出行'): 1600000,
    ('SF-US','消耗品'): 900000, ('SF-US','喂养'): 1400000, ('SF-US','家居'): 800000,
    ('SF-US','洗护'): 500000, ('SF-US','玩具'): 700000, ('SF-US','出行'): 600000,
    ('TT-US','消耗品'): 800000, ('TT-US','喂养'): 900000, ('TT-US','家居'): 500000,
    ('TT-US','洗护'): 400000, ('TT-US','玩具'): 1100000, ('TT-US','出行'): 400000,
    ('TT-UK','消耗品'): 300000, ('TT-UK','喂养'): 350000, ('TT-UK','家居'): 200000,
    ('TT-UK','洗护'): 150000, ('TT-UK','玩具'): 400000, ('TT-UK','出行'): 150000,
    ('ML-MX','消耗品'): 700000, ('ML-MX','喂养'): 400000, ('ML-MX','家居'): 350000,
    ('ML-MX','洗护'): 250000, ('ML-MX','玩具'): 300000, ('ML-MX','出行'): 250000,
    ('SF-EU','消耗品'): 600000, ('SF-EU','喂养'): 800000, ('SF-EU','家居'): 700000,
    ('SF-EU','洗护'): 300000, ('SF-EU','玩具'): 500000, ('SF-EU','出行'): 400000,
    ('TMALL','消耗品'): 1500000, ('TMALL','喂养'): 600000, ('TMALL','家居'): 500000,
    ('TMALL','洗护'): 400000, ('TMALL','玩具'): 500000, ('TMALL','出行'): 300000,
}
TOT = sum(CH_GMV.values())
data2 = [[ch, cat, gmv, round(gmv / TOT * 100, 1)] for (ch, cat), gmv in CH_GMV.items()]
data2.sort(key=lambda x: -x[2])
style_sheet(ws2, hdr2, data2, [10, 10, 15, 9],
 f'{COMPANY} · 附件02 分渠道GMV结构（90天，渠道×一级类目，USD）',
 notes=[f'口径：渠道×一级类目90天GMV合计${TOT:,}；占比=该行GMV/总GMV；渠道代码：AMZ-US=Amazon US、AMZ-EU=Amazon EU(DE/UK)、SF=Shopify独立站、TT=TikTok Shop、ML-MX=Mercado Libre墨西哥、TMALL=天猫/京东国际。'])
wb.save(os.path.join(ATT, '附件02_类目经营数据.xlsx'))

# ============ 附件03 竞品与趋势简报 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞品情报'
hdr = ['二级类目', '主要竞品', '竞品在售SKU数', '价格带中位(USD)', '竞争强度指数(1-5)', '趋势信号']
data = [[c[0], c[1], c[2], c[3], c[4], c[5]] for c in COMP]
style_sheet(ws, hdr, data, [10, 34, 14, 18, 20, 44],
 f'{COMPANY} · 附件03 竞品与趋势简报（{len(COMP)}个二级类目，调研于2025-12）',
 notes=['口径说明：①竞争强度指数1=蓝海~5=红海（竞品在售数+价格战烈度+品牌壁垒综合）；②趋势信号为类目级定性判断；③本表与附件04候选池二级类目一一对应。'])
wb.save(os.path.join(ATT, '附件03_竞品与趋势简报.xlsx'))

# ============ 附件04 新品候选池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选池'
hdr = ['候选编码', '商品名称', '一级类目', '二级类目', '成本(USD)', '建议售价(USD)', '毛利率目标', '重量(kg)', '生命周期', '关联诉求主题', '存量延伸', '合规可行', '备注']
data = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], '、'.join(c[9]), c[10], c[11], c[12]] for c in CANDS]
style_sheet(ws, hdr, data, [10, 20, 8, 10, 10, 12, 10, 9, 9, 22, 10, 9, 44],
 f'{COMPANY} · 附件04 新品候选池（{len(CANDS)}个，2026春季立项评审）',
 notes=['口径说明：①关联诉求主题=附件01主题编号，该主题诉求量将计入需求热度；②存量延伸=与在售SKU同二级类目且仅规格差异；③合规可行=初步合规预审结论；④毛利率目标=(售价-成本-头程)/售价的目标值。'])
wb.save(os.path.join(ATT, '附件04_新品候选池.xlsx'))

# ============ 附件05 需求评估模型 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '评估模型'
hdr = ['规则编号', '评分项', '公式/口径', '权重或门槛']
rules = [
    ['R1', '需求热度S1', 'S1=min(关联诉求量/400,1)×100；诉求量=附件01关联主题工单量+差评评数合计（90天）', '权重35%'],
    ['R2', '市场空间S2', 'S2=min(二级类目90天GMV/60万美元,1)×100；GMV取附件02', '权重25%'],
    ['R3', '竞争空白S3', 'S3=(6-竞争强度指数)/5×100；指数取附件03', '权重20%'],
    ['R4', '商业可行S4', 'S4=毛利率档位：≥0.50→100；0.45~0.50→80；0.40~0.45→50；<0.40→20', '权重20%'],
    ['R5', '综合需求分', '综合分=0.35×S1+0.25×S2+0.20×S3+0.20×S4（保留两位小数）', '—'],
    ['R6', '存量延伸排除', '候选与在售SKU同二级类目且仅规格/片数/克重差异→判定存量延伸，不进入评分（附件04"存量延伸"=是）', '—'],
    ['G1', '立项门槛', '综合分≥60 且 毛利率目标≥0.45 且 生命周期≠衰退期 且 类目退货率≤12% 且 合规可行=是', '五项同时满足'],
    ['G2', '名额规则', '门槛通过者按综合分降序取前4名→2026春季「萌芽计划」入选SKU', '名额=4'],
    ['G3', '需求声明要求', '每个入选SKU须输出≥3条产品需求声明，每条须引用附件01诉求主题编号与诉求量', '每SKU≥3条'],
]
style_sheet(ws, hdr, rules, [10, 18, 95, 22],
 f'{COMPANY} · 附件05 需求评估模型与立项门槛（2026春季立项评审口径）',
 notes=['口径说明：①S1诉求量封顶400条（防大盘类目单一维度主导）；②S2按二级类目GMV封顶60万美元；③退货率门槛12%依据大件品类退货成本红线；④存量延伸品不占用新品名额。'])
wb.save(os.path.join(ATT, '附件05_需求评估模型.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '候选评分明细'
hdr = ['候选编码', '商品名称', '二级类目', '诉求量(90天)', 'S1需求热度', 'S2市场空间', 'S3竞争空白', 'S4商业可行', '综合需求分', '毛利率', '退货率%', '生命周期', '门槛判定', '判定说明']
data = []
for e in EVAL:
    if e['ext']:
        data.append([e['code'], e['name'], e['cat2'], e['vol'], '—', '—', '—', '—', '—',
                     e['margin'], e['ret'], e['life'], '排除', '存量延伸（R6），不进入评分'])
    else:
        ok = '通过' if not e['fails'] else '未通过'
        data.append([e['code'], e['name'], e['cat2'], e['vol'], e['s1'], e['s2'], e['s3'], e['s4'],
                     e['score'], e['margin'], e['ret'], e['life'], ok,
                     '；'.join(e['fails']) if e['fails'] else f"入选第{TOP4.index(e['code'])+1 if e['code'] in TOP4 else '—'}优先级" if e['code'] in TOP4 else '门槛通过但超出前4名额'])
style_sheet(ws, hdr, data, [10, 20, 10, 13, 11, 11, 11, 11, 11, 9, 9, 9, 9, 44],
 f'{COMPANY} · 2026春季新品候选评分明细（评估日{ANALYSIS_DATE}）',
 notes=[f'口径：综合分=0.35S1+0.25S2+0.20S3+0.20S4；门槛=综合分≥{SCORE_GATE}且毛利率≥{MARGIN_GATE}且退货率≤{RET_GATE}%且非衰退期且合规可行；存量延伸不评分。'])

ws2 = wb.create_sheet('需求证据汇总')
hdr2 = ['证据类型', '内容', '数据来源']
# Top诉求主题（按诉求量排序取Top8）
top_topics = sorted(TOPICS, key=lambda t: -(t[3] + t[4]))[:8]
ev = [['客户诉求TOP8', '；'.join(f"{t[0]}{t[2]}({t[3]+t[4]}条)" for t in top_topics), '附件01'],
      ['类目景气', '增长最快二级类目：服饰+15.3%、睡袋+12.1%、辅食电器+11.5%；退货率最高：婴儿车13.5%、服饰12.4%', '附件02'],
      ['竞争格局', '红海类目(指数5)：纸尿裤/婴儿车/安全座椅；蓝海(指数≤2)：床品/感统玩具', '附件03'],
      ['诉求-候选映射', '入选4 SKU关联诉求量：FM-03=239/SC-300=185/BS-5P=141/TK-200=169条', '附件01+04']]
style_sheet(ws2, hdr2, ev, [14, 100, 14], '需求证据汇总')

ws3 = wb.create_sheet('立项结论与需求声明')
hdr3 = ['入选SKU', '商品名称', '综合分', '排名', '需求声明编号', '需求声明', '诉求证据']
data3 = []
for i, code in enumerate(TOP4):
    e = CAND[code]
    for rd, decl, evd in REQS_DECL[code]:
        data3.append([code, e[1], [x['score'] for x in EVAL if x['code']==code][0], i+1, rd, decl, evd])
style_sheet(ws3, hdr3, data3, [10, 20, 10, 8, 11, 30, 52],
 f'{COMPANY} · 2026春季「萌芽计划」立项结论与产品需求声明',
 notes=['口径：每SKU≥3条需求声明（G3），均可回溯至附件01诉求主题；入选=门槛通过且综合分前4。'])

ws4 = wb.create_sheet('落选分析')
hdr4 = ['候选编码', '商品名称', '综合分', '落选原因']
data4 = []
for e in EVAL:
    if e['code'] in TOP4: continue
    if e['ext']:
        data4.append([e['code'], e['name'], '—', '存量延伸（R6排除）：与NB-DB01同二级类目仅片数差异，需求已被存量满足'])
    else:
        data4.append([e['code'], e['name'], e['score'], '；'.join(e['fails']) if e['fails'] else '门槛通过但综合分未进前4'])
style_sheet(ws4, hdr4, data4, [10, 20, 10, 70], '落选候选分析')

ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目', '口径']
data5 = [
    ['评估范围', f"{len(CANDS)}个候选：4个入选（萌芽计划）+1个存量延伸排除+3个门槛未过"],
    ['评分模型', 'S1需求热度35%/S2市场空间25%/S3竞争空白20%/S4商业可行20%；公式见附件05 R1~R5'],
    ['门槛', f"综合分≥{SCORE_GATE}、毛利率≥{MARGIN_GATE}、类目退货率≤{RET_GATE}%、生命周期≠衰退期、合规可行=是（G1）"],
    ['名额', '门槛通过者按综合分降序取前4（G2）；本次入选：FM-03/SC-300/BS-5P/TK-200'],
    ['诉求量', '附件01主题工单+差评合计（90天）；候选诉求量=关联主题求和（T11+T12+T13等）'],
    ['后续衔接', '入选4 SKU进入PRD编写与产品验收标准定义（零售产品需求与发布工作流下游环节）'],
]
style_sheet(ws5, hdr5, data5, [14, 110], '口径说明')
wb.save(os.path.join(DEL, '2026春季新品业务需求分析报告.xlsx'))

# ============ 打印核对 ============
print('topics:', N_TOPICS, 'cands:', len(CANDS))
for e in EVAL:
    print(f"  {e['code']} {e['name']}: vol={e['vol']} ext={e['ext']} "
          f"S1={e['s1']} S2={e['s2']} S3={e['s3']} S4={e['s4']} score={e['score']} fails={e.get('fails')}")
print('selected:', SELECTED, 'passed:', [e['code'] for e in passed])
print('top4:', TOP4)
