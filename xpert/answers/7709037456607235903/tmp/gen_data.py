#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037456607235903 识别目标市场监管要求（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，规划进入美国市场，首批拟售SKU-U01~U15共15项，目标上市日2026-07-01。
# 识别体系RR-01~08：联邦类目适用（FR-01~14，CPSC/FDA/FTC/CBP）→宣称/成分触发（FR-04磁件/FR-06治疗/FR-14功效）
# →州级加层（ST-01~05：CA Prop65+AB-1817、WA CHCC、OR TFKA、多州EPR）→强制层级M1/M2/M3
# →凭证映射（CRED-01~19）→要求项矩阵（SKU×命中规则=1行）→排除结论留痕。
# 与同s3姊妹题差异化：T2=沙特SFDA+SASO海湾单一国别注册体系；本题=美国联邦+州双层监管矩阵
# （联邦四机构准入+州级报告/禁限用/EPR加层，宣称触发FDA路径升级）。
# 自包含：SKU清单/规则手册/联邦库/州库/凭证表全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

LAUNCH = dt.date(2026, 7, 1)       # 目标上市日
BRAND = '棉朵BloomBaby'
TASK = '美国市场监管要求识别（首批15SKU）'

def D(s):
    return dt.date.fromisoformat(s)

# ============ 附件01 首批进美SKU清单（SKU-U01~U15） ============
# (sku, 品名, 类目, 材质/成分要点, 页面宣称, 儿童产品, 功效宣称, 磁件/小部件, 治疗宣称)
SKUS = [
 ('SKU-U01','棉柔云感纸尿裤NB码','婴儿纸尿裤','无纺布/SAP吸水树脂/氨纶','超薄透气·整夜12h干爽','是','是','否','否'),
 ('SKU-U02','婴儿保湿面霜50g','婴童护肤','甘油/神经酰胺/燕麦提取物','舒缓湿疹干痒','否','是','否','是'),
 ('SKU-U03','婴儿洗发沐浴露二合一300ml','婴童洗护','氨基酸表活/无香精','温和洁净','否','否','否','否'),
 ('SKU-U04','婴幼儿PPSU奶瓶240ml','喂养用品','PPSU瓶身/硅胶奶嘴','食品级材质·不含BPA','是','是','否','否'),
 ('SKU-U05','婴儿硅胶奶嘴M号','喂养用品','液态硅胶','仿母乳实感','是','是','否','否'),
 ('SKU-U06','婴儿纯棉连体衣0-6月','婴童服饰','精梳棉','A类婴幼儿标准','是','否','否','否'),
 ('SKU-U07','儿童睡衣套装2-4岁','儿童睡衣','纯棉罗纹','贴身舒适睡衣','是','否','否','否'),
 ('SKU-U08','婴儿纱布口水巾6条装','婴童纺织','全棉纱布','可啃咬放心用','是','是','否','否'),
 ('SKU-U09','磁力建构片玩具64件','婴童玩具','ABS+钕铁硼磁件','STEM益智3+','是','是','是','否'),
 ('SKU-U10','婴幼儿高铁米粉原味','婴儿辅食','大米/焦磷酸铁','高铁营养配方','否','是','否','否'),
 ('SKU-U11','儿童实木积木桶','婴童玩具','榉木/水性漆','环保水性漆','是','是','否','否'),
 ('SKU-U12','儿童保温杯316不锈钢','儿童餐具水杯','316不锈钢+PP','保温12h','是','是','否','否'),
 ('SKU-U13','婴儿恒温睡袋秋冬款','婴儿寝居','棉+聚酯填充','恒温安睡','是','是','否','否'),
 ('SKU-U14','跨境婴儿液态配方奶6瓶装','婴配食品','水奶/乳基配方','接近母乳配方','否','是','否','否'),
 ('SKU-U15','轻便可折叠婴儿推车','耐用婴幼儿产品','铝合金车架/涤纶布套','单手秒收折叠','是','是','否','否'),
]
assert len(SKUS) == 15
TEXTILE_CATS = {'婴童服饰', '儿童睡衣', '婴童纺织', '婴儿寝居'}

# ============ 附件03 联邦监管要求库（FR-01~FR-14） ============
# (规则编号, 机构, 法规/标准, 适用条件, 层级, 凭证, 备注)
FRS = [
 ('FR-01','CPSC','CPSIA §102/103 儿童产品证书（CPC）+CPSC认可第三方检测+溯源标签','儿童产品标记=是','M1','CRED-CPC','证书随货同行，溯源标签含批次/产地/日期'),
 ('FR-02','CPSC','ASTM F963-23玩具安全强制标准（16 CFR 1250）','类目=婴童玩具','M1','CRED-F963','机械物理/燃烧/化学全项'),
 ('FR-03','CPSC','CPSIA §101/108 铅≤100ppm/涂层铅≤90ppm/邻苯8项≤0.1%','儿童产品标记=是','M1','CRED-CHEM','基材+涂层+可塑化部件'),
 ('FR-04','CPSC','16 CFR 1501小部件+16 CFR 1262磁铁安全','磁件/小部件标记=是','M1','CRED-MAG','磁通量指数与松脱测试'),
 ('FR-05','FDA','MoCRA化妆品设施注册+产品列名+安全证实（FD&C §607）','类目=婴童护肤/婴童洗护','M1','CRED-MOCRA','设施注册+每品列名+不良事件记录'),
 ('FR-06','FDA','OTC药品路径：功效宣称（湿疹/尿布疹/抗菌）升级monograph+NDC+药品GMP','治疗宣称标记=是','M1','CRED-OTC','化妆品宣称治疗即按药品监管'),
 ('FR-07','FDA','食品接触材料合规（21 CFR 174-178/FCN）','类目=喂养用品/儿童餐具水杯','M1','CRED-FCN','材质溶出/迁移符合性'),
 ('FR-08','FDA','食品设施注册（FD&C §415）+进口Prior Notice+标签21 CFR 101','类目=婴儿辅食/婴配食品','M1','CRED-FDR','境外设施须指定美国代理'),
 ('FR-09','FDA','婴儿配方食品21 CFR 106/107+新配方90天上市前通知','类目=婴配食品','M1','CRED-IFM','营养素限量+上市前通知+年度核验'),
 ('FR-10','FTC','纺织品标识规则（纤维成分/原产国/护理标签，Textile Act）','纺织品类目','M2','CRED-LBL','上市前完成标签合规'),
 ('FR-11','CPSC','纺织品燃烧性16 CFR 1610；儿童睡衣16 CFR 1615/1616','纺织品类目','M1','CRED-FLM','睡衣走紧身款豁免路径须尺寸合规'),
 ('FR-12','CPSC','耐用婴幼儿产品16 CFR 1227（推车/ASTM F833）+消费者注册卡16 CFR 1130','类目=耐用婴幼儿产品','M1','CRED-DUR','注册卡随产品+召回登记义务'),
 ('FR-13','CBP','HTS归类+原产国标识19 USC 1304+UFLPA供应链声明','全部SKU','M1','CRED-CUS','棉制品供应链追溯申明'),
 ('FR-14','FTC','广告宣称证实（FTC Act §5 功效/性能宣称须有依据）','功效宣称标记=是','M2','CRED-ADV','宣称证据档案（检测报告/依据）'),
]
FR_OF = {f[0]: f for f in FRS}

# ============ 附件04 州级加层要求库（ST-01~ST-05） ============
# (规则编号, 州/辖区, 法规, 适用条件, 层级, 凭证, 备注)
STS = [
 ('ST-01','加利福尼亚州','Prop65（安全饮用水与有毒物质强制法）清单物质暴露警示评估','全部SKU（默认销往加州）','M3','CRED-P65','评估义务+超标时警示标签'),
 ('ST-02','加州AB-1817+NYS/CO/MN同类','纺织品PFAS禁令：禁有意添加全氟/多氟烷基物质','纺织品类目（服饰/睡衣/纺织/寝居）','M1','CRED-PFAS','2025-01起生效，无纺布纸尿裤不列纺织品类目'),
 ('ST-03','华盛顿州','CSPA儿童产品CHCC（RCW 70.240）85项高关注物质年度报告','儿童产品标记=是','M3','CRED-CHCC','每年向Ecology报告含量区间'),
 ('ST-04','俄勒冈州','TFKA（HB3162）儿童产品HPCCCH两年一期通报+移除计划','儿童产品标记=是','M3','CRED-TFKA','通报周期两年，含移除/替代计划'),
 ('ST-05','CA/OR/CO/MN/ME','包装EPR生产者责任：注册+年费+包装数据报告','全部SKU','M2','CRED-EPR','按州生产者责任组织登记'),
]
ST_OF = {s[0]: s for s in STS}

# ============ 附件05 合规凭证时限与费用表（CRED-01~19） ============
# (凭证编号, 凭证名称, 对应规则, 办理内容, 时限天, 费用USD/实例, 责任方)
CREDS = [
 ('CRED-CPC','CPC儿童产品证书','FR-01','CPSC认可实验室测试+证书签发+溯源标签设计',45,3200,'第三方实验室+合规专员'),
 ('CRED-F963','ASTM F963-23测试报告','FR-02','玩具全项机械/燃烧/化学测试',30,2400,'第三方实验室'),
 ('CRED-CHEM','CPSIA化学测试报告','FR-03','铅/涂层铅/邻苯8项化学测试',21,1500,'第三方实验室'),
 ('CRED-MAG','小部件/磁铁专项测试','FR-04','16 CFR 1501/1262磁通量与松脱测试',25,900,'第三方实验室'),
 ('CRED-MOCRA','MoCRA设施注册+产品列名','FR-05','设施注册+每SKU产品列名+安全证实档案',20,1100,'合规专员'),
 ('CRED-OTC','OTC药品注册路径','FR-06','NDC注册+药品GMP审核+monograph符合性',150,18000,'外部律所+药政顾问'),
 ('CRED-FCN','食品接触符合性声明','FR-07','材质迁移测试+21 CFR符合性声明',25,1600,'第三方实验室'),
 ('CRED-FDR','食品设施注册+Prior Notice','FR-08','设施注册+美国代理指定+进口预报流程',15,600,'合规专员'),
 ('CRED-IFM','婴配食品通知+注册','FR-09','新配方90天上市前通知+21 CFR 106/107符合',150,22000,'外部律所+营养顾问'),
 ('CRED-LBL','纺织品标签合规','FR-10','纤维成分/原产国/护理标签审定',10,300,'合规专员'),
 ('CRED-FLM','燃烧性测试','FR-11','16 CFR 1610/1615/1616燃烧测试',25,1200,'第三方实验室'),
 ('CRED-DUR','耐用产品合规+注册卡','FR-12','16 CFR 1227测试+1130注册卡设计',40,3800,'第三方实验室+合规专员'),
 ('CRED-CUS','海关归类与供应链声明','FR-13','HTS归类+原产国标识+UFLPA供应链文件',12,800,'报关行+合规专员'),
 ('CRED-ADV','宣称证据档案','FR-14','功效宣称依据收集与档案（检测报告/文献）',15,900,'合规专员+法务'),
 ('CRED-P65','Prop65评估报告','ST-01','清单物质筛查评估+警示语（如需）',20,1000,'第三方实验室'),
 ('CRED-PFAS','PFAS符合性确认','ST-02','总氟筛查+供应商PFAS承诺',20,1300,'第三方实验室+采购'),
 ('CRED-CHCC','WA CHCC年度报告','ST-03','85项高关注物质含量区间报告',15,500,'合规专员'),
 ('CRED-TFKA','OR TFKA通报','ST-04','HPCCCH通报+移除计划（如需）',15,500,'合规专员'),
 ('CRED-EPR','包装EPR生产者注册','ST-05','多州PRO注册+包装数据报告',25,2200,'合规专员'),
]
CRED_OF = {c[0]: c for c in CREDS}
assert len(CREDS) == 19

# ============ 命中判定（RR-02/03/04） ============
CAT_FR = {
 '婴儿纸尿裤': ['FR-01', 'FR-03', 'FR-13'],
 '婴童护肤': ['FR-05', 'FR-13'],
 '婴童洗护': ['FR-05', 'FR-13'],
 '喂养用品': ['FR-01', 'FR-03', 'FR-07', 'FR-13'],
 '婴童服饰': ['FR-01', 'FR-03', 'FR-10', 'FR-11', 'FR-13'],
 '儿童睡衣': ['FR-01', 'FR-03', 'FR-10', 'FR-11', 'FR-13'],
 '婴童纺织': ['FR-01', 'FR-03', 'FR-10', 'FR-11', 'FR-13'],
 '婴儿寝居': ['FR-01', 'FR-03', 'FR-10', 'FR-11', 'FR-13'],
 '婴童玩具': ['FR-01', 'FR-02', 'FR-03', 'FR-13'],
 '婴儿辅食': ['FR-08', 'FR-13'],
 '婴配食品': ['FR-08', 'FR-09', 'FR-13'],
 '儿童餐具水杯': ['FR-01', 'FR-03', 'FR-07', 'FR-13'],
 '耐用婴幼儿产品': ['FR-01', 'FR-03', 'FR-12', 'FR-13'],
}

def fed_hits(s):
    hits = list(CAT_FR[s[2]])
    if s[7] == '是':
        hits.append('FR-04')
    if s[8] == '是':
        hits.append('FR-06')
    if s[6] == '是':
        hits.append('FR-14')
    return sorted(hits)

def state_hits(s):
    hits = ['ST-01', 'ST-05']
    if s[2] in TEXTILE_CATS:
        hits.insert(1, 'ST-02')
    if s[5] == '是':
        hits += ['ST-03', 'ST-04']
    return sorted(hits)

FED_OF = {s[0]: fed_hits(s) for s in SKUS}
ST_OF_HIT = {s[0]: state_hits(s) for s in SKUS}
SKU_OF = {s[0]: s for s in SKUS}

# ---- 断言：联邦/州/逐SKU/层级/凭证/预算/排期 ----
fed_n = sum(len(v) for v in FED_OF.values())
st_n = sum(len(v) for v in ST_OF_HIT.values())
assert fed_n == 70 and st_n == 56 and fed_n + st_n == 126, (fed_n, st_n)

PER_SKU_N = {s[0]: len(FED_OF[s[0]]) + len(ST_OF_HIT[s[0]]) for s in SKUS}
EXP_N = {'SKU-U01': 8, 'SKU-U02': 6, 'SKU-U03': 4, 'SKU-U04': 9, 'SKU-U05': 9,
         'SKU-U06': 10, 'SKU-U07': 10, 'SKU-U08': 11, 'SKU-U09': 10, 'SKU-U10': 5,
         'SKU-U11': 9, 'SKU-U12': 9, 'SKU-U13': 11, 'SKU-U14': 6, 'SKU-U15': 9}
assert PER_SKU_N == EXP_N, PER_SKU_N

RULE_N = OrderedDict()
for sk, rules in list(FED_OF.items()) + list(ST_OF_HIT.items()):
    for r in rules:
        RULE_N[r] = RULE_N.get(r, 0) + 1
EXP_RULE_N = {'FR-01': 11, 'FR-02': 2, 'FR-03': 11, 'FR-04': 1, 'FR-05': 2, 'FR-06': 1,
              'FR-07': 3, 'FR-08': 2, 'FR-09': 1, 'FR-10': 4, 'FR-11': 4, 'FR-12': 1,
              'FR-13': 15, 'FR-14': 12, 'ST-01': 15, 'ST-02': 4, 'ST-03': 11,
              'ST-04': 11, 'ST-05': 15}
assert dict(sorted(RULE_N.items())) == dict(sorted(EXP_RULE_N.items())), RULE_N

m1 = sum(1 for sk, rules in list(FED_OF.items()) + list(ST_OF_HIT.items()) for r in rules
         if (FR_OF.get(r) or ST_OF[r])[4] == 'M1')
m2 = sum(1 for sk, rules in list(FED_OF.items()) + list(ST_OF_HIT.items()) for r in rules
         if (FR_OF.get(r) or ST_OF[r])[4] == 'M2')
m3 = sum(1 for sk, rules in list(FED_OF.items()) + list(ST_OF_HIT.items()) for r in rules
         if (FR_OF.get(r) or ST_OF[r])[4] == 'M3')
assert (m1, m2, m3) == (58, 31, 37), (m1, m2, m3)

# 凭证：规则→凭证一一映射；实例=要求项126；预算=费用×命中SKU数
cred_hits = OrderedDict()
for r, n in RULE_N.items():
    cred = (FR_OF.get(r) or ST_OF[r])[5]
    cred_hits[cred] = cred_hits.get(cred, 0) + n
assert len(cred_hits) == 19 and sum(cred_hits.values()) == 126
budget = sum(CRED_OF[c][5] * n for c, n in cred_hits.items())
assert budget == 202400, budget

# 排期：最迟启动=上市日-该SKU最长凭证时限
sku_lead = {}
sku_cost = {}
for s in SKUS:
    rules = FED_OF[s[0]] + ST_OF_HIT[s[0]]
    leads = [CRED_OF[(FR_OF.get(r) or ST_OF[r])[5]][4] for r in rules]
    sku_lead[s[0]] = max(leads)
    sku_cost[s[0]] = sum(CRED_OF[(FR_OF.get(r) or ST_OF[r])[5]][5] for r in rules)
sku_start = {sk: str(LAUNCH - dt.timedelta(days=d)) for sk, d in sku_lead.items()}
assert sku_lead['SKU-U02'] == 150 and sku_lead['SKU-U14'] == 150
assert sku_start['SKU-U02'] == '2026-02-01' and sku_start['SKU-U14'] == '2026-02-01'
assert sku_lead['SKU-U03'] == 25 and sku_lead['SKU-U10'] == 25      # 最长时限=EPR 25天
assert sku_start['SKU-U03'] == '2026-06-06' and sku_start['SKU-U10'] == '2026-06-06'
cpc_skus = sorted(sk for sk in sku_start if sku_start[sk] == '2026-05-17')
assert len(cpc_skus) == 11, cpc_skus

print('联邦命中', fed_n, '州命中', st_n, '合计', fed_n + st_n)
print('层级 M1/M2/M3 =', m1, m2, m3, '凭证类', len(cred_hits), '预算', budget)
print('最迟启动分布:', {d: sum(1 for v in sku_start.values() if v == d) for d in sorted(set(sku_start.values()))})

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '首批进美SKU清单'
write_title(ws, f'{BRAND} · 附件01 首批进美SKU清单（{TASK} · 目标上市日{LAUNCH}）', 10)
ws.append([])
hdr = ['SKU编号', '品名', '类目', '材质/成分要点', '页面宣称', '儿童产品标记', '功效宣称标记', '磁件/小部件标记', '治疗宣称标记', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NOTES = {'SKU-U02': '宣称"舒缓湿疹"属治疗宣称→FR-06 OTC药品路径',
         'SKU-U09': '含钕铁硼磁件→FR-04磁铁安全',
         'SKU-U14': '婴配食品→FR-09新配方90天上市前通知',
         'SKU-U15': '耐用婴幼儿产品→FR-12注册卡义务',
         'SKU-U05': '奶瓶奶嘴非安抚奶嘴，不适用16 CFR 1511',
         'SKU-U13': '可穿戴毯非倾斜睡眠产品，不适用Safe Sleep Act',
         'SKU-U01': '无纺布纸尿裤不列纺织品类目（ST-02/FR-10/FR-11不命中）'}
for s in SKUS:
    ws.append(list(s) + [NOTES.get(s[0], '')])
autowidth(ws, [9, 26, 14, 22, 18, 11, 11, 13, 11, 44]); wrap_all(ws, ws.max_row - len(SKUS) + 1)
ws2 = wb.create_sheet('标记口径说明')
ws2.append(['标记项', '口径']); style_header(ws2, 1, 2)
for a, b in [
 ('儿童产品标记', '是=CPSIA意义下主要为≤12岁儿童设计的产品（纸尿裤/喂养器具/服饰/玩具/寝居/推车）；否=化妆品（FDA监管）与食品（FDA监管），不命中FR-01/FR-03与ST-03/ST-04'),
 ('功效宣称标记', '页面宣称含可量化功效/性能词（12h/保温/恒温/BPA/仿母乳/可啃咬/STEM/环保/高铁/接近母乳/秒收/超薄等）→FR-14 FTC宣称证实；U03"温和洁净"、U06"A类"、U07"贴身"为感官表述不计'),
 ('治疗宣称标记', '宣称治疗/缓解疾病症状（湿疹/尿布疹/抗菌消炎）→FR-06 OTC药品路径升级；仅SKU-U02命中'),
 ('磁件/小部件标记', '产品含磁铁部件或可吞入小部件→FR-04（16 CFR 1501/1262）；仅SKU-U09命中，U11实木积木不含小部件'),
 ('排除项留痕', 'U05奶瓶奶嘴非安抚奶嘴不适用16 CFR 1511；U13睡袋为可穿戴毯非倾斜睡眠产品不适用Safe Sleep Act禁售项；U10/U14食品不属儿童产品；U01无纺布纸尿裤不列纺织品类目'),
]: ws2.append([a, b])
autowidth(ws2, [16, 120]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_首批进美SKU清单.xlsx')); print('att01 done')

# ============ 附件02 识别规则手册（RR-01~08） ============
RRS = [
 ('RR-01','识别口径',f'本矩阵为美国市场进入监管要求识别：全集=附件01首批拟售SKU-U01~SKU-U15共15项，目标上市日{LAUNCH}；双层结构=联邦规则库FR-01~FR-14（附件03，CPSC/FDA/FTC/CBP四机构）+州级加层ST-01~ST-05（附件04）；输出=要求项矩阵，SKU×命中规则=1行','联邦管准入与标签、州层加报告/禁限用/EPR义务，两层缺一不可'),
 ('RR-02','联邦适用判定','按附件01类目映射FR规则：纸尿裤→FR-01/03/13；护肤·洗护→FR-05/13；喂养·餐具水杯→FR-01/03/07/13；纺织四目（服饰/睡衣/纺织/寝居）→FR-01/03/10/11/13；玩具→FR-01/02/03/13；辅食→FR-08/13；婴配→FR-08/09/13；耐用→FR-01/03/12/13；FR-13海关合规适用全部SKU','类目判定表见本手册"类目-联邦规则映射"表'),
 ('RR-03','宣称与成分触发','治疗宣称=是→FR-06（OTC药品路径，化妆品宣称治疗即按药品监管）；磁件/小部件=是→FR-04；功效宣称=是→FR-14（FTC宣称证实）；标记以附件01为准','宣称误判会使FDA路径升级被漏判'),
 ('RR-04','州级加层判定','ST-01加州Prop65评估→全部SKU（默认销往加州）；ST-02纺织PFAS禁令→纺织品类目；ST-03华盛顿CHCC与ST-04俄勒冈TFKA→儿童产品标记=是；ST-05多州包装EPR→全部SKU','州层多为报告/注册义务，属M2/M3'),
 ('RR-05','强制层级分级','M1准入门梿=无凭证不得进口或上市（FR-01~09/11/12/13、ST-02）；M2上市前完成=标签/注册/证实（FR-10/14、ST-05）；M3上市后持续义务=评估/报告（ST-01/03/04）','层级以规则库"层级"列为准'),
 ('RR-06','凭证映射','每命中规则映射附件05唯一合规凭证；凭证办理实例=要求项数；办理费用按实例计价（同规则多SKU命中按SKU数计）','凭证去重类型=规则数19类'),
 ('RR-07','排期测算',f'最迟启动日=目标上市日{LAUNCH}−该SKU命中凭证最长时限；时限≥150天的SKU列为关键路径','取最长时限不取平均'),
 ('RR-08','字段与复核','要求项必含字段=SKU/品名/类目/规则编号/机构或州/法规标准/强制层级/合规凭证/办理时限；排除结论（标记不触发项与法规范围外项）须在口径表留痕；复核链=合规专员识别→合规负责人初审→外部律所终审','矩阵版本=美国首批SKU进入立项版'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别规则'
write_title(ws, f'{BRAND} · 附件02 监管要求识别规则手册（RR-01~08，{TASK}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RRS: ws.append(list(r))
autowidth(ws, [9, 16, 100, 40]); wrap_all(ws, ws.max_row - len(RRS) + 1)
ws2 = wb.create_sheet('类目-联邦规则映射')
ws2.append(['类目', '命中联邦规则', '说明']); style_header(ws2, 1, 3)
cat_note = {'婴儿纸尿裤': '无纺布纸尿裤不列纺织品类目，不命中FR-10/11', '婴童护肤': '化妆品路径；治疗宣称另触发FR-06',
            '婴童洗护': '化妆品路径', '喂养用品': '儿童产品+食品接触双监管', '婴童服饰': '纺织品类目+FR-11燃烧性1610',
            '儿童睡衣': '纺织品类目+FR-11燃烧性1615/1616', '婴童纺织': '纺织品类目', '婴儿寝居': '纺织品类目；睡袋为可穿戴毯',
            '婴童玩具': '+FR-02 ASTM F963；磁件/小部件另触发FR-04', '婴儿辅食': '食品路径，非儿童产品',
            '婴配食品': '食品路径+FR-09婴配特殊规', '儿童餐具水杯': '儿童产品+食品接触双监管', '耐用婴幼儿产品': '+FR-12耐用产品标准与注册卡'}
for cat, rules in CAT_FR.items():
    ws2.append([cat, '+'.join(rules), cat_note[cat]])
autowidth(ws2, [16, 40, 56]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_监管要求识别规则手册.xlsx')); print('att02 done')

# ============ 附件03 联邦监管要求库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '联邦规则库'
write_title(ws, f'{BRAND} · 附件03 联邦监管要求库（FR-01~FR-14 · CPSC/FDA/FTC/CBP）', 7)
ws.append([])
hdr = ['规则编号', '监管机构', '法规/标准', '适用条件', '强制层级', '合规凭证', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for f in FRS: ws.append(list(f))
autowidth(ws, [9, 9, 56, 30, 9, 12, 42]); wrap_all(ws, ws.max_row - len(FRS) + 1)
ws2 = wb.create_sheet('机构口径说明')
ws2.append(['机构', '管辖范围与本期命中']); style_header(ws2, 1, 2)
for a, b in [
 ('CPSC', f'消费品安全：CPC/ASTM F963/化学限量/小部件磁铁/燃烧性/耐用产品——FR-01/02/03/04/11/12，命中{RULE_N["FR-01"]+RULE_N["FR-02"]+RULE_N["FR-03"]+RULE_N["FR-04"]+RULE_N["FR-11"]+RULE_N["FR-12"]}项'),
 ('FDA', f'化妆品（MoCRA）/OTC药品路径/食品接触/食品与婴配——FR-05/06/07/08/09，命中{RULE_N["FR-05"]+RULE_N["FR-06"]+RULE_N["FR-07"]+RULE_N["FR-08"]+RULE_N["FR-09"]}项'),
 ('FTC', f'纺织品标识与广告宣称证实——FR-10/14，命中{RULE_N["FR-10"]+RULE_N["FR-14"]}项'),
 ('CBP', f'海关归类/原产国标识/UFLPA供应链声明——FR-13，命中{RULE_N["FR-13"]}项（全部SKU）'),
 ('排除口径', '食品（U10/U14）与化妆品（U02/U03）不属CPSIA儿童产品，不命中FR-01/FR-03；安抚奶嘴标准16 CFR 1511不适用奶瓶奶嘴U05；Safe Sleep Act禁售项不适用可穿戴毯U13'),
]: ws2.append([a, b])
autowidth(ws2, [10, 120]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_联邦监管要求库.xlsx')); print('att03 done')

# ============ 附件04 州级加层要求库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '州级加层规则库'
write_title(ws, f'{BRAND} · 附件04 州级加层要求库（ST-01~ST-05 · CA/WA/OR/多州EPR）', 7)
ws.append([])
hdr = ['规则编号', '州/辖区', '法规', '适用条件', '强制层级', '合规凭证', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STS: ws.append(list(s))
autowidth(ws, [9, 20, 50, 32, 9, 12, 42]); wrap_all(ws, ws.max_row - len(STS) + 1)
ws2 = wb.create_sheet('加层口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('双层结构', '美国联邦+州双层监管：联邦（附件03）管准入/标签/检测；州层管暴露警示/禁限用物质/报告/EPR注册，不豁免联邦义务，两层独立命中'),
 ('命中统计', f'ST-01 Prop65×{RULE_N["ST-01"]}（全部SKU）；ST-02 PFAS×{RULE_N["ST-02"]}（纺织品类目）；ST-03 CHCC×{RULE_N["ST-03"]}与ST-04 TFKA×{RULE_N["ST-04"]}（儿童产品标记=是）；ST-05 EPR×{RULE_N["ST-05"]}（全部SKU）；州要求项合计56行'),
 ('默认销往口径', '棉朵BloomBaby规划全美线上销售（亚马逊美国站+自营独立站），默认覆盖含加州/华盛顿州/俄勒冈州在内的全部辖区'),
]: ws2.append([a, b])
autowidth(ws2, [16, 120]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_州级加层要求库.xlsx')); print('att04 done')

# ============ 附件05 合规凭证时限与费用表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '凭证时限费用表'
write_title(ws, f'{BRAND} · 附件05 合规凭证时限与费用表（CRED-01~CRED-19 · 目标上市日{LAUNCH}）', 7)
ws.append([])
hdr = ['凭证编号', '凭证名称', '对应规则', '办理内容', '办理时限（天）', '费用（USD/实例）', '责任方']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CREDS: ws.append(list(c))
autowidth(ws, [11, 26, 10, 46, 13, 14, 22]); wrap_all(ws, ws.max_row - len(CREDS) + 1)
ws2 = wb.create_sheet('计价与排期口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('计价口径', f'费用按办理实例计价：同规则命中n项SKU即n个实例；本期办理实例=要求项126项，预算合计={budget}美元'),
 ('排期口径', f'最迟启动日=目标上市日{LAUNCH}−该SKU命中凭证最长时限；关键路径=时限≥150天的凭证（CRED-OTC/CRED-IFM）'),
 ('时限口径', '办理时限=提交到取证的常规周期（不含整改重测）；复测与补件另计'),
]: ws2.append([a, b])
autowidth(ws2, [16, 120]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_合规凭证时限与费用表.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '矩阵概况'
write_title(ws, f'{BRAND} · 美国市场监管要求识别矩阵（首批15SKU · 目标上市日{LAUNCH} · 依据附件02 RR-01~08）', 2)
ws.append([])
for a, b in [
 ('识别口径', f'美国市场进入识别：全集=附件01首批拟售SKU共15项，规则体系=联邦FR-01~14（CPSC/FDA/FTC/CBP）+州级加层ST-01~05（CA/WA/OR/多州EPR），SKU×命中规则=1行要求项'),
 ('命中构成', f'要求项合计126行=联邦{fed_n}行+州{st_n}行；联邦规则分布=FR-01×11/FR-02×2/FR-03×11/FR-04×1/FR-05×2/FR-06×1/FR-07×3/FR-08×2/FR-09×1/FR-10×4/FR-11×4/FR-12×1/FR-13×15/FR-14×12'),
 ('州层构成', f'ST-01 Prop65×15（全部SKU）+ST-02 PFAS×4（纺织品类目）+ST-03 CHCC×11+ST-04 TFKA×11（儿童产品）+ST-05 EPR×15（全部SKU）=56行'),
 ('层级分布', f'M1准入门梿{m1}项+M2上市前完成{m2}项+M3上市后义务{m3}项=126闭合'),
 ('凭证与预算', f'凭证去重{len(cred_hits)}类（CRED-01~19与规则一一映射），办理实例{sum(cred_hits.values())}项，预算合计{budget}美元；单项最高CRED-IFM 22,000（U14）/CRED-OTC 18,000（U02），放量项CRED-CPC 3,200×11与CRED-EPR 2,200×15'),
 ('排期与关键路径', f'最迟启动日=上市日{LAUNCH}−SKU最长凭证时限：SKU-U02/U14各150天→2026-02-01；CPC路径11项SKU（45天）→2026-05-17；SKU-U03/SKU-U10最长25天（CRED-EPR）→2026-06-06'),
 ('分类闭合', '逐SKU命中数=U01:8/U02:6/U03:4/U04:9/U05:9/U06:10/U07:10/U08:11/U09:10/U10:5/U11:9/U12:9/U13:11/U14:6/U15:9，合计126；排除结论见口径与复核说明'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 124]); wrap_all(ws, 3)

ws = wb.create_sheet('联邦监管要求矩阵')
hdr = ['SKU编号', '品名', '类目', '规则编号', '监管机构', '法规/标准', '强制层级', '合规凭证', '办理时限（天）']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in SKUS:
    for r in FED_OF[s[0]]:
        f = FR_OF[r]; cred = CRED_OF[f[5]]
        ws.append([s[0], s[1], s[2], r, f[1], f[2], f[4], f[5], cred[4]])
ws.append(['合计', f'联邦要求项{fed_n}行', '', '', '', '', '', '', ''])
autowidth(ws, [9, 26, 14, 9, 9, 56, 9, 12, 13]); wrap_all(ws, 2)

ws = wb.create_sheet('州级加层要求矩阵')
hdr = ['SKU编号', '品名', '类目', '规则编号', '州/辖区', '法规', '强制层级', '合规凭证']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in SKUS:
    for r in ST_OF_HIT[s[0]]:
        st = ST_OF[r]
        ws.append([s[0], s[1], s[2], r, st[1], st[2], st[4], st[5]])
ws.append(['合计', f'州级要求项{st_n}行', '', '', '', '', '', ''])
autowidth(ws, [9, 26, 14, 9, 22, 52, 9, 12]); wrap_all(ws, 2)

ws = wb.create_sheet('合规凭证与SKU排期')
write_title(ws, f'凭证办理排期（去重{len(cred_hits)}类 · 实例{sum(cred_hits.values())}项 · 预算{budget}美元 · 上市日{LAUNCH}）', 8)
ws.append([])
hdr = ['凭证编号', '凭证名称', '对应规则', '命中SKU数', '时限（天）', '费用（USD）', '费用小计（USD）', '最迟启动日']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c, n in cred_hits.items():
    cr = CRED_OF[c]
    ws.append([c, cr[1], cr[2], n, cr[4], cr[5], cr[5] * n, str(LAUNCH - dt.timedelta(days=cr[4]))])
ws.append(['合计', '', '', sum(cred_hits.values()), '', '', budget, ''])
ws.append([]); ws.append([])
ws.cell(row=ws.max_row + 1, column=1, value='SKU关键路径（最迟启动=上市日−该SKU最长凭证时限）').font = openpyxl.styles.Font(bold=True)
hdr = ['SKU编号', '品名', '凭证数', '最长时限（天）', '最迟启动日', '费用小计（USD）', '关键路径标记']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    mark = '关键路径（150天）' if sku_lead[s[0]] >= 150 else ''
    ws.append([s[0], s[1], PER_SKU_N[s[0]], sku_lead[s[0]], sku_start[s[0]], sku_cost[s[0]], mark])
ws.append(['合计', '15项SKU', sum(PER_SKU_N.values()), '', '', budget, ''])
autowidth(ws, [11, 26, 10, 10, 13, 12, 15, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('口径复算', f'全集15项SKU；要求项126=联邦{fed_n}+州{st_n}；层级M1={m1}/M2={m2}/M3={m3}；凭证{len(cred_hits)}类/实例{sum(cred_hits.values())}/预算{budget}美元；全部可由附件01~05按RR-01~08复算'),
 ('命中判定', '联邦=类目映射（RR-02）+宣称/成分触发（RR-03）；州=辖区适用（RR-04）；层级以规则库列为准（RR-05）'),
 ('排除结论', 'U11无磁件/小部件→不命中FR-04；U03无治疗宣称→不命中FR-06；U10/U14食品非儿童产品→不命中FR-01/FR-03与ST-03/ST-04；U05奶瓶奶嘴非安抚奶嘴→不适用16 CFR 1511；U13可穿戴毯非倾斜睡眠产品→不适用Safe Sleep Act；U01无纺布纸尿裤不列纺织品类目→不命中FR-10/FR-11/ST-02'),
 ('排期口径', f'最迟启动=目标上市日{LAUNCH}−SKU命中凭证最长时限；关键路径=U02 OTC路径与U14婴配路径（各150天→2026-02-01）'),
 ('体系差异', '本题=美国联邦+州双层监管矩阵（联邦四机构准入+州级警示/禁限用/报告/EPR加层+宣称触发FDA路径升级），与海湾单一国别注册体系（单一国别SFDA/SASO平台准入）分属不同口径'),
 ('复核链', '合规专员识别矩阵→合规负责人初审→外部律所终审→随美国进入立项包归档（版本=首批SKU进入立项版）'),
]: ws.append([a, b])
autowidth(ws, [14, 124]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '美国市场监管要求识别矩阵（首批15SKU）.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('launch', str(LAUNCH)),
 ('sku_n', len(SKUS)),
 ('rules', OrderedDict([('federal', len(FRS)), ('state', len(STS)), ('total', len(FRS) + len(STS))])),
 ('hits', OrderedDict([('federal', fed_n), ('state', st_n), ('total', fed_n + st_n),
                       ('per_sku', PER_SKU_N), ('per_rule', OrderedDict(sorted(RULE_N.items())))])),
 ('levels', OrderedDict([('M1', m1), ('M2', m2), ('M3', m3)])),
 ('credentials', OrderedDict([('types', len(cred_hits)), ('instances', sum(cred_hits.values())),
                              ('budget_usd', budget), ('per_cred', OrderedDict(cred_hits))])),
 ('schedule', OrderedDict([('per_sku_lead', OrderedDict((sk, sku_lead[sk]) for sk in sorted(sku_lead))),
                           ('per_sku_start', OrderedDict((sk, sku_start[sk]) for sk in sorted(sku_start))),
                           ('per_sku_cost', OrderedDict((sk, sku_cost[sk]) for sk in sorted(sku_cost))),
                           ('critical', ['SKU-U02', 'SKU-U14'])])),
 ('closure', '要求项126=联邦70+州56=M1 58+M2 31+M3 37；凭证实例126=要求项'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
