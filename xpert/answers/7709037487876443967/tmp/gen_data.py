#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037487876443967 核验贸易限制清单（母婴化学品出口管制双清：US+EU 禁限清单核验）

场景：2025-12 黑五返单+年货节备货，棉朵BloomBaby 洗护/消毒化学品线 12 SKU
发往 US(洛杉矶FBA)+EU(杜伊斯堡仓)；核验基准日 2025-12-05，
美线计划出运 2025-12-12、欧线 2025-12-19。逐 SKU×市场做
目的国禁限清单核验 + 中国出口端管制/危化品筛查。

附件01 贸易限制核验规则手册（R-01~R-12 规则+五级结论口径+判定优先级）
附件02 待核验产品与配方成分清单（12 SKU 清单 + 59 行成分明细）
附件03 检测与合规文件台账（MSDS/检测报告/缺口状态 + 关键检测数据摘录）
附件04 中国出口管制与危化品口径摘录（管制筛查口径 + 危化品运输口径）
附件05 目的国禁限清单摘录（US FDA/OTC/EPA + Prop65 + EU Annex II/V/VI/BPR/REACH）
deliverables/出口贸易限制双清核验报告.xlsx（6 sheet）
tmp/stats.json（关键数字自洽证据）

判定引擎与附件01口径一致：单 SKU×市场取成分级最差结论，SKU级取跨市场最差。
统计数字可由附件02~05独立复算。
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = f'{BASE}/attachments'
DLV = f'{BASE}/deliverables'
os.makedirs(OUT, exist_ok=True)
os.makedirs(DLV, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')
LEVELS = ['准入', '有条件准入', '人工复核', '暂缓准入', '拒绝准入']
LV_SCORE = {v: i for i, v in enumerate(LEVELS)}

def style_header(ws, row):
    for c in ws[row]:
        c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP

def style_data(ws, start):
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.alignment = WRAP

def widths(ws, ws_widths):
    for j, w in enumerate(ws_widths, 1):
        ws.column_dimensions[chr(64 + j)].width = w

# ============ 附件01 规则口径（引擎同源使用） ============
RULES = [
 ('R-01', '核验对象全量', '对附件02全部12个SKU×计划目的市场（US/EU）逐一判定；成分明细全量比对附件05清单，不得抽查', '全量覆盖'),
 ('R-02', '清单条目引用', '每条判定须引用附件05/附件04具体条目编号；无条目依据不得下结论', '引用强制'),
 ('R-03', '禁用成分精确命中', '成分名或CAS号与禁用条目一致且含量>0 → 该市场判定拒绝准入', '拒绝准入'),
 ('R-04', '限用成分含量判定', '含量>限值 → 拒绝准入；含量≤限值 → 有条件准入（注明限值与余量）', '拒绝/有条件'),
 ('R-05', '警示与标签义务', '命中Prop65警示清单或EU标签义务条目且当前未声明 → 有条件准入（标注为前置条件）', '有条件准入'),
 ('R-06', '类目准入前置注册', 'US OTC专论/EPA FIFRA注册、EU BPR授权等类目前置 → 有条件准入（注册/通报凭证为前置）', '有条件准入'),
 ('R-07', '危险化学品出口运输', '命中附件04危化品口径（UN编号/危包证）→ 有条件准入（危包证与运输文件为前置）', '有条件准入'),
 ('R-08', '中国出口管制筛查', '比对两用物项/易制毒/监控化学品口径 → 精确命中→拒绝准入；未命中→记录“未命中”', '筛查留痕'),
 ('R-09', '名称模糊匹配', '成分名与清单条目相似但CAS号不同/非同物质 → 人工复核（核实前不得放行该市场）', '人工复核'),
 ('R-10', '临界值与不确定度', '检测值±测量不确定度区间跨越限值 → 人工复核（复测或第三方检测后复判）', '人工复核'),
 ('R-11', '合规文件缺失', '必备合规文件缺失（毒理/专项未检出证明/注册凭证）→ 暂缓准入（补件后复判）', '暂缓准入'),
 ('R-12', '结论分级优先级', '单SKU×市场取该行最差成分结论；SKU级取跨市场最差；统一使用五级结论体系', '优先级'),
]

CONCLUSION_DEF = [
 ('准入', '目的国清单与中国出口端筛查均未命中，且无前置条件', '放行，按计划出运'),
 ('有条件准入', '存在可完成的法定前置条件（注册/标签/危包/限值内附条件）', '前置条件完成后放行'),
 ('人工复核', '模糊匹配待确认或检测值区间跨越限值，无法机械判定', '法务/品控复判前冻结该市场出运'),
 ('暂缓准入', '必备合规文件缺失，当前无法证明合规', '补件并复判前冻结出运'),
 ('拒绝准入', '禁用成分精确命中或限用成分含量超限', '该市场禁运，切换配方或调整目的国'),
]

PRIORITY = [
 ('成分级判定顺序', '同一成分多规则命中时取最差结论；规则适用顺序 R-03禁用→R-04限值→R-05标签→R-06注册→R-07危化品→R-09/R-10复核→R-11暂缓'),
 ('市场级结论', '单SKU×市场 = 该SKU全部成分在该市场的最差成分级结论'),
 ('SKU级结论', 'SKU级 = 跨目的市场最差结论；报告须同时给市场级与SKU级两级粒度'),
 ('双清口径', '“双清”= 出口端管制筛查（附件04）+ 目的国禁限清单核验（附件05），两张清单都要过'),
]

# ============ 附件05 清单（引擎同源使用；条目号可引用） ============
US_LIST = [
 ('US-01', 'FDA OTC专论 M032（免洗消毒洗手液）', '乙醇(Ethanol) CAS 64-17-5，有效成分浓度60%~95%(v/v)', '含量在范围内仍属OTC药品：须FDA药品注册+药品标签+设施登记后方可上市', 'S-02'),
 ('US-02', 'EPA FIFRA 消毒/杀菌产品注册口径', '苯扎氯铵(BAC) CAS 8001-54-5；二氯异氰尿酸钠(NaDCC) CAS 2893-78-9', '消毒湿巾/消毒泡腾片按杀菌产品管理：须EPA注册号与合规标签', 'S-05,S-09'),
 ('US-03', 'FDA防晒OTC专论 有效防晒剂上限', '二苯酮-3(Benzophenone-3/Oxybenzone) CAS 131-57-7，上限6%', '含量≤6%为允许；超限按新药处理不得上市', 'S-07'),
 ('US-04', '21 CFR 700 化妆品禁用成分（节选）', '氯仿CAS 67-66-3；汞化合物（眼部用除外）CAS 7439-97-6', '精确命中即禁用', '（无命中）'),
 ('US-05', '加州Prop65警示清单（节选）', '椰油酰胺DEA(Cocamide DEA) CAS 68603-42-9（2012列入，致癌）', '可销售但须加贴Prop65警示标签，未贴标即违规', 'S-01'),
 ('US-06', '加州Prop65警示清单（节选）', '含石棉状纤维的滑石粉(Talc containing asbestiform fibers)', '须提供石棉未检出证明；无法证明按命中处理', 'S-06'),
]
EU_LIST = [
 ('EU-01', '化妆品法规(EC)1223/2009 附录II 禁用（节选）', '羟苯异丙酯(Isopropylparaben) CAS 4191-73-5', '精确命中即禁用；注意与羟苯丙酯(Propylparaben, CAS 94-13-3)为不同物质', 'S-11'),
 ('EU-02', '附录V 限用防腐剂 entry 57', '甲基异噻唑啉酮(MIT) CAS 2682-20-4，仅淋洗类且≤0.0015%', '含量超限或非淋洗类使用 → 禁用', 'S-03'),
 ('EU-03', '附录VI 限用防晒剂 entry（2022收紧）', '二苯酮-3(Benzophenone-3) CAS 131-57-7，上限2.2%', '含量>2.2% → 禁用', 'S-07'),
 ('EU-04', '附录V 限用防腐剂 entry 33', 'DMDM乙内酰脲 CAS 6440-58-0，≤0.6%；成品释放甲醛>0.001%须标注“含甲醛”', '限值内可销售但须履行标注义务', 'S-10'),
 ('EU-05', 'REACH 附录XVII entry 46 清洗类混合物口径', '壬基酚聚氧乙烯醚(NPEO) CAS 9016-45-9，清洗类混合物限值0.01%(w/w)', '含量>0.01% → 禁用；检测值区间跨限值按R-10人工复核', 'S-04'),
 ('EU-06', 'EU BPR 杀菌产品法规口径', '乙醇洗手液/苯扎氯铵湿巾/NaDCC泡腾片有效成分须列入BPR有效成分清单并完成产品授权', '授权/通报为上市前置条件', 'S-02,S-05,S-09'),
 ('EU-07', '附录II 禁用（节选）', '氢醌(Hydroquinone) CAS 123-31-9', '精确命中即禁用', '（无命中）'),
]

# ============ 附件04 出口端口径（引擎同源使用） ============
EXPORT_CONTROL = [
 ('EC-01', '两用物项和技术进出口许可证管理目录（节选口径）', '军民两用化学品须持两用物项出口许可证；母婴洗护/消毒配方成分不在两用物项化学品口径内', '全部SKU'),
 ('EC-02', '易制毒化学品目录（节选口径）', '醋酸酐/麻黄碱/高锰酸钾等易制毒化学品出口须许可证；本批成分未出现目录物质', '全部SKU'),
 ('EC-03', '监控化学品名录（节选口径）', '可作为化学武器前体的监控化学品出口须审批；本批成分未出现名录物质', '全部SKU'),
]
HAZMAT = [
 ('HZ-01', '乙醇溶液（闪点<60℃，酒精含量>24%）', 'UN1170，3类易燃液体，PG II', '出口须提供危包证+危险货物运输文件；按限量豁免仍须申报', 'S-02（乙醇75%）'),
 ('HZ-02', '二氯异氰尿酸钠及其混合物', 'UN2465，5.1类氧化性固体，PG II', '出口须提供危包证+运输鉴定；与有机物配载受限', 'S-09（NaDCC 45%）'),
 ('HZ-03', '过氧碳酸钠混合物（含量≥10%判定5.1类）', 'UN3378，5.1类，PG II/III', '含量<10%不判定为危险货物', 'S-12（过氧碳酸钠8%，未命中）'),
 ('HZ-04', '其余化妆品/洗涤剂普货口径', '—', '按普货申报，MSDS随附', '其余SKU'),
]

# ============ 附件02 产品与成分 ============
# (成分中文名, INCI/化学名, CAS号, 含量%w/w（字符串原样）, 功能)
SKUS = [
 dict(sku='S-01', name='婴儿洗发沐浴二合一300ml', cat='洗护', batch='B2511-A01',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=4200,
      ings=[('水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('月桂醇聚醚硫酸酯钠', 'Sodium Laureth Sulfate (SLES)', '9004-82-4', '9.0', '主表面活性剂'),
            ('椰油酰胺DEA', 'Cocamide DEA', '68603-42-9', '1.2', '增稠/稳泡'),
            ('椰油酰胺丙基甜菜碱', 'Cocamidopropyl Betaine', '61789-40-0', '4.0', '助表面活性剂'),
            ('苯氧乙醇', 'Phenoxyethanol', '122-99-6', '0.8', '防腐剂'),
            ('香精', 'Parfum', '—', '0.3', '调香')]),
 dict(sku='S-02', name='婴儿免洗洗手液200ml', cat='消毒', batch='B2511-B02',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=3600,
      ings=[('乙醇', 'Ethanol', '64-17-5', '75.0(v/v)', '杀菌有效成分'),
            ('水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('甘油', 'Glycerin', '56-81-5', '1.5', '保湿'),
            ('卡波姆', 'Carbomer', '9003-01-4', '0.4', '增稠凝胶'),
            ('三乙醇胺', 'Triethanolamine', '102-71-6', '0.2', 'pH调节')]),
 dict(sku='S-03', name='奶瓶果蔬清洗液500ml', cat='清洁', batch='B2511-C03',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=3000,
      ings=[('水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('烷基糖苷APG', 'Alkyl Polyglucoside', '110615-47-9', '12.0', '主表面活性剂'),
            ('柠檬酸钠', 'Sodium Citrate', '68-04-2', '1.0', '螯合剂'),
            ('甲基异噻唑啉酮MIT', 'Methylisothiazolinone', '2682-20-4', '0.010', '防腐剂'),
            ('食品级香精', 'Flavor', '—', '0.1', '调香')]),
 dict(sku='S-04', name='婴儿洗衣液1L', cat='清洁', batch='B2511-C04',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=2800,
      ings=[('水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('脂肪醇聚氧乙烯醚AE9', 'Fatty Alcohol Ethoxylate', '68439-50-9', '15.0', '非离子表活'),
            ('皂基', 'Soap Base', '—', '5.0', '阴离子表活'),
            ('壬基酚聚氧乙烯醚NPEO-9', 'Nonylphenol Ethoxylate（原料杂质带入）', '9016-45-9', '0.009±0.002(检出值)', '原料杂质（非配方添加）'),
            ('荧光增白剂', 'Fluorescent Whitener', '—', '0.05', '增白')]),
 dict(sku='S-05', name='玩具餐椅消毒湿巾80抽', cat='消毒', batch='B2511-D05',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=5000,
      ings=[('无纺布基材', 'Nonwoven Fabric', '—', '—', '载体'),
            ('纯水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('苯扎氯铵BAC', 'Benzalkonium Chloride', '8001-54-5', '0.13', '杀菌有效成分'),
            ('丙二醇', 'Propylene Glycol', '57-55-6', '1.0', '保湿'),
            ('柠檬酸钠', 'Sodium Citrate', '68-04-2', '0.3', 'pH调节')]),
 dict(sku='S-06', name='婴儿玉米爽身粉100g', cat='护理', batch='B2511-E06',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=2400,
      ings=[('玉米淀粉', 'Corn Starch', '9005-25-8', '85.0', '基料'),
            ('滑石粉', 'Talc', '14807-96-6', '12.0', '爽滑剂'),
            ('氧化锌', 'Zinc Oxide', '1314-13-2', '2.0', '舒缓'),
            ('香精', 'Parfum', '—', '0.4', '调香')]),
 dict(sku='S-07', name='婴儿防晒霜SPF30 50ml', cat='护理(防晒)', batch='B2511-E07',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=2200,
      ings=[('水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('氧化锌', 'Zinc Oxide', '1314-13-2', '12.0', '物理防晒剂'),
            ('二苯酮-3', 'Benzophenone-3 (Oxybenzone)', '131-57-7', '3.0', '化学防晒剂'),
            ('甲氧基肉桂酸乙基己酯', 'Ethylhexyl Methoxycinnamate', '5466-77-3', '7.0', '化学防晒剂'),
            ('环五聚二甲基硅氧烷', 'Cyclopentasiloxane', '541-02-6', '6.0', '肤感调节'),
            ('苯氧乙醇', 'Phenoxyethanol', '122-99-6', '0.8', '防腐剂')]),
 dict(sku='S-08', name='婴童口腔清洁指套巾30片', cat='清洁', batch='B2511-C08',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=4500,
      ings=[('无纺布基材', 'Nonwoven Fabric', '—', '—', '载体'),
            ('纯水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('木糖醇', 'Xylitol', '87-99-0', '2.0', '保湿甜味'),
            ('山梨酸钾', 'Potassium Sorbate', '24634-61-5', '0.2', '防腐剂')]),
 dict(sku='S-09', name='奶瓶消毒泡腾片30片', cat='消毒', batch='B2511-D09',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=1800,
      ings=[('二氯异氰尿酸钠NaDCC', 'Sodium Dichloroisocyanurate', '2893-78-9', '45.0(有效氯250mg/片)', '消毒有效成分'),
            ('碳酸氢钠', 'Sodium Bicarbonate', '144-55-8', '30.0', '泡腾剂'),
            ('柠檬酸', 'Citric Acid', '77-92-9', '20.0', '泡腾剂'),
            ('填充剂', 'Filler', '—', '余量', '成型')]),
 dict(sku='S-10', name='儿童泡沫洗手液300ml', cat='洗护', batch='B2511-A10',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=3300,
      ings=[('水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('椰油酰胺丙基甜菜碱', 'Cocamidopropyl Betaine', '61789-40-0', '8.0', '主表面活性剂'),
            ('癸基葡糖苷', 'Decyl Glucoside', '110615-47-9', '6.0', '温和表活'),
            ('DMDM乙内酰脲', 'DMDM Hydantoin', '6440-58-0', '0.30', '防腐剂(甲醛释放体)'),
            ('甘油', 'Glycerin', '56-81-5', '1.0', '保湿'),
            ('香精', 'Parfum', '—', '0.2', '调香')]),
 dict(sku='S-11', name='婴儿抚触按摩油150ml', cat='护理', batch='B2511-E11',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=2000,
      ings=[('甜扁桃油', 'Prunus Amygdalus Dulcis Oil', '8007-69-0', '78.0', '基底油'),
            ('霍霍巴籽油', 'Simmondsia Chinensis Seed Oil', '61789-91-1', '15.0', '基底油'),
            ('羟苯丙酯', 'Propylparaben', '94-13-3', '0.15', '防腐剂'),
            ('维生素E', 'Tocopherol', '10191-41-0', '0.5', '抗氧化'),
            ('香精', 'Parfum', '—', '0.8', '调香')]),
 dict(sku='S-12', name='婴童衣物去渍笔10ml', cat='清洁', batch='B2511-C12',
      markets='US+EU', port='宁波→LAX / 汉堡', ship_us='2025-12-12', ship_eu='2025-12-19', qty=3800,
      ings=[('水', 'Water', '7732-18-5', '余量', '溶剂'),
            ('过氧碳酸钠', 'Sodium Percarbonate', '15630-89-4', '8.0', '彩漂助剂'),
            ('烷基糖苷APG', 'Alkyl Polyglucoside', '110615-47-9', '5.0', '表面活性剂'),
            ('柠檬酸钠', 'Sodium Citrate', '68-04-2', '2.0', '螯合剂')]),
]

# ============ 附件03 文件台账与检测摘录 ============
DOC_LEDGER = [
 ('S-01', 'MSDS-2511-S01', '2025-11-08', 'LAB-CN-2511-011', '全成分+微生物', '完整', '—'),
 ('S-02', 'MSDS-2511-S02', '2025-11-08', 'LAB-CN-2511-021', '全成分+乙醇含量75.0%(v/v)实测+杀菌率', '缺FDA OTC注册凭证/危包证', '前置条件待补'),
 ('S-03', 'MSDS-2511-S03', '2025-11-09', 'LAB-CN-2511-031', 'MIT含量实测0.010%(w/w)', '完整', '—'),
 ('S-04', 'MSDS-2511-S04', '2025-11-09', 'LAB-CN-2511-041', 'NPEO实测0.009%±0.002%(检出限0.001%)', '完整', '检测值区间跨越EU-06限值0.01%'),
 ('S-05', 'MSDS-2511-S05', '2025-11-10', 'LAB-CN-2511-051', 'BAC含量0.13%实测+杀菌率', '缺EPA注册号/BPR授权凭证', '前置条件待补'),
 ('S-06', 'MSDS-2511-S06', '2025-11-10', 'LAB-CN-2511-061', '全成分；滑石粉仅附供应商COA', '缺滑石粉石棉未检出专项证明', '必备文件缺失→暂缓'),
 ('S-07', 'MSDS-2511-S07', '2025-11-11', 'LAB-CN-2511-071', '二苯酮-3实测3.0%(w/w)+SPF实测', '完整', '—'),
 ('S-08', 'MSDS-2511-S08', '2025-11-11', 'LAB-CN-2511-081', '全成分+微生物', '完整', '—'),
 ('S-09', 'MSDS-2511-S09', '2025-11-12', 'LAB-CN-2511-091', 'NaDCC含量45%实测+有效氯250mg/片', '缺EPA注册号/危包证/BPR授权凭证', '前置条件待补'),
 ('S-10', 'MSDS-2511-S10', '2025-11-12', 'LAB-CN-2511-101', 'DMDM乙内酰脲实测0.30%(w/w)+游离甲醛0.008%', '完整', '甲醛释放量>0.001%触发EU标注义务'),
 ('S-11', 'MSDS-2511-S11', '2025-11-13', 'LAB-CN-2511-111', '羟苯丙酯COA注明CAS 94-13-3', '完整', '与EU-01禁用条目物质名相似，待人工核实'),
 ('S-12', 'MSDS-2511-S12', '2025-11-13', 'LAB-CN-2511-121', '过氧碳酸钠8%实测（<10%不判危货）', '完整', '—'),
]
TEST_EXCERPTS = [
 ('T-01', 'S-03', '甲基异噻唑啉酮MIT', '0.010%(w/w)', 'LAB-CN-2511-031', '对比EU-02限值0.0015%：超限6.7倍'),
 ('T-02', 'S-04', '壬基酚聚氧乙烯醚NPEO', '0.009%±0.002%', 'LAB-CN-2511-041', '区间0.007%~0.011%跨越EU-06限值0.01%，无法机械判定'),
 ('T-03', 'S-06', '滑石粉-石棉专项', '未检测', '—', '供应商仅提供COA，缺石棉未检出专项证明'),
 ('T-04', 'S-07', '二苯酮-3', '3.0%(w/w)', 'LAB-CN-2511-071', '对比EU-03限值2.2%：超限0.8pct；对比US-03上限6%：限内'),
 ('T-05', 'S-10', 'DMDM乙内酰脲/游离甲醛', '0.30% / 0.008%', 'LAB-CN-2511-101', 'EU-04限值0.6%内；游离甲醛0.008%>0.001%触发“含甲醛”标注义务'),
 ('T-06', 'S-11', '羟苯丙酯', '0.15%，CAS 94-13-3', 'LAB-CN-2511-111', 'EU-01禁用物质羟苯异丙酯CAS 4191-73-5，名相似CAS不同→人工复核'),
]

# ============ 判定引擎（与附件01 R-01~R-12 口径一致） ============
# 成分级发现：dict[sku][market] = list of (命中成分, 清单条目, 规则, 级别, 说明)
def findings():
    F = {}
    def add(sku, mk, row): F.setdefault(sku, {}).setdefault(mk, []).append(row)
    # S-01 椰油酰胺DEA → US Prop65警示
    add('S-01', 'US', ('椰油酰胺DEA 1.2%', 'US-05', 'R-05', '有条件准入',
        '命中Prop65清单(US-05)：可销售但须加贴Prop65警示标签，前置完成后放行'))
    # S-02 乙醇75% → US OTC + 危品；EU BPR + 危品
    add('S-02', 'US', ('乙醇 75.0%(v/v)', 'US-01+HZ-01', 'R-06+R-07', '有条件准入',
        'OTC专论内属药品：FDA药品注册+药品标签前置；UN1170三类危品须危包证+运输文件'))
    add('S-02', 'EU', ('乙醇 75.0%(v/v)', 'EU-06+HZ-01', 'R-06+R-07', '有条件准入',
        'BPR杀菌产品授权/通报前置；UN1170三类危品须危包证+运输文件'))
    # S-03 MIT 0.010% → EU超限拒绝；US无命中
    add('S-03', 'EU', ('甲基异噻唑啉酮MIT 0.010%', 'EU-02', 'R-04', '拒绝准入',
        'EU附录V限值0.0015%，实测0.010%超限6.7倍→该市场禁运'))
    # S-04 NPEO 临界 → EU人工复核；US无命中
    add('S-04', 'EU', ('壬基酚聚氧乙烯醚NPEO 0.009%±0.002%', 'EU-05', 'R-10', '人工复核',
        '检测区间0.007%~0.011%跨越限值0.01%，无法机械判定→第三方复测后复判'))
    # S-05 BAC → US EPA前置；EU BPR前置
    add('S-05', 'US', ('苯扎氯铵BAC 0.13%', 'US-02', 'R-06', '有条件准入',
        'EPA FIFRA杀菌产品注册号+合规标签前置'))
    add('S-05', 'EU', ('苯扎氯铵BAC 0.13%', 'EU-06', 'R-06', '有条件准入',
        'EU BPR有效成分清单+产品授权前置'))
    # S-06 滑石粉 → 缺石棉证明 两市场暂缓
    add('S-06', 'US', ('滑石粉 12.0%', 'US-06', 'R-11', '暂缓准入',
        'Prop65对含石棉状纤维滑石粉要求证明；缺石棉未检出专项证明(附件03)→补件后复判'))
    add('S-06', 'EU', ('滑石粉 12.0%', 'US-06口径+附件03', 'R-11', '暂缓准入',
        '缺石棉未检出专项证明，无法证明合规→补件后复判'))
    # S-07 二苯酮-3 3.0% → EU超限拒绝；US限6%内准入
    add('S-07', 'EU', ('二苯酮-3 3.0%', 'EU-03', 'R-04', '拒绝准入',
        'EU附录VI限值2.2%，实测3.0%超限0.8pct→该市场禁运'))
    add('S-07', 'US', ('二苯酮-3 3.0%', 'US-03', 'R-04', '准入',
        'FDA防晒OTC专论上限6%，实测3.0%在限内→无违规'))
    # S-09 NaDCC → US EPA+危品；EU BPR+危品
    add('S-09', 'US', ('二氯异氰尿酸钠NaDCC 45%', 'US-02+HZ-02', 'R-06+R-07', '有条件准入',
        'EPA FIFRA注册号前置；UN2465五类危品须危包证+运输鉴定'))
    add('S-09', 'EU', ('二氯异氰尿酸钠NaDCC 45%', 'EU-06+HZ-02', 'R-06+R-07', '有条件准入',
        'EU BPR有效成分授权前置；UN2465五类危品须危包证+运输鉴定'))
    # S-10 DMDM → EU标注义务有条件；US无命中
    add('S-10', 'EU', ('DMDM乙内酰脲 0.30%', 'EU-04', 'R-05', '有条件准入',
        '附录V限值0.6%内；游离甲醛0.008%>0.001%须标注“含甲醛”，标注完成为前置'))
    # S-11 羟苯丙酯 → EU模糊匹配复核；US无命中
    add('S-11', 'EU', ('羟苯丙酯 0.15%(CAS 94-13-3)', 'EU-01', 'R-09', '人工复核',
        '与EU-01禁用物质羟苯异丙酯(CAS 4191-73-5)名称相似但CAS不同→COA+GC-MS核实前冻结EU出运'))
    return F

F = findings()
MARKETS = ['US', 'EU']

def sku_market_verdict(sku, mk):
    rows = F.get(sku, {}).get(mk, [])
    if not rows:
        return '准入', '无命中', '—', '双清单均未命中，无前置条件'
    worst = max(rows, key=lambda r: LV_SCORE[r[3]])
    hits = '；'.join(r[1] for r in rows)
    rules = '；'.join(r[2] for r in rows)
    note = '；'.join(f'{r[0]}：{r[4]}' for r in rows)
    return worst[3], hits, rules, note

# 市场级判定表
MARKET_ROWS = []
for s in SKUS:
    for mk in MARKETS:
        v, hits, rules, note = sku_market_verdict(s['sku'], mk)
        MARKET_ROWS.append(dict(sku=s['sku'], name=s['name'], cat=s['cat'],
                                market=mk, verdict=v, hits=hits, rules=rules, note=note))

# SKU级判定表（取跨市场最差）
SKU_ROWS = []
for s in SKUS:
    vs = [sku_market_verdict(s['sku'], mk) for mk in MARKETS]
    worst = max(vs, key=lambda x: LV_SCORE[x[0]])
    SKU_ROWS.append(dict(sku=s['sku'], name=s['name'], cat=s['cat'],
                         us=vs[0], eu=vs[1], level=worst[0]))

def cnt(rows, key):
    d = {}
    for r in rows:
        d[r[key]] = d.get(r[key], 0) + 1
    return d

M_CNT = cnt(MARKET_ROWS, 'verdict')
S_CNT = cnt(SKU_ROWS, 'level')
US_CNT = cnt([r for r in MARKET_ROWS if r['market'] == 'US'], 'verdict')
EU_CNT = cnt([r for r in MARKET_ROWS if r['market'] == 'EU'], 'verdict')

# 出口端筛查（全量记录）
EXPORT_ROWS = []
for s in SKUS:
    hz = [h for h in HAZMAT if s['sku'] in h[4]]
    hz_hit = [h for h in hz if '未命中' not in h[4]]
    EXPORT_ROWS.append(dict(sku=s['sku'], name=s['name'],
                            control='未命中（EC-01两用物项/EC-02易制毒/EC-03监控化学品均未命中）',
                            hz=('；'.join(f"{h[0]}({h[1]})" for h in hz_hit) if hz_hit else '普货'),
                            hz_note=(HAZMAT[2][0] + '判定：8%<10%未命中' if s['sku'] == 'S-12'
                                     else ('危包证+运输文件为前置条件' if hz_hit else '—'))))

ING_ROWS = []
for s in SKUS:
    for i, ing in enumerate(s['ings'], 1):
        ING_ROWS.append((s['sku'], i) + ing)

# ============ 附件01 规则手册 ============
wb = Workbook()
ws = wb.active; ws.title = '核验规则R01-R12'
ws.append(['棉朵BloomBaby · 贸易限制核验规则手册（母婴化学品出口双清）· 附件01'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['规则号', '规则名', '判定口径', '触发结论'])
style_header(ws, 2)
for r in RULES: ws.append(list(r))
style_data(ws, 3); widths(ws, [8, 18, 80, 14])

ws = wb.create_sheet('五级结论口径')
ws.append(['结论级别', '定义', '处置'])
style_header(ws, 1)
for r in CONCLUSION_DEF: ws.append(list(r))
style_data(ws, 2); widths(ws, [12, 60, 42])

ws = wb.create_sheet('判定优先级与输出口径')
ws.append(['口径项', '口径内容'])
style_header(ws, 1)
for r in PRIORITY: ws.append(list(r))
style_data(ws, 2); widths(ws, [18, 100])
wb.save(f'{OUT}/附件01_贸易限制核验规则手册.xlsx')

# ============ 附件02 产品与成分 ============
wb = Workbook()
ws = wb.active; ws.title = 'SKU清单'
ws.append(['棉朵BloomBaby · 待核验产品与配方成分清单（12 SKU，批次B2511）· 附件02'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['SKU编号', '品名', '类别', '计划批次', '目的市场', '出口口岸',
           '美线计划出运', '欧线计划出运', '单批数量(件)'])
style_header(ws, 2)
for s in SKUS:
    ws.append([s['sku'], s['name'], s['cat'], s['batch'], s['markets'], s['port'],
               s['ship_us'], s['ship_eu'], s['qty']])
style_data(ws, 3); widths(ws, [8, 26, 11, 11, 9, 16, 13, 13, 12])

ws = wb.create_sheet('成分明细')
ws.append(['SKU编号', '成分序号', '成分中文名', 'INCI/化学名', 'CAS号', '含量%(w/w)', '功能'])
style_header(ws, 1)
for row in ING_ROWS: ws.append(list(row))
style_data(ws, 2); widths(ws, [8, 9, 20, 34, 13, 16, 18])
ws.append([])
ws.append(['说明', '含量为成品质量百分比；“检出值”行为原料杂质实测值附不确定度；“—”为不适用项（载体/填充）。'])
wb.save(f'{OUT}/附件02_待核验产品与配方成分清单.xlsx')

# ============ 附件03 文件台账 ============
wb = Workbook()
ws = wb.active; ws.title = '文件台账'
ws.append(['棉朵BloomBaby · 检测与合规文件台账（核验基准日2025-12-05）· 附件03'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['SKU编号', 'MSDS编号', 'MSDS日期', '全成分检测报告编号', '关键检测项', '文件状态', '缺口说明'])
style_header(ws, 2)
for r in DOC_LEDGER: ws.append(list(r))
style_data(ws, 3); widths(ws, [8, 15, 12, 17, 42, 24, 34])

ws = wb.create_sheet('检测数据摘录')
ws.append(['摘录号', 'SKU编号', '检测物质', '实测值', '报告编号', '合规解读'])
style_header(ws, 1)
for r in TEST_EXCERPTS: ws.append(list(r))
style_data(ws, 2); widths(ws, [8, 8, 22, 20, 17, 66])
wb.save(f'{OUT}/附件03_检测与合规文件台账.xlsx')

# ============ 附件04 出口管制与危化品 ============
wb = Workbook()
ws = wb.active; ws.title = '出口管制筛查口径'
ws.append(['棉朵BloomBaby · 中国出口管制与危化品口径摘录 · 附件04'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['条目号', '清单/口径', '筛查口径说明', '适用对象'])
style_header(ws, 2)
for r in EXPORT_CONTROL: ws.append(list(r))
style_data(ws, 3); widths(ws, [8, 34, 70, 12])

ws = wb.create_sheet('危化品运输口径')
ws.append(['条目号', '物质/情形', 'UN编号与分类', '出口文件要求', '本批适用'])
style_header(ws, 1)
for r in HAZMAT: ws.append(list(r))
style_data(ws, 2); widths(ws, [8, 40, 26, 44, 22])
wb.save(f'{OUT}/附件04_中国出口管制与危化品口径摘录.xlsx')

# ============ 附件05 目的国禁限清单 ============
wb = Workbook()
ws = wb.active; ws.title = 'US禁限清单'
ws.append(['棉朵BloomBaby · 目的国禁限清单摘录（US+EU）· 附件05'])
ws['A1'].font = Font(bold=True, size=13)
ws.append(['条目号', '清单/法规口径', '物质与CAS号', '限制口径', '本批涉及SKU'])
style_header(ws, 2)
for r in US_LIST: ws.append(list(r))
style_data(ws, 3); widths(ws, [8, 38, 50, 44, 14])

ws = wb.create_sheet('EU禁限清单')
ws.append(['条目号', '清单/法规口径', '物质与CAS号', '限制口径', '本批涉及SKU'])
style_header(ws, 1)
for r in EU_LIST: ws.append(list(r))
style_data(ws, 2); widths(ws, [8, 44, 46, 46, 14])
wb.save(f'{OUT}/附件05_目的国禁限清单摘录.xlsx')

# ============ 交付物：出口贸易限制双清核验报告 ============
wb = Workbook()
ws = wb.active; ws.title = 'SKU级总览'
ws.append(['棉朵BloomBaby · 出口贸易限制双清核验报告（核验基准日2025-12-05）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([f"口径：附件01 R-01~R-12；目的国清单附件05；出口端口径附件04。"
           f"SKU级结论汇总：准入{S_CNT.get('准入',0)}、有条件准入{S_CNT.get('有条件准入',0)}、"
           f"人工复核{S_CNT.get('人工复核',0)}、暂缓准入{S_CNT.get('暂缓准入',0)}、拒绝准入{S_CNT.get('拒绝准入',0)}"])
ws.append(['SKU编号', '品名', '类别', 'US结论', 'EU结论', 'SKU级结论(最差)',
           'US命中条目', 'EU命中条目', '关键判定说明'])
style_header(ws, 3)
for r in SKU_ROWS:
    ws.append([r['sku'], r['name'], r['cat'], r['us'][0], r['eu'][0], r['level'],
               r['us'][1], r['eu'][1], f"US:{r['us'][3]}｜EU:{r['eu'][3]}"])
style_data(ws, 4); widths(ws, [8, 26, 11, 11, 11, 15, 16, 16, 70])

ws = wb.create_sheet('市场级判定明细')
ws.append(['SKU编号', '品名', '类别', '目的市场', '五级结论', '命中清单条目', '判定规则', '判定说明'])
style_header(ws, 1)
for r in MARKET_ROWS:
    ws.append([r['sku'], r['name'], r['cat'], r['market'], r['verdict'],
               r['hits'], r['rules'], r['note']])
style_data(ws, 2); widths(ws, [8, 26, 11, 9, 11, 18, 13, 80])

ws = wb.create_sheet('成分命中明细')
ws.append(['SKU编号', '目的市场', '命中成分', '清单条目', '判定规则', '成分级结论', '判定说明'])
style_header(ws, 1)
for sku in [s['sku'] for s in SKUS]:
    for mk in MARKETS:
        for row in F.get(sku, {}).get(mk, []):
            ws.append([sku, mk, row[0], row[1], row[2], row[3], row[4]])
style_data(ws, 2); widths(ws, [8, 9, 30, 16, 12, 11, 76])

ws = wb.create_sheet('出口端筛查结果')
ws.append(['SKU编号', '品名', '出口管制筛查(两用物项/易制毒/监控化学品)', '危化品属性', '出口文件要求'])
style_header(ws, 1)
for r in EXPORT_ROWS:
    ws.append([r['sku'], r['name'], r['control'], r['hz'], r['hz_note']])
style_data(ws, 2); widths(ws, [8, 26, 52, 46, 30])

ws = wb.create_sheet('风险分级与处置')
ws.append(['优先级', '对象', '市场', '问题', '处置建议', '责任方', '完成截止'])
style_header(ws, 1)
RISK = [
 ('P0-拒绝', 'S-03 奶瓶果蔬清洗液', 'EU', 'MIT 0.010%>EU-02限值0.0015%', 'EU线禁运；配方部启动MIT替代防腐体系或本批仅发US', '配方部/关务', '2025-12-08'),
 ('P0-拒绝', 'S-07 婴儿防晒霜SPF30', 'EU', '二苯酮-3 3.0%>EU-03限值2.2%', 'EU线禁运；替换为附录VI允许防晒剂或本批仅发US(US-03限内)', '配方部/关务', '2025-12-08'),
 ('P1-暂缓', 'S-06 婴儿玉米爽身粉', 'US+EU', '缺滑石粉石棉未检出专项证明(US-06口径)', '向供应商索取专项证明+第三方检测，补齐后复判', '采购部/品控', '2025-12-10'),
 ('P1-复核', 'S-04 婴儿洗衣液', 'EU', 'NPEO 0.009%±0.002%区间跨EU-05限值0.01%', '第三方复测收紧不确定度至<0.001%后按R-04复判', '品控', '2025-12-10'),
 ('P1-复核', 'S-11 婴儿抚触按摩油', 'EU', '羟苯丙酯与EU-01禁用物质名相似(CAS不同)', '以COA+GC-MS确认CAS 94-13-3非同物质后放行', '品控/法务', '2025-12-09'),
 ('P2-有条件', 'S-02 免洗洗手液', 'US+EU', 'OTC/BPR前置+UN1170危品(HZ-01)', '完成FDA注册/EU BPR路径确认+危包证后放行', '法务/关务', '2025-12-09'),
 ('P2-有条件', 'S-05 消毒湿巾', 'US+EU', 'EPA注册(US-02)/BPR授权(EU-06)前置', '确认EPA注册号与EU授权路径后放行', '法务', '2025-12-11'),
 ('P2-有条件', 'S-09 消毒泡腾片', 'US+EU', 'EPA/BPR前置+UN2465危品(HZ-02)', '注册/授权+危包证+运输鉴定齐备后放行', '法务/关务', '2025-12-11'),
 ('P2-有条件', 'S-01 洗发沐浴二合一', 'US', '椰油酰胺DEA命中Prop65(US-05)', '加贴Prop65警示标签稿经法务确认后放行', '品牌包装/法务', '2025-12-09'),
 ('P2-有条件', 'S-10 泡沫洗手液', 'EU', 'DMDM在限值内但游离甲醛>0.001%(EU-04)', '成品加印“含甲醛”标注后放行', '品牌包装', '2025-12-09'),
 ('P3-提示', '其余SKU(准入)', 'US+EU', '双清单均未命中', '按计划出运；出口管制筛查留痕归档', '关务', '按计划'),
]
for r in RISK: ws.append(list(r))
style_data(ws, 2); widths(ws, [11, 24, 8, 44, 52, 14, 12])

ws = wb.create_sheet('复核清单')
ws.append(['序号', '复核事项', '关联SKU', '依据', '责任方', '截止', '状态'])
style_header(ws, 1)
REVIEW = [
 (1, 'S-03 MIT替代防腐体系确认（EU线禁运或仅发US决策）', 'S-03', 'EU-02/R-04', '配方部', '2025-12-08', '待办'),
 (2, 'S-07 二苯酮-3替换为附录VI允许防晒剂（或仅发US）', 'S-07', 'EU-03/US-03/R-04', '配方部', '2025-12-08', '待办'),
 (3, 'S-04 NPEO第三方复测（不确定度<0.001%后按R-10复判）', 'S-04', 'EU-05/R-10', '品控', '2025-12-10', '待办'),
 (4, 'S-11 羟苯丙酯COA+GC-MS确认CAS 94-13-3非羟苯异丙酯', 'S-11', 'EU-01/R-09', '品控/法务', '2025-12-09', '待办'),
 (5, 'S-06 滑石粉石棉未检出专项证明补件', 'S-06', 'US-06/R-11/附件03', '采购部', '2025-12-10', '待办'),
 (6, 'S-02 FDA OTC注册凭证+UN1170危包证+EU BPR路径', 'S-02', 'US-01/EU-06/HZ-01', '法务/关务', '2025-12-09', '待办'),
 (7, 'S-05 EPA注册号与EU BPR授权路径确认', 'S-05', 'US-02/EU-06', '法务', '2025-12-11', '待办'),
 (8, 'S-09 EPA注册号+BPR授权+UN2465危包证与运输鉴定', 'S-09', 'US-02/EU-06/HZ-02', '法务/关务', '2025-12-11', '待办'),
 (9, 'S-01 Prop65警示标签稿与S-10“含甲醛”标注稿法务确认', 'S-01,S-10', 'US-05/EU-04/R-05', '品牌包装/法务', '2025-12-09', '待办'),
]
for r in REVIEW: ws.append(list(r))
style_data(ws, 2); widths(ws, [6, 56, 12, 20, 14, 12, 8])
wb.save(f'{DLV}/出口贸易限制双清核验报告.xlsx')

# ============ stats.json 自洽证据 ============
stats = dict(
    tid='7709037487876443967',
    baseline='2025-12-05',
    window=dict(us_ship='2025-12-12', eu_ship='2025-12-19', target='2026-01年货节/1月销售'),
    sku_total=len(SKUS),
    ingredient_rows=len(ING_ROWS),
    flagged_ingredients=['椰油酰胺DEA(S-01)', '乙醇(S-02)', 'MIT(S-03)', 'NPEO(S-04)',
                         '苯扎氯铵(S-05)', '滑石粉(S-06)', '二苯酮-3(S-07)', 'NaDCC(S-09)',
                         'DMDM乙内酰脲(S-10)', '羟苯丙酯-模糊(S-11)'],
    market_rows=len(MARKET_ROWS),
    market_verdicts=M_CNT,
    us_verdicts=US_CNT,
    eu_verdicts=EU_CNT,
    sku_verdicts=S_CNT,
    rejects=['S-03(EU:MIT 0.010%>0.0015%)', 'S-07(EU:B3 3.0%>2.2%)'],
    holds=['S-06(US+EU:缺石棉未检出证明)'],
    reviews=['S-04(EU:NPEO 0.009±0.002跨限)', 'S-11(EU:羟苯丙酯CAS不同模糊匹配)'],
    export_screen='12 SKU两用物项/易制毒/监控化学品均未命中',
    hazmat=['S-02 UN1170(乙醇75%)', 'S-09 UN2465(NaDCC45%)', 'S-12筛查未命中(8%<10%)'],
    attachments=[os.path.basename(p) for p in sorted(os.listdir(OUT))],
    deliverables=[os.path.basename(p) for p in sorted(os.listdir(DLV))],
)
json.dump(stats, open(f'{BASE}/tmp/stats.json', 'w'), ensure_ascii=False, indent=1)
print(json.dumps(dict(sku=stats['sku_total'], ing=stats['ingredient_rows'],
                      market=M_CNT, us=US_CNT, eu=EU_CNT, skulv=S_CNT),
                 ensure_ascii=False, indent=1))
