#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""由 derived.json 生成 tmp/spec.json，确保 golden/steps/rubrics 数字与计算一致"""
import json, os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(os.path.join(BASE, 'tmp', 'derived.json')))
rows = d['rows']; cat_agg = d['cat_agg']; camp_agg = d['camp_agg']; S = d['summary']

T = S['rows_total']; NEG = S['neg_total']; NC = S['new_cand']; ZC = S['zero_click']
CC = S['cat_counts']; AC = S['action_counts']
NS = S['neg_spend']; CS = S['new_cand_spend']; CSEL = S['new_cand_sales']
tot = S['totals']
# 关键派生值
def pct(a, b): return round(a / b * 100, 1)
ctr_all = round(tot['clk'] / tot['imp'] * 100, 2)
cvr_all = round(tot['orders'] / tot['clk'] * 100, 2)
acos_all = tot['acos']
# 品类泛词/无关词等亮点数字
gen = cat_agg['品类泛词']; irr = cat_agg['无关词']; tgt = cat_agg['目标关键词']; br = cat_agg['品牌词']
comp = cat_agg['竞品品牌词']; mis = cat_agg['错拼变体']; lon = cat_agg['长尾词']
# 代表性明细（供golden引用）
def find(cid, term):
    for r in rows:
        if r['cid'] == cid and r['term'] == term: return r
ex_irrel = find('C15', 'adult bedding king size')
ex_comp = find('C01', 'pampers newborn diapers')
ex_brand_neg = find('C01', 'bloombaby diapers')
ex_brand_keep = find('C04', 'bloombaby diapers')
ex_waste_tgt = find('C14', 'straw cup for 6 month old')
ex_miss_neg = find('C05', 'diapar overnight nb')
ex_cand = find('C22', 'jogging stroller for runners')

prompt = """你是棉朵BloomBaby海外运营中心Amazon广告组的搜索词分析师。双11（2025-11-08开售）前广告健康度体检：需对Amazon US站2025年10月SP/SB广告搜索词报告完成全量分析，识别无效花费、保护品牌词、防守目标词、沉淀可新增关键词，结果将直接决定11月投放调整。

现提供广告活动与SKU结构（附件01，24个活动的类型/目标ACOS/日预算/品牌防守标记）、搜索词报告明细（附件02，322行客户搜索词×活动的曝光/点击/花费/销售额/订单）、搜索词分析与处置规则ST-01~08（附件03）、词库与品牌清单（附件04，含我方品牌变体/竞品品牌/各SKU目标关键词库/品类泛词/无关词/错拼词典及匹配口径）、分析任务单与验收标准（附件05）。

请按ST-01~08完成《搜索词分析与否定建议表》，须包含6个sheet：①分类处置汇总（按7类词汇总行数/曝光/点击/花费/销售额/订单/ACOS/CTR/CVR与处置分布/新增候选数）；②搜索词处置明细（322行逐行含词类别、派生指标CTR/CPC/CVR/ACOS、处置动作、处置理由、否定层级、新增候选标记）；③否定词清单（含本月花费/预计节省/否定层级）；④新增关键词候选（按ST-05条件筛选并按归一化词+SKU去重）；⑤活动效率汇总（24个活动实际ACOS vs 目标ACOS达标判定）；⑥汇总指标（整体CTR/CPC/CVR/ACOS等，百分比须标明分母）。所有处置判定须引用ST规则编号，不得虚构搜索词或改变判定口径。"""

steps = f"""Step 1｜锁定分析口径
读取附件03 ST-01~08与附件04匹配口径：词类别按ST-01七级优先级判定（品牌词→竞品品牌词→目标关键词→无关词→品类泛词→错拼变体→长尾词，先命中先归类）；归一化=小写+压缩空格+去标点；词典匹配采用词边界口径——无关词典'pet '/'dog '/'cat '的尾随空格为词边界标记，'cat '仅匹配cat后随空格的整词，不命中indicator/educational/vacation等词内子串（ST-C02-04/ST-C21-07/ST-C23-07据此判长尾词而非无关词）；最小分析单元=报告行（归一化词×活动）；点击=0行记"无消耗不动作"不参与处置；效率指标按ST-03重算（CTR=点击/曝光、CPC=花费/点击、CVR=订单/点击、ACOS=花费/广告销售额，销售额=0记"—"按超限处理）；目标ACOS取附件01活动值（28%~35%）。

Step 2｜ST-01词类别判定（322行）
按附件04词典与优先级逐行分类：品牌词{CC['品牌词']}行（我方品牌变体bloombaby/cotton bud baby等）、竞品品牌词{CC['竞品品牌词']}行（pampers/huggies/waterwipes等命中竞品清单）、目标关键词{CC['目标关键词']}行（归一化后命中该SKU目标词库全等）、无关词{CC['无关词']}行（adult/dog/pet/diaper rash cream/cloth diaper/stroller fan等不相关特征）、品类泛词{CC['品类泛词']}行（baby diapers/baby wipes/crib mattress/stroller等品类通用词）、错拼变体{CC['错拼变体']}行（daiper/diapar/bottel/wipess/new born/sippyyp/stroler等错拼token）、长尾词{CC['长尾词']}行（其余属性/场景长尾）。

Step 3｜ST-03效率指标重算
对322行逐行重算CTR/CPC/CVR/ACOS：整体口径为Σ点击/Σ曝光={ctr_all}%（{tot['clk']:,}/{tot['imp']:,}）、Σ花费/Σ点击=${round(tot['spend']/tot['clk'],2)}、Σ订单/Σ点击={cvr_all}%（{tot['orders']:,}/{tot['clk']:,}）、Σ花费/Σ广告销售额={acos_all}%（{tot['spend']:,.2f}/{tot['sales']:,.2f}）。销售额=0行ACOS记"—"按超限处理。

Step 4｜ST-04处置判定（点击>0的{T-ZC}行）
按类别执行处置：①无关词{CC['无关词']}行全部否定精准（如C15"adult bedding king size"花费${ex_irrel['spend']:.2f}/订单{ex_irrel['orders']}）；②竞品品牌词{CC['竞品品牌词']}行全部否定精准（如C01"pampers newborn diapers"花费${ex_comp['spend']:.2f}/ACoS{ex_comp['acos']}%）；③品牌词{CC['品牌词']}行分流——品牌防守活动（SB-BRAND-*）内{S['brand_in_brand']}行保持，非品牌活动内{S['brand_in_non']}行否定精准移交品牌活动（如C01"bloombaby diapers"在SP-EXACT-NB01被否定、同词在SB-BRAND-NB01保持）；④目标关键词/品类泛词/长尾词按效率四分支：订单≥3且ACoS≤目标×1.2保持（目标词59行）、订单≥3且ACoS>目标×1.2降价优化（共{AC['降价优化']}行）、订单<3且花费≥$40否定精准无效花费（共15行，含目标词"straw cup for 6 month old"花费${ex_waste_tgt['spend']:.2f}/订单{ex_waste_tgt['orders']}、长尾词"crinkle ball for baby"及词边界改判的"baby shower educational gifts"$61.06/"family vacation baby gear"$265.65）、订单<3且花费<$40保留观察；⑤错拼变体{CC['错拼变体']}行：订单≥2保留观察10行（如"stroler for travel"订单2/花费$39.52）、订单<2且花费≥$20否定精准2行（如C05"diapar overnight nb"花费$40.00/订单1）、其余保留观察。

Step 5｜ST-05新增候选与ST-06否定层级
新增候选：类别∈品类泛词/长尾词/错拼变体 且订单≥5且ACoS≤目标ACOS×1.0且不在目标词库→{NC}条（品类泛词4条+长尾词9条），按（归一化词,Sku）去重取订单最高行，如C22"jogging stroller for runners"订单{ex_cand['orders']}/ACoS{ex_cand['acos']}%/目标28%。否定层级：SP活动=campaign级精准否定{sum(1 for r in rows if r['action']=='否定精准' and r['ctype']!='SB品牌词')}行，SB活动=ad group级词组否定{sum(1 for r in rows if r['action']=='否定精准' and r['ctype']=='SB品牌词')}行（竞品词在SB-BRAND活动内），品牌防守活动不执行否定。

Step 6｜ST-07/08汇总验收并输出交付物
终态：322行→保持{AC['保持']}、降价优化{AC['降价优化']}、否定精准{NEG}（预计节省${NS:,.2f}）、保留观察{AC['保留观察']}、无消耗不动作{ZC}；词类别分布品牌{CC['品牌词']}/竞品{CC['竞品品牌词']}/目标{CC['目标关键词']}/泛词{CC['品类泛词']}/无关{CC['无关词']}/错拼{CC['错拼变体']}/长尾{CC['长尾词']}；整体ACOS{acos_all}%（花费/广告销售额）。输出《搜索词分析与否定建议表》6表，全部数字可由附件01~05独立复算。"""

golden = f"""《搜索词分析与否定建议表》
（Amazon US站 · 数据窗口2025-10-01~10-31 · 币种USD · 规则依据附件03 ST-01~08）

一、分析总览

对附件02共{T}行搜索词报告（归一化词×活动）完成ST-01~08全量分析：词类别分布为品牌词{CC['品牌词']}行、竞品品牌词{CC['竞品品牌词']}行、目标关键词{CC['目标关键词']}行、品类泛词{CC['品类泛词']}行、无关词{CC['无关词']}行、错拼变体{CC['错拼变体']}行、长尾词{CC['长尾词']}行。处置分布：保持{AC['保持']}行、降价优化{AC['降价优化']}行、否定精准{NEG}行、保留观察{AC['保留观察']}行、无消耗不动作{ZC}行。整体效率：曝光{tot['imp']:,}、点击{tot['clk']:,}、CTR={ctr_all}%（点击/曝光）、花费${tot['spend']:,.2f}、广告销售额${tot['sales']:,.2f}、订单{tot['orders']:,}、CVR={cvr_all}%（订单/点击）、整体ACOS={acos_all}%（花费/广告销售额）。

二、词类别与处置结果

1. 品牌词{CC['品牌词']}行（ACOS={br['acos']}%）：品牌防守活动（SB-BRAND-NB01/FW80/BS300）内{S['brand_in_brand']}行全部保持；非品牌活动内{S['brand_in_non']}行否定精准移交品牌活动（C01"bloombaby diapers"、C02"bloombaby newborn diapers"、C03"cotton bud baby diapers"、C10"bloombaby sensitive wipes"、C18"bloombaby daily wash"），避免品牌词在普通campaign中低效消耗。
2. 竞品品牌词{CC['竞品品牌词']}行（ACOS={comp['acos']}%，花费${comp['spend']:,.2f}）：全部否定精准——本次为品牌防守型投放不做竞品截流，典型如"pampers newborn diapers"（C01，花费${ex_comp['spend']:.2f}）、"waterwipes sensitive 12 pack"（C09）、"uppababy vista stroller"（C22）；SB品牌活动内竞品词按ad group级词组否定（ST-06）。
3. 无关词{CC['无关词']}行（ACOS={irr['acos']}%）：全部否定精准{CC['无关词']}行，预计节省为最大头——如C15"adult bedding king size"、C12"baby doll clothes set"、C22"dog stroller pet carrier"、C09"pet grooming wipes"、C16"mattress topper queen size"、C18"face wash cleanser foaming"等，覆盖成人用品/宠物/配件/其他品类。
4. 目标关键词{CC['目标关键词']}行（ACOS={tgt['acos']}%）：保持59行、降价优化9行、保留观察12行、否定精准1行——目标词并非全部保留，如SC-250"straw cup for 6 month old"订单2/花费${ex_waste_tgt['spend']:.2f}≥$40触发ST-04④无效花费否定。
5. 品类泛词{CC['品类泛词']}行（ACOS={gen['acos']}%，全站最高）：保持5、降价优化29、保留观察4、否定精准11、无消耗不动作6——泛词量大但效率最差，是本次否定与降价的主要来源，如"newborn baby diapers"（C03，花费$176.00/订单2）被否定。
6. 错拼变体{CC['错拼变体']}行：保留观察10行（如"stroler for travel"订单2/花费$39.52）、否定精准2行（C05"diapar overnight nb"花费$40.00/订单1、C06"wipess overnight sensitive"花费$27.00/订单0，均订单<2且花费≥$20）。
7. 长尾词{CC['长尾词']}行（ACOS={lon['acos']}%）：保持17、保留观察18、无消耗不动作5、降价优化1、否定精准3——词边界口径下"diapers with wetness indicator"（花费$13.95/订单0）判保留观察，"baby shower educational gifts"（$61.06/订单1）与"family vacation baby gear"（$265.65/订单2）订单<3且花费≥$40判否定精准无效花费，另有"crinkle ball for baby"（$42.00/订单1）。

三、新增关键词候选与否定清单

1. 新增候选{NC}条（ST-05：品类泛词4+长尾词9，订单≥5且ACO≤目标×1.0且不在目标词库，按归一化词+SKU去重取订单最高行）：头部如C22"jogging stroller for runners"（订单27/ACOS18.7%/目标28%）、C22"reclining stroller for newborn"（订单16/ACOS21.9%）、C06"bamboo fiber diapers nb"（订单12/ACOS23.5%）、C24"baby shower sensory gifts"（订单12/ACOS12.3%）；候选行合计花费${CS:,.2f}/销售${CSEL:,.2f}，建议加入对应SKU手动精准/词组活动观察14天。
2. 否定词清单{NEG}行，预计节省${NS:,.2f}（=Σ否定行花费，ST-07）：构成=无关词62+竞品品牌词50+品牌词移交5+无效花费15+错拼无效2；层级=campaign级精准否定{sum(1 for r in rows if r['action']=='否定精准' and r['ctype']!='SB品牌词')}行、ad group级词组否定{sum(1 for r in rows if r['action']=='否定精准' and r['ctype']=='SB品牌词')}行；品牌防守活动不执行否定。建议11-05前同步至各campaign执行。

四、交付物与后续

- 《搜索词分析与否定建议表》6表：分类处置汇总/搜索词处置明细（322行）/否定词清单（{NEG}行）/新增关键词候选（{NC}条）/活动效率汇总（24活动）/汇总指标。
- 结构性发现：品类泛词ACOS{gen['acos']}%为全站最高（分母=该类广告销售额${gen['sales']:,.2f}），贡献{round(gen['spend']/tot['spend']*100,1)}%总花费；无关词ACOS{irr['acos']}%纯为浪费；目标词ACOS{tgt['acos']}%健康；品牌词ACOS{br['acos']}%最高效。
- 降价优化{AC['降价优化']}行建议按-10%~15%阶梯降价观察7天；保留观察{AC['保留观察']}行下月复评；零点击{ZC}行不动作。
- 验收标准见附件05（AC-01~07）；所有处置判定可由附件01~05按ST-01~08独立复算。"""

long_attach1 = """附件02含322行客户搜索词原始报告，需先按ST-01七级优先级+附件04六类词典逐行分类，再按ST-03重算四个派生指标、按ST-04~06执行分类处置与否定层级判定，人工逐行判定工作量大且易错；附件01提供24个活动的目标ACOS/品牌防守标记（处置分支的取数来源），附件04提供词典与匹配口径（分类的唯一依据），缺任一附件即无法复现分类与处置结果。"""

long_attach2 = """交付物含322行逐行处置明细（词类别+四项派生指标+处置动作+理由+否定层级+候选标记）+134行否定清单+13条新增候选+24活动效率汇总+分类/汇总指标，需与附件01~05逐一对应，属广告预算决策的完整审计留痕；附件化便于广告组批量执行否定与双11复盘对照，压缩会丢失可复算证据。"""

spec = {
 'tid': '7705057544993460009',
 's2': '搜索与站内流量运营工作流',
 's3': '分析商品搜索词',
 'industry': '零售电商',
 'skill_desc': '搜索与站内流量运营工作流是「站内流量与广告增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖广告搜索词报告的分类、效率归因、否定词管理与关键词新增的全链路质量门禁。',
 'roles': '广告投放专员、Amazon运营专员、站内搜索运营、付费广告经理、搜索词分析师、增长运营专员',
 'ability': '搜索词报告结构化解析 ||| 词类别多级判定与词典匹配 ||| CTR/CPC/CVR/ACOS效率指标重算 ||| 分类处置与否定词层级管理 ||| 新增关键词候选识别与去重 [5/6]',
 'prompt': prompt,
 'attach_list': '附件01_广告活动与SKU结构.xlsx；附件02_搜索词报告明细.xlsx；附件03_搜索词分析与处置规则.xlsx；附件04_词库与品牌清单.xlsx；附件05_分析任务单与验收标准.xlsx（5份）',
 'long_attach1': long_attach1,
 'steps': steps,
 'golden': golden,
 'deliverable': '搜索词分析与否定建议表.xlsx（deliverables/）',
 'long_attach2': long_attach2,
 'rubrics': [
  ["ST-01词类别判定完整且优先级正确", f"322行全部完成七级分类；分布=品牌词{CC['品牌词']}/竞品{CC['竞品品牌词']}/目标{CC['目标关键词']}/泛词{CC['品类泛词']}/无关{CC['无关词']}/错拼{CC['错拼变体']}/长尾{CC['长尾词']}；先命中先归类", "分类是后续处置的唯一依据，优先级错误会把品牌词误判为泛词或把目标词误判为长尾", "附件03 ST-01、附件04词库与匹配口径、附件02搜索词", "类别计数与词典匹配一致；抽查≥5行分类正确（如bloombaby→品牌词、pampers→竞品、diaper rash cream→无关词、daiper→错拼）", "允许边界词归入相邻类别但须说明命中词典依据", "忽略优先级直接按文本主观分类——品牌词/竞品词/目标词系统性误判"],
  ["ST-02/03归一化与效率指标口径正确", f"最小单元=报告行；点击=0行{ZC}条记无消耗不动作；CTR=点击/曝光、CPC=花费/点击、CVR=订单/点击、ACOS=花费/广告销售额（销售额=0记'—'按超限）；整体CTR={ctr_all}%/CVR={cvr_all}%/ACOS={acos_all}%", "派生指标是所有效率判定的输入，口径错则处置全错", "附件03 ST-02/ST-03、附件02原始指标", "整体四指标与Σ口径一致；销售额=0行处理正确；抽查≥3行手工重算一致", "允许比率保留2位小数，判定用未舍入值", "用行均值或未归一化原文做匹配——口径错误"],
  ["ST-04①②③否定类处置正确", f"无关词{CC['无关词']}行+竞品品牌词{CC['竞品品牌词']}行+非品牌活动品牌词{S['brand_in_non']}行全部否定精准；品牌防守活动内品牌词{S['brand_in_brand']}行保持", "无效词否定是预算止损核心；品牌词须区分防守/非防守活动", "附件01品牌防守标记、附件03 ST-04①②③", "否定中无关+竞品+品牌移交=117行；品牌防守活动内13行品牌词全部保持无一否定", "允许把品牌词移交建议写入备注而非直接否定", "品牌词在所有活动一刀切保持或一刀切否定——ST-04③未执行"],
  ["ST-04④可投类四分支判定正确", f"目标/泛词/长尾按订单与ACOS分流：保持{AC['保持']}、降价{AC['降价优化']}、无效花费否定15（订单<3且花费≥$40，含词边界改判的baby shower educational gifts/family vacation baby gear）、观察{AC['保留观察']}中的低消耗部分；边界=订单3/花费$40/ACoS目标×1.2", "四分支阈值是可投类词的唯一处置依据，边界含混会改变大量行归属", "附件03 ST-04④、附件01目标ACOS", f"抽查≥5行分支判定正确；目标词'straw cup for 6 month old'（订单2/花费$45）判否定；泛词ACOS最高{gen['acos']}%", "允许ACoS按未舍入值判定，边界±0.5%内说明即可", "只按ACOS高低一刀切或漏掉订单<3花费≥$40分支——无效花费未止损"],
  ["ST-04⑤错拼变体分支正确", f"错拼{CC['错拼变体']}行：订单≥2观察10行、订单<2且花费≥$20否定2行（diapar overnight $40/wipess overnight $27）、其余观察", "错拼词有独立阈值（$20 vs $40），混用会误杀有效错拼流量", "附件03 ST-04⑤、附件04错拼词典", "12行错拼全部有处置；2条否定行花费均≥$20且订单<2", "允许错拼高效词备注说明保留理由", "错拼词按可投类$40阈值处理——'wipess overnight'（$27）会被漏否定"],
  ["ST-05新增候选条件与去重正确", f"候选{NC}条=品类泛词4+长尾词9；条件=类别∈品类泛词/长尾词/错拼变体且订单≥5且ACOS≤目标×1.0且不在目标词库；按（归一化词,Sku）去重取订单最高行", "候选是下期投放增量来源，条件缺一即混入低质词", "附件03 ST-05、附件04目标词库", f"{NC}条候选全部满足四条件；头部'jogging stroller for runners'订单{ex_cand['orders']}/ACOS{ex_cand['acos']}%≤28%；无目标词库内词混入", "允许候选标注建议匹配类型（精准/词组）", "把所有高订单词都列为候选不管类别与ACOS——条件未执行"],
  ["ST-06否定层级正确", f"SP活动否定=campaign级精准否定；SB活动否定=ad group级词组否定（共{sum(1 for r in rows if r['action']=='否定精准' and r['ctype']=='SB品牌词')}行）；品牌防守活动不执行否定", "否定层级决定执行可行性，层级错则方案无法落地", "附件01广告类型、附件03 ST-06", "否定清单层级标注与活动类型一致；SB-BRAND活动内无campaign级否定", "允许否定层级在备注列说明", "所有否定统一标campaign级——SB活动层级错误"],
  ["ST-07节省测算与汇总指标正确", f"否定预计节省=Σ否定行花费=${NS:,.2f}（{NEG}行）；候选预计销售=Σ候选行销售额=${CSEL:,.2f}；整体ACOS={acos_all}%（花费/广告销售额分母明确）", "节省测算是方案价值量化依据，分母不明则数字不可比", "附件03 ST-07、否定词清单、汇总指标", f"节省额=否定清单花费列合计；整体ACOS分母=广告销售额${tot['sales']:,.2f}", "允许节省额保留整数美元", "节省额按销售额或订单数估算——口径错误"],
  ["交付物结构完整可复核", "xlsx含分类处置汇总/搜索词处置明细/否定词清单/新增关键词候选/活动效率汇总/汇总指标6表；明细含词类别+派生指标+处置理由+否定层级+候选标记", "交付物是广告调整的审计留痕，缺逐行明细无法复核", "附件05验收标准AC-01~07、ST-08", "6表齐全；322行逐行判定可查；汇总与明细加总一致", "结构可不同但逐行判定要素不可缺", "只有汇总结论没有逐行明细——不可审计"],
  ["全链路数字一致性", f"golden引用数字（322/{CC['品牌词']}/{CC['竞品品牌词']}/{CC['目标关键词']}/{CC['品类泛词']}/{CC['无关词']}/{CC['错拼变体']}/{CC['长尾词']}、处置{AC['保持']}/{AC['降价优化']}/{NEG}/{AC['保留观察']}/{ZC}、候选{NC}、节省${NS:,.2f}、ACOS{acos_all}%）与附件数据复算一致", "golden是评分基准，数字必须可独立复算", "附件01~05、处置明细", "关键计数全部可复算；无自相矛盾", "允许百分比四舍五入到1位小数", "golden出现附件中不存在的数字或前后口径矛盾——基准失效"],
 ],
 'online': False,
}

out = os.path.join(BASE, 'tmp', 'spec.json')
json.dump(spec, open(out, 'w'), ensure_ascii=False, indent=1)
print('spec.json written, rubrics:', len(spec['rubrics']))
for k in [str(T), str(NEG), str(NC), str(acos_all)]:
    assert k in golden, k
import re
for k, v in spec.items():
    if isinstance(v, str):
        assert '{' not in v or '}' not in v or '{{' in v, (k, v[:80])
for r_ in spec['rubrics']:
    for cell in r_:
        assert '{' not in cell and '}' not in cell, cell[:60]
print('no placeholders OK')
