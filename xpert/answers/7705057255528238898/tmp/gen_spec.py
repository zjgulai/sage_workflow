#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""由 derived.json 生成 tmp/spec.json，确保 golden/steps/rubrics 数字与计算一致"""
import json, os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(os.path.join(BASE, 'tmp', 'derived.json')))
recs = d['recs']; per = d['per_sku']; S = d['summary']

T = S['total']; SEL = S['sel']; NEG = S['neg']; DFR = S['dfr']; BAK = S['bak']; ELIM = S['elim']
RT = S['reason_tot']; MT = S['mt_tot']; TG = S['tag_tot']
new_total = sum(1 for r in recs if r['new_word'])
sel_by = {s: v['sel'] for s, v in per.items()}
trunc_skus = {s: v['bak'] for s, v in per.items() if v['bak'] > 0}

prompt = """你是棉朵BloomBaby海外运营中心Amazon广告组的关键词分析师。双11（2025-11-08开售）投放筹备期，需为Amazon US站12个核心SKU完成Sponsored Products手动广告的目标关键词筛选，筛选结果将直接决定11-08档期的投放结构。

现提供在售SKU与投放基线（附件01，12个SKU的售价/目标ACOS上限/SP月预算/目标关键词数上限）、关键词候选池（附件02，262条候选词，含月搜索量/竞争指数/建议CPC/近90天转化率/季节系数/属性标签）、关键词筛选规则KS-01~09（附件03）、站点参数与类目基准转化率（附件04）、筛选任务单与验收标准（附件05）。

请按KS-01~09完成《双11目标关键词筛选表》，须包含：①对262条候选词逐词执行相关性分级、硬门槛与效率过滤，输出每词判定结果（入选/否定/延后/候补/淘汰）与首个失败规则编号；②按KS-08为入选词分配匹配类型（A级"精准+词组"/B级"词组"/C级"广泛"）；③按KS-09对超上限SKU按得分降序截断并输出候补池；④输出D级竞品词否定清单与季节延后词池；⑤汇总各SKU入选/否定/延后/候补/淘汰数量与匹配类型分布。所有结论必须可由附件数据按规则独立复算，不得虚构关键词或改变判定口径。"""

steps = f"""Step 1｜锁定筛选口径
读取附件03 KS-01~09与附件04参数：相关性分级按属性标签映射（A核心品类/B规格属性/C场景人群/D竞品品牌/E无关）；E级淘汰、D级转否定；效率过滤顺序KS-03搜索量→KS-04竞争度→KS-05 CPC→KS-06转化率→KS-07季节系数，首个失败即归因；KS-08匹配类型、KS-09上限截断。关键参数：月搜索量门槛成熟期800/成长期300（附件01）、竞争指数上限80、CPC上限=售价×目标ACOS上限×类目基准CVR（KS-05）、转化率下限=类目基准×60%、季节系数下限0.6、每SKU词数上限成熟期12/成长期10（附件01）、得分=月搜索量×有效转化率÷(1+竞争指数/100)（KS-09）。

Step 2｜KS-01/02相关性分级与硬门槛
262条候选词按属性标签分级：A{TG['A']}条、B{TG['B']}条、C{TG['C']}条、D{TG['D']}条、E{TG['E']}条。E级{RT['R-E']}条一律淘汰不进否定清单；D级{RT['R-D']}条全部转入否定词清单（campaign级精准否定），不再执行效率过滤。

Step 3｜A/B/C级效率过滤（{TG['A']+TG['B']+TG['C']}条进入）
逐词按KS-03→KS-07顺序判定：搜索量不足{RT['R-VOL']}条（如NB-DB01"NB diapers quilted soft"700<800、BB-1000"compact stroller for preemies"280<300）；竞争指数>80共{RT['R-COMP']}条（FW-80"sensitive wipes baby no fragrance"82、SC-250"leak proof sippy cup toddler"81、TK-100"montessori practical life toys"83）；建议CPC超上限{RT['R-CPC']}条（CPC上限示例：NB-DB01=9.90×30%×22%=0.6534、FW-80=4.90×32%×24%=0.3763、BB-1000=199×28%×6%=3.3432，如FW-80"baby wipes sensitive skin"CPC0.98>0.3763淘汰）；转化率不足{RT['R-CVR']}条（含8条实测低于基准×60%与1条无数据且搜索量<2000的"NB pull ups ultra absorbent"1800<2000）。

Step 4｜KS-06b新词豁免与KS-07季节延后
转化率缺失（"—"）且月搜索量≥2000的词豁免保留并标记"新词"：仅NB-DB02"bamboo fiber diapers NB"（2400）1条入选。季节系数<0.6延后{RT['R-SEASON']}条：SW-60"swim play ball for babies"（0.30）、"sensory ball for water table"（0.35）、BB-1000"stroller fan for hot weather"（0.30），转入季节词池不进否定清单。

Step 5｜KS-08匹配类型分配与KS-09上限截断
存活词按级别分配匹配类型：A级→"精准+词组"、B级→"词组"、C级→"广泛"。每SKU按得分=月搜索量×有效转化率÷(1+竞争指数/100)降序截断至词数上限：共{RT['R-CAP']}条入候补池——BS-4P截断3条（nursery decor for baby girl第13名得分242.0、baby registry must haves第14名220.0、crib sheet deep pocket第15名198.6）、TK-100截断3条（toddler birthday gift ideas第13名268.3、first learning toys for baby第14名257.9、baby shower educational gifts第15名169.2）、BB-1000截断5条（含全部3条C级场景词，获广泛匹配数为0）、SW-60截断1条（multi texture baby ball第13名189.0）、CM-90截断1条（crib mattress organic wool第11名37.6）。

Step 6｜汇总验收并输出交付物
终态：{T}条候选词→入选{SEL}条（{round(SEL/T*100,1)}%）、否定{NEG}条、延后{DFR}条、候补{BAK}条、淘汰{ELIM}条。匹配类型分布：精准+词组{MT.get('精准+词组',0)}条、词组{MT.get('词组',0)}条、广泛{MT.get('广泛',0)}条。各SKU入选数：NB-DB01 {sel_by['NB-DB01']}、NB-DB02 {sel_by['NB-DB02']}、NB-Pull {sel_by['NB-Pull']}、FW-80 {sel_by['FW-80']}、BF-150 {sel_by['BF-150']}、SC-250 {sel_by['SC-250']}、BS-4P {sel_by['BS-4P']}、CM-90 {sel_by['CM-90']}、BS-300 {sel_by['BS-300']}、TK-100 {sel_by['TK-100']}、SW-60 {sel_by['SW-80' if 'SW-80' in sel_by else 'SW-60']}、BB-1000 {sel_by['BB-1000']}。输出《双11目标关键词筛选表》六表（筛选执行汇总/淘汰原因透视/目标关键词明细/否定词清单/季节词池与候补池/汇总指标），每词判定可由附件02~05独立复算。"""

golden = f"""《双11目标关键词筛选表》
（Amazon US站 · 数据基准2025-11-01 · 投放窗口2025-11-08~11-21 · 规则依据附件03 KS-01~09）

一、筛选总览

对附件02共{T}条关键词候选词完成KS-01~09全量筛选：入选{SEL}条（占{round(SEL/T*100,1)}%）、否定{NEG}条、延后{DFR}条、候补{BAK}条、淘汰{ELIM}条。候选词按属性标签分级：A级{TG['A']}条、B级{TG['B']}条、C级{TG['C']}条、D级{TG['D']}条、E级{TG['E']}条。

二、各环节处置结果

1. 相关性硬门槛（KS-02）：E级无关词{RT['R-E']}条全部淘汰且不进否定清单（如"adult diapers large size"41000搜索量、"sports water bottle 32oz"21400）；D级竞品品牌词{RT['R-D']}条全部转入否定词清单（campaign级精准否定），典型如"pampers newborn diapers"33000、"waterwipes sensitive 12 pack"24500、"uppababy vista stroller"11200——本次为品牌防守型投放，不做竞品截流。
2. 效率过滤（KS-03~07）对{TG['A']+TG['B']+TG['C']}条A/B/C级词执行，首个失败即归因：
   - 搜索量不足{RT['R-VOL']}条：NB-DB01"NB diapers quilted soft"（700<800）、FW-80"baby wipes for eczema"（720<800）、SC-250"straw cup for 6 month old"（260<300）、BB-1000"compact stroller for preemies"（280<300）。
   - 竞争度超限{RT['R-COMP']}条：均为竞争指数81~83，如FW-80"sensitive wipes baby no fragrance"（82）、SC-250"leak proof sippy cup toddler"（81）、TK-100"montessori practical life toys"（83）。
   - CPC超限{RT['R-CPC']}条：CPC上限=售价×目标ACOS上限×类目基准CVR，低客单SKU受压最重——FW-80上限仅0.3763，"baby wipes sensitive skin"（0.98）、"baby wipes 80 count"（0.92）、"hypoallergenic baby wipes"（0.88）、"unscented baby wipes bulk"（0.85）等头部词全部淘汰，仅"organic baby wipes"（0.35）等长尾词幸存；NB-DB01上限0.6534，"newborn baby diapers"（0.71）等4条A级词因出价被淘汰。
   - 转化率不足{RT['R-CVR']}条：8条实测转化率低于类目基准×60%（多为C级场景词，如"baby shower gift set diapers"10%<22%×60%=13.2%），另1条"NB pull ups ultra absorbent"转化率缺失且月搜索量1800<2000不豁免。
3. 新词豁免（KS-06b）：转化率缺失且月搜索量≥2000的词豁免保留——仅NB-DB02"bamboo fiber diapers NB"（2400）1条入选并标记"新词"。
4. 季节延后（KS-07）：季节系数<0.6共{RT['R-SEASON']}条——SW-60"swim play ball for babies"（0.30）、"sensory ball for water table"（0.35）、BB-1000"stroller fan for hot weather"（0.30），转入季节词池待12-15圣诞档期/2026-01-10年货节再评估。

三、入选结构（{SEL}条）

1. 匹配类型分布（KS-08）：A级"精准+词组"{MT.get('精准+词组',0)}条、B级"词组"{MT.get('词组',0)}条、C级"广泛"{MT.get('广泛',0)}条。
2. 各SKU入选数：NB-DB01 {sel_by['NB-DB01']}、NB-DB02 {sel_by['NB-DB02']}、NB-Pull {sel_by['NB-Pull']}、FW-80 {sel_by['FW-80']}、BF-150 {sel_by['BF-150']}、SC-250 {sel_by['SC-250']}、BS-4P {sel_by['BS-4P']}、CM-90 {sel_by['CM-90']}、BS-300 {sel_by['BS-300']}、TK-100 {sel_by['TK-100']}、SW-60 {sel_by['SW-60']}、BB-1000 {sel_by['BB-1000']}，均未超附件01词数上限（成熟期12/成长期10）。
3. 结构性发现：FW-80/BS-300/BF-150/SC-250等低客单SKU的A级头部词因CPC上限普遍被淘汰，入选词以B/C级长尾为主（如FW-80仅1条A级"organic baby wipes"幸存）；BB-1000全部3条C级场景词在KS-09得分截断中出局，本期无广泛匹配投放。
4. 上限截断（KS-09）：{RT['R-CAP']}条存活词按得分排名超上限入候补池——BS-4P 3条、TK-100 3条、BB-1000 5条（含全部C级词）、SW-60 1条、CM-90 1条；得分最高被截断词为TK-100"toddler birthday gift ideas"（268.3）。

四、交付物与后续

- 否定词清单{NEG}条（全部D级竞品品牌词），建议11-05前同步至各campaign执行campaign级精准否定。
- 季节词池{DFR}条、候补池{BAK}条不进本期投放不进否定清单，分别于圣诞档期/年货节与下期活动复评。
- 12个SKU的投放任务单（附件01b）要求2025-11-05 18:00前提交筛选结果；验收标准见附件05。"""

long_attach1 = """附件02含262条关键词候选词，需按KS-03→KS-07顺序逐词执行五层过滤并保留首个失败归因，叠加KS-09按SKU得分截断，人工抽查无法覆盖；附件01提供每SKU售价/目标ACOS上限/词数上限/生命周期（搜索量门槛分母），附件04提供类目基准CVR（CPC上限与转化率门槛的取数来源），缺任一参数即无法复现CPC上限与得分。"""

long_attach2 = """交付物含262条逐词判定结果+120条入选明细（含得分/排名/匹配类型）+42条否定词+16条延后/候补，需与附件01~05逐一对应，属投放决策的完整审计留痕；附件化便于广告组导入与双11复盘对照，压缩会丢失可复算证据。"""

spec = {
 'tid': '7705057255528238898',
 's2': '搜索与站内流量运营工作流',
 's3': '筛选商品目标关键词',
 'industry': '零售电商',
 'skill_desc': '搜索与站内流量运营工作流是「站内流量与广告增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品关键词从候选池采集、相关性判定、效率过滤到投放分层与否定词管理的全链路质量门禁。',
 'roles': '广告投放专员、Amazon运营专员、站内搜索运营、付费广告经理、关键词分析师、增长运营专员',
 'ability': '关键词候选池相关性分级 ||| 搜索量/竞争度/CPC/转化率多维过滤 ||| CPC可行性测算 ||| 匹配类型分层与否定词管理 ||| 关键词数上限截断与得分排序 [5/6]',
 'prompt': prompt,
 'attach_list': '附件01_在售SKU与投放基线.xlsx；附件02_关键词候选池.xlsx；附件03_关键词筛选规则.xlsx；附件04_站点参数与类目基准.xlsx；附件05_筛选任务单与验收标准.xlsx（5份）',
 'long_attach1': long_attach1,
 'steps': steps,
 'golden': golden,
 'deliverable': '双11目标关键词筛选表.xlsx（deliverables/）',
 'long_attach2': long_attach2,
 'rubrics': [
  ["KS-01/02相关性分级与硬门槛执行完整", f"262条候选词全部判定；按属性标签分级A{TG['A']}/B{TG['B']}/C{TG['C']}/D{TG['D']}/E{TG['E']}；E级{RT['R-E']}条淘汰、D级{RT['R-D']}条转否定清单", "相关性分级是后续所有过滤的前提，漏分级即漏处置", "附件02属性标签列、附件03 KS-01/KS-02", "级别计数与附件02标签分布一致；D+E合计88条", "允许把D级同时列入淘汰统计，但须明确其转入否定清单", "只按关键词文本主观判相关性而忽略属性标签列——口径错误"],
  ["KS-03/04搜索量与竞争度过滤正确", f"搜索量门槛按生命周期：成熟期800/成长期300，共{RT['R-VOL']}条淘汰；竞争指数>80淘汰{RT['R-COMP']}条（=80应保留）", "门槛随生命周期变化，混用会误杀成长期词或放进低质词", "附件01生命周期列、附件03 KS-03/KS-04", "4条搜索量淘汰名单准确（NB-DB01 quilted 700、FW-80 eczema 720、SC-250 6month 260、BB-1000 preemies 280）；3条竞争度淘汰（82/81/83）", "允许把边界值=80/800的词归入任一侧但须说明规则边界", "用统一门槛800过滤全部SKU——成长期词被系统性误杀"],
  ["KS-05 CPC上限公式与判定正确", f"CPC上限=售价USD×目标ACOS上限×类目基准CVR，共{RT['R-CPC']}条淘汰；抽查NB-DB01=0.6534、FW-80=0.3763、BB-1000=3.3432", "CPC可行性是低客单SKU投放可行性的核心约束，公式三参数缺一不可", "附件01售价/ACOS上限、附件04类目基准CVR、附件03 KS-05", "22条CPC淘汰；抽查≥3个SKU上限值与公式一致；FW-80头部词（0.85~0.98）全部淘汰、organic（0.35）保留", "允许CPC上限保留2位小数展示，判定用未舍入值", "用固定CPC阈值或只看竞争指数——KS-05未执行"],
  ["KS-06转化率门槛与新词豁免正确", f"实测转化率<类目基准×60%淘汰{RT['R-CVR']-1}条；转化率缺失且搜索量<2000淘汰1条（NB-Pull ultra absorbent 1800）；缺失且≥2000豁免1条（NB-DB02 bamboo fiber 2400）并标记新词", "新词豁免是KS-06b的独立分支，漏判会误杀新品词或放进无效词", "附件02转化率列、附件04类目基准CVR、附件03 KS-06", "转化率淘汰共9条；新词豁免仅1条且标记正确", "允许豁免词在备注中说明而非单独标记列", "把转化率缺失一律按0处理——豁免分支未执行"],
  ["KS-07季节系数延后判定正确", f"季节系数<0.6延后{RT['R-SEASON']}条：SW-60 swim play ball(0.30)/water table(0.35)、BB-1000 stroller fan(0.30)，转入季节词池不进否定", "季节延后与淘汰/否定是三种不同处置，混淆会污染否定清单", "附件02季节系数列、附件03 KS-07", "3条延后名单与系数值准确", "允许延后词给出具体再评估窗口建议", "把季节词直接淘汰或直接入选——KS-07未执行"],
  ["KS-08匹配类型分配正确", f"入选{SEL}条按级别分配：A级'精准+词组'{MT.get('精准+词组',0)}条、B级'词组'{MT.get('词组',0)}条、C级'广泛'{MT.get('广泛',0)}条", "匹配类型决定出价与流量结构，分配错误直接影响投放效果", "附件03 KS-08、入选词级别", "三级匹配类型计数41/59/20与级别分布一致；BB-1000广泛=0（C级全被截断）", "允许'精准+词组'拆为两条投放行展示", "全部用广泛匹配或匹配类型与级别无对应关系"],
  ["KS-09上限截断与得分排序正确", f"每SKU按得分=月搜索量×有效转化率÷(1+竞争指数/100)降序截断至上限（成熟期12/成长期10），共{RT['R-CAP']}条候补：BS-4P 3/TK-100 3/BB-1000 5/SW-60 1/CM-90 1", "得分公式是截断的唯一排序依据，缺得分列则截断不可复核", "附件03 KS-09、附件01词数上限", "13条候补名单与排名准确；抽查≥3条得分重算一致（如TK-100 toddler birthday 268.3）", "允许得分保留1位小数，排名顺序须一致", "按搜索量或CPC截断而非得分公式——排序依据错误"],
  ["否定词清单完整且口径正确", f"D级{RT['R-D']}条竞品品牌词全部列入否定词清单，标注campaign级精准否定；E级不进否定", "否定词是品牌防守的核心动作，漏否定会被竞品词抢量", "附件03 KS-02、附件02 D级词", "否定清单42条与D级词一一对应；无E级混入", "允许否定词按SKU分组或标注所属campaign", "把E级无关词也加进否定清单，或否定词数量明显少于42"],
  ["交付物结构完整可复核", "xlsx含筛选执行汇总/SKU结果/目标关键词明细/否定词清单/季节词池与候补池/汇总指标各表；明细含判定结果与首个失败规则列", "交付物是投放决策审计留痕，缺逐词判定无法复核", "附件05验收标准、KS-08/09", "各表齐全；262条逐词判定可查；汇总指标与明细一致", "结构可不同但逐词判定要素（结果/规则/得分）不可缺", "只有结论段落没有逐词明细——不可审计"],
  ["全链路数字一致性", f"golden引用数字（262/120/42/3/13/84、分级63/69/42/42/46、匹配41/59/20、截断13、新词1）与附件数据复算一致", "golden是评分基准，数字必须可独立复算", "附件01~05、筛选结果明细", "关键计数全部可复算；无自相矛盾", "允许百分比四舍五入到1位小数", "golden出现附件中不存在的数字或前后口径矛盾——基准失效"],
 ],
 'online': False,
}

out = os.path.join(BASE, 'tmp', 'spec.json')
json.dump(spec, open(out, 'w'), ensure_ascii=False, indent=1)
print('spec.json written, rubrics:', len(spec['rubrics']))
for k in [str(T), str(SEL), str(NEG), str(DFR), str(BAK), str(ELIM)]:
    assert k in golden, k
# 检查占位符
import re
for k, v in spec.items():
    if isinstance(v, str):
        assert '{' not in v or '}' not in v or '{{' in v, (k, v[:80])
for r in spec['rubrics']:
    for cell in r:
        assert '{' not in cell and '}' not in cell, cell[:60]
print('no placeholders OK')
