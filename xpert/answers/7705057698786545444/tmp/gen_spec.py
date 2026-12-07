#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""由 tmp/derived.json 生成 tmp/spec.json（题 7705057698786545444 核验用户授权状态-广告受众上传）"""
import json, os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(os.path.join(BASE,'tmp','derived.json')))
N=d['n']; PS=d['pset']; PL=d['plat']; RK=d['risk']; DR=d['drop']
plan=d['plan']; auth=d['auth']

def pct(a): return f"{a}/{N}={a/N*100:.1f}%"

prompt = """你是棉朵BloomBaby品牌营销中心的营销运营合规专员。双11大促（2025-11-08~11-21）前，市场部计划于2025-11-05/06向Meta Customer Match、Google Customer Match、TikTok Custom Audience上传三批广告受众用于再营销。受众池含未授权、已撤回、删除请求、未成年等高风险记录，上传前必须完成授权核验。现提供：附件01广告受众候选清单（150条，含email/phone SHA256）、附件02用户授权与同意台账（150条）、附件03删除请求与特殊标记（16条）、附件04广告受众上传规则AD-RULE-001~008、附件05广告平台受众规格与上传批次计划（3批次）。

请完成《广告受众上传授权核验报告》，须包含：①对150条受众逐条判定Meta/Google/TikTok三平台可传性（各含判定依据）及可上传平台集；②按AD-RULE-003优先执行特殊标记（删除请求/未成年标记/法务冻结）；③按AD-RULE-004核验哈希规范并识别明文PII等违规；④按AD-RULE-005/006执行平台字段与国家差异（Google需email_hash、TikTok国家限制、EEA/UK合法利益边界）；⑤按AD-RULE-007处理版本与时效复核；⑥将附件05三批计划与授权结果做差异核对；⑦输出分组统计（百分比须标分母=150）、异常与清理清单、口径说明。所有判定必须可由附件数据复算，不得虚构同意状态。"""

steps = f"""Step 1｜建立核验基线：解析附件04 AD-RULE-001~008——判定全集=受众候选清单150条、证据优先级（特殊标记>同意状态>平台规格）、哈希规范、平台字段/国家差异、时效复核、输出口径。
Step 2｜建立关联索引：以受众ID关联附件01↔02↔03；识别附件03命中16条（删除请求8+未成年标记6+法务冻结2）。
Step 3｜基础授权判定：已撤回/未记录→全平台禁止；同意须版本v2025.03或法务豁免且同意时间≤36个月（≥2022-11-01）；合法利益仅EEA/UK且仅Google/TikTok。
Step 4｜哈希字段核验：SHA256小写64位hex为有效；剔除明文/短哈希/HASH_PENDING/NULL等非标值；email_hash剔除{DR.get('email_hash',0)}条、phone_hash剔除{DR.get('phone_hash',0)}条。
Step 5｜平台级判定：Meta=任一合法hash；Google=合法email_hash必需；TikTok=任一合法hash+支持国家（MX/BR/AR/CL/CO不支持）。
Step 6｜汇总：全平台可传{PS.get('Meta+Google+TikTok',0)}条（{pct(PS.get('Meta+Google+TikTok',0))}）、部分平台{sum(v for k,v in PS.items() if k not in ('Meta+Google+TikTok','无可传平台'))}条、全平台不可传{PS.get('无可传平台',0)}条（{pct(PS.get('无可传平台',0))}）；平台维度Meta可传{PL['Meta']['可传']}条（{pct(PL['Meta']['可传'])}）、Google{PL['Google']['可传']}条（{pct(PL['Google']['可传'])}）、TikTok{PL['TikTok']['可传']}条（{pct(PL['TikTok']['可传'])}）。
Step 7｜计划差异核对：JOB-META-01计划{plan['Meta']}vs授权{auth['Meta']}（差{plan['Meta']-auth['Meta']}）、JOB-GOOG-01计划{plan['Google']}vs授权{auth['Google']}（差{plan['Google']-auth['Google']}）、JOB-TIKTOK-01计划{plan['TikTok']}vs授权{auth['TikTok']}（差{plan['TikTok']-auth['TikTok']}），合计计划{sum(plan.values())}vs授权{sum(auth.values())}（差{sum(plan.values())-sum(auth.values())}），须裁剪后上传。
Step 8｜输出交付物：《广告受众上传授权核验报告》含核验总表150条、分组统计、上传计划差异、异常与清理清单、口径说明，全部判定可由附件01–05按AD-RULE复算。"""

golden = f"""《广告受众上传授权核验报告》核验说明（基准日2025-11-01；数据来源附件01–05，规则依据AD-RULE-001~008；分母=受众候选清单150条）

一、核验结论总览
对150条受众候选完成Meta/Google/TikTok三平台上传授权核验：全平台可传{PS.get('Meta+Google+TikTok',0)}条（{pct(PS.get('Meta+Google+TikTok',0))}）、部分平台可传{sum(v for k,v in PS.items() if k not in ('Meta+Google+TikTok','无可传平台'))}条（{sum(v for k,v in PS.items() if k not in ('Meta+Google+TikTok','无可传平台'))/N*100:.1f}%）、全平台不可传{PS.get('无可传平台',0)}条（{pct(PS.get('无可传平台',0))}）。

二、平台维度可传量
Meta可传{PL['Meta']['可传']}条（{pct(PL['Meta']['可传'])}）、不可传{PL['Meta']['不可传']}条；Google可传{PL['Google']['可传']}条（{pct(PL['Google']['可传'])}）、不可传{PL['Google']['不可传']}条；TikTok可传{PL['TikTok']['可传']}条（{pct(PL['TikTok']['可传'])}）、不可传{PL['TikTok']['不可传']}条。可传平台集分布：Meta+Google+TikTok {PS.get('Meta+Google+TikTok',0)}条、Meta+TikTok {PS.get('Meta+TikTok',0)}条、Google+TikTok {PS.get('Google+TikTok',0)}条、Meta+Google {PS.get('Meta+Google',0)}条、Google单平台 {PS.get('Google',0)}条、无可传平台{PS.get('无可传平台',0)}条。

三、全平台不可传原因（合计{PS.get('无可传平台',0)}条）
特殊标记命中16条中删除请求8条+未成年标记6条+法务冻结2条（法务冻结2条与已撤回场景重叠，按AD-RULE-003优先显示冻结）；已撤回广告同意（未被冻结覆盖）10条；无同意记录15条；同意版本v2024.01未豁免10条；同意时间>36个月6条。禁止类合计{PS.get('无可传平台',0)}条判风险=高/中。

四、部分平台可传原因（合计{sum(v for k,v in PS.items() if k not in ('Meta+Google+TikTok','无可传平台'))}条）
email_hash非法/缺失17条（含2条明文邮箱PII违规）→Google不可传（需email_hash）、Meta/TikTok经phone_hash可传；EEA/UK「合法利益」8条→Meta需明确同意不可传、Google/TikTok可传；TikTok不支持国家（MX/BR/AR/CL/CO）7条→仅TikTok不可传。

五、哈希与时效
email_hash剔除字段{DR.get('email_hash',0)}条（{pct(DR.get('email_hash',0))}）、phone_hash剔除{DR.get('phone_hash',0)}条；复核标记{d['review']}条（旧版未豁免10+时效过期6，AD-RULE-007）。

六、上传计划差异核对
JOB-META-01计划{plan['Meta']}条vs授权可传{auth['Meta']}条，差{plan['Meta']-auth['Meta']}条；JOB-GOOG-01计划{plan['Google']}条vs授权{auth['Google']}条，差{plan['Google']-auth['Google']}条；JOB-TIKTOK-01计划{plan['TikTok']}条vs授权{auth['TikTok']}条，差{plan['TikTok']-auth['TikTok']}条；合计计划{sum(plan.values())}条vs授权{sum(auth.values())}条，差{sum(plan.values())-sum(auth.values())}条。三批计划均超授权量，须按核验可传清单裁剪后方可上传。

七、风险分布与口径
风险=高{RK['高']}条（{pct(RK['高'])}，禁止类：撤回/删除/未成年/冻结）、中{RK['中']}条（{pct(RK['中'])}，边界类：无记录/旧版/过期/哈希缺陷/字段不全/合法利益）、低{RK['低']}条（{pct(RK['低'])}，正常可传）。全部百分比分母=150；全部结论可由附件01–05按AD-RULE-001~008复算。"""

long_attach1 = """本题需要5份附件：附件01是判定全集（150条受众候选含SHA256哈希与国家），缺它无从判定；附件02同意台账是授权状态核心证据（同意/合法利益/已撤回/未记录+版本+时效）；附件03特殊标记是最高优先级禁止源（删除请求/未成年/法务冻结16条）；附件04 AD-RULE-001~008是判定规则唯一依据（哈希规范/平台差异/时效复核）；附件05平台规格与上传计划提供平台硬性要求与计划差异核对基线。五者分别承担全集、授权证据、禁止源、规则、平台规格五类角色，缺一则核验不完整。"""
long_attach2 = """交付物含150条逐条三平台判定、平台维度统计、计划差异核对与异常清理清单，属上传前授权合规留痕与裁剪依据；逐条判定须与附件01–05一一对应，压缩会丢失平台级裁剪与争议追溯依据。"""

spec = {
 'tid':'7705057698786545444',
 's2':'消费者与数据合规工作流',
 's3':'核验用户授权状态',
 'industry':'零售电商',
 'skill_desc':'消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。',
 'roles':'营销运营合规专员、数据合规专员、CRM运营专员、生命周期营销经理、合规审计专员、用户增长运营',
 'ability':'多源授权数据交叉核验 ||| 平台差异化授权判定 ||| 特殊标记优先执行 ||| 哈希规范与PII核验 ||| 受众上传台账输出 [5/6]',
 'prompt':prompt,
 'attach_list':'附件01_广告受众候选清单.xlsx；附件02_用户授权与同意台账.xlsx；附件03_删除请求与特殊标记.xlsx；附件04_广告受众上传规则.xlsx；附件05_广告平台受众规格与上传计划.xlsx（5份）',
 'long_attach1':long_attach1,
 'steps':steps,
 'golden':golden,
 'deliverable':'广告受众上传授权核验报告.xlsx（deliverables/）',
 'long_attach2':long_attach2,
 'rubrics':[
  ["核验全集与关联完整",
   "以受众候选清单150条为唯一全集完成逐条三平台判定，受众ID正确关联同意台账与特殊标记，无遗漏",
   "受众上传是全量门禁，漏核验即合规风险敞口；关联键错误导致误判",
   "附件01受众ID全集150条；附件02/03关联键",
   "150条全覆盖；附件03命中16条正确识别",
   "允许匹配表述为'按受众ID join'，覆盖率须=100%",
   "只抽查部分受众或漏关联附件03特殊标记——全集口径错误"],
  ["特殊标记优先执行",
   "命中附件03任一标记（删除请求/未成年标记/法务冻结）→全平台禁止，优先级高于同意状态；删除8+未成年6+冻结2=16条",
   "特殊标记是合规红线，优先级错误会让已删除/未成年数据流入广告平台",
   "附件03标记类型列；附件04 AD-RULE-003",
   "16条命中全部禁止；删除请求已受理/处理中/已完成均视为命中",
   "允许标记类型归类粒度不同，禁止结论不得错",
   "让同意状态覆盖特殊标记，或漏判未成年标记——AD-RULE-003未执行"],
  ["基础授权与时效判定",
   "同意须v2025.03版本或法务豁免且同意时间≤36个月（≥2022-11-01）；已撤回/未记录/旧版未豁免/超36月→全平台禁止并按规则标记复核",
   "授权时效是上传合法性基础，旧版同意与超期同意不得沿用",
   "附件02同意版本/时间列；附件04 AD-RULE-002/007",
   "旧版未豁免10条、超36月6条判禁止+复核；复核合计16条",
   "允许复核阈值表述为'>36个月'，对象不得错",
   "把v2024.01未豁免或2021~2022年同意当有效授权——AD-RULE-007误用"],
  ["哈希规范与PII核验",
   "SHA256小写64位hex为有效；剔除明文/短哈希/HASH_PENDING/NULL等非标值；识别2条明文邮箱PII违规；email_hash剔除17条、phone_hash剔除0条",
   "哈希规范是平台接收前提，明文PII上传属数据泄露事件",
   "附件01哈希列；附件04 AD-RULE-004",
   "email_hash剔除17条（含2条明文）；phone_hash剔除0条",
   "允许非标值枚举表述不同，剔除计数不得错",
   "把HASH_PENDING/明文当合法hash上传，或漏报明文PII——AD-RULE-004未执行"],
  ["平台字段差异判定",
   "Meta=任一合法hash；Google=合法email_hash必需（phone-only不可）；TikTok=任一合法hash+支持国家；结果Meta可传85、Google 76、TikTok 86",
   "三平台字段要求不同，统一口径会导致Google批量失败或TikTok违规",
   "附件05平台规格；附件04 AD-RULE-005",
   "Meta85/Google76/TikTok86；Google不可传74含email_hash缺失17+禁止类57中部分",
   "允许平台判定表述为'可传/不可传'，计数不得错",
   "用Meta口径套Google（忽略email必需），或让phone-only进Google——AD-RULE-005误用"],
  ["国家/地区与合法利益边界",
   "TikTok仅支持附件05列表国家（MX/BR/AR/CL/CO不支持）→7条仅TikTok不可传；EEA/UK合法利益8条→Meta需明确同意不可传、Google/TikTok可传",
   "国家与法域差异是平台级合规边界，误判导致覆盖缺口或违规上传",
   "附件05支持列表；附件02同意状态；附件04 AD-RULE-002/006",
   "国家限制7条仅TikTok不可传；合法利益8条Google+TikTok可传",
   "允许法域表述为'EEA/UK'，判定方向不得反",
   "让合法利益用户进Meta，或把MX用户传TikTok——边界规则误用"],
  ["可上传平台集合成",
   "合成可上传平台集：Meta+Google+TikTok 61条（40.7%）、Meta+TikTok 17条、Google+TikTok 8条、Meta+Google 7条、Google单平台0条、无可传平台57条（38.0%）；百分比分母=150",
   "平台集是裁剪上传文件的直接依据，合成错误导致过传或漏传",
   "deliverable核验总表/分组统计；AD-RULE-008",
   "61/17/8/7/0/57六档分布；各占比分母=150",
   "允许平台集表述为'全平台/部分平台/无'，计数不得错",
   "把不可传平台计入可传集，或百分比分母用其他值——统计口径错误"],
  ["风险分级标记",
   "风险=高26条（禁止类：撤回/删除/未成年/冻结，占比17.3%）、中56条（边界类：无记录/旧版/过期/哈希缺陷/字段不全/合法利益，占比37.3%）、低68条（正常可传，占比45.3%）",
   "风险分级决定整改优先级，禁止类与边界类混淆影响处置时效",
   "deliverable风险列；AD-RULE-008",
   "高26/中56/低68；各占比分母=150",
   "允许风险定义粒度不同，三档计数不得错",
   "把禁止类标低或把正常记录标高——分级口径错误"],
  ["上传计划差异核对",
   "将附件05三批计划与授权结果核对：JOB-META-01计划95vs授权85差10、JOB-GOOG-01计划82vs授权76差6、JOB-TIKTOK-01计划92vs授权86差6，合计269vs247差22；结论=须裁剪后上传",
   "计划差异是市场部与合规的对齐凭证，超授权上传即违规",
   "附件05上传批次计划；deliverable上传计划差异表",
   "三批差异10/6/6、合计22；差异方向=计划-授权",
   "允许差异表述为'超授权N条'，方向不得反",
   "忽略计划差异或把授权数当计划数——AD-RULE-008差异核对未执行"],
  ["交付物完整可复算",
   "输出《广告受众上传授权核验报告》含核验总表150条/分组统计/上传计划差异/异常与清理清单/口径说明；逐条判定含三平台依据；数字可由附件复算",
   "核验报告是上传放行凭证，缺逐条依据则无法审计复核",
   "全部附件；deliverable五个工作表",
   "150条逐条三平台判定+依据完整；统计分母标注",
   "结构可不同，逐条明细/统计/差异/异常/口径不可缺",
   "只有汇总数字没有逐条判定依据——报告不可复核"],
 ],
 'online':False,
}

out = os.path.join(BASE,'tmp','spec.json')
json.dump(spec, open(out,'w'), ensure_ascii=False, indent=1)
print('spec.json written, rubrics:', len(spec['rubrics']))
for k in ['150','61','57','85','76','86','17','26','56','68','16','95','82','92','AD-RULE-003','2022-11-01']:
    assert k in golden or k in steps or k in prompt, k
print('golden key numbers OK')
