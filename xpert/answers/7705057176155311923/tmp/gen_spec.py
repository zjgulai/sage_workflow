#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057176155311923 spec.json 生成"""
import json, os

BASE = "/Users/pray/project/xpert/answers/7705057176155311923"
TMP = os.path.join(BASE, "tmp")

PROMPT = """你是棉朵BloomBaby数据治理委员会的血缘分析专员。商品中心与财务法务部联合发起字段变更申请CR-2025-11-001：将ERP商品主数据AS-09的成本字段cost_price拆分为cost_fob/freight_inbound/duty_tax三字段并新增landed_cost统一成本口径。数据治理委员会要求在变更实施前完成字段级血缘影响评估，基准日2025-11-10。

现提供数据血缘追踪规范LT-01~06（附件01，含正向血缘/派生字段传导/未登记链路规则）、字段级血缘登记表（附件02，11条资产间字段边，覆盖成本/价格/收入/SKU四域）、资产与报表消费清单（附件03，15份报表的消费资产与消费字段+关键资产字段清单）、指标口径与消费方（附件04，13项指标公式与权威资产）、字段变更申请单（附件05，变更内容/范围/生效要求/问题背景）。

请完成《字段变更血缘影响分析报告》，须包含：①自AS-09.cost_price出发沿字段级血缘正向遍历，识别全部受影响资产、报表、指标；②区分直接影响与资产内派生影响（如cogs/gross_margin_rate由unit_cost派生）；③识别未登记直连链路风险；④判定不受影响的报表与指标并说明理由；⑤输出变更与影响总览、血缘追踪图谱、影响资产/报表/指标清单、未登记链路风险、迁移与重述建议、汇总统计、口径说明。所有判定必须可由附件数据独立复算，不得虚构字段或报表。"""

STEPS = """Step 1｜建立追踪基线：解析LT-01~06——字段级血缘=资产.字段→作业→资产.字段；正向血缘从变更源字段遍历至消费终端；资产内派生字段（cogs=unit_cost×units、gross_margin=(revenue−cogs)/revenue）视为受影响并传导；报表消费字段命中受影响字段即判定受影响；指标公式含成本字段即判定受影响；未登记直连链路单列风险。
Step 2｜构建字段级血缘图：以附件02的11条边为邻接，成本链=FE-01(AS-09.cost_price→AS-27.cost_price)→FE-02(AS-27.cost_price→AS-36.unit_cost)→FE-03(AS-36.unit_cost→AS-41.unit_cost)+FE-04(AS-36.gross_margin_rate→AS-41.gross_margin_rate)；AS-36内unit_cost派生cogs与gross_margin_rate（LT-04）。
Step 3｜正向遍历受影响字段：从AS-09.cost_price出发可达7个字段——AS-27.cost_price、AS-36.unit_cost/cogs/gross_margin_rate、AS-41.unit_cost/gross_margin_rate；受影响中间层资产=AS-27/AS-36/AS-41共3个（另含变更源AS-09）。
Step 4｜报表影响判定：对照附件03消费字段——RPT-03消费AS-41.unit_cost+gross_margin_rate命中、RPT-14消费AS-09.cost_price命中（且为直连未登记链路）、RPT-15消费AS-36.unit_cost+cogs+gross_margin_rate命中→影响报表3份；其余12份（除已停用RPT-07）消费字段不含成本链→不受影响。
Step 5｜指标影响判定：对照附件04公式——毛利率/COGS/库存成本/促销毛利校验/定价底价公式含unit_cost/cogs/landed_cost→影响指标5项；GMV/净收入/结算净收入/退货率/动销率/AOV/ROAS/CSAT不含成本字段→不受影响（动销率虽取AS-36但不含成本字段）。
Step 6｜风险与建议：RPT-14直连AS-09无作业（LT-05未登记链路）列为P0风险；给出JOB-E07/E23/E33字段映射切换landed_cost、历史成本重述、双跑校验等迁移建议与时限。
Step 7｜汇总：影响资产3中间层+变更源、影响报表3、影响指标5、不受影响报表11/指标8、未登记链路风险1。"""

GOLDEN = """《字段变更血缘影响分析报告》（变更CR-2025-11-001；基准日2025-11-10；规则依据LT-01~06；数据来源附件01~05）

一、变更与追踪结论
变更对象=AS-09.cost_price拆分为cost_fob/freight_inbound/duty_tax并新增landed_cost。自AS-09.cost_price沿字段级血缘正向遍历，可达7个受影响字段、3个中间层资产、3份报表、5项指标；另识别未登记直连链路风险1条。

二、字段级血缘追踪图谱（成本链）
AS-09.cost_price →JOB-E07→ AS-27.cost_price →JOB-E23→ AS-36.unit_cost →JOB-E33→ AS-41.unit_cost
AS-36.unit_cost ┣资产内派生→ AS-36.cogs（=unit_cost×units_sold）
              ┗资产内派生→ AS-36.gross_margin_rate（=(revenue_usd−cogs)/revenue_usd）
AS-36.gross_margin_rate →JOB-E33→ AS-41.gross_margin_rate
对照组：收入分支AS-29.net_amt_usd→AS-36.revenue_usd→AS-41.revenue_usd、价格分支AS-09.price_usd→AS-27/36/41，与成本分支在AS-36汇合但字段独立，不受本次成本变更影响。

三、影响资产清单（3个中间层+变更源）
AS-27 ods_sku_master（ODS，cost_price/landed_cost，JOB-E07映射切换）；AS-36 dws_sku_daily（DWS，unit_cost/cogs/gross_margin_rate，按landed_cost重算并重述）；AS-41 商品看板指标表（BI，unit_cost/gross_margin_rate，JOB-E33同步切换）。

四、影响报表清单（3份）
RPT-03商品分析看板←AS-41.unit_cost+gross_margin_rate；RPT-14价格监控看板←AS-09.cost_price（直连源资产，未登记链路）；RPT-15财务毛利月报←AS-36.unit_cost+cogs+gross_margin_rate。

五、不受影响范围
其余11份在用报表消费字段不含成本链（RPT-01/02/04/05/06/08/09/10/11/12/13；RPT-07已停用另计）；8项指标（GMV/净收入/结算净收入/退货率/动销率/AOV/ROAS/CSAT）公式不含成本字段——其中动销率虽取自AS-36但不含成本字段，故不受影响。

六、影响指标清单（5项）
毛利率（(revenue−cogs)/revenue，分子分母均受影响）、商品成本COGS（unit_cost×units）、库存成本（avg(unit_cost)×stock_qty）、促销毛利校验（(promo_price−landed_cost)/promo_price）、定价底价（landed_cost×(1+margin_floor)）——成本基准统一切换为landed_cost。

七、未登记链路风险（1条）
RSK-01：RPT-14价格监控看板直连AS-09源资产，无ETL作业支撑（LT-05）。cost_price拆分后三列展示字段变更，该报表不会随JOB-E07自动更新，存在口径滞后/断更风险，列为P0整改（变更前补登血缘或改经AS-27.landed_cost取数）。

八、迁移与重述建议
P0：RPT-14补登/改取数（2025-11-30前）、JOB-E07映射切landed_cost（2025-12-01）、AS-36/41历史成本重述（2025-12-01）；P1：RPT-15重跑JOB-E23/E33重述当月毛利（2025-12-05）、RPT-03双跑验证（2025-12-05）、促销毛利/定价底价规则更新（2025-12-10）；P2：库存成本重估（2025-12-15）、字段级血缘台账补登新字段边（2025-12-15）。

九、汇总统计与口径说明
受影响字段7个；影响资产3中间层+变更源；影响报表3；不受影响在用报表11/指标8；未登记链路风险1。追踪方法=附件02字段边正向遍历+LT-04资产内派生传导；报表影响以附件03消费字段命中判定；指标影响以附件04公式含成本字段判定。本报告为变更前影响评估，不含成本数值重算。"""

DELIVERABLE = "字段变更血缘影响分析报告.xlsx（deliverables/，含变更与影响总览/血缘追踪图谱/影响资产清单/影响报表清单/影响指标清单/未登记链路风险/迁移与重述建议/汇总统计/口径说明九表）"
LONG1 = "本题需要5份附件：附件01给出LT-01~06血缘追踪规范（正向遍历/派生传导/未登记链路/影响输出规则，全部判定依据）；附件02给出11条字段级血缘边（成本/价格/收入/SKU四域，构成可遍历的血缘图）；附件03给出15份报表的消费资产与消费字段及关键资产字段清单（报表影响判定基准）；附件04给出13项指标公式与权威资产（指标影响判定基准）；附件05给出变更申请单（变更对象/范围/生效要求/问题背景）。缺任一附件，正向血缘遍历与影响判定均不可复算。"
LONG2 = "交付物《字段变更血缘影响分析报告》含九表，覆盖LT-01~06全部规则适用，是字段变更上线前的血缘影响评估与迁移依据，属数据变更治理的质量门禁。"

SKILL_DESC = "零售数据治理工作流是「数据与分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖零售经营数据的标准定义、质量规则、血缘追踪、访问权限分配与审计整改的全周期治理。"
ROLES = "数据治理专员、数据管理员、BI开发工程师、数据合规专员、内控审计专员"
ABILITY = "字段级血缘建图 ||| 正向影响遍历 ||| 派生字段传导识别 ||| 报表消费命中判定 ||| 指标公式依赖分析 ||| 迁移风险评估 [6/6]"
ATTACH_LIST = "附件01_数据血缘追踪规范.xlsx；附件02_字段级血缘登记表.xlsx；附件03_资产与报表消费清单.xlsx；附件04_指标口径与消费方.xlsx；附件05_字段变更申请单.xlsx（5份）"

RUBRICS = [
 ["变更对象与血缘方向正确",
  "识别变更对象=AS-09.cost_price拆分为cost_fob/freight_inbound/duty_tax+landed_cost；沿正向血缘从变更源遍历至消费终端（LT-02）",
  "变更影响分析必须明确变更源字段与追踪方向",
  "附件05变更申请单、附件01 LT-02、附件02字段血缘",
  "变更对象与追踪方向表述正确",
  "允许将landed_cost表述为统一成本基准，变更字段不得错",
  "方向搞反（从报表倒推）或变更对象错误——影响分析失效"],
 ["受影响资产识别",
  "影响中间层资产3个：AS-27(ODS)、AS-36(DWS)、AS-41(BI)；另含变更源AS-09；受影响字段7个",
  "资产影响=血缘图上变更字段可达的资产节点",
  "附件02字段血缘边、deliverables影响资产清单",
  "3个中间层资产全部识别；AS-27/36/41归类正确",
  "允许将AS-09计入影响范围（变更源），资产数4或3均可但须说明",
  "漏判AS-36或AS-41等中间层——血缘遍历不完整"],
 ["成本链正向遍历完整",
  "成本链：AS-09.cost_price→AS-27.cost_price→AS-36.unit_cost→AS-41.unit_cost，并AS-36.unit_cost派生cogs/gross_margin_rate→AS-41.gross_margin_rate",
  "字段级血缘须逐跳追踪至终端",
  "附件02 FE-01~04边、附件01 LT-04派生规则",
  "成本链各跳全部识别；派生字段cogs/gross_margin_rate被纳入",
  "允许图谱表述形式不同，链路节点不得缺",
  "漏掉AS-36→AS-41跳或忽略资产内派生——遍历不完整"],
 ["派生字段传导识别",
  "AS-36内cogs=unit_cost×units_sold、gross_margin_rate=(revenue_usd−cogs)/revenue_usd由unit_cost派生，视为受影响并向AS-41/RPT-15传导（LT-04）",
  "派生字段是成本变更的隐性影响路径",
  "附件02备注、附件01 LT-04、附件04毛利率/COGS公式",
  "cogs与gross_margin_rate派生关系识别并纳入影响",
  "允许合并表述为'成本派生指标'，两字段不得漏",
  "只追踪显式字段边忽略派生——影响范围低估"],
 ["影响报表识别",
  "影响报表3份：RPT-03(AS-41.unit_cost+gross_margin_rate)、RPT-14(AS-09.cost_price)、RPT-15(AS-36.unit_cost+cogs+gross_margin_rate)",
  "报表消费字段命中受影响字段即判定受影响（LT-03）",
  "附件03报表消费字段、deliverables影响报表清单",
  "3份报表全部识别；命中字段引用正确",
  "允许RPT-14同时标注未登记链路，报表归类不得错",
  "漏判RPT-15或误判不含成本字段的报表——消费命中判定失败"],
 ["不受影响范围正确排除",
  "其余11份在用报表（RPT-01/02/04/05/06/08/09/10/11/12/13）消费字段不含成本链→不受影响；RPT-07已停用另计",
  "影响分析须证明范围边界，避免过度扩大",
  "附件03全部报表消费字段、deliverables汇总统计",
  "不受影响报表范围界定正确；RPT-07停用状态说明",
  "允许将RPT-07归入'不适用'，11份在用不受影响计数不得错",
  "把不含成本字段的报表误判为受影响——范围失控"],
 ["影响指标识别",
  "影响指标5项：毛利率、商品成本COGS、库存成本、促销毛利校验、定价底价（公式含unit_cost/cogs/landed_cost）；不受影响8项含动销率（取AS-36但不含成本字段）",
  "指标影响以公式是否含成本字段判定",
  "附件04指标口径公式、deliverables影响指标清单",
  "5项影响指标全部识别；动销率不受影响的边界判定正确",
  "允许库存成本归类有争议（涉及AS-23），5项不得少",
  "漏判定价底价/促销毛利校验等业务指标——指标依赖分析不全"],
 ["未登记链路风险识别",
  "RSK-01：RPT-14价格监控直连AS-09源资产，无ETL作业支撑（LT-05未登记链路），cost_price拆分后不会随JOB-E07自动更新",
  "未登记直连链路不计入作业遍历但须单列风险",
  "附件03 RPT-14备注、附件01 LT-05、附件05风险提示",
  "RPT-14未登记链路风险识别并给出处置建议",
  "允许建议改经AS-27取数或补登作业，风险判定不得改",
  "漏判未登记链路或未给迁移前处置——风险遗漏"],
 ["迁移与重述建议",
  "P0三项（RPT-14补登/改取数、JOB-E07映射切landed_cost、AS-36/41历史成本重述）+P1三项+P2两项，覆盖字段映射切换/历史重述/双跑校验/血缘台账更新",
  "变更治理须覆盖映射切换、历史重述、口径统一、台账更新",
  "deliverables迁移与重述建议、附件05生效要求、附件01 LT-06",
  "建议覆盖映射切换+历史重述+双跑+台账更新；时限不晚于2025-12-01生效要求",
  "允许建议项合并或增补，核心三项（映射/重述/未登记链路）不得缺",
  "缺历史重述或未提未登记链路处置——迁移方案不完整"],
 ["交付物结构完整（加分）",
  "报告xlsx含变更与影响总览/血缘追踪图谱/影响资产清单/影响报表清单/影响指标清单/未登记链路风险/迁移与重述建议/汇总统计/口径说明九表",
  "变更影响评估是上线前质量门禁依据",
  "deliverables/字段变更血缘影响分析报告.xlsx",
  "九表齐全；判定与golden一致",
  "允许sheet命名不同，九类信息不可缺",
  "缺血缘图谱或口径说明——交付物不完整"],
]

spec = dict(
 tid="7705057176155311923", s2="零售数据治理工作流", s3="追踪数据血缘关系",
 industry="零售电商", skill_desc=SKILL_DESC, roles=ROLES, ability=ABILITY,
 prompt=PROMPT, attach_list=ATTACH_LIST, long_attach1=LONG1,
 steps=STEPS, golden=GOLDEN, deliverable=DELIVERABLE, long_attach2=LONG2,
 rubrics=RUBRICS, online=False,
)
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w"), ensure_ascii=False, indent=1)
print("spec.json written")
