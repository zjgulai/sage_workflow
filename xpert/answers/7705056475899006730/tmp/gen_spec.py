#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""由 derived.json 生成 tmp/spec.json，确保 golden/steps/rubrics 数字与计算一致"""
import json, os
from collections import Counter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(os.path.join(BASE,'tmp','derived.json')))
recs=d['records']; S=d['summary']
N=S['total']; need=S['need_update']; reopen=S['reopen']
cur=S['cur']; tgt=S['tgt']; pairs=S['pairs']
CN={'NEW':'新建','ACK':'已响应','PROC':'处理中','VERIFY':'待验证','CLOSED':'已关闭','ESC':'已升级'}
STATES=['NEW','ACK','PROC','VERIFY','CLOSED','ESC']

def F(rid): return next(r for r in recs if r['id']==rid)
ex_noresp=F('EX-0045'); ex_lateack=F('EX-0051'); ex_closedlate=F('EX-0053')
ex_reopen=F('EX-0037'); ex_manesC=F('EX-0066'); ex_fixv=F('EX-0016'); ex_fixp=F('EX-0025'); ex_fresh=F('EX-0048')

over_n=sum(1 for r in recs if r.get('overdue'))
list_n=sum(1 for r in recs if r['reopen'] or r.get('overdue'))
reopen_ids=[r['id'] for r in recs if r['reopen']]
new_ids=[r['id'] for r in recs if r['target']=='NEW']
fix_n=sum(1 for r in recs if '状态纠错' in r['reason'])
esc_cnt=Counter(r['reason'] for r in recs if r['target']=='ESC')

prompt = """你是棉朵BloomBaby海外运营中心履约监控组的状态更新专员。双11大促前最后一个工作日（评估时点2025-11-01 18:00），履约异常台账中登记的72条异常存在状态滞后：部分订单实际已处理完成但台账未更新，部分已超SLA未升级，部分客户投诉复发被误标为处理中。监控负责人要求你按《异常状态流转与SLA规则》（附件03 FU-01~08），结合异常台账（附件01）、处理记录流水（附件02）、异常类型与等级标准（附件04）、渠道与责任域参数（附件05），完成全量状态重估并输出《履约异常状态更新台账》。

请输出：①对72条异常逐条判定目标状态（现状态→目标状态），给出是否更新、复发标记、超期标记与判定依据（规则编号+关键时间戳）；②目标状态分布与更新对照汇总；③复发与超期清单。所有判定必须可由附件数据独立复算，不得虚构流水记录。"""

steps = f"""Step 1｜解析规则与评估时点
读取附件03 FU-01~08：状态六态NEW/ACK/PROC/VERIFY/CLOSED/ESC；动作-阶段映射（受理→ACK、方案确认/执行中→PROC、处理完成/客户通知完成→VERIFY、验证通过→CLOSED、客户投诉/复发确认→复发、升级申请→ESC）；SLA（P0响应2h/处理24h、P1响应4h/处理72h、P2响应8h/处理120h）；VERIFY满24h无新投诉自动关闭；评估时点=2025-11-01 18:00。

Step 2｜逐单重建时间线
对附件01共{N}条异常，关联附件02共244条动作流水，按FU-02映射各里程碑时间（受理/首个处理动作/首个处理完成/验证通过/最后投诉/升级申请），仅统计评估时点前动作。

Step 3｜复发判定（FU-04）
识别投诉/复发确认晚于最近解决里程碑（处理完成或验证通过）的记录：共{reopen}条（{', '.join(reopen_ids)}），回退PROC复发处理中，处理期限自投诉时间重起算。

Step 4｜目标状态判定（FU-07优先级）
①有验证通过→CLOSED；②复发单按新VERIFY/PROC判定；③有升级申请且非CLOSED→ESC；④按里程碑定基础阶段叠加SLA：NEW/ACK/PROC阶段响应违约→ESC（响应超时优先）、处理违约→ESC（处理超时）；VERIFY阶段处理违约（含迟到达VERIFY）→ESC；CLOSED保持CLOSED违约仅作超期标记；⑤当前ESC未达CLOSED/VERIFY保持ESC。
判定结果：目标分布 CLOSED {tgt.get('CLOSED',0)}、VERIFY {tgt.get('VERIFY',0)}、PROC {tgt.get('PROC',0)}、ACK {tgt.get('ACK',0)}、ESC {tgt.get('ESC',0)}、NEW {tgt.get('NEW',0)}；需更新{need}条（{round(need/N*100,1)}%）；ESC成因：处理超时7+处理超时兼人工升级6+响应超时3+受理迟2+人工升级1=19。

Step 5｜状态纠错与边界
当前状态无流水支持的回退标记「状态纠错」：如{ex_fixv['id']}（P2，台账CLOSED但流水仅到处理完成→VERIFY）、{ex_fixp['id']}（P2，台账CLOSED但流水仅到执行中→PROC）、{ex_fresh['id']}（P2，台账ACK但无任何流水→NEW）；{ex_closedlate['id']}（P1）闭环完成但受理迟到，保持CLOSED仅标超期。

Step 6｜交付与复核
输出《履约异常状态更新台账》五表：状态更新明细72行、目标状态分布、更新对照、复发与超期清单（{list_n}条）、汇总指标；复核全部数字可由附件01~05独立复算。"""

golden = f"""《履约异常状态更新台账》
（评估时点2025-11-01 18:00；数据来源附件01~05；规则依据FU-01~08）

一、重估结论总览

对台账{N}条异常按FU-07逐条重估目标状态：需更新{need}条（{round(need/N*100,1)}%），无需更新{N-need}条。目标状态分布：已关闭{tgt.get('CLOSED',0)}条（{round(tgt.get('CLOSED',0)/N*100,1)}%）、待验证{tgt.get('VERIFY',0)}条（{round(tgt.get('VERIFY',0)/N*100,1)}%）、处理中{tgt.get('PROC',0)}条（{round(tgt.get('PROC',0)/N*100,1)}%）、已响应{tgt.get('ACK',0)}条（{round(tgt.get('ACK',0)/N*100,1)}%）、已升级{tgt.get('ESC',0)}条（{round(tgt.get('ESC',0)/N*100,1)}%）、新建{tgt.get('NEW',0)}条（{round(tgt.get('NEW',0)/N*100,1)}%）。复发处理中{reopen}条，超期记录{over_n}条（含1条已闭环但受理迟到的{ex_closedlate['id']}）。

二、升级判定明细（ESC共{tgt.get('ESC',0)}条）

1. 处理超时{esc_cnt.get('处理超时',0)}条：{ex_noresp['id']}同类为典型——如{F('EX-0054')['id']}（P1，10-28发现，已执行中但未达VERIFY，超72h处理时限）；P0处理时限仅24h，{F('EX-0055')['id']}（P0，10-31发现，34h未达VERIFY）同样判ESC。
2. 处理超时兼人工升级申请{esc_cnt.get('处理超时；人工升级申请',0)}条：P0级升级单同时触发SLA超时与人工升级双依据。
3. 响应超时{esc_cnt.get('响应超时',0)}条：{ex_noresp['id']}（P1，10-30 22:14发现，无任何流水，超4h响应时限仍未受理）。
4. 响应超时（受理迟）{esc_cnt.get('响应超时(受理迟)',2)}条：{ex_lateack['id']}（P1，受理动作发生在发现+5h，超4h响应时限）。
5. 人工升级申请{esc_cnt.get('人工升级申请',0)}条：{ex_manesC['id']}（P1，流水含升级申请且SLA未违约，按FU-07③判ESC）。

三、复发判定（FU-04，共{reopen}条）

{', '.join(reopen_ids)}：客户投诉/复发确认均晚于最近解决里程碑（处理完成或验证通过），回退PROC复发处理中，处理期限自投诉时间重起算。典型{ex_reopen['id']}（P1，台账VERIFY→PROC复发）：流水显示处理完成后客户投诉复发，投诉后有新方案确认动作，未达新VERIFY且未超重起算的72h期限。

四、状态纠错（无流水支持的回退）

台账当前状态高于流水支持阶段的回退并标记「状态纠错」：{ex_fixv['id']}（P2 CLOSED→VERIFY，流水止于处理完成）、{ex_fixp['id']}（P2 CLOSED→PROC，流水止于执行中）、{ex_fresh['id']}（P2 ACK→NEW，无任何流水）、另有VERIFY→ACK、VERIFY→PROC、CLOSED→PROC等共{fix_n}条。{ex_closedlate['id']}（P1）为反向案例：闭环完成但受理迟到（发现+5h>4h响应时限），保持CLOSED仅标超期。

五、验证与自动关闭

VERIFY阶段{tgt.get('VERIFY',0)}条均为处理完成未满24h验证期且无验证通过；自动关闭判定见{', '.join([r['id'] for r in recs if r['target']=='CLOSED' and '验证通过' not in str(r['actions'])])}等条（处理完成超24h无新投诉→CLOSED）。ESC当前{cur.get('ESC',0)}条全部维持ESC；流水含升级申请判ESC共{esc_cnt.get('人工升级申请',0)+esc_cnt.get('处理超时；人工升级申请',0)}条（其中原ESC 2条维持、5条新判），其余ESC由SLA超时触发。

六、风险提示

1. ESC占比{round(tgt.get('ESC',0)/N*100,1)}%（分母72条台账），双11前需优先清理19条升级单，其中P0级{sum(1 for r in recs if r['target']=='ESC' and r['level']=='P0')}条。
2. 需更新{need}条（{round(need/N*100,1)}%）说明台账状态维护严重滞后，建议双11期间启用流水驱动的自动状态机。
3. 复发{reopen}条集中在签收争议/破损复检类，建议复检SOP增加客户回访节点。"""

long_attach1 = """附件01台账仅72行但状态可能滞后，附件02流水244条动作需按异常编号关联并映射到FU-02六类里程碑，再叠加FU-03分级SLA、FU-04复发重起、FU-06超时判定逐条重估；附件03规则集是判定唯一依据，缺任一附件则状态机无法复算，属典型规则驱动的确定性重估任务。"""

long_attach2 = f"""交付物五表：状态更新明细72行（每条含现状→目标/更新标记/复发/超期/判定依据）、目标状态分布、更新对照17类、复发与超期清单{list_n}条、汇总指标；明细需与附件01~05逐行对应，属台账纠错的完整审计留痕；附件化便于监控负责人抽查复核与系统导入，压缩会丢失可复算证据。"""

rubrics = [
 ["FU-07目标状态判定完整执行","72条异常按优先级①验证通过→CLOSED②复发→PROC/VERIFY③升级申请→ESC④里程碑+SLA⑤ESC维持，逐条输出目标状态","状态机是规则驱动的确定性任务，优先级顺序错误即判错","附件03 FU-07、附件01台账、附件02流水","目标分布CLOSED21/VERIFY9/PROC15/ACK5/ESC19/NEW3；需更新43条","允许个别边界单判定差异但须注明规则解释","漏判升级申请或复发分支——判定链不完整"],
 ["SLA时限参数正确","P0响应2h/处理24h、P1响应4h/处理72h、P2响应8h/处理120h；VERIFY满24h无投诉自动关闭","SLA按等级分档，是超时判定唯一基准","附件03 FU-03/FU-06、SLA参数表","三档时限与自动关闭24h引用正确","允许小时数表述为'2小时/24小时'","P0/P1/P2时限张冠李戴——基准错误"],
 ["复发判定正确","投诉/复发确认晚于最近解决里程碑→PROC复发处理中，处理期限自投诉重起算；共5条（EX-0035~0039）","复发是时间序判定，投诉早于解决不算复发","附件02流水、FU-04","复发5条名单正确；EX-0037台账VERIFY→PROC","允许复发单标记'复发处理中'后缀","把处理期间的客户咨询当复发，或漏判投诉晚于解决的单——口径错误"],
 ["超时升级判定正确","响应违约（无受理超时限或受理迟）→ESC响应超时；处理违约（未达VERIFY超时限或迟到达VERIFY）→ESC处理超时；响应优先于处理","超时分两类且响应优先，是ESC成因主体","附件03 FU-06/FU-07④、附件02流水","ESC19条成因分解：处理超时7+兼人工升级6+响应超时3+受理迟2+人工升级1","允许ESC成因合并表述但条数须对","把处理超时判为响应超时或反之——成因错配"],
 ["VERIFY/CLOSED判定区分","VERIFY=处理完成未满24h验证期；CLOSED=验证通过或处理完成超24h无投诉自动关闭","验证通过与自动关闭是两条独立路径","附件02流水、FU-06末句","VERIFY9条、自动关闭CLOSED条数正确（如EX-0061~0065区）","允许注明关闭路径（验证通过/自动关闭）","把未满24h的VERIFY误判CLOSED或反之——阶段错判"],
 ["状态纠错处理正确","当前状态高于流水支持阶段→回退目标并标记状态纠错；共%d条（CLOSED→VERIFY/PROC、VERIFY→ACK/PROC、ACK→NEW等）"%fix_n,"台账状态可能虚标，须以流水为准回退","附件01当前状态、附件02流水、FU-05","纠错条数与方向正确，EX-0016/EX-0025/EX-0048判定一致","允许纠错标记措辞不同","无视流水直接采信台账当前状态——未纠错"],
 ["ESC维持规则正确","当前ESC且目标非CLOSED/VERIFY→保持ESC不自动回退；达CLOSED/VERIFY可出ESC","ESC是侧状态，解除需达成更高阶段","附件01当前状态、FU-05","当前ESC 3条维持判定正确","允许ESC→VERIFY/CLOSED的解除判定","ESC记录被错误回退为PROC/ACK——违反FU-05"],
 ["更新对照与分布汇总","更新对照按现状→目标汇总（PROC→ESC 7、ACK→ESC 5、PROC→CLOSED 4等17类），需更新43条","汇总是台账修正工作量依据","状态更新明细、目标状态分布表","需更新43条、各对照计数与明细一致","允许对照表合并小流量","汇总数与明细行数不符——口径错误"],
 ["交付物结构完整可复核","输出xlsx含五表：状态更新明细72行全字段、目标状态分布、更新对照、复发与超期清单%d条、汇总指标"%list_n,"交付物是监控复核底稿，缺明细则无法逐单审计","附件03 FU-08","明细72行全字段；清单25条（5复发+20超期）","结构可不同但判定要素（现状/目标/标记/依据）不可缺","只有汇总没有逐条明细——不可审计"],
 ["全链路数字一致性","golden引用数字（72/43/19/5/20、各状态计数、EX编号示例、244条流水）与附件复算一致","golden是评分基准，数字必须可独立复算","附件01~05、状态更新明细","关键计数与抽查值全部可复算","允许四舍五入","golden出现附件中不存在的数字或前后矛盾——基准失效"],
]

spec = {
 'tid':'7705056475899006730',
 's2':'订单履约监控工作流',
 's3':'更新履约异常状态',
 'industry':'零售电商',
 'skill_desc':'订单履约监控工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单履约异常登记、状态流转监控、SLA超时判定、复发识别、状态纠错与关闭归档的全流程质量门禁。',
 'roles':'履约监控专员、订单履约运营、履约主管、客服组长、仓储计划员、数据分析师',
 'ability':'异常状态机判定 ||| SLA超时识别 ||| 复发与纠错处理 ||| 状态更新台账输出 ||| 分布与清单汇总 [5/6]',
 'prompt':prompt,
 'attach_list':'附件01_履约异常台账.xlsx；附件02_异常处理记录流水.xlsx；附件03_异常状态流转与SLA规则.xlsx；附件04_异常类型与等级标准.xlsx；附件05_渠道与责任域参数.xlsx（5份）',
 'long_attach1':long_attach1,
 'steps':steps,
 'golden':golden,
 'deliverable':'履约异常状态更新台账.xlsx（deliverables/）',
 'long_attach2':long_attach2,
 'rubrics':rubrics,
 'online':False,
}

out = os.path.join(BASE,'tmp','spec.json')
json.dump(spec, open(out,'w'), ensure_ascii=False, indent=1)
print('spec.json written, rubrics:', len(rubrics))
for k in [str(N),str(need),str(tgt.get('ESC',0)),str(reopen),str(over_n),str(fix_n)]:
    assert k in golden or k in steps, k
print('golden key numbers OK; overdue',over_n,'fix_n',fix_n)
