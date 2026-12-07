#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""由 tmp/derived.json 生成 tmp/spec.json，确保 golden/steps/rubrics 数字与计算一致"""
import json, os
from collections import Counter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(os.path.join(BASE, 'tmp', 'derived.json')))
rows = d['rows']; SD = d['status_dist']
TOTAL = d['scope']

def pct(n, den=TOTAL): return f'{n}/{den}={n / den * 100:.1f}%'

# 关键派生值
attr_rate = d['attr_orders'] / d['win_orders'] * 100
mapped_cov = d['mapped_count'] / TOTAL * 100
touch_cov = d['cust_with_touch'] / TOTAL * 100
unattr_rate = d['unattr_orders'] / d['win_orders'] * 100
t_touch_res = d['t_by_user'] / d['t_valid'] * 100
c_res = d['c_by_user'] / d['c_valid'] * 100
plat = d['plat_attr']; ptouch = d['plat_touch']
meta_ctr = ptouch['Meta'][1] / ptouch['Meta'][0] * 100
tk_ctr = ptouch['TikTok Ads'][1] / ptouch['TikTok Ads'][0] * 100
gg_ctr = ptouch['Google Ads'][1] / ptouch['Google Ads'][0] * 100
top_cmp = list(d['camp_attr'].items())[:3]
order_cust = sum(1 for r in rows if r['ord_n'] > 0)
overlap = d['mapped_count'] + order_cust - TOTAL

prompt = """你是棉朵BloomBaby增长团队的CDP数据分析师。2025年双11大促投放启动前，需整合广告触达、内容互动与订单数据，构建全域客户营销行为轨迹底表，为归因分析与分层触达提供依据。

现提供CDP营销身份映射表（附件01，683名客户的Meta/TikTok/Google广告ID与邮件哈希）、广告触达明细（附件02，20,617条曝光/点击原始记录）、内容互动数据（附件03，3,439条TikTok直播+EDM记录）、订单明细（附件04，6,076笔全量订单）、整合与归因规则（附件05，MK-00~11）。

请以2025-11-01为基准日完成《全域客户营销行为轨迹表》，须包含：①按MK-02/03清洗时间戳与窗口外数据、按MK-04去重；②按MK-05以附件01为唯一依据解析uid_hash归属客户；③按MK-07/08计算每客户曝光/点击/CTR/内容互动/首末次触达等指标；④按MK-06执行末次点击归因（7天回看窗）计算归因订单数与金额；⑤按MK-10判定整合状态；⑥输出campaign/platform维度归因分布与异常未匹配汇总；⑦标注数据质量与边界说明。所有指标必须可由附件数据复算，不得虚构记录。"""

steps = f"""Step 1｜确立口径：解析附件05规则MK-00~11——统计窗口=2025-07-15~10-31（含端点）；客户范围=附件01映射表683名∪窗口内已完成订单客户；归因=末次点击、7天回看窗（[下单日期−7天,下单日期]自然日粒度）；内容互动不参与归因。
Step 2｜触达清洗（MK-02/03/04）：附件02共{d['t_raw']}条→时间戳异常{d['t_bad_ts']}条→窗口外{d['t_out_win']}条→60秒内重复剔除{d['t_dup_removed']}条→有效{d['t_valid']}条。
Step 3｜内容清洗：附件03共{d['c_raw']}条→窗口外{d['c_out_win']}条→重复剔除{d['c_dup_removed']}条→有效{d['c_valid']}条（时间戳异常{d['c_bad_ts']}条）。
Step 4｜身份归属（MK-05）：uid_hash按前缀解析——M_/T_/G_数字为广告平台uid、E_8位十六进制为邮件哈希，均查附件01；匿名/表外ID入未识别桶。触达归属{d['t_by_user']}/{d['t_valid']}={t_touch_res:.1f}%，未识别{d['t_unmatched']}条（{d['t_unmatched_uids']}个uid）；内容归属{d['c_by_user']}/{d['c_valid']}={c_res:.1f}%，未识别{d['c_unmatched']}条（{d['c_unmatched_uids']}个uid）。customer_id_hint不作判定依据。
Step 5｜客户轨迹聚合（MK-07/08）：范围{TOTAL}名=映射{d['mapped_count']}∪窗口订单客户{order_cust}（重叠{overlap}）；触达覆盖{d['cust_with_touch']}名（{pct(d['cust_with_touch'])}）、内容互动{d['cust_with_content']}名（{pct(d['cust_with_content'])}）、双通道{d['cust_with_both']}名；曝光{d['imp_total']}、点击{d['clk_total']}、CTR={d['clk_total'] / d['imp_total'] * 100:.2f}%（分母=曝光）、内容互动合计{d['content_total']}。
Step 6｜末次点击归因（MK-06）：窗口内已完成订单{d['win_orders']}笔→归因{d['attr_orders']}笔（{attr_rate:.1f}%）、未归因{d['unattr_orders']}笔（{unattr_rate:.1f}%）；归因金额${d['attr_amt']:,.2f}、未归因金额${d['unattr_amt']:,.2f}；归因客户{SD.get('归因转化客户', 0)}名。
Step 7｜状态判定与结构发现（MK-10）：五态分布=归因转化{SD.get('归因转化客户', 0)}、仅订单无营销触达{SD.get('仅订单无营销触达', 0)}、订单未归因{SD.get('订单未归因客户', 0)}、有触达无订单{SD.get('有营销触达无窗口订单', 0)}、无记录{SD.get('无窗口内营销与订单记录', 0)}；平台归因Meta{plat['Meta'][0]}单/${plat['Meta'][1]:,.2f}、TikTok{plat['TikTok Ads'][0]}单/${plat['TikTok Ads'][1]:,.2f}、Google{plat['Google Ads'][0]}单/${plat['Google Ads'][1]:,.2f}；Top活动{top_cmp[0][0]}({top_cmp[0][1][0]}单/${top_cmp[0][1][1]:,.2f})、{top_cmp[1][0]}({top_cmp[1][1][0]}单/${top_cmp[1][1][1]:,.2f})、{top_cmp[2][0]}({top_cmp[2][1][0]}单/${top_cmp[2][1][1]:,.2f})。输出《全域客户营销行为轨迹表》五表。"""

golden = f"""《全域客户营销行为轨迹表》（基准日2025-11-01；数据来源附件01–05；规则依据MK-00~11）

一、整合范围与数据清洗
客户范围{TOTAL:,}名=附件01映射表{d['mapped_count']}名（占{mapped_cov:.1f}%）∪窗口内已完成订单客户（两集重叠380名）。广告触达原始{d['t_raw']:,}条：时间戳异常{d['t_bad_ts']}条、窗口外{d['t_out_win']}条、60秒内重复剔除{d['t_dup_removed']}条→有效{d['t_valid']:,}条；内容互动原始{d['c_raw']:,}条：窗口外{d['c_out_win']}条、重复剔除{d['c_dup_removed']}条→有效{d['c_valid']:,}条。身份归属：触达已归属{d['t_by_user']:,}条（{t_touch_res:.1f}%，分母=有效触达{d['t_valid']:,}）、未识别{d['t_unmatched']:,}条（{d['t_unmatched_uids']}个匿名uid，占有效触达{d['t_unmatched'] / d['t_valid'] * 100:.1f}%）；内容已归属{d['c_by_user']:,}条（{c_res:.1f}%）、未识别{d['c_unmatched']}条（{d['c_unmatched_uids']}个uid，主要为匿名直播观众与匿名邮件）。customer_id_hint不作为归属依据。

二、客户轨迹与整合状态
整合状态（MK-10互斥判定）：归因转化客户{SD.get('归因转化客户', 0)}名（{pct(SD.get('归因转化客户', 0))}）、仅订单无营销触达{SD.get('仅订单无营销触达', 0)}名（{pct(SD.get('仅订单无营销触达', 0))}）、订单未归因客户{SD.get('订单未归因客户', 0)}名（{pct(SD.get('订单未归因客户', 0))}）、有营销触达无窗口订单{SD.get('有营销触达无窗口订单', 0)}名（{pct(SD.get('有营销触达无窗口订单', 0))}）、无窗口内营销与订单记录{SD.get('无窗口内营销与订单记录', 0)}名（{pct(SD.get('无窗口内营销与订单记录', 0))}）。触达覆盖：{d['cust_with_touch']}名客户有≥1条有效广告触达（{touch_cov:.1f}%范围客户；占映射表客户{d['cust_with_touch'] / d['mapped_count'] * 100:.1f}%）、{d['cust_with_content']}名有内容互动（{pct(d['cust_with_content'])}）、双通道{d['cust_with_both']}名。全范围曝光{d['imp_total']:,}、点击{d['clk_total']:,}、整体CTR={d['clk_total'] / d['imp_total'] * 100:.2f}%（分母=曝光数）；内容互动合计{d['content_total']:,}条。

三、末次点击归因结果（MK-06，7天回看窗）
窗口内已完成订单{d['win_orders']:,}笔、金额${d['attr_amt'] + d['unattr_amt']:,.2f}：归因订单{d['attr_orders']}笔（{attr_rate:.1f}%，分母=窗口订单{d['win_orders']:,}）、金额${d['attr_amt']:,.2f}；自然流量/未归因订单{d['unattr_orders']:,}笔（{unattr_rate:.1f}%）、金额${d['unattr_amt']:,.2f}。归因客户{SD.get('归因转化客户', 0)}名（户均归因{d['attr_orders'] / SD.get('归因转化客户', 1):.2f}笔）。平台维度：Meta归因{plat['Meta'][0]}笔/${plat['Meta'][1]:,.2f}（曝光{ptouch['Meta'][0]:,}/点击{ptouch['Meta'][1]:,}/CTR{meta_ctr:.2f}%）、TikTok Ads归因{plat['TikTok Ads'][0]}笔/${plat['TikTok Ads'][1]:,.2f}（曝光{ptouch['TikTok Ads'][0]:,}/点击{ptouch['TikTok Ads'][1]:,}/CTR{tk_ctr:.2f}%）、Google Ads归因{plat['Google Ads'][0]}笔/${plat['Google Ads'][1]:,.2f}（曝光{ptouch['Google Ads'][0]:,}/点击{ptouch['Google Ads'][1]:,}/CTR{gg_ctr:.2f}%）。Top归因活动：{top_cmp[0][0]}（{top_cmp[0][1][0]}笔/${top_cmp[0][1][1]:,.2f}）、{top_cmp[1][0]}（{top_cmp[1][1][0]}笔/${top_cmp[1][1][1]:,.2f}）、{top_cmp[2][0]}（{top_cmp[2][1][0]}笔/${top_cmp[2][1][1]:,.2f}）——12个在投活动均有归因记录。

四、结构发现与业务含义
①营销ID覆盖度：映射表仅覆盖范围客户{mapped_cov:.1f}%（{d['mapped_count']}/{TOTAL}），{SD.get('仅订单无营销触达', 0)}名客户有窗口订单但零营销触达/互动，属自然流量或未投放人群，是ID补全与人群扩展的首要目标；②触达活跃度：映射客户中{d['cust_with_touch'] / d['mapped_count'] * 100:.1f}%在窗口内有广告触达，{d['cust_with_content'] / d['mapped_count'] * 100:.1f}%有内容互动，双通道{d['cust_with_both'] / d['mapped_count'] * 100:.1f}%——内容互动覆盖高于广告触达，直播/EDM是低成本补量入口；③归因效率：末次点击7天窗归因率仅{attr_rate:.1f}%，主因是触达稀疏（每映射客户平均触达{d['t_by_user'] / d['mapped_count']:.1f}条）与大量自然订单并存，建议结合站内行为（任务2底表）做全域归因；④未识别触达{d['t_unmatched']:,}条（{d['t_unmatched_uids']}个匿名uid）提示平台侧存在未绑定ID流量，需推动平台ID与CDP身份打通；⑤平台效率：TikTok单均归因金额${plat['TikTok Ads'][1] / plat['TikTok Ads'][0]:.1f}高于Meta（${plat['Meta'][1] / plat['Meta'][0]:.1f}）与Google（${plat['Google Ads'][1] / plat['Google Ads'][0]:.1f}），但样本小需谨慎外推。交付物《全域客户营销行为轨迹表》含1,331行客户轨迹明细、归因漏斗与活动分布、整合状态分布、异常与未匹配、口径说明五表，全部指标可由附件01–05独立复算。"""

rubrics = [
 ["客户范围与统计窗口口径正确", "客户范围=附件01映射表全部客户∪窗口内（2025-07-15~10-31）已完成订单客户（MK-00）；范围{TOTAL:,}名（映射{d['mapped_count']}+窗口订单客户{order_cust}，重叠{overlap}）", "范围错则分母全错；未接入营销ID的订单客户漏掉则归因覆盖度失真", "附件05 MK-00/MK-01、附件01映射表、附件04订单", f"范围={TOTAL}名；窗口=2025-07-15~10-31含端点；订单仅计已完成", "允许范围含窗口内未完成订单客户但须口径声明", "只用映射表客户或只用有触达客户——范围错误"],
 ["时间清洗与去重执行正确", f"触达{d['t_raw']:,}条→异常{d['t_bad_ts']}+窗口外{d['t_out_win']}→去重{d['t_dup_removed']}→有效{d['t_valid']:,}；内容{d['c_raw']:,}条→窗口外{d['c_out_win']}→去重{d['c_dup_removed']}→有效{d['c_valid']:,}；去重键=uid+campaign+type（触达）/uid+source+type+ref（内容），60秒内保留首条", "清洗去重决定有效样本量，漏步则指标虚高", "附件05 MK-02/03/04、附件02/03原始数据", "四个计数与上述一致；去重在归属前执行", "允许合并展示清洗漏斗但各环节数字须可复算", "未去重直接聚合或把窗口外/异常数据计入——口径错误"],
 ["身份归属判定正确", "uid_hash按前缀解析：M_/T_/G_数字=广告平台uid、E_8位十六进制=邮件哈希，均查附件01映射表；匿名ID与表外ID入未识别桶；customer_id_hint不作判定依据；触达归属率{t_touch_res:.1f}%（分母=有效触达{d['t_valid']:,}）", "归属是整合核心，错用hint或漏解析邮件哈希则客户轨迹错位", "附件05 MK-05、附件01映射表、附件02/03 uid_hash", f"归属{d['t_by_user']:,}条触达/{d['c_by_user']:,}条内容；未识别{d['t_unmatched']:,}+{d['c_unmatched']}条", "允许额外用customer_id_hint交叉核对但判定须以映射表为准", "直接采用customer_id_hint或漏掉E_邮件哈希解析——归属错误"],
 ["触达指标口径正确", "曝光数/点击数=去重后归属客户的触达条数；CTR=点击÷曝光（分母=曝光数，无曝光记—）；首末次触达=该客户有效触达最早/最晚时间；末次点击渠道/活动=最晚click的platform/campaign_name；全范围曝光{d['imp_total']:,}/点击{d['clk_total']:,}/CTR{d['clk_total'] / d['imp_total'] * 100:.2f}%", "CTR分母错或把未识别触达计入则指标失真", "附件05 MK-07、客户轨迹明细", "CTR分母=曝光数；全范围CTR≈{d['clk_total'] / d['imp_total'] * 100:.2f}%", "允许按platform/campaign分列CTR但须标分母", "CTR=点击÷客户数或把impression与click混算——口径错误"],
 ["内容互动指标口径正确", "TikTok直播互动数=归属客户source=TikTok LIVE事件数；邮件互动数=source=Email事件数；合计=两者之和；不计入广告CTR；全范围内容互动{d['content_total']:,}条、覆盖{d['cust_with_content']}名客户", "内容互动是独立维度，混入CTR或漏分source则口径混乱", "附件05 MK-08、附件03、客户轨迹明细", "三项计数与上述一致；email click不算广告click", "允许按event_type细分展示但须保留source合计", "把邮件click计入广告点击或归因——口径错误"],
 ["末次点击归因规则执行正确", "对每笔窗口内已完成订单：取客户在[下单日期−7天,下单日期]内（自然日粒度含两端）touch_time最晚的广告click归因到其campaign/platform；无click→自然流量/未归因；一单至多归因1个campaign；内容互动不参与归因", "归因窗口与'最晚click'判定错则归因结果不可复算", "附件05 MK-06、附件02点击、附件04订单", f"归因{d['attr_orders']}笔/未归因{d['unattr_orders']}笔；合计={d['win_orders']:,}", "允许窗口为[od−7,od)或[od−6,od]但须与规则声明一致并说明差异", "按首次点击/线性归因或把曝光计入归因——规则未执行"],
 ["归因结果数值正确", f"窗口订单{d['win_orders']:,}笔/${d['attr_amt'] + d['unattr_amt']:,.2f}；归因{d['attr_orders']}笔（{attr_rate:.1f}%）/${d['attr_amt']:,.2f}；未归因{d['unattr_orders']}笔（{unattr_rate:.1f}%）/${d['unattr_amt']:,.2f}；平台=Meta{plat['Meta'][0]}笔/${plat['Meta'][1]:,.2f}+TikTok{plat['TikTok Ads'][0]}笔/${plat['TikTok Ads'][1]:,.2f}+Google{plat['Google Ads'][0]}笔/${plat['Google Ads'][1]:,.2f}=77笔", "归因率与金额是投放决策核心数字，错则结论误导", "附件05 MK-06/09、归因漏斗表、订单明细", "笔数/金额/占比与上述一致；分母=窗口内已完成订单", "允许额外给出campaign维度拆分", "归因笔数与订单数不符或金额合计对不上——计算错误"],
 ["整合状态判定正确", "按MK-10优先级互斥：归因转化{SD.get('归因转化客户', 0)}、仅订单无营销触达{SD.get('仅订单无营销触达', 0)}、订单未归因{SD.get('订单未归因客户', 0)}、有触达无订单{SD.get('有营销触达无窗口订单', 0)}、无记录{SD.get('无窗口内营销与订单记录', 0)}；五态合计={TOTAL}", "状态是分层运营入口，互斥性破坏则重复计数", "附件05 MK-10、客户轨迹明细", "五态计数与上述一致；合计=1,331", "允许状态命名不同但判定逻辑须等价", "状态重叠或漏判——口径错误"],
 ["异常与未匹配口径完整", "未识别触达按uid_hash聚合（触达{d['t_unmatched_uids']}个uid/{d['t_unmatched']:,}条、内容{d['c_unmatched_uids']}个uid/{d['c_unmatched']}条）；时间戳异常/窗口外/去重剔除分别计数；匿名桶不进客户明细", "异常汇总是数据质量门禁，缺失则无法评估覆盖偏差", "附件05 MK-11、异常与未匹配表", "各类异常计数与附件02/03可复算一致", "允许合并异常类别但须保留uid数与事件数", "只给总数不给分类或把未识别事件计入客户指标——口径错误"],
 ["交付物结构完整可复核", "输出《全域客户营销行为轨迹表》xlsx：客户轨迹明细（1,331行×20字段）、归因漏斗与活动分布、整合状态分布、异常与未匹配、口径说明五表", "轨迹明细是下游分层触达输入，结构缺失则无法使用", "RB交付要求；附件01-05", "五表齐全；明细行数=1,331；字段与MK口径一一对应", "sheet命名与列顺序可不同但字段不可缺", "只有汇总结论没有逐客户明细——不可审计"],
]


def _rf(s):
    try:
        return eval('f' + repr(s))
    except Exception:
        return s
rubrics = [[_rf(v) for v in r] for r in rubrics]

spec = dict(tid='7705057756105477929', s2='客户分层与画像工作流', s3='整合客户行为数据',
            industry='零售电商',
            skill_desc='客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖多源客户行为数据整合、身份解析、事件清洗、归因计算、分群画像与分层运营的全链路质量门禁。',
            roles='CDP数据分析师、增长运营数据分析师、CRM数据分析师、数据分析师、投放数据运营',
            ability='多源营销数据整合 ||| 身份ID解析与归属 ||| 末次点击归因计算 ||| 数据质量异常清单输出 [4/6]',
            prompt=prompt,
            attach_list='附件01_CDP营销身份映射表.xlsx；附件02_广告触达明细.xlsx；附件03_内容互动数据.xlsx；附件04_订单明细.xlsx；附件05_整合与归因规则.xlsx（5份）',
            long_attach1='附件02含20,617条广告触达与附件03含3,439条内容互动原始记录，需按MK规则清洗去重后对1,331名客户逐一聚合并对1,892笔窗口订单执行末次点击归因，属程序化归因工程；附件01为身份解析唯一依据、附件05为整合口径唯一规则，人工抽查无法覆盖。',
            steps=steps, golden=golden,
            deliverable='全域客户营销行为轨迹表.xlsx（deliverables/）',
            long_attach2='客户轨迹明细含1,331客户×20字段及归因漏斗/状态分布/异常汇总，需与附件01–05逐字段对应，属归因底表完整留痕，压缩会丢失可复算性。',
            rubrics=rubrics, online=False)
json.dump(spec, open(os.path.join(BASE, 'tmp', 'spec.json'), 'w'), ensure_ascii=False, indent=1)
print('spec.json written')
