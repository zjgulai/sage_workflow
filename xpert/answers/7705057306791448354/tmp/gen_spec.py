#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""由 tmp/derived.json 生成 tmp/spec.json，确保 golden/steps/rubrics 数字与计算一致"""
import json, os
from collections import Counter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
d = json.load(open(os.path.join(BASE, 'tmp', 'derived.json')))
rows = d['rows']; SD = d['status_dist']; SCOPE = d['scope']

tot = Counter()
for r in rows:
    for k in ['page_view', 'product_view', 'search', 'add_to_cart', 'remove_from_cart',
              'begin_checkout', 'purchase_success']:
        tot[k] += r[k]
cart_s = sum(r['cart_sess'] for r in rows); purch_s = sum(r['purch_sess'] for r in rows)
cnp = sum(r['cart_no_purch'] for r in rows); cnp_cust = sum(1 for r in rows if r['cart_no_purch'] > 0)
ev_tot = sum(r['n_events'] for r in rows); sess_tot = sum(r['n_sessions'] for r in rows)
ord_n = sum(r['ord_n'] for r in rows); ord_amt = round(sum(r['ord_amt'] for r in rows), 2)
cp_n = sum(r['n_complaints'] for r in rows)

def pct(n, den=SCOPE): return f'{n}/{den}={n / den * 100:.1f}%'

prompt = """你是棉朵BloomBaby CDP数据组的数据工程师。2025年11月双11大促启动前，需将独立站行为埋点、订单系统、客服工单三类数据整合为客户行为底表，供画像分群与营销触达使用。

现提供CDP访客ID映射表（附件01，780名客户的visitor_id绑定）、独立站行为事件流（附件02，23,849条原始埋点，未清洗）、订单明细（附件03，全量6,076笔）、客诉与售后记录（附件04，130条）、行为数据整合规则（附件05，BI-00~09，含处理顺序与全部口径）。

请按附件05规则完成《客户行为数据整合底表》，须包含：①按BI-02/03清洗时间戳异常与窗口外事件，按BI-05去重，输出各环节剔除/保留计数；②按BI-04优先级完成客户归属判定，输出user_id/visitor_id/未注册访客三类归属计数及无法解析明细；③按BI-00界定客户范围，按BI-06/07计算每客户会话数、事件类型计数、加购/下单/加购未购会话、活跃天数；④按BI-08关联窗口内订单与客诉指标；⑤按BI-09输出异常与未匹配汇总及整合状态分布。所有结果必须可由附件数据复算，不得虚构记录。"""

steps = f"""Step 1｜建立处理基线：解析附件05规则BI-00~09——处理顺序=BI-02/03时间清洗→BI-05去重→BI-04归属→BI-06会话→BI-07/08聚合→BI-09异常汇总；统计窗口=2025-07-01~10-31；客户范围=映射表客户∪窗口内有效订单客户。
Step 2｜时间清洗（BI-02/03）：对附件02的{d['total_events_file']:,}条事件逐条解析event_time——{d['n_bad_ts']}条格式无法解析计入"时间戳异常"；{d['n_out_win']}条合法但落在窗口外计入"窗口外事件"；清洗后{d['after_time_clean']:,}条进入去重。
Step 3｜事件去重（BI-05）：按visitor_id+event_type+sku_code分组排序，60秒滚动窗口内仅保留首条，剔除{d['dup_removed']}条重复事件，保留{d['kept_events']:,}条。
Step 4｜客户归属（BI-04）：user_id命中客户主数据→{d['n_by_user']:,}条（method=user_id，占{d['n_by_user'] / (d['n_by_user'] + d['n_by_visitor'] + d['n_unmatched']) * 100:.1f}%）；user_id为空或不在主数据（{d['n_user_bad']}条）回退visitor_id映射→{d['n_by_visitor']:,}条；均无法解析→{d['n_unmatched']:,}条归未注册访客桶（visitor_id未注册码{d['n_visitor_bad']:,}条）。
Step 5｜客户范围与会话（BI-00/06/07）：范围={SCOPE:,}名=映射表{d['mapped_count']}名+未接入埋点订单客户{d['unmapped_count']}名；对780名映射客户的{ev_tot:,}条归属事件按客户级事件流30分钟间隔划分会话，共{sess_tot:,}个会话；加购会话{cart_s:,}、下单会话{purch_s}、加购未购会话{cnp:,}（含add_to_cart无purchase_success）；{cnp_cust}名客户有加购未购会话。
Step 6｜关联指标（BI-08）：窗口内有效订单{ord_n:,}笔/实付${ord_amt:,.2f}、窗口内客诉{cp_n}条；事件类型合计：page_view{tot['page_view']:,}/product_view{tot['product_view']:,}/search{tot['search']:,}/add_to_cart{tot['add_to_cart']:,}/remove_from_cart{tot['remove_from_cart']:,}/begin_checkout{tot['begin_checkout']:,}/purchase_success{tot['purchase_success']}。
Step 7｜异常汇总与状态（BI-09）：未注册访客{d['anon_visitors']}个/事件{d['anon_events']:,}条/会话{d['anon_sessions']}个；整合状态分布=完整行为画像{SD.get('完整行为画像', 0)}({pct(SD.get('完整行为画像', 0))})、行为活跃未购{SD.get('行为活跃未购', 0)}({pct(SD.get('行为活跃未购', 0))})、仅订单无站内行为{SD.get('仅订单无站内行为', 0)}({pct(SD.get('仅订单无站内行为', 0))})。输出《客户行为数据整合底表》四表（客户行为汇总{SCOPE:,}行/整合状态分布/异常与未匹配/口径说明）。"""

golden = f"""《客户行为数据整合底表》（窗口2025-07-01~10-31；数据来源附件01–05；规则依据BI-00~09）

一、整合处理结论
对附件02原始事件{d['total_events_file']:,}条完成清洗-去重-归属-聚合全流程：时间戳异常{d['n_bad_ts']}条、窗口外事件{d['n_out_win']}条、60秒重复事件剔除{d['dup_removed']}条，最终保留{d['kept_events']:,}条有效事件；归属判定user_id命中{d['n_by_user']:,}条、visitor_id映射{d['n_by_visitor']:,}条、未注册访客{d['n_unmatched']:,}条。客户范围{SCOPE:,}名（映射表{d['mapped_count']}名+未接入埋点订单客户{d['unmapped_count']}名），全部指标可由附件复算。

二、客户行为画像分布
整合状态：完整行为画像{SD.get('完整行为画像', 0)}名（{pct(SD.get('完整行为画像', 0))}）、行为活跃未购{SD.get('行为活跃未购', 0)}名（{pct(SD.get('行为活跃未购', 0))}）、仅订单无站内行为{SD.get('仅订单无站内行为', 0)}名（{pct(SD.get('仅订单无站内行为', 0))}）。780名接入埋点客户人均{ev_tot / d['mapped_count']:.1f}条有效事件、{sess_tot / d['mapped_count']:.1f}个会话；{cnp_cust}名客户（占范围{cnp_cust / SCOPE * 100:.1f}%）存在加购未购会话，是双11再营销首要人群。

三、行为漏斗与关联指标
事件类型合计：product_view{tot['product_view']:,}、page_view{tot['page_view']:,}、add_to_cart{tot['add_to_cart']:,}、search{tot['search']:,}、begin_checkout{tot['begin_checkout']:,}、remove_from_cart{tot['remove_from_cart']:,}、purchase_success{tot['purchase_success']}。会话级漏斗：加购会话{cart_s:,}、下单会话{purch_s}、加购未购会话{cnp:,}（加购会话→下单转化约{purch_s / cart_s * 100:.1f}%，分母=加购会话{cart_s:,}）。窗口内有效订单{ord_n:,}笔/实付${ord_amt:,.2f}、窗口内客诉{cp_n}条——订单与行为分属不同系统独立统计，站内purchase_success事件与独立站订单存在埋点覆盖差异，不强制勾稽。

四、异常与未匹配（BI-09）
时间戳异常{d['n_bad_ts']}条、窗口外事件{d['n_out_win']}条、重复剔除{d['dup_removed']}条、user_id无法解析{d['n_user_bad']}条（回退visitor_id判定）、visitor_id未注册码{d['n_visitor_bad']:,}条；未注册访客桶{d['anon_visitors']}个访客/{d['anon_events']:,}条事件/{d['anon_sessions']}个会话，占有效事件{d['n_unmatched'] / d['kept_events'] * 100:.1f}%——匿名流量不可忽视，建议评估登录引导与ID绑定激励。

五、数据质量与口径
①去重键=visitor_id+event_type+sku_code、窗口60秒；②归属优先级user_id>visitor_id映射表；③会话=客户级事件流30分钟间隔；④加购未购会话=含add_to_cart无purchase_success；⑤"仅订单无站内行为"{SD.get('仅订单无站内行为', 0)}名客户（占{pct(SD.get('仅订单无站内行为', 0))}）未接入埋点，行为指标记0，反映CDP覆盖缺口；⑥订单/客诉与事件独立统计。交付物《客户行为数据整合底表》含客户行为汇总{SCOPE:,}行、整合状态分布、异常与未匹配、口径说明四表。"""

rubrics = [
 ["时间清洗正确", "按BI-02/03执行：event_time无法解析计{d['n_bad_ts']}条时间戳异常、窗口外合法时间戳计{d['n_out_win']}条、清洗后{d['after_time_clean']:,}条进入去重", "时间清洗是归属与聚合的前置，口径错则全盘失真", "附件05 BI-02/BI-03、附件02事件流", "bad_ts=71、out_win=143、after_clean=23,635", "允许将两类异常合并表述但须分别计数", "把窗口外事件计入聚合或漏报异常计数"],
 ["事件去重规则执行正确", "按BI-05以visitor_id+event_type+sku_code分组、60秒滚动窗口仅保留首条，剔除{d['dup_removed']}条、保留{d['kept_events']:,}条", "去重口径决定事件总数与会话划分，窗口长度错即误删/漏删", "附件05 BI-05、附件02事件流", "dup_removed=579、kept=23,056", "允许按visitor+type不含sku去重但须说明差异及影响", "不过滤去重或用错误时间窗（如5分钟）"],
 ["客户归属优先级正确", "按BI-04：user_id命中客户主数据→{d['n_by_user']:,}条；user_id为空/不在主数据（{d['n_user_bad']}条）回退visitor_id→{d['n_by_visitor']:,}条；均无法解析→{d['n_unmatched']:,}条归未注册访客", "归属优先级错误会把已登录行为错挂到匿名访客或反之", "附件05 BI-04、附件01映射表、附件02事件流", "user=10,954、visitor=8,936、unmatched=3,166；三者合计=kept_events", "允许归属方法字段命名不同但优先级须一致", "visitor_id优先于user_id或无法解析事件强行归入客户"],
 ["客户范围界定正确", "按BI-00：范围={SCOPE:,}名=映射表{d['mapped_count']}名∪窗口内有效订单未映射客户{d['unmapped_count']}名；未接入埋点客户行为指标记0并标注", "漏掉订单客户会低估CDP覆盖缺口，范围错则分母全错", "附件05 BI-00、附件01映射表、附件03订单", "scope=1,409；unmapped=629占44.6%", "允许将范围表述为\"有窗口信号的客户\"但构成须一致", "只覆盖映射表780名——遗漏629名订单客户"],
 ["会话划分与漏斗指标正确", "按BI-06客户级事件流30分钟间隔划分会话：会话总数{sess_tot:,}；加购会话{cart_s:,}、下单会话{purch_s}、加购未购会话{cnp:,}；{cnp_cust}名客户有加购未购", "会话口径决定漏斗指标，会话边界错则加购未购失真", "附件05 BI-06/BI-07、客户行为汇总表", "sessions=6,310、cart=2,489、purchase=600、cart_no_purch=2,478", "允许会话阈值表述为\">30分钟\"或\"≥30分钟\"但须与规则一致", "按visitor_id而非客户级划分会话或漏算加购未购"],
 ["事件类型计数完整", "输出7类事件计数合计：product_view{tot['product_view']:,}/page_view{tot['page_view']:,}/add_to_cart{tot['add_to_cart']:,}/search{tot['search']:,}/begin_checkout{tot['begin_checkout']:,}/remove_from_cart{tot['remove_from_cart']:,}/purchase_success{tot['purchase_success']}，合计={ev_tot:,}", "类型计数是行为结构分析基础，缺类或错分即漏斗断裂", "附件02事件流、客户行为汇总表", "各类计数与汇总表一致；总计19,890", "允许合并展示但须能还原各类计数", "只报总事件数不分类型——分析不完整"],
 ["关联指标口径正确", "窗口内订单{ord_n:,}笔/实付${ord_amt:,.2f}、客诉{cp_n}条；订单仅计状态\"已完成\"且日期在窗口内；事件与订单独立统计不强制勾稽", "关联指标是行为-交易关联的证据，口径错则转化分析失真", "附件05 BI-08、附件03订单、附件04客诉", "orders=2,167、amount=$61,902.00、complaints=48", "允许订单金额含/不含券抵扣但须声明口径", "把已退款订单计入或要求purchase_success与订单一一勾稽"],
 ["异常与未匹配汇总完整", "按BI-09输出：未注册访客{d['anon_visitors']}个/{d['anon_events']:,}事件/{d['anon_sessions']}会话、user_id无法解析{d['n_user_bad']}、visitor_id未注册码{d['n_visitor_bad']:,}、重复剔除{d['dup_removed']}、窗口外{d['n_out_win']}、时间戳异常{d['n_bad_ts']}", "异常明细是数据质量审计依据，缺失则底表可信度无法评估", "附件05 BI-09、异常与未匹配表", "anon=359访客/3,166事件/882会话；user_bad=63；visitor_bad=3,166", "允许异常按原因合并但须可回查", "只报未注册访客总数不分解原因"],
 ["整合状态判定与覆盖缺口分析", "按BI-00/07判定三类状态：完整行为画像{SD.get('完整行为画像', 0)}、行为活跃未购{SD.get('行为活跃未购', 0)}、仅订单无站内行为{SD.get('仅订单无站内行为', 0)}；识别629名未接入埋点客户为CDP覆盖缺口", "状态分布是底表可用性的直接度量，覆盖缺口须显式指出", "附件05 BI-00/BI-07、整合状态分布表", "483/297/629三类计数与分布表一致", "允许将行为活跃未购细分（如按有无加购）但须保留三类主状态", "不区分有无埋点覆盖或漏掉未接入客户分析"],
 ["交付物结构完整可复核", "输出《客户行为数据整合底表》xlsx，含客户行为汇总({SCOPE:,}行×23字段)、整合状态分布、异常与未匹配、口径说明四表", "底表是CDP画像输入，结构缺失则无法使用", "RB交付要求；附件01-05", "四表齐全；明细行数={SCOPE:,}；字段与BI口径一一对应", "sheet命名与列顺序可不同但字段不可缺", "只有汇总结论没有逐客户明细——不可审计"],
]


def _rf(s):
    try:
        return eval('f' + repr(s))
    except Exception:
        return s
rubrics = [[_rf(v) for v in r] for r in rubrics]

spec = dict(tid='7705057306791448354', s2='客户分层与画像工作流', s3='整合客户行为数据',
            industry='零售电商',
            skill_desc='客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖多源客户行为数据整合、ID解析、事件清洗、特征聚合、分群画像与分层运营的全链路质量门禁。',
            roles='CDP数据工程师、CRM数据分析师、客户数据平台运营、数据分析师、增长运营',
            ability='多源行为数据整合 ||| 客户ID解析与去重 ||| 会话化与漏斗指标计算 ||| 数据质量异常清单输出 [4/6]',
            prompt=prompt,
            attach_list='附件01_CDP访客ID映射表.xlsx；附件02_独立站行为事件流.xlsx；附件03_订单明细.xlsx；附件04_客诉与售后记录.xlsx；附件05_行为数据整合规则.xlsx（5份）',
            long_attach1='附件02含23,849条原始埋点事件（含格式异常/窗口外/重复/ID异常噪声），清洗去重归属聚合需程序化处理，人工抽查无法覆盖；附件01映射表是归属判定唯一依据，附件03/04提供跨系统关联面，附件05为处理顺序与口径的唯一规则源。',
            steps=steps, golden=golden,
            deliverable='客户行为数据整合底表.xlsx（deliverables/）',
            long_attach2='底表含%d客户×23字段及状态分布/异常汇总，需与附件01–05逐字段对应，属数据整合完整留痕，压缩会丢失可复算性。' % SCOPE,
            rubrics=rubrics, online=False)
json.dump(spec, open(os.path.join(BASE, 'tmp', 'spec.json'), 'w'), ensure_ascii=False, indent=1)
print('spec.json written')
