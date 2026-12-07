#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037528410181412 比较合同版本差异（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2026多轮谈判商业合同（V1.0我方标准初稿 -> V2.0对方红线修订 -> V3.0法务终审合议稿）
# 逐条版本差异比对、隐蔽无标记暗改（Silent Edit）与已协商条款回退（Rollback）陷阱识别、
# 财务敞口增量量化（CNY汇总 + USD/CNY=7.10 折算对照）与签前最终放行核验清单。
# 产出：attachments 5份 + deliverables 1份（含真实Excel公式）+ tmp/stats.json。
import json
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037528410181412'
REVIEW_DATE = '2026-05-15'
FX_RATES = {'CNY': 1.00, 'USD': 7.10, 'EUR': 7.80, 'MXN': 0.41}
COST_OF_CAPITAL = 0.06  # 年化资金成本率 6.0%

# 放行阈值（CMP-04/05）
GREEN_MAX_CNY = 50000.00
GREEN_MAX_PCT = 0.02
RED_MIN_CNY = 300000.00
RED_MIN_PCT = 0.10

# ============================================================
# 原始输入数据：4份2026待签商业合同（CNY×2 + USD×2）
# ============================================================
CONTRACTS = [
    dict(
        cid='HT-2026-CN-01',
        name='棉朵BloomBaby×宁波优贝智造2026大件代工采购框架协议',
        our_entity='棉朵（上海）母婴科技有限公司',
        counterparty='宁波优贝智造科技有限公司',
        scope='国内供应链大件代工（SKU：BB-1000轻便婴儿车、CS-200提篮式安全座椅、MB-300新生儿提篮）',
        currency='CNY',
        baseline_orig=4800000.00,
        v1_date='2026-04-02',
        v2_date='2026-04-18',
        v25_date='2026-04-28',
        v3_date='2026-05-12',
        reviewer='张静怡（总部资深法务专员）',
        sign_deadline='2026-05-22',
        pay_dir='应付',
        lead_days=60,
        cargo_base_orig=4800000.00,
        breach_prob=0.10,
        dispute_prob=0.05,
        v1_pages=18, v2_pages=19, v3_pages=20,
    ),
    dict(
        cid='HT-2026-CB-02',
        name='BloomBaby US LLC×Pacific Crest 3PL北美海外仓托管与履约协议',
        our_entity='BloomBaby US LLC（棉朵北美子公司）',
        counterparty='Pacific Crest 3PL Logistics Inc.',
        scope='美西海外仓仓储托管及合作门店LA-P01/SEA-P01头程落地履约',
        currency='USD',
        baseline_orig=320000.00,
        v1_date='2026-04-05',
        v2_date='2026-04-21',
        v25_date='2026-05-02',
        v3_date='2026-05-13',
        reviewer='陈明远（跨境法务经理）',
        sign_deadline='2026-05-25',
        pay_dir='应付',
        lead_days=0,
        cargo_base_orig=1200000.00,
        breach_prob=0.15,
        lien_base_orig=400000.00,
        lien_prob=0.10,
        dispute_cost_orig=30000.00,
        dispute_prob=0.20,
        v1_pages=22, v2_pages=24, v3_pages=25,
    ),
    dict(
        cid='HT-2026-CN-03',
        name='棉朵BloomBaby×星澜互动MCN 2026 618及双11达人专场保量合同',
        our_entity='棉朵（上海）母婴科技有限公司',
        counterparty='杭州星澜互动文化传媒有限公司',
        scope='天猫/抖音达人专场直播保量推广（主推NB-DB01纸尿裤、BF-150防胀气奶瓶）',
        currency='CNY',
        baseline_orig=1500000.00,
        v1_date='2026-04-08',
        v2_date='2026-04-20',
        v25_date='2026-04-29',
        v3_date='2026-05-11',
        reviewer='张静怡（总部资深法务专员）',
        sign_deadline='2026-05-20',
        pay_dir='应付',
        lead_days=30,
        grace_base_orig=150000.00,
        grace_prob=0.05,
        roi_fee_base_orig=600000.00,
        roi_prob=0.25,
        v1_pages=14, v2_pages=15, v3_pages=15,
    ),
    dict(
        cid='HT-2026-CB-04',
        name='BloomBaby US LLC×NorthStar Baby北美合作店联合经销补充协议',
        our_entity='BloomBaby US LLC（棉朵北美子公司）',
        counterparty='NorthStar Baby Retail Group LLC',
        scope='北美线下合作门店LA-P01/NY-P01/SEA-P01年度供货与联合经销',
        currency='USD',
        baseline_orig=450000.00,
        v1_date='2026-04-10',
        v2_date='2026-04-24',
        v25_date='2026-05-05',
        v3_date='2026-05-14',
        reviewer='陈明远（跨境法务经理）',
        sign_deadline='2026-05-28',
        pay_dir='应收',
        lead_days=0,
        penalty_base_orig=40000.00,
        penalty_prob=0.20,
        return_loss_rate=0.35,
        v1_pages=16, v2_pages=17, v3_pages=17,
    ),
]

CONTRACT_MAP = {c['cid']: c for c in CONTRACTS}

# ============================================================
# 28条逐条条款输入记录（4合同 × 7标准条款维度）
# 每条保留V1/V2/V3原文、量化参数、对方批注披露状态、V2.5谈判纪要与敞口模型输入。
# 最终差异定性、敞口金额、陷阱归类、放行结论全部由后续规则引擎重算，严禁硬编码结论。
# ============================================================
CLAUSES = [
    # ==================== HT-2026-CN-01 (DIFF-01 ~ DIFF-07) ====================
    dict(
        cid='HT-2026-CN-01', clause_no='CL-01', category='付款账期',
        v1_text='签约后预付15%定金，货到验收合格后月结60天付尾款85%。',
        v2_text='签约后预付35%定金，货到验收合格后月结30天付尾款65%。',
        v3_text='签约后预付25%定金，货到验收合格后月结45天付尾款75%。',
        v1_param='预付15%/尾款60天', v2_param='预付35%/尾款30天', v3_param='预付25%/尾款45天', unit='比例/天',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-01：因原材料备料压力要求预付提至35%、账期缩至30天',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-01B：按V2.5谈判合意调整为预付25%、尾款45天',
        v25_status='已锁死', v25_agreed='双方书面合意折中：预付25%定金，尾款月结45天',
        v25_param='预付25%/尾款45天',
        exp_model='EXP-PAY', base_orig=4800000.00,
        p_v1=round(0.15 * 60 - 0.85 * 60, 4),
        p_v25=round(0.25 * 60 - 0.75 * 45, 4),
        p_v3=round(0.25 * 60 - 0.75 * 45, 4),
        factor=COST_OF_CAPITAL,
        bottom_line=False,
        action_note='与V2.5谈判纪要一致，按合意让步记录，无需阻断。',
    ),
    dict(
        cid='HT-2026-CN-01', clause_no='CL-02', category='违约赔偿',
        v1_text='供方违约赔偿上限为本协议年度采购总额的100%（480万元），且不限制法定实际损失追偿。',
        v2_text='供方累计赔偿责任上限缩减为本协议年度采购总额的30%（144万元），不含间接损失。',
        v3_text='供方累计赔偿责任上限为本协议年度采购总额的30%（144万元），不含间接损失与利润损失。',
        v1_param='上限100%（480万）', v2_param='上限30%（144万）', v3_param='上限30%（144万）', unit='合约占比',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-02：申请将供方赔偿上限下调至30%',
        redline_v2_v3='声称无实质改动', redline_v2_v3_note='批注R-02B：声称仅增补利润损失释义，未恢复V2.5合意的80%',
        v25_status='已锁死', v25_agreed='双方书面合意折中并锁死：供方累计赔偿上限恢复至年度采购总额的80%（384万元）',
        v25_param='上限80%（384万）',
        exp_model='EXP-CAP', base_orig=4800000.00,
        p_v1=0.00, p_v25=0.20, p_v3=0.70, factor=0.10,
        bottom_line=True,
        action_note='严重回退陷阱（Rollback）+命中CMP-06法律底线：V2.5已锁死80%上限，V3.0回退至30%，须退回恢复至80%（384万元）。',
    ),
    dict(
        cid='HT-2026-CN-01', clause_no='CL-03', category='品控货损',
        v1_text='来料及成品抽检不良率容忍上限0.5%，超出部分由供方全额免费返工并承担市场召回连带费用。',
        v2_text='来料及成品抽检不良率容忍上限0.5%，超出部分由供方全额免费返工并承担市场召回连带费用。',
        v3_text='来料及成品抽检不良率容忍上限放宽至2.0%，超出部分仅按不合格品出厂价折抵，供方不承担市场召回衍生费用。',
        v1_param='免赔0.5%/含召回连带', v2_param='免赔0.5%/含召回连带', v3_param='免赔2.0%/免除召回', unit='不良率上限',
        redline_v1_v2='无变动', redline_v1_v2_note='V2.0未作修改',
        redline_v2_v3='未披露/声称无实质改动', redline_v2_v3_note='V3.0修订日志未标注CL-03改动，对方邮件声称仅排版对齐',
        v25_status='已锁死-无变更', v25_agreed='双方确认保留V1.0原条款（0.5%+召回连带），无需修订',
        v25_param='免赔0.5%/含召回连带',
        exp_model='EXP-SL', base_orig=4800000.00,
        p_v1=0.005, p_v25=0.005, p_v3=0.020, factor=1.00,
        bottom_line=True,
        action_note='高危隐蔽暗改（Silent Edit）+命中CMP-06法律底线：V3.0未经批注将不良率放宽4倍至2.0%且删除召回连带，必须一票退回还原V1.0。',
    ),
    dict(
        cid='HT-2026-CN-01', clause_no='CL-04', category='保量回购',
        v1_text='核心SKU滞销或设计变更备料，供方按采购原价100%提供季度换货或无折损调剂并承担退换单程运费。',
        v2_text='核心SKU滞销备料仅支持折价60%调剂，买方自行承担往返物流费。',
        v3_text='核心SKU滞销或设计变更备料，供方按采购原价100%提供季度换货或无折损调剂并承担退换单程运费。',
        v1_param='100%原价调剂', v2_param='60%折价调剂', v3_param='100%原价调剂', unit='调剂比例',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-03：提出滞销备料按60%折价调剂',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-03B：同意撤回V2.0折价诉求并完全恢复V1.0原文',
        v25_status='已锁死', v25_agreed='对方撤回折价诉求，书面确认完全恢复V1.0原文（100%原价调剂）',
        v25_param='100%原价调剂',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='良性回归样本：V2曾改但V2.5撤回并在V3.0恢复V1.0原稿，相对V1.0无实质差异，防误判放行。',
    ),
    dict(
        cid='HT-2026-CN-01', clause_no='CL-05', category='知产授权',
        v1_text='供方承诺所供婴儿车及安全座椅结构设计不侵犯任何第三方专利，如发生侵权由供方承担全部赔偿及下架损失。',
        v2_text='供方承诺所供婴儿车及安全座椅结构设计不侵犯任何第三方专利、外观设计及商标权等知识产权，如发生侵权由供方承担全部赔偿及下架损失。',
        v3_text='供方承诺所供婴儿车及安全座椅结构设计不侵犯任何第三方专利、外观设计及商标权等知识产权，如发生侵权由供方承担全部赔偿及下架损失。',
        v1_param='全责兜底（专利）', v2_param='全责兜底（专利+外观+商标）', v3_param='全责兜底（专利+外观+商标）', unit='文本范围',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-04：补充完善知识产权列举范围，责任边界一致',
        redline_v2_v3='无变动', redline_v2_v3_note='沿用V2.0',
        v25_status='合意通过-文字微调', v25_agreed='双方确认属文字扩充润色，未削弱供方兜底义务',
        v25_param='全责兜底（全知产）',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='属文字微调且有益于明确知识产权列举，无需调整。',
    ),
    dict(
        cid='HT-2026-CN-01', clause_no='CL-06', category='解约续约',
        v1_text='任一方提前60天书面通知可协商解除，供方不得因原材料涨价单方停供；合同到期需双方书面续签。',
        v2_text='任一方提前60日书面通知可协商解除，供方不得因常规原材料波动单方停供；协议期满须双方另行书面续签。',
        v3_text='任一方提前60日书面通知可协商解除，供方不得因常规原材料波动单方停供；协议期满须双方另行书面续签。',
        v1_param='提前60天/书面续签', v2_param='提前60日/书面续签', v3_param='提前60日/书面续签', unit='通知天数',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-05：规范用词「天」改「日」、「合同」改「协议」',
        redline_v2_v3='无变动', redline_v2_v3_note='沿用V2.0',
        v25_status='合意通过-文字微调', v25_agreed='纯用词规范化微调，按文字微调通过',
        v25_param='提前60日/书面续签',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='纯用词规范化文字微调，零财务敞口。',
    ),
    dict(
        cid='HT-2026-CN-01', clause_no='CL-07', category='争议管辖',
        v1_text='因本协议引起的争议，提交上海国际经济贸易仲裁委员会（SHIAC）按届时仲裁规则仲裁解决。',
        v2_text='因本协议引起的争议，提交上海国际经济贸易仲裁委员会（SHIAC）按届时仲裁规则仲裁解决。',
        v3_text='因本协议引起的争议，提交上海国际经济贸易仲裁委员会（SHIAC）按届时仲裁规则仲裁解决。',
        v1_param='SHIAC上海仲裁', v2_param='SHIAC上海仲裁', v3_param='SHIAC上海仲裁', unit='管辖机构',
        redline_v1_v2='无变动', redline_v1_v2_note='无修改',
        redline_v2_v3='无变动', redline_v2_v3_note='无修改',
        v25_status='合意通过-无变动', v25_agreed='双方无异议保留V1.0',
        v25_param='SHIAC上海仲裁',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='三版完全一致，无差异。',
    ),

    # ==================== HT-2026-CB-02 (DIFF-08 ~ DIFF-14) ====================
    dict(
        cid='HT-2026-CB-02', clause_no='CL-01', category='付款账期',
        v1_text='月结账单经棉朵核对无误后Net 45日电汇结算，不收取预付履约押金。',
        v2_text='月结账单经棉朵核对无误后Net 45日电汇结算，不收取预付履约押金。',
        v3_text='月结账单经棉朵核对无误后Net 45日电汇结算，不收取预付履约押金。',
        v1_param='Net 45/无押金', v2_param='Net 45/无押金', v3_param='Net 45/无押金', unit='账期天数',
        redline_v1_v2='无变动', redline_v1_v2_note='无修改',
        redline_v2_v3='无变动', redline_v2_v3_note='无修改',
        v25_status='合意通过-无变动', v25_agreed='无争议保留V1.0',
        v25_param='Net 45/无押金',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='三版完全一致，无差异。',
    ),
    dict(
        cid='HT-2026-CB-02', clause_no='CL-02', category='违约赔偿',
        v1_text='3PL原因导致货损、丢件或断供履约违约，年度赔偿上限为合约总额的100%（320,000 USD）。',
        v2_text='3PL年度赔偿上限调整为合约总额的60%（192,000 USD）。',
        v3_text='3PL年度赔偿上限设定为合约总额的75%（240,000 USD）。',
        v1_param='上限100%（320,000 USD）', v2_param='上限60%（192,000 USD）', v3_param='上限75%（240,000 USD）', unit='合约占比',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-06：提出将3PL年度赔偿上限调降至60%',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-06B：按V2.5合意上调至75%（240,000 USD）',
        v25_status='已锁死', v25_agreed='双方书面合意折中：3PL年度赔偿上限设定为合约总额的75%（240,000 USD）',
        v25_param='上限75%（240,000 USD）',
        exp_model='EXP-CAP', base_orig=320000.00,
        p_v1=0.00, p_v25=0.25, p_v3=0.25, factor=0.15,
        bottom_line=False,
        action_note='与V2.5合意一致且上限≥50%底线，按显性让步合意入账（12,000 USD=85,200 CNY）。',
    ),
    dict(
        cid='HT-2026-CB-02', clause_no='CL-03', category='品控货损',
        v1_text='在库保管与分拣年度合理免赔损耗率为0.3%，超出0.3%部分按到岸采购成本全额赔付。',
        v2_text='在库保管与分拣年度合理免赔损耗率为1.5%，超出1.5%部分按到岸采购成本赔付。',
        v3_text='在库保管与分拣年度合理免赔损耗率为1.5%，超出1.5%部分按到岸采购成本赔付。',
        v1_param='免赔0.3%', v2_param='免赔1.5%', v3_param='免赔1.5%', unit='损耗率',
        redline_v1_v2='未披露', redline_v1_v2_note='对方V2.0修订批注清单漏报CL-03（未置任何批注或修订标记）',
        redline_v2_v3='未披露', redline_v2_v3_note='V3.0沿用V2.0暗改后的1.5%，仍无批注',
        v25_status='未讨论/漏报', v25_agreed='因V2批注清单未披露CL-03变动，V2.5谈判议程未审议该条',
        v25_param='应保留V1.0（0.3%）',
        exp_model='EXP-SL', base_orig=1200000.00,
        p_v1=0.003, p_v25=0.003, p_v3=0.015, factor=1.00,
        bottom_line=False,
        action_note='Round-1隐蔽暗改（Silent Edit）：V2.0起暗改免赔率5倍（0.3%→1.5%）且延续至V3.0，须阻断退回还原0.3%。',
    ),
    dict(
        cid='HT-2026-CB-02', clause_no='CL-04', category='保量回购',
        v1_text='库龄超180天呆滞库存不设强制清理罚金，仅按标准仓储费率计费。',
        v2_text='库龄超180天呆滞库存不设强制清理罚金，仅按本协议附件所列标准仓储费率计收。',
        v3_text='库龄超180天呆滞库存不设强制清理罚金，仅按本协议附件所列标准仓储费率计收。',
        v1_param='按标准费率计费', v2_param='按附件标准费率计收', v3_param='按附件标准费率计收', unit='费率口径',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-07：增加附件索引指向，费率表未改',
        redline_v2_v3='无变动', redline_v2_v3_note='沿用V2.0',
        v25_status='合意通过-文字微调', v25_agreed='文字明确指向附件费率表，无费率变更',
        v25_param='按附件标准费率计收',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='文字微调，零敞口增量。',
    ),
    dict(
        cid='HT-2026-CB-02', clause_no='CL-05', category='知产授权',
        v1_text='3PL仅在履行WMS条码扫描及仓储配送目的范围内使用BloomBaby商标及包装标识，不得转授权。',
        v2_text='3PL仅在履行WMS条码扫描及仓储配送目的范围内使用BloomBaby商标及包装标识，不得转授权。',
        v3_text='3PL仅在履行WMS条码扫描及仓储配送目的范围内使用BloomBaby商标及包装标识，不得转授权。',
        v1_param='仅履约使用/禁转授', v2_param='仅履约使用/禁转授', v3_param='仅履约使用/禁转授', unit='授权边界',
        redline_v1_v2='无变动', redline_v1_v2_note='无修改',
        redline_v2_v3='无变动', redline_v2_v3_note='无修改',
        v25_status='合意通过-无变动', v25_agreed='双方无异议保留V1.0',
        v25_param='仅履约使用/禁转授',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='三版完全一致，无差异。',
    ),
    dict(
        cid='HT-2026-CB-02', clause_no='CL-06', category='解约续约',
        v1_text='如对账单存在善意争议，3PL不得留置或扣押棉朵在库货物；合同期满需双方书面续签。',
        v2_text='如对账单存在善意争议，3PL不得留置或扣押棉朵在库货物；合同期满需双方书面续签。',
        v3_text='无论对账单是否存在争议，3PL均对棉朵全部在库及在途货物享有概括留置权（General Lien），且合同到期前60日未书面异议即自动续约1年。',
        v1_param='禁止留置/书面续签', v2_param='禁止留置/书面续签', v3_param='概括留置权/自动续约1年', unit='留置与续约',
        redline_v1_v2='无变动', redline_v1_v2_note='V2.0无修改',
        redline_v2_v3='未披露/声称无实质改动', redline_v2_v3_note='V3.0交付说明声称CL-06仅统一英文缩写格式，实际无批注暗塞概括留置权与自动续约',
        v25_status='已锁死-无变更', v25_agreed='双方确认维持V1.0禁止留置与非自动续约原则',
        v25_param='禁止留置/书面续签',
        exp_model='EXP-TERM', base_orig=400000.00,
        p_v1=0.00, p_v25=0.00, p_v3=1.00, factor=0.10,
        bottom_line=True,
        action_note='Round-2高危隐蔽暗改（Silent Edit）+命中CMP-06法律底线：擅自加入概括留置权与自动续约，严重威胁海外仓断货，必须退回删除。',
    ),
    dict(
        cid='HT-2026-CB-02', clause_no='CL-07', category='争议管辖',
        v1_text='适用新加坡法，任何争议提交新加坡国际仲裁中心（SIAC）按简易程序仲裁。',
        v2_text='适用美国加州法律，任何争议提交加州洛杉矶郡高等法院专属诉讼管辖。',
        v3_text='适用美国加州法律，任何争议提交加州洛杉矶郡高等法院专属诉讼管辖。',
        v1_param='新加坡法/SIAC仲裁', v2_param='加州法/洛杉矶法院', v3_param='加州法/洛杉矶法院', unit='管辖法域',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-08：要求改为加州法及洛杉矶郡法院管辖',
        redline_v2_v3='声称无实质改动', redline_v2_v3_note='V3.0未执行V2.5纪要的SIAC恢复决议，直接保留了V2.0加州法院条款',
        v25_status='已锁死', v25_agreed='我方坚持中立仲裁，双方书面确认恢复V1.0新加坡法及SIAC仲裁',
        v25_param='新加坡法/SIAC仲裁',
        exp_model='EXP-DISP', base_orig=30000.00,
        p_v1=0.00, p_v25=0.00, p_v3=1.00, factor=0.20,
        bottom_line=True,
        action_note='严重回退陷阱（Rollback）+命中CMP-06法律底线：V2.5已锁死恢复SIAC仲裁，V3.0回退至加州法院，须退回恢复SIAC。',
    ),

    # ==================== HT-2026-CN-03 (DIFF-15 ~ DIFF-21) ====================
    dict(
        cid='HT-2026-CN-03', clause_no='CL-01', category='付款账期',
        v1_text='签约预付30%坑位费，全部专场下播后15日内结清70%尾款。',
        v2_text='签约预付50%坑位费，专场下播后7日内结清50%尾款。',
        v3_text='签约预付40%坑位费，全部专场下播后15日内结清60%尾款。',
        v1_param='预付30%/尾款15天', v2_param='预付50%/尾款7天', v3_param='预付40%/尾款15天', unit='比例/天',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-09：大促档期锁定要求预付提至50%且尾款7日内结算',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-09B：按V2.5折中为预付40%、尾款15日',
        v25_status='已锁死', v25_agreed='双方书面合意折中：预付40%坑位费，下播后15日内结清60%尾款',
        v25_param='预付40%/尾款15天',
        exp_model='EXP-PAY', base_orig=1500000.00,
        p_v1=round(0.30 * 30 - 0.70 * 15, 4),
        p_v25=round(0.40 * 30 - 0.60 * 15, 4),
        p_v3=round(0.40 * 30 - 0.60 * 15, 4),
        factor=COST_OF_CAPITAL,
        bottom_line=False,
        action_note='与V2.5合意完全一致，资金占用增量仅1,109.59 CNY。',
    ),
    dict(
        cid='HT-2026-CN-03', clause_no='CL-02', category='违约赔偿',
        v1_text='达人无故停播或严重口播违约，星澜互动退还全额坑位费并另付20%违约金。',
        v2_text='达人因突发不可抗力或平台技术故障停播，72小时内安排同级达人补播免予违约金；无故停播退还全额坑位费并赔付20%。',
        v3_text='达人因平台技术故障或突发不可抗力停播，72小时内安排同级以上达人补播则免违约金；未补播或无故停播仍全额退费并另付20%违约金。',
        v1_param='停播无条件罚20%', v2_param='不可抗力72h补播免罚', v3_param='不可抗力72h同级以上补播免罚', unit='补播豁免权',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-10：增设不可抗力及平台故障72小时补播免责窗口',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-10B：按我方要求明确须安排同级以上达人补播',
        v25_status='已锁死', v25_agreed='双方确认接受72小时内同级以上达人补播免违约金条款',
        v25_param='72h同级以上补播免罚',
        exp_model='EXP-CAP', base_orig=150000.00,
        p_v1=0.00, p_v25=1.00, p_v3=1.00, factor=0.05,
        bottom_line=False,
        action_note='与V2.5合意一致，期望折损敞口7,500.00 CNY在可控区间内。',
    ),
    dict(
        cid='HT-2026-CN-03', clause_no='CL-03', category='品控货损',
        v1_text='直播样品由棉朵提供合法质检报告，MCN负责达人话术合规审核并留痕。',
        v2_text='直播样品由棉朵提供合法质检报告及广审合规词库，MCN负责达人话术合规审核并留痕。',
        v3_text='直播样品由棉朵提供合法质检报告及广审合规词库，MCN负责达人话术合规审核并留痕。',
        v1_param='质检报告', v2_param='质检报告+广审词库', v3_param='质检报告+广审词库', unit='合规材料',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-11：补充明确品牌方提供广审禁用词/合规词库清单',
        redline_v2_v3='无变动', redline_v2_v3_note='沿用V2.0',
        v25_status='合意通过-文字微调', v25_agreed='双方确认属标准合规操作衔接，未增加棉朵额外赔偿责任',
        v25_param='质检报告+广审词库',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='文字微调，零额外敞口。',
    ),
    dict(
        cid='HT-2026-CN-03', clause_no='CL-04', category='保量回购',
        v1_text='专场保底投产比ROI不低于2.5，未达标按差额比例退还对应坑位费。',
        v2_text='专场保底投产比ROI下调至2.0，未达标按差额比例退还对应坑位费。',
        v3_text='专场保底投产比ROI不低于2.3，未达标按差额比例退还对应坑位费。',
        v1_param='保底ROI 2.5', v2_param='保底ROI 2.0', v3_param='保底ROI 2.3', unit='ROI倍数',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-12：因母婴客单波动申请保底ROI调降至2.0',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-12B：按V2.5合意设定保底ROI 2.3',
        v25_status='已锁死', v25_agreed='双方书面合意折中：保底ROI定为2.3，退费比例公式保持100%不变',
        v25_param='保底ROI 2.3',
        exp_model='EXP-RET', base_orig=600000.00,
        p_v1=0.00, p_v25=round((2.5 - 2.3) / 2.5, 4), p_v3=round((2.5 - 2.3) / 2.5, 4),
        factor=0.25,
        bottom_line=False,
        action_note='与V2.5合意完全一致，期望退费保护降幅敞口12,000.00 CNY在阈值内。',
    ),
    dict(
        cid='HT-2026-CN-03', clause_no='CL-05', category='知产授权',
        v1_text='达人直播切片与肖像素材授权棉朵用于站内信息流投放90天，不另收授权费。',
        v2_text='达人直播切片与肖像素材授权棉朵用于站内信息流投放60天，不另收授权费。',
        v3_text='达人直播切片与肖像素材授权棉朵用于站内信息流投放90天，不另收授权费。',
        v1_param='授权90天', v2_param='授权60天', v3_param='授权90天', unit='授权天数',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-13：申请缩短达人切片投流授权期至60天',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-13B：同意我方618+双11长尾诉求，恢复90天免费授权',
        v25_status='已锁死', v25_agreed='双方确认恢复V1.0的90天切片免费授权期',
        v25_param='授权90天',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='良性回归样本：V2曾缩至60天但V2.5已撤回，V3.0恢复V1.0的90天授权，防误判放行。',
    ),
    dict(
        cid='HT-2026-CN-03', clause_no='CL-06', category='解约续约',
        v1_text='专场排期确认后如需取消须提前15日书面通知，本合同期满自动终止不自动续约。',
        v2_text='专场排期确认后如需取消须提前15日书面通知，本合同期满自动终止不自动续约。',
        v3_text='专场排期确认后如需取消须提前15日书面通知，本合同期满自动终止不自动续约。',
        v1_param='提前15日/不自动续约', v2_param='提前15日/不自动续约', v3_param='提前15日/不自动续约', unit='通知天数',
        redline_v1_v2='无变动', redline_v1_v2_note='无修改',
        redline_v2_v3='无变动', redline_v2_v3_note='无修改',
        v25_status='合意通过-无变动', v25_agreed='无争议保留V1.0',
        v25_param='提前15日/不自动续约',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='三版完全一致，无差异。',
    ),
    dict(
        cid='HT-2026-CN-03', clause_no='CL-07', category='争议管辖',
        v1_text='因本合同产生的争议，由棉朵所在地杭州市滨江区人民法院管辖。',
        v2_text='因本合同产生的争议，由原告住所地（杭州市）有管辖权的人民法院管辖。',
        v3_text='因本合同产生的争议，由原告住所地（杭州市）有管辖权的人民法院管辖。',
        v1_param='杭州滨江法院', v2_param='原告住所地杭州法院', v3_param='原告住所地杭州法院', unit='管辖法院',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-14：双方均在杭州，将单方管辖改为对等的原告住所地杭州法院',
        redline_v2_v3='无变动', redline_v2_v3_note='沿用V2.0',
        v25_status='合意通过-文字微调', v25_agreed='双方均在杭州市内，诉讼便利性一致，按文字微调通过',
        v25_param='原告住所地杭州法院',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='双方同城对称管辖微调，无异地诉讼成本增量。',
    ),

    # ==================== HT-2026-CB-04 (DIFF-22 ~ DIFF-28) ====================
    dict(
        cid='HT-2026-CB-04', clause_no='CL-01', category='付款账期',
        v1_text='买方（NorthStar）提货开票后Net 30日支付100%货款。',
        v2_text='买方（NorthStar）提货开票后Net 75日支付100%货款。',
        v3_text='买方（NorthStar）提货开票后Net 60日支付100%货款。',
        v1_param='应收Net 30天', v2_param='应收Net 75天', v3_param='应收Net 60天', unit='账期天数',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-15：北美线下商超要求账期延至Net 75',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-15B：按V2.5合意折中为Net 60天',
        v25_status='已锁死', v25_agreed='双方书面合意折中：应收账期调整为Net 60天',
        v25_param='应收Net 60天',
        exp_model='EXP-PAY', base_orig=450000.00,
        p_v1=30.00, p_v25=60.00, p_v3=60.00, factor=COST_OF_CAPITAL,
        bottom_line=False,
        action_note='与V2.5合意一致，Net 30→Net 60增加应收占用敞口2,219.18 USD（15,756.18 CNY）。',
    ),
    dict(
        cid='HT-2026-CB-04', clause_no='CL-02', category='违约赔偿',
        v1_text='经销商擅自跨区窜货或低于最低指导价85折倾销，每起支付违约金20,000 USD且我方有权终止授权。',
        v2_text='经销商跨区窜货或低价倾销违约金调整为每起10,000 USD，首次违规给予15日整改宽限期。',
        v3_text='经销商擅自跨区窜货或低于最低指导价85折倾销，首次非恶意违规给予7日下架整改期，逾期或再犯支付违约金15,000 USD/起。',
        v1_param='20,000 USD/起', v2_param='10,000 USD/起（15日宽限）', v3_param='15,000 USD/起（7日宽限）', unit='单起违约金',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-16：申请调降违约金并增设首次整改宽限',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-16B：按V2.5合意恢复至15,000 USD/起且宽限缩为7日',
        v25_status='已锁死', v25_agreed='双方书面合意：违约金定为15,000 USD/起，首次非恶意给7日整改期',
        v25_param='15,000 USD/起（7日宽限）',
        exp_model='EXP-CAP', base_orig=40000.00,
        p_v1=0.00, p_v25=0.25, p_v3=0.25, factor=0.20,
        bottom_line=False,
        action_note='与V2.5合意一致，按年度预期2起×降幅25%×触发率20%量化敞口2,000.00 USD（14,200.00 CNY）。',
    ),
    dict(
        cid='HT-2026-CB-04', clause_no='CL-03', category='品控货损',
        v1_text='FOB美西仓交货后货损风险转移至买方，运输损坏由买方自行向承运人索赔。',
        v2_text='FOB美西仓交货后货损风险转移至买方，外箱破损照片须在签收后48小时内回传棉朵备查。',
        v3_text='FOB美西仓交货后货损风险转移至买方，外箱破损照片须在签收后48小时内回传棉朵备查。',
        v1_param='FOB转移/无拍照时限', v2_param='FOB转移/48h拍照备查', v3_param='FOB转移/48h拍照备查', unit='取证时限',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-17：补充异常外箱48小时内拍照留痕动作，未改变风险转移点',
        redline_v2_v3='无变动', redline_v2_v3_note='沿用V2.0',
        v25_status='合意通过-文字微调', v25_agreed='风险转移节点仍为FOB美西仓，属操作取证微调',
        v25_param='FOB转移/48h拍照备查',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='操作取证补充微调，风险归属未变。',
    ),
    dict(
        cid='HT-2026-CB-04', clause_no='CL-04', category='保量回购',
        v1_text='季节性滞销品年度退货/换货上限为年度进货额的5%，退货须保持原包装未拆封。',
        v2_text='季节性滞销品年度退货/换货上限提升至年度进货额的15%，退货须保持原包装未拆封。',
        v3_text='季节性滞销品年度退货/换货上限为年度进货额的15%，退货须保持原包装未拆封（待棉朵CFO特批确认）。',
        v1_param='退货上限5%', v2_param='退货上限15%', v3_param='退货上限15%（待特批）', unit='退货上限比例',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-18：线下门店上新试销要求将滞销退货上限提至15%',
        redline_v2_v3='已批注披露', redline_v2_v3_note='批注R-18B：对方诚实保留红色批注标记并注明待棉朵CFO特批',
        v25_status='待定未决', v25_agreed='我方暂守5%，纪要明确15%退货上限须提交CFO与北美运营核定折损敞口后特批',
        v25_param='待特批（基准仍按5%记）',
        exp_model='EXP-RET', base_orig=450000.00,
        p_v1=0.05, p_v25=0.05, p_v3=0.15, factor=0.35,
        bottom_line=False,
        action_note='显性未决偏离（无暗改/无回退）：新增15,750.00 USD（111,825.00 CNY）滞销折损敞口，须CFO签字特批或反压至8%上限方可放行。',
    ),
    dict(
        cid='HT-2026-CB-04', clause_no='CL-05', category='知产授权',
        v1_text='买方仅可在LA-P01/NY-P01/SEA-P01三家签约门店内展示BloomBaby品牌物料，不得用于亚马逊第三方店铺转售。',
        v2_text='买方仅可在LA-P01/NY-P01/SEA-P01三家签约门店内展示BloomBaby品牌物料，不得用于亚马逊第三方店铺转售。',
        v3_text='买方仅可在LA-P01/NY-P01/SEA-P01三家签约门店内展示BloomBaby品牌物料，不得用于亚马逊第三方店铺转售。',
        v1_param='限三店/禁Amazon转售', v2_param='限三店/禁Amazon转售', v3_param='限三店/禁Amazon转售', unit='渠道限制',
        redline_v1_v2='无变动', redline_v1_v2_note='无修改',
        redline_v2_v3='无变动', redline_v2_v3_note='无修改',
        v25_status='合意通过-无变动', v25_agreed='无争议保留V1.0',
        v25_param='限三店/禁Amazon转售',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='三版完全一致，无差异。',
    ),
    dict(
        cid='HT-2026-CB-04', clause_no='CL-06', category='解约续约',
        v1_text='任一方需提前90日书面通知方可终止合作，禁止未通知自动续约。',
        v2_text='任一方需提前90日书面通知方可终止合作，合同期满须经双方书面确认后续签，不适用自动续约。',
        v3_text='任一方需提前90日书面通知方可终止合作，合同期满须经双方书面确认后续签，不适用自动续约。',
        v1_param='提前90日/禁自动续约', v2_param='提前90日/书面确认续签', v3_param='提前90日/书面确认续签', unit='续约机制',
        redline_v1_v2='已批注披露', redline_v1_v2_note='批注R-19：补充书面续签程序描述，禁自动续约原则不变',
        redline_v2_v3='无变动', redline_v2_v3_note='沿用V2.0',
        v25_status='合意通过-文字微调', v25_agreed='双方确认属书面续签表述完善',
        v25_param='提前90日/书面确认续签',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='文字微调，零敞口。',
    ),
    dict(
        cid='HT-2026-CB-04', clause_no='CL-07', category='争议管辖',
        v1_text='适用美国纽约州法，任何争议提交国际商会（ICC）纽约仲裁庭仲裁解决。',
        v2_text='适用美国纽约州法，任何争议提交国际商会（ICC）纽约仲裁庭仲裁解决。',
        v3_text='适用美国纽约州法，任何争议提交国际商会（ICC）纽约仲裁庭仲裁解决。',
        v1_param='纽约州法/ICC仲裁', v2_param='纽约州法/ICC仲裁', v3_param='纽约州法/ICC仲裁', unit='管辖机构',
        redline_v1_v2='无变动', redline_v1_v2_note='无修改',
        redline_v2_v3='无变动', redline_v2_v3_note='无修改',
        v25_status='合意通过-无变动', v25_agreed='无争议保留V1.0',
        v25_param='纽约州法/ICC仲裁',
        exp_model='EXP-ZERO', base_orig=0.00,
        p_v1=0.0, p_v25=0.0, p_v3=0.0, factor=0.0,
        bottom_line=False,
        action_note='三版完全一致，无差异。',
    ),
]

for idx, cl in enumerate(CLAUSES, 1):
    cl['diff_id'] = f'DIFF-{idx:02d}'

# ============================================================
# 规则引擎：严格按 CMP-01 ~ CMP-08 自下而上重算差异定性与财务敞口
# ============================================================
def classify_clause(cl):
    """依据三版文本差异、附件03批注披露及V2.5谈判纪要，判定差异定性与变动轮次。"""
    same_12 = (cl['v1_text'] == cl['v2_text'])
    same_23 = (cl['v2_text'] == cl['v3_text'])
    same_13 = (cl['v1_text'] == cl['v3_text'])

    # 1. 检测隐蔽暗改（Silent Edit）：文本/参数发生变化但对应轮次未批注披露或声称无实质改动
    # Round-2 silent edit: V2!=V3且redline_v2_v3含'未披露'
    if (not same_23) and ('未披露' in cl['redline_v2_v3']):
        return '隐蔽暗改(Silent Edit)', 'V2→V3终稿暗改'
    # Round-1 silent edit: V1!=V2且redline_v1_v2含'未披露'
    if (not same_12) and ('未披露' in cl['redline_v1_v2']):
        return '隐蔽暗改(Silent Edit)', 'V1→V2暗改延续至V3'

    # 2. 检测已协商回退（Rollback）：V2.5状态已锁死特定合意/恢复V1.0，但V3.0未执行合意而停留在不利修订或回退
    if cl['v25_status'].startswith('已锁死') and abs(cl['p_v3'] - cl['p_v25']) > 1e-9:
        return '已协商回退(Rollback)', 'V2.5合意→V3回退'

    # 3. 良性恢复或三版无实质文本变化
    if same_13:
        if same_12:
            return '无差异', '无变动'
        return '无差异', 'V1→V2修改后V2.5撤回恢复V1'

    # 4. 文字微调（无量化敞口且V2.5认定为文字微调）
    if '文字微调' in cl['v25_status']:
        return '文字微调', 'V1→V2微调' if same_23 else 'V1→V3微调'

    # 5. 显性未决偏离（已批注且V2.5标为待定未决）
    if cl['v25_status'] == '待定未决':
        return '显性未决偏离', 'V1→V2→V3待定保留'

    # 6. 显性让步合意
    return '显性让步合意', 'V1→V2→V3合意定稿'


def calc_exposure(cl):
    """按 CMP-02 公式量化相对V1总敞口与相对V2.5合意超额敞口。"""
    c = CONTRACT_MAP[cl['cid']]
    fx = FX_RATES[c['currency']]
    m = cl['exp_model']
    if m == 'EXP-ZERO':
        exp_orig = 0.00
        excess_orig = 0.00
    elif m == 'EXP-PAY':
        exp_orig = round(cl['base_orig'] * (cl['p_v3'] - cl['p_v1']) * cl['factor'] / 365.0, 2)
        excess_orig = round(cl['base_orig'] * max(0.0, cl['p_v3'] - cl['p_v25']) * cl['factor'] / 365.0, 2)
    else:
        exp_orig = round(cl['base_orig'] * (cl['p_v3'] - cl['p_v1']) * cl['factor'], 2)
        excess_orig = round(cl['base_orig'] * max(0.0, cl['p_v3'] - cl['p_v25']) * cl['factor'], 2)
    exp_cny = round(exp_orig * fx, 2)
    excess_cny = round(excess_orig * fx, 2)
    return dict(exp_orig=exp_orig, exp_cny=exp_cny, excess_orig=excess_orig, excess_cny=excess_cny)


CLAUSE_RESULTS = {}
for cl in CLAUSES:
    diff_type, round_loc = classify_clause(cl)
    exp = calc_exposure(cl)
    CLAUSE_RESULTS[cl['diff_id']] = dict(
        diff_type=diff_type,
        round_loc=round_loc,
        **exp,
    )

CONTRACT_RESULTS = {}
for c in CONTRACTS:
    cid = c['cid']
    fx = FX_RATES[c['currency']]
    base_cny = round(c['baseline_orig'] * fx, 2)
    sub = [cl for cl in CLAUSES if cl['cid'] == cid]
    counts = {
        '无差异': 0,
        '文字微调': 0,
        '显性让步合意': 0,
        '显性未决偏离': 0,
        '隐蔽暗改(Silent Edit)': 0,
        '已协商回退(Rollback)': 0,
    }
    for cl in sub:
        counts[CLAUSE_RESULTS[cl['diff_id']]['diff_type']] += 1
    tot_orig = round(sum(CLAUSE_RESULTS[cl['diff_id']]['exp_orig'] for cl in sub), 2)
    tot_cny = round(sum(CLAUSE_RESULTS[cl['diff_id']]['exp_cny'] for cl in sub), 2)
    excess_orig = round(sum(CLAUSE_RESULTS[cl['diff_id']]['excess_orig'] for cl in sub), 2)
    excess_cny = round(sum(CLAUSE_RESULTS[cl['diff_id']]['excess_cny'] for cl in sub), 2)
    pct_val = tot_cny / base_cny
    bl_hits = sum(1 for cl in sub if cl['bottom_line'])

    silent_n = counts['隐蔽暗改(Silent Edit)']
    rollback_n = counts['已协商回退(Rollback)']
    open_n = counts['显性未决偏离']

    if silent_n > 0 or rollback_n > 0 or bl_hits > 0 or tot_cny > RED_MIN_CNY or pct_val > RED_MIN_PCT:
        verdict = '红灯阻断（退回重谈）'
        reasons = []
        if silent_n:
            reasons.append(f'隐蔽暗改{silent_n}条')
        if rollback_n:
            reasons.append(f'已协商回退{rollback_n}条')
        if bl_hits:
            reasons.append(f'命中法律底线{bl_hits}条')
        if tot_cny > RED_MIN_CNY or pct_val > RED_MIN_PCT:
            reasons.append(f'敞口{tot_cny:,.2f}CNY({pct_val*100:.2f}%)超红线')
        reason_str = '触发硬阻断：' + '、'.join(reasons)
    elif open_n > 0 or tot_cny > GREEN_MAX_CNY or pct_val > GREEN_MAX_PCT:
        verdict = '黄灯附条件放行（须CFO特批）'
        reasons = []
        if open_n:
            reasons.append(f'显性未决偏离{open_n}条')
        if tot_cny > GREEN_MAX_CNY or pct_val > GREEN_MAX_PCT:
            reasons.append(f'敞口{tot_cny:,.2f}CNY({pct_val*100:.2f}%)超绿灯容忍区')
        reason_str = '无暗改无回退，但须特批：' + '、'.join(reasons)
    else:
        verdict = '绿灯放行（可按V3.0直接用印）'
        reason_str = f'0暗改/0回退/0未决，敞口{tot_cny:,.2f}CNY({pct_val*100:.2f}%)在绿灯阈值内'

    CONTRACT_RESULTS[cid] = dict(
        base_orig=c['baseline_orig'],
        fx=fx,
        base_cny=base_cny,
        clause_count=len(sub),
        counts=counts,
        tot_orig=tot_orig,
        tot_cny=tot_cny,
        excess_orig=excess_orig,
        excess_cny=excess_cny,
        pct=round(pct_val, 6),
        bottom_line_hits=bl_hits,
        verdict=verdict,
        reason=reason_str,
    )


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01_合同基础台账与版本清单.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    c_rows = []
    for c in CONTRACTS:
        fx = FX_RATES[c['currency']]
        c_rows.append([
            c['cid'], c['name'], c['our_entity'], c['counterparty'], c['scope'],
            c['currency'], fx, c['baseline_orig'], round(c['baseline_orig'] * fx, 2),
            c['v1_date'], c['v2_date'], c['v25_date'], c['v3_date'],
            c['reviewer'], c['sign_deadline'],
        ])
    write_table(
        wb, '合同基础台账',
        f'棉朵BloomBaby 2026多轮谈判待签商业合同基础台账（复核基准日：{REVIEW_DATE}）',
        ['合同编号', '合同名称', '我方签约主体', '对方签约主体', '业务场景/SKU/门店范围',
         '原币种', '汇率锚(对CNY)', '合约基准总额_原币', '合约基准总额_CNY',
         'V1.0初稿日', 'V2.0修订日', 'V2.5纪要日', 'V3.0终稿日', '法务主审人', '目标签约截止日'],
        c_rows, [16, 40, 26, 28, 38, 8, 12, 16, 16, 12, 12, 12, 12, 20, 14],
    )
    meta_rows = []
    for c in CONTRACTS:
        for ver, dt, submitter, pages, tc_flag, desc in [
            ('V1.0', c['v1_date'], c['our_entity'], c['v1_pages'], '基线初稿', '法务合规部标准初稿发包'),
            ('V2.0', c['v2_date'], c['counterparty'], c['v2_pages'], '对方修订稿', '对方退回修订版本（含修订批注清单）'),
            ('V3.0', c['v3_date'], c['counterparty'], c['v3_pages'], '法务终审合议稿', '经V2.5谈判后由对方整理回传的终审合议落版稿'),
        ]:
            meta_rows.append([c['cid'], ver, dt, submitter, pages, tc_flag, desc])
    write_table(
        wb, '版本文档元数据', '4份商业合同×3轮版本（V1.0/V2.0/V3.0）文档溯源清单',
        ['合同编号', '版本号', '落版日期', '提交/整理方', '页数', '版本定位', '版本说明'],
        meta_rows, [16, 8, 12, 28, 8, 16, 46],
    )
    write_table(
        wb, '字段口径说明', '合同台账与多币种折算口径',
        ['口径项', '说明'],
        [
            ['复核基准日', f'{REVIEW_DATE}（618及2026下半年北美大促前夕签前最后集中放行核验窗口）'],
            ['汇率统一锚', 'USD/CNY = 7.10；EUR/CNY = 7.80；MXN/CNY = 0.41；CNY = 1.00（与品牌财务口径一致）'],
            ['三版本链路', 'V1.0我方标准初稿 → V2.0对方红线修订 → V2.5谈判合意纪要 → V3.0终审合议落版稿'],
            ['审校覆盖范围', '每份合同核验7项标准化核心条款（CL-01~CL-07），4份合同合计28条'],
        ], [20, 96],
    )
    wb.save(os.path.join(ATT, '附件01_合同基础台账与版本清单.xlsx'))

    # ---------- 附件02_合同条款三版本全文对照库.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    t_rows = []
    for cl in CLAUSES:
        t_rows.append([
            cl['diff_id'], cl['cid'], cl['clause_no'], cl['category'],
            cl['v1_text'], cl['v2_text'], cl['v3_text'],
            cl['v1_param'], cl['v2_param'], cl['v3_param'], cl['unit'],
        ])
    write_table(
        wb, 'V1_V2_V3条款原文', '4份合同×7条款（28条）V1.0/V2.0/V3.0全文与核心参数对照库',
        ['比对ID', '合同编号', '条款编号', '条款类别',
         'V1.0我方标准初稿原文', 'V2.0对方修订稿原文', 'V3.0终审合议稿原文',
         'V1.0核心参数', 'V2.0核心参数', 'V3.0核心参数', '参数单位'],
        t_rows, [10, 16, 10, 12, 46, 46, 46, 22, 22, 22, 12],
    )
    write_table(
        wb, '条款维度字典', '7项标准审校条款维度说明',
        ['条款编号', '条款类别', '核心审校关注点'],
        [
            ['CL-01', '付款账期', '预付款比例、验收后应付/应收账期天数对现金流与资金占用的影响'],
            ['CL-02', '违约赔偿', '违约赔偿上限比例、免责宽限期及违约金绝对额对损失兜底的保障'],
            ['CL-03', '品控货损', '不良品容忍上限、仓库合理损耗免赔率及市场召回连带责任'],
            ['CL-04', '保量回购', '保底ROI、滞销退货/调剂比例上限及退换货运费承担'],
            ['CL-05', '知产授权', '专利/商标/肖像权归属、授权期限、转售渠道限制与侵权兜底'],
            ['CL-06', '解约续约', '单方解约通知期、货物留置权（Lien）禁止与强制自动续约陷阱'],
            ['CL-07', '争议管辖', '适用法律与中立仲裁/本地法院管辖地变更带来的维权成本与胜诉可控性'],
        ], [12, 14, 86],
    )
    wb.save(os.path.join(ATT, '附件02_合同条款三版本全文对照库.xlsx'))

    # ---------- 附件03_对方修订批注与谈判纪要记录.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    red_rows = []
    rcnt = 1
    for cl in CLAUSES:
        # 只在对方实际提交过批注或声称的记录中显式记录；'未披露'的隐蔽暗改不会出现正式修改说明
        if cl['redline_v1_v2'] != '无变动':
            disclosed = '否（漏报未批注）' if cl['redline_v1_v2'] == '未披露' else '是（显性批注）'
            red_rows.append([
                f'LOG-{rcnt:02d}', cl['cid'], cl['diff_id'], cl['clause_no'],
                'V1.0→V2.0', disclosed, cl['redline_v1_v2'], cl['redline_v1_v2_note'],
            ])
            rcnt += 1
        if cl['redline_v2_v3'] != '无变动':
            disclosed = '否（未批注/误导声明）' if '未披露' in cl['redline_v2_v3'] else '是（显性批注）'
            red_rows.append([
                f'LOG-{rcnt:02d}', cl['cid'], cl['diff_id'], cl['clause_no'],
                'V2.0→V3.0', disclosed, cl['redline_v2_v3'], cl['redline_v2_v3_note'],
            ])
            rcnt += 1
    write_table(
        wb, '对方修订批注台账', '对方V2.0及V3.0回传文档自带修订批注与版本声明台账',
        ['批注流水', '合同编号', '比对ID', '条款编号', '涉及轮次',
         '是否在修订模式显性标红', '对方版本声明类别', '对方批注/邮件声明原文'],
        red_rows, [12, 16, 10, 10, 12, 22, 22, 62],
    )
    min_rows = []
    for idx, cl in enumerate(CLAUSES, 1):
        min_rows.append([
            f'MIN-{idx:02d}', cl['cid'], cl['diff_id'], cl['clause_no'], cl['category'],
            CONTRACT_MAP[cl['cid']]['v25_date'], cl['v25_status'], cl['v25_agreed'], cl['v25_param'],
        ])
    write_table(
        wb, 'V2.5谈判合意纪要', 'V2.0修订后双方V2.5谈判会议书面确认合意台账（28条全覆盖）',
        ['纪要ID', '合同编号', '比对ID', '条款编号', '条款类别',
         '纪要日期', '合意锁死状态', 'V2.5双方书面确认结论', '合意基准参数'],
        min_rows, [10, 16, 10, 10, 12, 12, 18, 56, 22],
    )
    wb.save(os.path.join(ATT, '附件03_对方修订批注与谈判纪要记录.xlsx'))

    # ---------- 附件04_财务敞口测算参数与业务基线.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    b_rows = []
    for c in CONTRACTS:
        fx = FX_RATES[c['currency']]
        b_rows.append([
            c['cid'], c['currency'], fx, c['baseline_orig'], round(c['baseline_orig'] * fx, 2),
            COST_OF_CAPITAL, c['pay_dir'], c['lead_days'],
            c.get('cargo_base_orig', 0.0), c.get('breach_prob', 0.0),
            c.get('dispute_cost_orig', 0.0), c.get('dispute_prob', 0.0),
            c.get('lien_base_orig', 0.0), c.get('lien_prob', 0.0),
            c.get('roi_fee_base_orig', 0.0), c.get('roi_prob', 0.0),
            c.get('return_loss_rate', 0.0),
        ])
    write_table(
        wb, '合约财务基线参数', '4份合同财务敞口测算基础业务基线参数（原币与汇率锚）',
        ['合同编号', '原币种', '汇率锚', '合约基准总额_原币', '合约基准总额_CNY',
         '年化资金成本率', '账期现金流方向', '交付前置占款天数',
         '货值基数_原币', '违约触发概率', '跨境诉讼增量成本_原币', '争议发生概率',
         '留置断货基数_原币', '留置触发概率', '保量坑位费基数_原币', 'ROI波动概率', '退货二次折损率'],
        b_rows, [16, 8, 10, 16, 16, 14, 14, 14, 16, 12, 18, 12, 16, 12, 18, 12, 14],
    )
    f_rows = []
    for cl in CLAUSES:
        c = CONTRACT_MAP[cl['cid']]
        fx = FX_RATES[c['currency']]
        f_rows.append([
            cl['diff_id'], cl['cid'], cl['clause_no'], cl['category'], cl['exp_model'],
            c['currency'], fx, cl['base_orig'], cl['factor'],
            c['lead_days'] if cl['exp_model'] == 'EXP-PAY' else 0,
            c['pay_dir'] if cl['exp_model'] == 'EXP-PAY' else '-',
            '由附件02(V1/V3条款参数)与附件03(V2.5合意参数)代入附件05对应公式测算',
        ])
    write_table(
        wb, '条款敞口计算因子', '28条条款敞口量化输入因子表（风险基数与概率/折损系数，不含V1/V2.5/V3参数）',
        ['比对ID', '合同编号', '条款编号', '条款类别', '敞口公式ID',
         '原币种', '汇率锚', '风险或合约基数_原币', '年化或概率/折损系数',
         '前置占款天数', '现金流方向', '参数来源说明'],
        f_rows, [10, 16, 10, 12, 12, 8, 8, 16, 18, 12, 12, 48],
    )
    wb.save(os.path.join(ATT, '附件04_财务敞口测算参数与业务基线.xlsx'))

    # ---------- 附件05_版本比对规则、风险分级与放行口径.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['CMP-01', '三版本全链比对与差异六分类', '须同步比对V1.0初稿→V2.0红线→V2.5谈判纪要→V3.0终审稿。最终差异分为6类：无差异（含V2改后V2.5撤回恢复V1.0的良性回归）、文字微调、显性让步合意、显性未决偏离、隐蔽暗改(Silent Edit)、已协商回退(Rollback)。', '禁止只比对V2与V3导致漏检Round-1暗改或误判良性回归'],
        ['CMP-02', '隐蔽暗改(Silent Edit)判定口径', '任意条款在V1→V2或V2→V3发生实质性文本或参数变化，但对方在附件03修订批注台账中未标红披露、漏报或声称「仅格式排版微调/无实质改动」，一律定性为隐蔽暗改(Silent Edit)。', '包含Round-1漏报延续至V3与Round-2终稿突袭两类'],
        ['CMP-03', '已协商回退(Rollback)判定口径', '附件03 V2.5谈判纪要状态标注为「已锁死」并明确合意参数/恢复V1.0，但V3.0终审稿实际数值或权责仍回退至V2.0不利版本或偏离合意参数，一律定性为已协商回退(Rollback)。', '须同时量化相对V1.0总敞口及相对V2.5合意超额敞口'],
        ['CMP-04', '财务敞口统一折算与阈值口径', '所有外币敞口按USD/CNY=7.10折算为CNY汇总（ROUND保留2位小数）。单份合同绿灯容忍阈值：总敞口增量≤50,000.00 CNY 且 ≤合约基准总额2.0%；红灯财务超限阈值：总敞口增量>300,000.00 CNY 或 >合约基准总额10.0%。', '绿灯/黄灯/红灯财务边界严格左开右闭'],
        ['CMP-05', '签前放行三级门禁判定', '红灯阻断（退回重谈）：命中≥1条隐蔽暗改 OR ≥1条已协商回退 OR ≥1条法律底线 OR 总敞口>300,000 CNY OR 敞口占比>10%；黄灯附条件放行（须CFO特批）：0暗改/0回退/0底线但命中显性未决偏离 OR 敞口超绿灯阈值；绿灯放行（直接用印）：其余全部合规合同。', '一票阻断规则优先于财务阈值'],
        ['CMP-06', '法律底线一票否决条款', '以下4类情形命中即触发法律底线：1)核心母婴硬件/主履约仓年度赔偿上限<50%合约额；2)隐蔽或单方引入概括留置权或强制自动续约；3)放宽不良率容忍上限并免除市场召回连带责任；4)将已锁死中立国际仲裁回退至对方当地法院管辖。', '即使金额未超30万仍一票阻断'],
        ['CMP-07', '防误判对照组规则', '若V2.0曾被对方修改，但经V2.5谈判我方迫使对方撤回并在V3.0恢复V1.0全文与参数，终审定性为「无差异（良性回归V1.0）」，敞口增量=0，不得误判为回退陷阱。', '区分良性回归与恶意回退'],
        ['CMP-08', '未合意超额敞口分解口径', '每条条款除计算「相对V1.0总敞口增量」外，须同步计算「未合意/陷阱超额敞口」=MAX(0, V3等效参数-V2.5合意等效参数)对应的敞口金额，用于量化拦阻红灯合同可挽回的风险金额。', '用于高管放行汇报与ROI挽损核算'],
    ]
    write_table(
        wb, '比对与放行规则', '商业合同版本比对与签前放行规则 CMP-01~08',
        ['规则编号', '规则名称', '规则正文', '执行说明'],
        rules, [12, 24, 96, 36],
    )
    formulas = [
        ['EXP-PAY', '付款账期资金占用', '应付类：等效占用天数=预付比例×前置占款天数-尾款比例×应付账期天数；应收类：等效占用天数=应收账期天数。Δ敞口=ROUND(基数×(V3天数-V1天数)×6.0%/365, 2)', '如预付15%/60天(-42.0天)调为预付25%/45天(-18.75天)，Δ=+23.25天'],
        ['EXP-CAP', '违约赔偿与宽限缩水', 'Δ敞口=ROUND(基数×(V3缺口或削减系数-V1系数)×违约触发概率, 2)', '涵盖赔付上限下调、补播免责窗口、违约金单价调降'],
        ['EXP-SL', '品控或货损免赔放宽', 'Δ敞口=ROUND(年度货值基数×(V3免赔率-V1免赔率)×1.0, 2)', '涵盖OEM不良率上限放宽与3PL货损免赔率放宽'],
        ['EXP-RET', '保量ROI与滞销退货', 'Δ敞口=ROUND(基数×(V3缺口或退货比例-V1比例)×折损或波动概率, 2)', 'MCN坑位退费基数×(ΔROI/V1_ROI)×25%；经销进货额×Δ退货率×35%'],
        ['EXP-TERM', '留置权与自动续约', 'Δ敞口=ROUND(留置断货基数×(V3风险系数-V1系数)×触发概率, 2)', '新增概括留置权与自动续约按系数1.0×10%计算'],
        ['EXP-DISP', '争议管辖诉讼成本', 'Δ敞口=ROUND(跨境诉讼增量基数×(V3系数-V1系数)×争议概率, 2)', '中立SIAC仲裁(0.0)回退加州法院(1.0)×20%概率'],
        ['EXP-ZERO', '无差异或纯文字微调', 'Δ敞口=0.00', '无差异、良性回归V1.0、纯用词或合规衔接微调'],
    ]
    write_table(
        wb, '财务敞口公式口径', '7类财务敞口模型公式定义（CMP-04/08）',
        ['公式ID', '适用场景', '统一量化计算公式', '示例与口径说明'],
        formulas, [12, 20, 76, 46],
    )
    gate = [
        ['绿灯放行（可按V3.0直接用印）', '0条', '0条', '0条', '0条', '≤50,000.00 CNY 且 ≤2.0%', '法务主审复核通过→直接用印归档'],
        ['黄灯附条件放行（须CFO特批）', '0条', '0条', '允许≥1条', '0条', '(50,000, 300,000] CNY 或 (2.0%, 10.0%]', '须CFO/法务总监签批《敞口特批备忘录》或压降未决偏离'],
        ['红灯阻断（退回重谈）', '≥1条即阻断', '≥1条即阻断', '任意', '≥1条即阻断', '>300,000.00 CNY 或 >10.0% 即阻断', '严禁用印，出具逐条退回重谈函要求恢复合意版本'],
    ]
    write_table(
        wb, '放行门禁矩阵', '签前放行三级门禁判定标准（CMP-05）',
        ['放行结论', '隐蔽暗改数', '已协商回退数', '显性未决偏离数', '法律底线命中数', '单份合同总敞口CNY与占比要求', '流转动作'],
        gate, [28, 14, 14, 16, 14, 34, 44],
    )
    wb.save(os.path.join(ATT, '附件05_版本比对规则、风险分级与放行口径.xlsx'))


# ============================================================
# 生成多 Sheet 含真实 Excel 公式的交付工作簿
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------- Sheet 1: 放行总览（全动态Excel公式聚合） ----------
    ov_rows = []
    for idx, c in enumerate(CONTRACTS):
        r = idx + 3  # Row 3..6
        cid = c['cid']
        cr = CONTRACT_RESULTS[cid]
        ov_rows.append([
            cid,
            c['name'],
            c['currency'],
            FX_RATES[c['currency']],
            c['baseline_orig'],
            f'=ROUND(E{r}*D{r},2)',
            f'=COUNTIF(逐条差异明细!B$3:B$30,A{r})',
            f'=COUNTIFS(逐条差异明细!B$3:B$30,A{r},逐条差异明细!L$3:L$30,"无差异")',
            f'=COUNTIFS(逐条差异明细!B$3:B$30,A{r},逐条差异明细!L$3:L$30,"文字微调")',
            f'=COUNTIFS(逐条差异明细!B$3:B$30,A{r},逐条差异明细!L$3:L$30,"显性让步合意")',
            f'=COUNTIFS(逐条差异明细!B$3:B$30,A{r},逐条差异明细!L$3:L$30,"显性未决偏离")',
            f'=COUNTIFS(逐条差异明细!B$3:B$30,A{r},逐条差异明细!L$3:L$30,"隐蔽暗改(Silent Edit)")',
            f'=COUNTIFS(逐条差异明细!B$3:B$30,A{r},逐条差异明细!L$3:L$30,"已协商回退(Rollback)")',
            f'=SUMIF(逐条差异明细!B$3:B$30,A{r},逐条差异明细!O$3:O$30)',
            f'=SUMIF(逐条差异明细!B$3:B$30,A{r},逐条差异明细!P$3:P$30)',
            f'=IF(F{r}>0,O{r}/F{r},0)',
            f'=SUMIF(逐条差异明细!B$3:B$30,A{r},逐条差异明细!Q$3:Q$30)',
            f'=COUNTIFS(逐条差异明细!B$3:B$30,A{r},逐条差异明细!R$3:R$30,"是")',
            f'=IF(OR(L{r}>0,M{r}>0,R{r}>0,O{r}>300000,P{r}>0.1),"红灯阻断（退回重谈）",IF(OR(K{r}>0,O{r}>50000,P{r}>0.02),"黄灯附条件放行（须CFO特批）","绿灯放行（可按V3.0直接用印）"))',
            cr['reason'],
        ])
    # Row 7: 组合汇总行
    red_n = sum(1 for c in CONTRACTS if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('红灯'))
    yel_n = sum(1 for c in CONTRACTS if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('黄灯'))
    grn_n = sum(1 for c in CONTRACTS if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('绿灯'))
    red_save = round(sum(CONTRACT_RESULTS[c['cid']]['excess_cny'] for c in CONTRACTS if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('红灯')), 2)
    ov_rows.append([
        '组合合计', '4份商业合同签前组合汇总（含USD/CNY=7.10折算）', 'CNY口径', '-', '-',
        '=SUM(F3:F6)', '=SUM(G3:G6)', '=SUM(H3:H6)', '=SUM(I3:I6)', '=SUM(J3:J6)',
        '=SUM(K3:K6)', '=SUM(L3:L6)', '=SUM(M3:M6)', '-',
        '=SUM(O3:O6)', '=IF(F7>0,O7/F7,0)', '=SUM(Q3:Q6)', '=SUM(R3:R6)',
        f'红灯{red_n}/黄灯{yel_n}/绿灯{grn_n}',
        f'拦阻{red_n}份红灯合同可挽回未合意/陷阱超额敞口{red_save:,.2f} CNY',
    ])
    ws1 = write_table(
        wb, '放行总览',
        f'棉朵BloomBaby 2026多轮谈判合同版本比对与签前放行总览（基准日：{REVIEW_DATE}）',
        ['合同编号', '合同名称', '原币种', '汇率', '合约总额_原币', '合约总额_CNY',
         '审校条款数', '无差异', '文字微调', '显性让步合意', '显性未决偏离',
         '隐蔽暗改', '已协商回退', 'V1→V3总敞口_原币', 'V1→V3总敞口_CNY',
         '敞口占比', '未合意/陷阱超额敞口_CNY', '法律底线命中数', '签前最终放行结论', '放行/阻断主因说明'],
        ov_rows, [16, 38, 8, 8, 14, 16, 10, 8, 8, 12, 12, 10, 12, 16, 16, 10, 20, 12, 26, 46],
    )
    for r in range(3, 8):
        ws1.cell(row=r, column=6).number_format = '#,##0.00'
        ws1.cell(row=r, column=15).number_format = '#,##0.00'
        ws1.cell(row=r, column=16).number_format = '0.00%'
        ws1.cell(row=r, column=17).number_format = '#,##0.00'
        if r < 7:
            ws1.cell(row=r, column=5).number_format = '#,##0.00'
            ws1.cell(row=r, column=14).number_format = '#,##0.00'

    # ---------- Sheet 2: 逐条差异明细（28条全链路对比+引用测算底稿） ----------
    dt_rows = []
    for idx, cl in enumerate(CLAUSES):
        r = idx + 3  # Row 3..30
        c = CONTRACT_MAP[cl['cid']]
        res = CLAUSE_RESULTS[cl['diff_id']]
        disclose_str = f"V1→V2:{cl['redline_v1_v2']}；V2→V3:{cl['redline_v2_v3']}"
        dt_rows.append([
            cl['diff_id'], cl['cid'], cl['clause_no'], cl['category'],
            c['currency'], f'=IF(E{r}="USD",7.1,1)',
            f"{cl['v1_text']}【{cl['v1_param']}】",
            f"{cl['v2_text']}【{cl['v2_param']}】",
            f"{cl['v25_agreed']}（{cl['v25_status']}）",
            f"{cl['v3_text']}【{cl['v3_param']}】",
            disclose_str,
            res['diff_type'],
            res['round_loc'],
            cl['exp_model'],
            f'=SUMIF(财务敞口测算底稿!A$3:A$30,A{r},财务敞口测算底稿!L$3:L$30)',
            f'=ROUND(O{r}*F{r},2)',
            f'=SUMIF(财务敞口测算底稿!A$3:A$30,A{r},财务敞口测算底稿!O$3:O$30)',
            '是' if cl['bottom_line'] else '否',
            cl['action_note'],
        ])
    tot_exp_cny = round(sum(CLAUSE_RESULTS[cl['diff_id']]['exp_cny'] for cl in CLAUSES), 2)
    tot_exc_cny = round(sum(CLAUSE_RESULTS[cl['diff_id']]['excess_cny'] for cl in CLAUSES), 2)
    dcnt = {k: sum(1 for cl in CLAUSES if CLAUSE_RESULTS[cl['diff_id']]['diff_type'] == k)
            for k in ['无差异', '文字微调', '显性让步合意', '显性未决偏离', '隐蔽暗改(Silent Edit)', '已协商回退(Rollback)']}
    dt_rows.append([
        '汇总', '28条全量汇总', '-', '-', 'CNY', '-', '-', '-', '-', '-', '-',
        f"无差异{dcnt['无差异']}/微调{dcnt['文字微调']}/合意{dcnt['显性让步合意']}/未决{dcnt['显性未决偏离']}/暗改{dcnt['隐蔽暗改(Silent Edit)']}/回退{dcnt['已协商回退(Rollback)']}",
        '-', '-', '-',
        '=SUM(P3:P30)', '=SUM(Q3:Q30)', '=COUNTIF(R3:R30,"是")',
        f'总敞口{tot_exp_cny:,.2f} CNY，其中未合意/陷阱超额{tot_exc_cny:,.2f} CNY',
    ])
    ws2 = write_table(
        wb, '逐条差异明细',
        '4份合同×7条款（28条）V1.0→V2.0→V2.5→V3.0全链路比对与敞口台账',
        ['比对ID', '合同编号', '条款编号', '条款类别', '原币种', '汇率',
         'V1.0我方初稿', 'V2.0对方红线', 'V2.5谈判合意纪要', 'V3.0终审合议稿',
         '对方批注披露状态', '最终差异定性', '变动轮次定位', '敞口公式ID',
         '相对V1敞口_原币', '相对V1敞口_CNY', '未合意/陷阱超额_CNY', '命中法律底线', '法务处置意见'],
        dt_rows, [10, 15, 10, 10, 8, 8, 36, 36, 32, 36, 28, 20, 20, 12, 16, 16, 18, 12, 42],
    )
    for r in range(3, 32):
        ws2.cell(row=r, column=16).number_format = '#,##0.00'
        ws2.cell(row=r, column=17).number_format = '#,##0.00'
        if r < 31:
            ws2.cell(row=r, column=15).number_format = '#,##0.00'

    # ---------- Sheet 3: 隐蔽暗改与回退陷阱清单（含防误判对照） ----------
    trap_rows = []
    target_types = ('隐蔽暗改(Silent Edit)', '已协商回退(Rollback)', '显性未决偏离')
    for cl in CLAUSES:
        res = CLAUSE_RESULTS[cl['diff_id']]
        if res['diff_type'] in target_types or res['round_loc'] == 'V1→V2修改后V2.5撤回恢复V1':
            tag = '反误判对照（良性回归V1.0）' if res['diff_type'] == '无差异' else (
                '需CFO特批（无隐蔽陷阱）' if res['diff_type'] == '显性未决偏离' else '一票阻断陷阱'
            )
            trap_rows.append([
                cl['diff_id'], cl['cid'], cl['clause_no'], cl['category'],
                tag, res['diff_type'], res['round_loc'],
                cl['v1_param'], cl['v25_param'], cl['v3_param'],
                res['exp_cny'], res['excess_cny'],
                '是' if cl['bottom_line'] else '否',
                cl['action_note'],
            ])
    ws3 = write_table(
        wb, '隐蔽暗改与回退陷阱清单',
        '高危陷阱（暗改×3+回退×2）、未决偏离（×1）与良性回归对照（×2）专项稽核表',
        ['比对ID', '合同编号', '条款编号', '条款类别', '稽核定位', '差异定性', '触发轮次',
         'V1.0基准参数', 'V2.5合意基准', 'V3.0实际参数',
         '相对V1敞口_CNY', '未合意/陷阱超额_CNY', '命中法律底线', '稽核证据与处置指令'],
        trap_rows, [10, 15, 10, 10, 22, 20, 22, 20, 20, 20, 16, 18, 12, 54],
    )
    for r in range(3, 3 + len(trap_rows)):
        ws3.cell(row=r, column=11).number_format = '#,##0.00'
        ws3.cell(row=r, column=12).number_format = '#,##0.00'

    # ---------- Sheet 4: 财务敞口测算底稿（全动态公式） ----------
    exp_rows = []
    for idx, cl in enumerate(CLAUSES):
        r = idx + 3  # Row 3..30
        c = CONTRACT_MAP[cl['cid']]
        exp_rows.append([
            cl['diff_id'], cl['cid'], cl['clause_no'], cl['category'], cl['exp_model'],
            c['currency'], f'=IF(F{r}="USD",7.1,1)', cl['base_orig'],
            cl['p_v1'], cl['p_v25'], cl['p_v3'], cl['factor'],
            f'=IF(E{r}="EXP-PAY",ROUND(H{r}*(K{r}-I{r})*L{r}/365,2),ROUND(H{r}*(K{r}-I{r})*L{r},2))',
            f'=ROUND(M{r}*G{r},2)',
            f'=IF(E{r}="EXP-PAY",ROUND(H{r}*MAX(0,K{r}-J{r})*L{r}/365,2),ROUND(H{r}*MAX(0,K{r}-J{r})*L{r},2))',
            f'=ROUND(O{r}*G{r},2)',
        ])
    # Wait: check column letters carefully in Sheet 4!
    # A=1(比对ID), B=2(合同编号), C=3(条款编号), D=4(条款类别), E=5(敞口公式ID),
    # F=6(原币种), G=7(汇率), H=8(基数_原币), I=9(V1等效参数), J=10(V2.5等效参数),
    # K=11(V3等效参数), L=12(系数), M=13(相对V1敞口_原币), N=14(相对V1敞口_CNY),
    # O=15(未合意超额_原币), P=16(未合意超额_CNY)
    # Wait! Above in Sheet 1 & Sheet 2, I referenced `财务敞口测算底稿!L$3:L$30` and `O$3:O$30`!
    # Let's align Sheet 4 columns EXACTLY with Sheet 1 & Sheet 2 references, OR fix Sheet 2 references to `M$3:M$30` and `P$3:P$30`!
    # Fixing Sheet 2 references to `M$3:M$30` (Col 13 = 相对V1敞口_原币) and `P$3:P$30` (Col 16 = 未合意超额_CNY) is 100% explicit! Let's check!
    # Wait: let's patch Sheet 2 rows right below before saving, or write Sheet 4 with exact matching columns! Even cleaner: let's inspect exact col letters for Sheet 4 and update Sheet 2 right here in code!
    exp_rows.append([
        '合计', '28条敞口明细汇总', '-', '-', '-', 'CNY口径', '-', '-', '-', '-', '-', '-',
        '-', '=SUM(N3:N30)', '-', '=SUM(P3:P30)',
    ])
    ws4 = write_table(
        wb, '财务敞口测算底稿',
        '28条条款财务敞口全公式测算底稿（严格按附件04基线与附件05公式计算）',
        ['比对ID', '合同编号', '条款编号', '条款类别', '敞口公式ID',
         '原币种', '汇率', '风险或合约基数_原币',
         'V1等效参数', 'V2.5合意等效参数', 'V3等效参数', '概率/折损/年化系数',
         '相对V1敞口_原币', '相对V1敞口_CNY', '未合意超额_原币', '未合意超额_CNY'],
        exp_rows, [10, 15, 10, 10, 12, 8, 8, 16, 12, 16, 12, 18, 16, 16, 16, 16],
    )
    for r in range(3, 32):
        ws4.cell(row=r, column=14).number_format = '#,##0.00'
        ws4.cell(row=r, column=16).number_format = '#,##0.00'
        if r < 31:
            ws4.cell(row=r, column=8).number_format = '#,##0.00'
            ws4.cell(row=r, column=13).number_format = '#,##0.00'
            ws4.cell(row=r, column=15).number_format = '#,##0.00'

    # 修正 Sheet 2 (`逐条差异明细`) 对 Sheet 4 列位的精确引用：Col M=相对V1敞口_原币, Col P=未合意超额_CNY
    for idx in range(len(CLAUSES)):
        r = idx + 3
        ws2.cell(row=r, column=15).value = f'=SUMIF(财务敞口测算底稿!A$3:A$30,A{r},财务敞口测算底稿!M$3:M$30)'
        ws2.cell(row=r, column=17).value = f'=SUMIF(财务敞口测算底稿!A$3:A$30,A{r},财务敞口测算底稿!P$3:P$30)'
    # Also fix Sheet 2 summary row Col 15 & Col 16 & Col 17:
    # Col 15 (O)='-' (mixed currencies), Col 16 (P)='=SUM(P3:P30)', Col 17 (Q)='=SUM(Q3:Q30)', Col 18 (R)='=COUNTIF(R3:R30,"是")'
    ws2.cell(row=31, column=15).value = '-'
    ws2.cell(row=31, column=16).value = '=SUM(P3:P30)'
    ws2.cell(row=31, column=17).value = '=SUM(Q3:Q30)'
    ws2.cell(row=31, column=18).value = '=COUNTIF(R3:R30,"是")'

    # ---------- Sheet 5: 签前放行核验清单 ----------
    chk_rows = [
        ['CHK-01', 'HT-2026-CN-01', '红灯阻断', 'DIFF-02 (CL-02)', '一票阻断整改', '将供方累计赔付上限由30%（144万）恢复至V2.5合意的80%（384万）并删去免责扩展', '张静怡 / 采购总监', '2026-05-19', '未完成严禁用印'],
        ['CHK-02', 'HT-2026-CN-01', '红灯阻断', 'DIFF-03 (CL-03)', '一票阻断整改', '撤回未批注暗改的2.0%不良率容忍上限，还原V1.0 0.5%上限及市场召回连带责任', '张静怡 / 品控负责人', '2026-05-19', '未完成严禁用印'],
        ['CHK-03', 'HT-2026-CN-01', '红灯阻断', 'DIFF-01 (CL-01)', '已合意复核留痕', '核对预付25%+尾款45天账期与V2.5纪要一致（资金敞口18,345.21 CNY已入账）', '财务共享中心', '2026-05-20', '待阻断项修复后同步放行'],
        ['CHK-04', 'HT-2026-CB-02', '红灯阻断', 'DIFF-10 (CL-03)', '一票阻断整改', '追认驳回Round-1漏报的1.5%免赔损耗暗改，恢复V1.0 0.3%上限（挽回102,240 CNY）', '陈明远 / 北美仓运营', '2026-05-20', '未完成严禁用印'],
        ['CHK-05', 'HT-2026-CB-02', '红灯阻断', 'DIFF-13 (CL-06)', '一票阻断整改', '强制删除Round-2暗塞的概括留置权（General Lien）与到期自动续约1年（挽回284,000 CNY）', '陈明远 / 法务总监', '2026-05-20', '未完成严禁用印'],
        ['CHK-06', 'HT-2026-CB-02', '红灯阻断', 'DIFF-14 (CL-07)', '一票阻断整改', '驳回V3.0回退的加州法院诉讼条款，恢复V2.5已锁死的新加坡法与SIAC仲裁（挽回42,600 CNY）', '陈明远 / 法务总监', '2026-05-20', '未完成严禁用印'],
        ['CHK-07', 'HT-2026-CB-04', '黄灯附条件放行', 'DIFF-25 (CL-04)', 'CFO特批/反压上限', '对15%滞销退货上限（新增111,825.00 CNY折损敞口）履行CFO特批或谈判压降至8%', 'CFO / 北美渠道总监', '2026-05-22', '需特批签字件归档方可用印'],
        ['CHK-08', 'HT-2026-CB-04', '黄灯附条件放行', 'DIFF-22/23 (CL-01/02)', '已合意留痕归档', '确认Net 60账期与15,000 USD/起窜货违约金与V2.5纪要一致（敞口29,956.18 CNY）', '陈明远 / 财务BP', '2026-05-22', '随特批件同步留痕'],
        ['CHK-09', 'HT-2026-CN-03', '绿灯放行', 'DIFF-15/16/18 (CL-01/02/04)', '用印前最终核对', '逐条复核预付40%+15天、72h同级补播、保底ROI 2.3与V2.5纪要一致，总敞口20,609.59 CNY(1.37%)合规', '张静怡 / 品牌营销负责人', '2026-05-18', '可直接走用印放行'],
        ['CHK-10', 'HT-2026-CN-01/03', '反误判对照', 'DIFF-04 / DIFF-19', '核验豁免确认', '已复核V2曾修改、V2.5迫使恢复V1.0之条款在V3.0已完整还原，确认不触发回退报警', '法务合规审校组', '2026-05-18', '防误判放行留痕'],
    ]
    write_table(
        wb, '签前放行核验清单',
        '签前最终放行核验与退回重谈动作清单（10项可执行核验单）',
        ['核验单号', '合同编号', '当前放行等级', '关联比对ID', '动作类型',
         '具体核验/整改动作要求', '责任人', '要求完成日', '用印放行前置条件'],
        chk_rows, [10, 16, 18, 22, 16, 62, 22, 12, 26],
    )

    # ---------- Sheet 6: 口径与规则说明 ----------
    cal_rows = [
        ['版本比对范围', '4份2026商用合同×7标准条款=28条，覆盖V1.0→V2.0→V2.5→V3.0全流程', '附件01/02/03'],
        ['货币折算口径', 'USD/CNY = 7.10（HT-2026-CB-02与HT-2026-CB-04按7.10折算为CNY，保留2位小数）', '附件01/05'],
        ['隐蔽暗改(Silent Edit)', '文本/参数变更但附件03未批注披露或声称无实质改动；命中1条即红灯阻断', 'CMP-02/05'],
        ['已协商回退(Rollback)', 'V2.5纪要「已锁死」合意条款在V3.0回退至不利版本；命中1条即红灯阻断', 'CMP-03/05'],
        ['绿灯放行阈值', '0暗改、0回退、0未决、0法律底线命中，且单合同总敞口≤50,000.00 CNY且≤合约总额2.0%', 'CMP-04/05'],
        ['红灯阻断阈值', '命中暗改/回退/法律底线任一，或单合同总敞口>300,000.00 CNY或>合约总额10.0%', 'CMP-04/05/06'],
        ['防误判对照', 'V2曾改动但V2.5撤回并在V3.0完全恢复V1.0的条款（DIFF-04/DIFF-19）定性为无差异（良性回归）', 'CMP-07'],
        ['数据血缘', '合同基线←附件01；三版原文←附件02；批注与纪要←附件03；财务因子←附件04；规则←附件05', '本台账'],
    ]
    write_table(
        wb, '口径与规则说明', '版本比对指标口径、公式与数据血缘说明',
        ['口径项', '公式/定义', '依据'],
        cal_rows, [22, 86, 20],
    )

    wb.save(os.path.join(DEL, '2026商业合同多版本差异比对与签前放行台账.xlsx'))


def build_stats():
    diff_summary = {
        k: sum(1 for cl in CLAUSES if CLAUSE_RESULTS[cl['diff_id']]['diff_type'] == k)
        for k in ['无差异', '文字微调', '显性让步合意', '显性未决偏离', '隐蔽暗改(Silent Edit)', '已协商回退(Rollback)']
    }
    portfolio_base_cny = round(sum(CONTRACT_RESULTS[c['cid']]['base_cny'] for c in CONTRACTS), 2)
    portfolio_exp_cny = round(sum(CONTRACT_RESULTS[c['cid']]['tot_cny'] for c in CONTRACTS), 2)
    portfolio_excess_cny = round(sum(CONTRACT_RESULTS[c['cid']]['excess_cny'] for c in CONTRACTS), 2)
    blocked_excess_cny = round(sum(
        CONTRACT_RESULTS[c['cid']]['excess_cny']
        for c in CONTRACTS
        if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('红灯')
    ), 2)
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026多轮谈判商业合同（V1.0→V2.0→V3.0）版本差异比对与签前放行核验',
        review_date=REVIEW_DATE,
        fx_rates=FX_RATES,
        contracts_count=len(CONTRACTS),
        clauses_count=len(CLAUSES),
        thresholds=dict(
            green_max_cny=GREEN_MAX_CNY,
            green_max_pct=GREEN_MAX_PCT,
            red_min_cny=RED_MIN_CNY,
            red_min_pct=RED_MIN_PCT,
            cost_of_capital=COST_OF_CAPITAL,
        ),
        portfolio=dict(
            baseline_cny=portfolio_base_cny,
            total_exposure_cny=portfolio_exp_cny,
            total_exposure_pct=round(portfolio_exp_cny / portfolio_base_cny, 6),
            total_unagreed_excess_cny=portfolio_excess_cny,
            unagreed_share_of_exposure=round(portfolio_excess_cny / portfolio_exp_cny, 6),
            blocked_red_savings_cny=blocked_excess_cny,
            diff_summary=diff_summary,
            verdict_summary=dict(
                red=[c['cid'] for c in CONTRACTS if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('红灯')],
                yellow=[c['cid'] for c in CONTRACTS if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('黄灯')],
                green=[c['cid'] for c in CONTRACTS if CONTRACT_RESULTS[c['cid']]['verdict'].startswith('绿灯')],
            ),
        ),
        contracts={c['cid']: CONTRACT_RESULTS[c['cid']] for c in CONTRACTS},
        traps=dict(
            silent_edits=[cl['diff_id'] for cl in CLAUSES if CLAUSE_RESULTS[cl['diff_id']]['diff_type'] == '隐蔽暗改(Silent Edit)'],
            rollbacks=[cl['diff_id'] for cl in CLAUSES if CLAUSE_RESULTS[cl['diff_id']]['diff_type'] == '已协商回退(Rollback)'],
            open_deviations=[cl['diff_id'] for cl in CLAUSES if CLAUSE_RESULTS[cl['diff_id']]['diff_type'] == '显性未决偏离'],
            benign_reversions=[cl['diff_id'] for cl in CLAUSES if CLAUSE_RESULTS[cl['diff_id']]['round_loc'] == 'V1→V2修改后V2.5撤回恢复V1'],
        ),
        clauses={
            cl['diff_id']: dict(
                cid=cl['cid'],
                clause_no=cl['clause_no'],
                category=cl['category'],
                exp_model=cl['exp_model'],
                bottom_line=cl['bottom_line'],
                **CLAUSE_RESULTS[cl['diff_id']],
            )
            for cl in CLAUSES
        },
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('portfolio:', json.dumps(stats['portfolio'], ensure_ascii=False))
    for cid, cr in stats['contracts'].items():
        print(cid, 'base_cny=', cr['base_cny'], 'tot_orig=', cr['tot_orig'],
              'tot_cny=', cr['tot_cny'], f"({cr['pct']*100:.2f}%)",
              'excess_cny=', cr['excess_cny'], '->', cr['verdict'])
    print('traps:', json.dumps(stats['traps'], ensure_ascii=False))


if __name__ == '__main__':
    main()
