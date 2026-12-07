#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037479513034538 指标体系与经营看板工作流 > 定义经营指标口径（P1，meta_hit=true）
场景：棉朵BloomBaby 跨境多平台营销与获客指标口径统一（2025-11-01 启动，样例复算期 2025-10）。
覆盖站点：Amazon US / Amazon EU / Shopify 独立站 / TikTok Shop US / TikTok Shop UK / Mercado Libre MX。
核心口径：USD 主口径 + USD/CNY=7.10 / EUR/CNY=7.80 / MXN/CNY=0.41 对照；
  ROAS / ACoS / TACoS / 新客 CAC / 7d-14d 归因窗口敏感度 / 跨站新客去重 / 异常剔除与退款归属。
输出：attachments/ × 5 xlsx + deliverables/跨境营销获客指标字典与血缘映射表.xlsx + tmp/stats.json。
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
import openpyxl  # noqa: E402
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037479513034538"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)


# ============ 精确四舍五入工具 ============
def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def r2(val):
    return float(d2(val))


def d_sum(vals):
    return sum((Decimal(str(v)) for v in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def to_usd_dec(orig_amt, curr):
    amt = Decimal(str(orig_amt))
    if curr == "USD":
        return amt.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    rate = Decimal(str(FX_CNY[curr]))
    usd_rate = Decimal(str(FX_CNY["USD"]))
    return (amt * rate / usd_rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def to_cny_orig_dec(orig_amt, curr):
    return (Decimal(str(orig_amt)) * Decimal(str(FX_CNY[curr]))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def usd_to_cny_dec(usd_amt):
    return (Decimal(str(usd_amt)) * Decimal(str(FX_CNY["USD"]))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def div2(num, den):
    if Decimal(str(den)) == 0:
        return 0.0
    return float((Decimal(str(num)) / Decimal(str(den))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def pct2(num, den):
    if Decimal(str(den)) == 0:
        return 0.0
    return float((Decimal(str(num)) / Decimal(str(den)) * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 基准参数（附件02 / 附件05 镜像） ============
ASOF_DATE = "2025-11-01"
SAMPLE_MONTH = "2025-10"
FX_CNY = {"USD": 7.10, "EUR": 7.80, "MXN": 0.41}

SITES = {
    "AMZ-US": ("Amazon US", "USD", "北美站点", "7d点击(SP)/14d(SB)混合→V1.0统一7d点击"),
    "AMZ-EU": ("Amazon EU", "EUR", "欧洲DE站点", "原币EUR按7.80/7.10折USD；V1.0统一7d点击"),
    "SHOP-US": ("Shopify 独立站", "USD", "北美/全球独立站", "原7d+1d浏览与14d混用→V1.0主口径7d点击+14d敏感度观测"),
    "TT-US": ("TikTok Shop US", "USD", "北美兴趣电商", "Ads花费与达人固定坑位费拆分离场；V1.0统一7d点击"),
    "TT-UK": ("TikTok Shop UK", "USD", "英国跨境店(USD结算)", "平台自2025-07起统一按USD结算账单与广告扣费"),
    "ML-MX": ("Mercado Libre MX", "MXN", "拉美墨西哥站", "原币MXN按0.41/7.10折USD；V1.0统一7d点击"),
}

# ============ 2. 治理规则 GOV-01~08（附件02） ============
GOV_RULES = [
    ("GOV-01", "公式与分母显式规范",
     "所有入库指标须具备唯一数学公式与精度标准（金额/比率保留2位小数，百分比格式为 xx.xx%）；比率/率值指标须显式标注分子与分母口径；严禁无明确业务决策归属或靠主观权重加权的指标立项。",
     "全量候选指标"),
    ("GOV-02", "时间窗与退款归属规范",
     "月度经营对账统一以自然月（2025-10-01~2025-10-31，UTC+8 对账口径）为基准；成交订单按支付成功日归属，退款按「退款确认完成日」归属当月扣减全渠道净销售额；状态为「退款处理中」的预申请单不提前扣减，跨月原单在本月确认退款的正常扣减。",
     "交易订单/退款/TACoS"),
    ("GOV-03", "多币种折算与双口径对照",
     "集团跨站点对比统一以 USD 为主口径，同步输出 CNY 对照口径。2025-10 锚点汇率：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41（TikTok Shop UK 跨境店账单直接以 USD 计价）。逐笔折算公式：单笔USD=ROUND(原币×对CNY汇率÷7.10, 2)；汇总CNY对照=ROUND(汇总USD×7.10, 2)。",
     "多站点金额指标"),
    ("GOV-04", "归因窗口与归因类型规范",
     "全渠道营销效率主口径（ROAS/ACoS/归因GMV）统一锁定「7天点击归因（7d Click-Through，点击至支付间隔 0~7 天）」，剔除仅浏览归因（View-Through）及点击后 >7 天转化；针对独立站/大件长决策周期，单设 MK-12（14d扩窗归因敏感度）核算 8~14 天点击归因增量占比作治理观测。",
     "广告归因指标"),
    ("GOV-05", "异常数据剔除与净消耗边界",
     "①广告计划表：仅保留「正常投放」，剔除「作废测试」计划，且净花费=账单花费-平台赠送抵扣券；②达人表：仅保留「已履约验收」，剔除「已解约作废」；③订单表：有效成交仅保留「已完成/已退款」，剔除「已取消/内部测试/刷单测评」；④7d/14d归因GMV须先关联订单表剔除无效状态单，按有效成交原始实付额核算。",
     "全链路明细清洗"),
    ("GOV-06", "新客判定与跨站去重规范",
     "基于全局客户主键（global_buyer_id）跨6站点去重判定有效新客：须同时满足「历史已成交订单数=0」且「当月有效净实付金额>0」（剔除首单即全额退款的无效拉新，及同客户跨站/同站多单重复计数）；新客CAC分子为「净广告花费+有效达人固定坑位费」，与纯竞价ACoS解耦。",
     "客户增长与CAC指标"),
    ("GOV-07", "血缘可追溯与字段完备规范",
     "正式指标须实现「源系统→ODS→DWD→DWS→ADS/BI」端到端血缘可追溯，并在数仓物理资产台账中具备已上线物理字段支撑；上游数仓尚未采集上线的指标一律退回补采，暂缓纳入 V1.0。",
     "数仓血缘与资产准入"),
    ("GOV-08", "候选受理与版本变更管理",
     "所有业务申报须通过「业务必要性+数仓可用性+非重复性」三重筛查（不达标判定为不予受理-驳回/合并归档/退回补数仓）；通过评审的12项指标统一发布为 V1.0（生效日 2025-11-01），后续口径变动须走版本评审。",
     "指标准入与发布"),
]

# ============ 3. 历史冲突 C-01~06（附件04 / 附件02） ============
CONFLICTS = [
    ("C-01", "多币种汇率锚点与主口径冲突", "MK-01/02/03/08/10",
     "欧洲运营按固定 1 EUR=1.08 USD 粗算，拉美组按月末即时汇率折算，财务按 CNY 汇总；看板间金额无法对齐。",
     "GOV-03",
     "统一 USD 为主口径，按 2025-10 锚点 USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41 经 ROUND(原币×对CNY汇率÷7.10,2) 折算，并附 CNY 对照。"),
    ("C-02", "7d vs 14d 归因窗口与浏览归因混用冲突", "MK-03/04/05/12",
     "投放组（V0.8投放看板）采用独立站 14d点击+1d浏览 归因口径，站点运营采用 Amazon SP 7d点击 口径，导致 ROAS 虚高、跨站失真。",
     "GOV-04",
     "主口径统一锁定「7d点击归因」（剔除仅浏览归因及 8~14d 长尾）；另立 MK-12 单列量化 8~14d 扩窗增量占比。"),
    ("C-03", "TACoS 分母与跨月退款归属冲突", "MK-02/06",
     "品牌组用「订单毛GMV（未扣退款且含取消单）」作 TACoS 分母压低费销比；财务组要求扣减当月全部已确认退款（含跨月原单本月确认）。",
     "GOV-02/05",
     "TACoS 分母统一锁定 MK-02 全渠道净销售额：剔除已取消/测试/测评单后，按退款确认日扣减当月「已确认退款」（不含退款处理中）。"),
    ("C-04", "新客判定与跨平台重复计数冲突", "MK-09/10/11",
     "各站后台按店铺账号统计首单数，未跨站去重且未剔除首单全额退款及取消单，导致新客数虚高、CAC 被系统性低估。",
     "GOV-05/06",
     "按 global_buyer_id 跨6站去重，仅「历史已成交=0 且 当月净实付>0」计入 MK-09 有效新客数。"),
    ("C-05", "平台赠送抵扣券与达人坑位费归属冲突", "MK-01/04/05/10",
     "投放组未扣除平台赠送抵扣金且未剔除作废测试计划；TikTok 组曾把达人固定坑位费直接并入广告花费导致 ACoS 异常飙升。",
     "GOV-05/06",
     "MK-01 净广告花费仅计正常计划实际现金净消耗（扣除平台赠送抵扣券与作废测试计划）；有效达人固定坑位费单列并与净广告花费合并计入 MK-10 新客CAC分子。"),
    ("C-06", "归因GMV关联订单状态清洗冲突", "MK-03/04/05",
     "广告平台回传的归因成交额包含未扣减的已取消单与测评补单，未与交易主表状态对齐。",
     "GOV-04/05",
     "MK-03 须先关联 DWD 订单表剔除已取消/内部测试/刷单测评单，保留有效成交（已完成+已退款）原始实付额，保持与平台归因引擎可对账。"),
]

# ============ 4. 15 项候选指标申报（附件01） ============
# (req_id, name, target_mk, dept, domain, cand_a, cand_b, cand_c, biz_bind, dw_ready, overlap, intake_status, rule_ref, reason)
CANDIDATES = [
    ("REQ-01", "净广告花费", "MK-01", "品牌营销中心", "广告投放域",
     "各平台账单总消耗直接相加（含抵扣券与测试计划）",
     "仅计正常投放计划账单消耗（不扣平台抵扣券）",
     "正常计划(账单花费-平台赠送抵扣券)按锚点汇率折USD（附CNY）",
     "投放预算管控与费率基数", "就绪(AS-01~03)", "无（含C-01/C-05分歧）",
     "正式立项", "GOV-03/05", "核心基数指标，采纳候选C（剔除作废测试与平台赠送抵扣券，按锚点折USD）。"),
    ("REQ-02", "全渠道净销售额", "MK-02", "财务法务部", "交易订单域",
     "全渠道下单总金额（含取消单与未扣退款）",
     "有效成交单实付金额（不扣跨月原单退款）",
     "有效成交实付折USD-当月已确认退款折USD（剔除取消/测试/测评及处理中退款）",
     "经营大盘与TACoS分母基准", "就绪(AS-07~10)", "无（含C-01/C-03分歧）",
     "正式立项", "GOV-02/03/05", "经营主口径，采纳候选C（按退款确认日扣减已确认退款，剔除无效单）。"),
    ("REQ-03", "7d点击归因GMV", "MK-03", "海外运营中心", "归因交易域",
     "14d点击+1d浏览归因成交额（平台后台直出）",
     "7d点击归因成交额（未关联订单表剔除取消/测评单）",
     "关联订单主表剔除无效状态后的7d点击归因有效成交额折USD",
     "广告投放归因产出评估", "就绪(AS-11~14)", "无（含C-02/C-06分歧）",
     "正式立项", "GOV-03/04/05", "全渠道可比归因主口径，采纳候选C（锁定7d点击且关联剔除无效订单）。"),
    ("REQ-04", "广告投资回报率 ROAS", "MK-04", "品牌营销中心", "营销效率域",
     "14d全归因GMV ÷ 账单总花费",
     "全渠道GMV ÷ 净广告花费",
     "MK-03 7d点击归因GMV ÷ MK-01 净广告花费",
     "广告投放效率核心KPI", "就绪(依赖MK-03/01)", "与ACoS互为倒数（均须保留）",
     "正式立项", "GOV-01/04", "投流效率核心指标，采纳候选C（分子=MK-03，分母=MK-01）。"),
    ("REQ-05", "广告销售成本比 ACoS", "MK-05", "海外运营中心", "营销效率域",
     "(净广告花费+达人坑位费) ÷ 7d归因GMV × 100%",
     "净广告花费 ÷ 14d归因GMV × 100%",
     "MK-01 净广告花费 ÷ MK-03 7d点击归因GMV × 100%",
     "Amazon/TT付费投放控本", "就绪(依赖MK-01/03)", "与ROAS配套用于站点控费",
     "正式立项", "GOV-01/04/05", "平台竞价控本指标，采纳候选C（达人坑位费不混入竞价ACoS）。"),
    ("REQ-06", "综合费销比 TACoS", "MK-06", "财务法务部", "经营综合域",
     "净广告花费 ÷ 全渠道毛GMV × 100%",
     "(净广告花费+达人坑位费) ÷ 全渠道毛GMV × 100%",
     "MK-01 净广告花费 ÷ MK-02 全渠道净销售额 × 100%",
     "全渠道广告对自然流量撬动评估", "就绪(依赖MK-01/02)", "无（含C-03分歧）",
     "正式立项", "GOV-01/02", "全局经营控费核心指标，采纳候选C（分母=MK-02全渠道净销售额）。"),
    ("REQ-07", "广告点击率 CTR", "MK-07", "品牌营销中心", "流量投放域",
     "总点击量 ÷ 总曝光量（含作废测试计划）",
     "有效点击量 ÷ 独立曝光人数（UV）",
     "有效计划点击量 ÷ 有效计划曝光量 × 100%（剔除作废测试）",
     "素材点击吸引力诊断", "就绪(AS-01~03)", "无",
     "正式立项", "GOV-01/05", "前端素材漏斗指标，采纳候选C（分母=有效计划曝光量）。"),
    ("REQ-08", "广告平均点击成本 CPC", "MK-08", "品牌营销中心", "流量投放域",
     "账单总花费 ÷ 总点击量",
     "净广告花费 ÷ 有效曝光量×1000（误作CPM）",
     "MK-01 净广告花费 ÷ 有效计划点击量（USD/次）",
     "流量采买单价监测", "就绪(AS-01~03)", "无",
     "正式立项", "GOV-01/03/05", "流量单价指标，采纳候选C（按净花费与有效点击折USD）。"),
    ("REQ-09", "全渠道有效新客数", "MK-09", "海外运营中心", "客户增长域",
     "各站点平台标记首单客户数直接加总",
     "跨站去重历史=0客户数（含首单全额退款客户）",
     "跨6站按global_buyer_id去重（历史=0且当月净实付>0）",
     "海外拉新规模核算", "就绪(AS-07/15)", "无（含C-04分歧）",
     "正式立项", "GOV-05/06", "拉新规模主口径，采纳候选C（跨站去重且剔除首单全额退款）。"),
    ("REQ-10", "全渠道新客获客成本 CAC", "MK-10", "财务法务部", "客户增长域",
     "净广告花费 ÷ 各站未去重首单数",
     "(净广告花费+达人坑位费) ÷ 含退款新客数",
     "(MK-01 净广告花费 + 有效达人固定坑位费USD) ÷ MK-09 有效新客数",
     "拉新ROI与预算分配", "就绪(AS-01~06/15)", "无（含C-04/C-05分歧）",
     "正式立项", "GOV-01/05/06", "全口径拉新成本指标，采纳候选C（含达人坑位费并按去重有效新客作分母）。"),
    ("REQ-11", "新客成交额占比", "MK-11", "商品中心", "客户增长域",
     "新客首单毛GMV ÷ 全渠道毛GMV × 100%",
     "有效新客净成交额 ÷ 广告归因GMV × 100%",
     "有效新客当月净成交额USD ÷ MK-02 全渠道净销售额 × 100%",
     "新老客结构健康度监控", "就绪(AS-07/10/15)", "无",
     "正式立项", "GOV-01/02/06", "客群结构指标，采纳候选C（分子分母均采用扣退款净口径）。"),
    ("REQ-12", "14d扩窗归因敏感度", "MK-12", "数据治理组", "归因治理域",
     "(14d+1d浏览GMV - 7d点击GMV) ÷ 7d点击GMV",
     "(14d点击GMV - 7d点击GMV) ÷ 全渠道净销售额",
     "(14d点击归因GMV - MK-03 7d点击归因GMV) ÷ MK-03 7d点击归因GMV × 100%",
     "独立站及大件长尾归因监测", "就绪(AS-11~14)", "与MK-03互补观测长决策窗",
     "正式立项", "GOV-01/04", "窗口治理观测指标，采纳候选C（量化8~14d长决策点击归因增量比例）。"),
    ("REQ-13", "站外曝光点击加权综合分", "—", "品牌营销中心", "流量投放域",
     "0.4×曝光指数 + 0.6×点击指数",
     "0.3×曝光指数 + 0.7×互动指数",
     "无财务与业务归因对应关系",
     "无直接预算或利润决策绑定", "缺少标准化基准分母", "主观加权无客观测算依据",
     "不予受理-驳回", "GOV-01/08", "公式权重为主观设定且无明确业务动作绑定，不满足GOV-01可复算与GOV-08准入标准，驳回。"),
    ("REQ-14", "混合长窗全归因GMV", "—", "海外运营中心", "归因交易域",
     "Amazon 7d + Shopify 14d+1d浏览 + TT 7d",
     "全站点 14d点击 + 1d浏览",
     "不可跨平台混窗，应拆分为7d主口径与14d对照",
     "多站点归因总成交汇总", "字段存在但逻辑冲突", "与REQ-03/REQ-12语义重叠且违反GOV-04",
     "合并归档", "GOV-04/08", "违反GOV-04禁止混入View-Through与跨站混窗，裁定并入MK-03（7d主口径）+MK-12（14d敏感度）。"),
    ("REQ-15", "多站点自然搜索品牌声量ROI", "—", "品牌营销中心", "品牌声量域",
     "自然搜索关联GMV ÷ 品牌种草总投入",
     "品牌词搜索指数增量 ÷ 广告花费",
     "缺品牌搜索指数与自然搜索归因底层表",
     "品牌心智溢价测算", "缺失(AS-GAP01未上线)", "无物理字段支撑血缘追溯",
     "退回补数仓", "GOV-07/08", "数仓未采集Amazon Brand Analytics/Google Trends品牌搜索物理表(AS-GAP01)，违反GOV-07，退回补采集。"),
]

# ============ 5. 原始样例数据 2025-10（附件03 四表） ============
# 表1：广告投放计划明细（18行：16正常 + 2作废测试）
# (camp_id, site, ad_type, curr, status, bill_spend, promo_credit, imp, clicks, note)
AD_CAMPAIGNS = [
    ("AD-01", "AMZ-US", "Amazon SP 出行大件", "USD", "正常投放", 175.00, 0.00, 19200, 326, "BB-1000/CS-200主推"),
    ("AD-02", "AMZ-US", "Amazon SP 耗材复购", "USD", "正常投放", 95.00, 0.00, 14500, 275, "NB-DB01/FW-80词组"),
    ("AD-03", "AMZ-US", "Amazon SB 喂养品牌", "USD", "正常投放", 70.00, 0.00, 9600, 154, "BF-150/FM-02品牌推广"),
    ("AD-04", "AMZ-US", "TEST-US 测试计划", "USD", "作废测试", 95.00, 0.00, 8200, 110, "误开测试计划已作废-应剔除"),
    ("AD-05", "AMZ-EU", "Amazon DE 出行主推", "EUR", "正常投放", 130.00, 25.00, 13200, 224, "含平台赠送抵扣券25EUR"),
    ("AD-06", "AMZ-EU", "Amazon DE 居家床品", "EUR", "正常投放", 80.00, 0.00, 9800, 167, "BS-4P/CM-90德站投放"),
    ("AD-07", "AMZ-EU", "Amazon DE 再营销SD", "EUR", "正常投放", 50.00, 0.00, 7400, 96, "SD展示再营销"),
    ("AD-08", "SHOP-US", "Meta 独立站拉新", "USD", "正常投放", 160.00, 25.00, 21000, 336, "含Meta广告抵扣金25USD"),
    ("AD-09", "SHOP-US", "Google PMax 大件", "USD", "正常投放", 135.00, 0.00, 16500, 248, "婴儿车与安全座椅PMax"),
    ("AD-10", "SHOP-US", "Google 品牌词Search", "USD", "正常投放", 60.00, 0.00, 6200, 186, "棉朵BloomBaby品牌词"),
    ("AD-11", "TT-US", "TikTok Shop 直播投流", "USD", "正常投放", 115.00, 0.00, 20500, 369, "美区直播间Feed投流"),
    ("AD-12", "TT-US", "TikTok Shop VSA视频", "USD", "正常投放", 80.00, 0.00, 15200, 243, "短视频带货"),
    ("AD-13", "TT-US", "TikTok Shop GMVMax", "USD", "正常投放", 60.00, 0.00, 10800, 173, "智能放量计划"),
    ("AD-14", "TT-UK", "TikTok UK 跨境直播", "USD", "正常投放", 75.00, 0.00, 12500, 213, "英区跨境USD结算账户"),
    ("AD-15", "TT-UK", "TikTok UK 短视频VSA", "USD", "正常投放", 45.00, 0.00, 8800, 141, "英区跨境USD结算账户"),
    ("AD-16", "TT-UK", "TEST-TT-UK 测试计划", "USD", "作废测试", 55.00, 0.00, 6100, 74, "英区测试单计划已作废-应剔除"),
    ("AD-17", "ML-MX", "Mercado Ads 核心词", "MXN", "正常投放", 1985.00, 355.00, 14000, 252, "含平台返利抵扣券355MXN"),
    ("AD-18", "ML-MX", "Mercado Ads 品牌词", "MXN", "正常投放", 1065.00, 0.00, 9500, 143, "拉美母婴刚需品"),
]

# 表2：达人合作投放明细（8行：7已履约验收 + 1已解约作废）
# (coop_id, site, creator_id, status, curr, fee_orig, sku, note)
CREATOR_SEEDING = [
    ("CR-01", "TT-US", "KOL-US-Mom01", "已履约验收", "USD", 55.00, "BB-1000", "美区母婴垂类短视频植入"),
    ("CR-02", "TT-US", "KOL-US-Nursery", "已履约验收", "USD", 50.00, "CS-200", "安全座椅开箱测评"),
    ("CR-03", "TT-US", "KOL-US-Care03", "已履约验收", "USD", 40.00, "BF-150", "喂养场景混剪"),
    ("CR-04", "TT-US", "KOL-US-Cancel", "已解约作废", "USD", 180.00, "BB-1100", "未按期交片已解约未付款-应剔除"),
    ("CR-05", "TT-UK", "KOL-UK-Mum01", "已履约验收", "USD", 45.00, "MB-300", "英区跨境USD签约结算"),
    ("CR-06", "TT-UK", "KOL-UK-Home02", "已履约验收", "USD", 35.00, "BS-4P", "英区跨境USD签约结算"),
    ("CR-07", "SHOP-US", "KOL-IG-Parent01", "已履约验收", "USD", 65.00, "FM-02", "独立站种草挂链"),
    ("CR-08", "SHOP-US", "KOL-YT-Baby02", "已履约验收", "USD", 45.00, "CM-90", "独立站评测挂链"),
]

# 表3：跨境订单与归因明细（58行，覆盖全部6站点、3币种、7d/14d/>14d/仅浏览/自然流量、跨站同ID去重、首单全额退款、取消/测试/测评）
# (oid, odate, site, curr, buyer_id, hist_orders, sku, qty, amt_orig, status, camp_id, attr_type, attr_days, note)
ORDERS = [
    # --- AMZ-US (USD) ---
    ("ORD-1001", "2025-10-02", "AMZ-US", "USD", "BUY-001", 0, "BB-1000", 2, 398.00, "已完成", "AD-01", "点击归因", 1, "7d归因新客首单(双车组合)"),
    ("ORD-1002", "2025-10-03", "AMZ-US", "USD", "BUY-002", 0, "CS-200", 2, 278.00, "已完成", "AD-01", "点击归因", 3, "7d归因新客首单"),
    ("ORD-1003", "2025-10-05", "AMZ-US", "USD", "BUY-003", 2, "BB-1100", 1, 289.00, "已完成", "AD-01", "点击归因", 5, "7d归因老客复购"),
    ("ORD-1004", "2025-10-06", "AMZ-US", "USD", "BUY-004", 0, "NB-DB01", 12, 118.80, "已完成", "AD-02", "点击归因", 2, "7d归因新客"),
    ("ORD-1005", "2025-10-08", "AMZ-US", "USD", "BUY-005", 1, "FW-80", 20, 98.00, "已完成", "AD-02", "点击归因", 4, "7d归因老客"),
    ("ORD-1006", "2025-10-10", "AMZ-US", "USD", "BUY-006", 0, "FM-02", 3, 207.00, "已完成", "AD-03", "点击归因", 6, "7d归因新客"),
    ("ORD-1007", "2025-10-11", "AMZ-US", "USD", "BUY-007", 0, "BB-1000", 1, 199.00, "已完成", "AD-01", "点击归因", 11, "11天点击归因(8~14d扩窗对照)"),
    ("ORD-1008", "2025-10-12", "AMZ-US", "USD", "BUY-008", 0, "BF-150", 6, 53.40, "已完成", "ORGANIC", "自然流量", "", "自然流量新客(后于SHOP-US复购)"),
    ("ORD-1009", "2025-10-14", "AMZ-US", "USD", "BUY-009", 3, "NB-Pull", 12, 154.80, "已完成", "ORGANIC", "自然流量", "", "自然流量老客"),
    ("ORD-1010", "2025-10-15", "AMZ-US", "USD", "BUY-010", 0, "MB-300", 1, 119.00, "已取消", "AD-01", "点击归因", 2, "下单后取消-应从GMV/归因/新客剔除"),
    ("ORD-1011", "2025-10-16", "AMZ-US", "USD", "BUY-011", 0, "CS-200", 1, 139.00, "已完成", "AD-03", "仅浏览归因", 1, "仅浏览归因-不计入7d/14d点击归因"),
    ("ORD-1012", "2025-10-18", "AMZ-US", "USD", "BUY-012", 1, "FM-02", 1, 69.00, "已退款", "AD-03", "点击归因", 2, "7d归因老客后全额退款(C-06归因保原始单/MK-02扣退款)"),
    ("ORD-1013", "2025-10-20", "AMZ-US", "USD", "BUY-991", 0, "BB-1000", 1, 199.00, "内部测试", "AD-04", "点击归因", 1, "内部测试单关联作废测试计划-全链路剔除"),
    ("ORD-1014", "2025-10-22", "AMZ-US", "USD", "BUY-013", 0, "SC-250", 8, 103.20, "已完成", "ORGANIC", "自然流量", "", "自然流量新客"),

    # --- AMZ-EU (EUR, EUR/CNY=7.80) ---
    ("ORD-1015", "2025-10-03", "AMZ-EU", "EUR", "BUY-014", 0, "BB-1000", 1, 213.00, "已完成", "AD-05", "点击归因", 2, "DE站7d点击归因新客"),
    ("ORD-1016", "2025-10-06", "AMZ-EU", "EUR", "BUY-015", 0, "CS-200", 2, 270.00, "已完成", "AD-05", "点击归因", 4, "DE站7d点击归因新客"),
    ("ORD-1017", "2025-10-09", "AMZ-EU", "EUR", "BUY-016", 1, "BS-4P", 4, 156.00, "已完成", "AD-06", "点击归因", 3, "DE站7d点击归因老客"),
    ("ORD-1018", "2025-10-12", "AMZ-EU", "EUR", "BUY-017", 0, "CM-90", 2, 178.00, "已完成", "AD-06", "点击归因", 5, "DE站7d点击归因新客(含部分退款)"),
    ("ORD-1019", "2025-10-14", "AMZ-EU", "EUR", "BUY-018", 0, "FM-02", 2, 132.00, "已完成", "AD-07", "点击归因", 10, "10天点击归因(8~14d扩窗对照)"),
    ("ORD-1020", "2025-10-17", "AMZ-EU", "EUR", "BUY-019", 2, "NB-DB02", 14, 161.00, "已完成", "ORGANIC", "自然流量", "", "DE站自然流量老客"),
    ("ORD-1021", "2025-10-19", "AMZ-EU", "EUR", "BUY-020", 0, "MB-300", 1, 112.00, "已退款", "AD-05", "点击归因", 1, "首单全额退款确认(净实付=0,不计有效新客)"),
    ("ORD-1022", "2025-10-23", "AMZ-EU", "EUR", "BUY-021", 0, "TK-100", 4, 116.00, "已完成", "ORGANIC", "自然流量", "", "DE站自然流量新客"),
    ("ORD-1023", "2025-10-25", "AMZ-EU", "EUR", "BUY-992", 0, "BS-300", 2, 29.00, "刷单测评", "AD-07", "点击归因", 1, "新品测评单-全链路剔除"),

    # --- SHOP-US (USD) ---
    ("ORD-1024", "2025-10-02", "SHOP-US", "USD", "BUY-022", 0, "BB-1100", 1, 289.00, "已完成", "AD-09", "点击归因", 3, "独立站7d点击归因新客"),
    ("ORD-1025", "2025-10-04", "SHOP-US", "USD", "BUY-023", 0, "BB-1000", 2, 398.00, "已完成", "AD-08", "点击归因", 6, "独立站7d点击归因新客"),
    ("ORD-1026", "2025-10-07", "SHOP-US", "USD", "BUY-024", 1, "CS-200", 2, 278.00, "已完成", "AD-09", "点击归因", 2, "独立站7d点击归因老客"),
    ("ORD-1027", "2025-10-09", "SHOP-US", "USD", "BUY-025", 0, "FM-02", 3, 207.00, "已完成", "AD-10", "点击归因", 1, "品牌词7d点击归因新客"),
    ("ORD-1028", "2025-10-11", "SHOP-US", "USD", "BUY-026", 0, "BB-1100", 1, 289.00, "已完成", "AD-08", "点击归因", 12, "大件12天点击归因(8~14d扩窗增量)"),
    ("ORD-1029", "2025-10-13", "SHOP-US", "USD", "BUY-027", 0, "CS-200", 1, 139.00, "已完成", "AD-09", "点击归因", 9, "大件9天点击归因(8~14d扩窗增量)"),
    ("ORD-1030", "2025-10-15", "SHOP-US", "USD", "BUY-028", 1, "BS-4P", 3, 119.70, "已完成", "AD-08", "仅浏览归因", 1, "Meta浏览归因-不计入7d/14d点击归因"),
    ("ORD-1031", "2025-10-17", "SHOP-US", "USD", "BUY-008", 0, "CM-90", 2, 178.00, "已完成", "AD-10", "点击归因", 4, "同BUY-008跨站复购(10-12已在AMZ-US首单,去重仅计1新客)"),
    ("ORD-1032", "2025-10-19", "SHOP-US", "USD", "BUY-029", 0, "MB-300", 1, 119.00, "已完成", "AD-08", "点击归因", 18, "18天超窗点击-不计入7d与14d归因"),
    ("ORD-1033", "2025-10-21", "SHOP-US", "USD", "BUY-030", 2, "NB-DB01", 12, 118.80, "已完成", "ORGANIC", "自然流量", "", "独立站自然流量老客(含退款处理中单)"),
    ("ORD-1034", "2025-10-24", "SHOP-US", "USD", "BUY-031", 0, "BF-250", 8, 79.20, "已完成", "ORGANIC", "自然流量", "", "独立站自然流量新客"),
    ("ORD-1035", "2025-10-26", "SHOP-US", "USD", "BUY-032", 0, "SW-60", 3, 74.70, "已取消", "AD-08", "点击归因", 1, "未支付取消单-全链路剔除"),

    # --- TT-US (USD) ---
    ("ORD-1036", "2025-10-03", "TT-US", "USD", "BUY-033", 0, "BB-1000", 1, 199.00, "已完成", "AD-11", "点击归因", 0, "TikTok直播间当日点击成交新客"),
    ("ORD-1037", "2025-10-05", "TT-US", "USD", "BUY-034", 0, "CS-200", 2, 278.00, "已完成", "AD-11", "点击归因", 1, "TT-US 7d点击归因新客"),
    ("ORD-1038", "2025-10-08", "TT-US", "USD", "BUY-035", 0, "FM-02", 3, 207.00, "已完成", "AD-12", "点击归因", 3, "TT-US 7d点击归因新客"),
    ("ORD-1039", "2025-10-10", "TT-US", "USD", "BUY-036", 1, "NB-Pull", 10, 129.00, "已完成", "AD-12", "点击归因", 2, "TT-US 7d点击归因老客"),
    ("ORD-1040", "2025-10-13", "TT-US", "USD", "BUY-037", 0, "BF-250", 8, 79.20, "已完成", "AD-13", "点击归因", 5, "TT-US 7d点击归因新客(同月再下单)"),
    ("ORD-1041", "2025-10-16", "TT-US", "USD", "BUY-037", 0, "SC-250", 6, 77.40, "已完成", "ORGANIC", "自然流量", "", "同BUY-037同月第2单(去重仅计1新客)"),
    ("ORD-1042", "2025-10-18", "TT-US", "USD", "BUY-038", 0, "TK-100", 4, 119.60, "已完成", "AD-13", "仅浏览归因", 1, "TT浏览归因-不计入7d/14d点击归因"),
    ("ORD-1043", "2025-10-20", "TT-US", "USD", "BUY-039", 2, "BS-300", 6, 89.40, "已完成", "ORGANIC", "自然流量", "", "TT自然流量老客"),
    ("ORD-1044", "2025-10-23", "TT-US", "USD", "BUY-040", 0, "CM-50", 8, 103.20, "已完成", "ORGANIC", "自然流量", "", "TT达人挂车自然成交新客"),
    ("ORD-1045", "2025-10-27", "TT-US", "USD", "BUY-993", 0, "FW-80", 4, 19.60, "内部测试", "ORGANIC", "自然流量", "", "内部直播测试单-剔除"),

    # --- TT-UK (USD 跨境结算) ---
    ("ORD-1046", "2025-10-04", "TT-UK", "USD", "BUY-041", 0, "MB-300", 2, 238.00, "已完成", "AD-14", "点击归因", 2, "英区跨境USD结算7d归因新客"),
    ("ORD-1047", "2025-10-07", "TT-UK", "USD", "BUY-042", 0, "BS-4P", 4, 159.60, "已完成", "AD-14", "点击归因", 4, "英区7d点击归因新客"),
    ("ORD-1048", "2025-10-11", "TT-UK", "USD", "BUY-043", 1, "FM-02", 2, 138.00, "已完成", "AD-15", "点击归因", 6, "英区7d点击归因老客(含部分退款)"),
    ("ORD-1049", "2025-10-15", "TT-UK", "USD", "BUY-044", 0, "CS-200", 1, 139.00, "已完成", "AD-15", "点击归因", 13, "英区13天点击归因(8~14d扩窗增量)"),
    ("ORD-1050", "2025-10-20", "TT-UK", "USD", "BUY-045", 0, "MP-60", 6, 119.40, "已完成", "ORGANIC", "自然流量", "", "英区自然流量新客"),
    ("ORD-1051", "2025-10-25", "TT-UK", "USD", "BUY-046", 2, "TK-100", 3, 89.70, "已完成", "ORGANIC", "自然流量", "", "英区自然流量老客"),

    # --- ML-MX (MXN, MXN/CNY=0.41) ---
    ("ORD-1052", "2025-10-04", "ML-MX", "MXN", "BUY-047", 0, "BB-1000", 1, 3920.00, "已完成", "AD-17", "点击归因", 2, "墨西哥站7d点击归因新客"),
    ("ORD-1053", "2025-10-08", "ML-MX", "MXN", "BUY-048", 0, "CS-200", 1, 2840.00, "已完成", "AD-17", "点击归因", 5, "墨西哥站7d点击归因新客"),
    ("ORD-1054", "2025-10-12", "ML-MX", "MXN", "BUY-049", 1, "BS-4P", 4, 2840.00, "已完成", "AD-18", "点击归因", 3, "墨西哥站7d点击归因老客"),
    ("ORD-1055", "2025-10-16", "ML-MX", "MXN", "BUY-050", 0, "FM-02", 2, 2460.00, "已完成", "AD-18", "点击归因", 7, "墨西哥站7d边界(第7天)归因新客"),
    ("ORD-1056", "2025-10-19", "ML-MX", "MXN", "BUY-051", 0, "NB-DB01", 12, 2150.00, "已完成", "ORGANIC", "自然流量", "", "墨西哥站自然流量新客"),
    ("ORD-1057", "2025-10-22", "ML-MX", "MXN", "BUY-052", 3, "BF-250", 8, 1440.00, "已完成", "ORGANIC", "自然流量", "", "墨西哥站自然流量老客"),
    ("ORD-1058", "2025-10-26", "ML-MX", "MXN", "BUY-994", 0, "FW-80", 6, 530.00, "刷单测评", "AD-17", "点击归因", 1, "墨西哥新品测评单-全链路剔除"),
]

# 表4：退款确认明细（7行：6已确认退款[含1跨月原单+1首单全额退款+2部分退款] + 1退款处理中[不扣减]）
# (ref_id, oid, orig_order_date, confirm_date, site, curr, refund_orig, ref_status, ref_type, buyer_id, note)
REFUNDS = [
    ("RF-01", "ORD-1012", "2025-10-18", "2025-10-24", "AMZ-US", "USD", 69.00, "已确认退款", "全额退款", "BUY-012", "老客7d归因单售后全额退款"),
    ("RF-02", "ORD-1021", "2025-10-19", "2025-10-25", "AMZ-EU", "EUR", 112.00, "已确认退款", "全额退款", "BUY-020", "首单全额退款确认(净实付=0，BUY-020剔除新客)"),
    ("RF-03", "ORD-1018", "2025-10-12", "2025-10-21", "AMZ-EU", "EUR", 35.50, "已确认退款", "部分退款", "BUY-017", "2件退1件部分退款(新客净实付仍>0)"),
    ("RF-04", "ORD-1048", "2025-10-11", "2025-10-22", "TT-UK", "USD", 20.00, "已确认退款", "部分退款", "BUY-043", "轻微破损部分退款20USD"),
    ("RF-05", "ORD-1054", "2025-10-12", "2025-10-23", "ML-MX", "MXN", 710.00, "已确认退款", "部分退款", "BUY-049", "3件退1件710MXN(折USD=41.00)"),
    ("RF-06", "ORD-0988", "2025-09-25", "2025-10-11", "AMZ-US", "USD", 139.00, "已确认退款", "全额退款", "BUY-090", "9月跨月原单于10月确认退款(GOV-02应扣减10月净销售额)"),
    ("RF-07", "ORD-1033", "2025-10-21", "", "SHOP-US", "USD", 39.60, "退款处理中", "部分退款", "BUY-030", "尚未确认退款完成(GOV-02本月暂不扣减)"),
]

# ============ 6. 血缘资产与责任人映射（附件04 / 附件05） ============
LINEAGE = [
    ("MK-01", "净广告花费", "品牌营销中心", "魏征", "BI-01/BI-02/BI-03",
     "Amazon Ads/Meta/Google/TT Ads/Mercado Ads API → ods_mkt_ad_campaign_d → dwd_mkt_ad_spend_clean_d → dws_mkt_site_spend_m → ads_mkt_core_metrics_m",
     "AS-01~03, AS-21, AS-28"),
    ("MK-02", "全渠道净销售额", "财务法务部", "董珊", "BI-01/BI-03",
     "Amazon SP/Shopify/TikTok/Mercado/OMS → ods_trd_order_d & ods_trd_refund_d → dwd_trd_valid_order_fx_d → dws_trd_channel_net_sales_m → ads_mkt_core_metrics_m",
     "AS-07~10, AS-22, AS-29"),
    ("MK-03", "7d点击归因GMV", "海外运营中心", "张弛", "BI-01/BI-02",
     "Platform Attribution Logs + OMS Order → ods_mkt_attr_log_d + dwd_trd_valid_order_fx_d → dwd_mkt_click_attr_7d_d → dws_mkt_attr_channel_m → ads_mkt_core_metrics_m",
     "AS-11~14, AS-23, AS-30"),
    ("MK-04", "广告投资回报率 ROAS", "品牌营销中心", "魏征", "BI-01/BI-02",
     "dws_mkt_attr_channel_m + dws_mkt_site_spend_m → dws_mkt_efficiency_m → ads_mkt_core_metrics_m",
     "AS-21, AS-23, AS-31"),
    ("MK-05", "广告销售成本比 ACoS", "海外运营中心", "张弛", "BI-02",
     "dws_mkt_site_spend_m + dws_mkt_attr_channel_m → dws_mkt_efficiency_m → ads_mkt_core_metrics_m",
     "AS-21, AS-23, AS-31"),
    ("MK-06", "综合费销比 TACoS", "财务法务部", "董珊", "BI-01/BI-03",
     "dws_mkt_site_spend_m + dws_trd_channel_net_sales_m → dws_mkt_efficiency_m → ads_mkt_core_metrics_m",
     "AS-21, AS-22, AS-31"),
    ("MK-07", "广告点击率 CTR", "品牌营销中心", "魏征", "BI-02",
     "Platform Ads API → ods_mkt_ad_campaign_d → dwd_mkt_ad_spend_clean_d → dws_mkt_funnel_m → ads_mkt_core_metrics_m",
     "AS-01~03, AS-21, AS-32"),
    ("MK-08", "广告平均点击成本 CPC", "品牌营销中心", "魏征", "BI-02",
     "Platform Ads API → ods_mkt_ad_campaign_d → dwd_mkt_ad_spend_clean_d → dws_mkt_funnel_m → ads_mkt_core_metrics_m",
     "AS-01~03, AS-21, AS-32"),
    ("MK-09", "全渠道有效新客数", "海外运营中心", "张弛", "BI-01/BI-04",
     "OMS + CRM OneID → ods_crm_buyer_id_map + dwd_trd_valid_order_fx_d → dwd_crm_new_buyer_dedup_d → dws_crm_growth_m → ads_mkt_core_metrics_m",
     "AS-07, AS-15, AS-24, AS-33"),
    ("MK-10", "全渠道新客获客成本 CAC", "财务法务部", "董珊", "BI-01/BI-03/BI-04",
     "dws_mkt_site_spend_m + dwd_mkt_creator_fee_d + dws_crm_growth_m → dws_crm_cac_m → ads_mkt_core_metrics_m",
     "AS-04~06, AS-21, AS-24, AS-34"),
    ("MK-11", "新客成交额占比", "商品中心", "郑禾", "BI-01/BI-04",
     "dwd_crm_new_buyer_dedup_d + dws_trd_channel_net_sales_m → dws_crm_growth_m → ads_mkt_core_metrics_m",
     "AS-10, AS-15, AS-24, AS-35"),
    ("MK-12", "14d扩窗归因敏感度", "数据治理组", "林微", "BI-02",
     "Platform Attribution Logs + dwd_trd_valid_order_fx_d → dwd_mkt_click_attr_14d_d → dws_mkt_attr_channel_m → ads_mkt_core_metrics_m",
     "AS-11~14, AS-25, AS-36"),
]

# ============ 7. 真实计算引擎（全量重算，绝无硬编码） ============
valid_camps = [c for c in AD_CAMPAIGNS if c[4] == "正常投放"]
excl_camps = [c for c in AD_CAMPAIGNS if c[4] != "正常投放"]
valid_camp_ids = {c[0] for c in valid_camps}

camp_rows = []
for c in AD_CAMPAIGNS:
    cid, site, ad_type, curr, status, bill, promo, imp, clicks, note_txt = c
    net_orig = r2(Decimal(str(bill)) - Decimal(str(promo)))
    net_usd = float(to_usd_dec(net_orig, curr)) if status == "正常投放" else 0.0
    excl_usd = float(to_usd_dec(net_orig, curr)) if status != "正常投放" else 0.0
    promo_usd = float(to_usd_dec(promo, curr)) if status == "正常投放" else 0.0
    camp_rows.append(dict(
        cid=cid, site=site, ad_type=ad_type, curr=curr, status=status,
        bill=bill, promo=promo, net_orig=net_orig,
        net_usd=net_usd, excl_usd=excl_usd, promo_usd=promo_usd,
        imp=imp, clicks=clicks, note=note_txt,
    ))

valid_creators = [x for x in CREATOR_SEEDING if x[3] == "已履约验收"]
excl_creators = [x for x in CREATOR_SEEDING if x[3] != "已履约验收"]

creator_rows = []
for x in CREATOR_SEEDING:
    coop_id, site, kol, status, curr, fee_orig, sku, note_txt = x
    fee_usd = float(to_usd_dec(fee_orig, curr)) if status == "已履约验收" else 0.0
    excl_usd = float(to_usd_dec(fee_orig, curr)) if status != "已履约验收" else 0.0
    creator_rows.append(dict(
        coop_id=coop_id, site=site, kol=kol, status=status, curr=curr,
        fee_orig=fee_orig, fee_usd=fee_usd, excl_usd=excl_usd, sku=sku, note=note_txt,
    ))

order_rows = []
for o in ORDERS:
    oid, odate, site, curr, buyer_id, hist_n, sku, qty, amt_orig, status, camp_id, attr_type, attr_days, note_txt = o
    is_valid_order = status in ("已完成", "已退款")
    amt_usd = float(to_usd_dec(amt_orig, curr))
    amt_cny_orig = float(to_cny_orig_dec(amt_orig, curr))
    in_7d = (
        is_valid_order
        and attr_type == "点击归因"
        and attr_days != ""
        and 0 <= int(attr_days) <= 7
        and camp_id in valid_camp_ids
    )
    in_14d = (
        is_valid_order
        and attr_type == "点击归因"
        and attr_days != ""
        and 0 <= int(attr_days) <= 14
        and camp_id in valid_camp_ids
    )
    order_rows.append(dict(
        oid=oid, odate=odate, site=site, curr=curr, buyer_id=buyer_id, hist_n=hist_n,
        sku=sku, qty=qty, amt_orig=amt_orig, amt_usd=amt_usd, amt_cny_orig=amt_cny_orig,
        status=status, is_valid=is_valid_order, camp_id=camp_id, attr_type=attr_type,
        attr_days=attr_days, in_7d=in_7d, in_14d=in_14d, note=note_txt,
    ))

refund_rows = []
for rf in REFUNDS:
    ref_id, oid, orig_date, conf_date, site, curr, ref_orig, ref_status, ref_type, buyer_id, note_txt = rf
    is_confirmed = ref_status == "已确认退款" and conf_date.startswith(SAMPLE_MONTH)
    ref_usd = float(to_usd_dec(ref_orig, curr))
    refund_rows.append(dict(
        ref_id=ref_id, oid=oid, orig_date=orig_date, conf_date=conf_date or "待确认",
        site=site, curr=curr, ref_orig=ref_orig, ref_usd=ref_usd,
        ref_status=ref_status, is_confirmed=is_confirmed, ref_type=ref_type,
        buyer_id=buyer_id, note=note_txt,
    ))

# 汇总核验计算
net_ad_spend_usd = float(d_sum(r["net_usd"] for r in camp_rows if r["status"] == "正常投放"))
net_ad_spend_cny = float(usd_to_cny_dec(net_ad_spend_usd))
excl_test_spend_usd = float(d_sum(r["excl_usd"] for r in camp_rows if r["status"] != "正常投放"))
deducted_promo_usd = float(d_sum(r["promo_usd"] for r in camp_rows if r["status"] == "正常投放"))

total_imp = sum(r["imp"] for r in camp_rows if r["status"] == "正常投放")
total_clicks = sum(r["clicks"] for r in camp_rows if r["status"] == "正常投放")
excl_imp = sum(r["imp"] for r in camp_rows if r["status"] != "正常投放")
excl_clicks = sum(r["clicks"] for r in camp_rows if r["status"] != "正常投放")

valid_creator_fee_usd = float(d_sum(r["fee_usd"] for r in creator_rows if r["status"] == "已履约验收"))
excl_creator_fee_usd = float(d_sum(r["excl_usd"] for r in creator_rows if r["status"] != "已履约验收"))
total_acq_cost_usd = r2(Decimal(str(net_ad_spend_usd)) + Decimal(str(valid_creator_fee_usd)))
total_acq_cost_cny = float(usd_to_cny_dec(total_acq_cost_usd))

valid_orders = [r for r in order_rows if r["is_valid"]]
excl_orders = [r for r in order_rows if not r["is_valid"]]
gross_valid_gmv_usd = float(d_sum(r["amt_usd"] for r in valid_orders))
excl_order_gmv_usd = float(d_sum(r["amt_usd"] for r in excl_orders))

confirmed_refunds = [r for r in refund_rows if r["is_confirmed"]]
pending_refunds = [r for r in refund_rows if not r["is_confirmed"]]
confirmed_refund_usd = float(d_sum(r["ref_usd"] for r in confirmed_refunds))
pending_refund_usd = float(d_sum(r["ref_usd"] for r in pending_refunds))
cross_month_refund_usd = float(d_sum(r["ref_usd"] for r in confirmed_refunds if r["orig_date"] < "2025-10-01"))

channel_net_sales_usd = r2(Decimal(str(gross_valid_gmv_usd)) - Decimal(str(confirmed_refund_usd)))
channel_net_sales_cny = float(usd_to_cny_dec(channel_net_sales_usd))

attr_7d_orders = [r for r in valid_orders if r["in_7d"]]
attr_14d_orders = [r for r in valid_orders if r["in_14d"]]
attr_8_14d_orders = [r for r in valid_orders if r["in_14d"] and not r["in_7d"]]
view_attr_orders = [r for r in valid_orders if r["attr_type"] == "仅浏览归因"]
expired_attr_orders = [r for r in valid_orders if r["attr_type"] == "点击归因" and r["attr_days"] != "" and int(r["attr_days"]) > 14]

attr_7d_gmv_usd = float(d_sum(r["amt_usd"] for r in attr_7d_orders))
attr_7d_gmv_cny = float(usd_to_cny_dec(attr_7d_gmv_usd))
attr_14d_gmv_usd = float(d_sum(r["amt_usd"] for r in attr_14d_orders))
attr_8_14d_delta_usd = r2(Decimal(str(attr_14d_gmv_usd)) - Decimal(str(attr_7d_gmv_usd)))
view_attr_gmv_usd = float(d_sum(r["amt_usd"] for r in view_attr_orders))
expired_attr_gmv_usd = float(d_sum(r["amt_usd"] for r in expired_attr_orders))

# 效率指标
roas_7d = div2(attr_7d_gmv_usd, net_ad_spend_usd)
roas_14d = div2(attr_14d_gmv_usd, net_ad_spend_usd)
acos_7d_pct = pct2(net_ad_spend_usd, attr_7d_gmv_usd)
tacos_pct = pct2(net_ad_spend_usd, channel_net_sales_usd)
tacos_gross_naive_pct = pct2(net_ad_spend_usd, r2(Decimal(str(gross_valid_gmv_usd)) + Decimal(str(excl_order_gmv_usd))))
ctr_pct = pct2(total_clicks, total_imp)
cpc_usd = div2(net_ad_spend_usd, total_clicks)
cpc_cny = float(usd_to_cny_dec(cpc_usd))
attr_14d_uplift_pct = pct2(attr_8_14d_delta_usd, attr_7d_gmv_usd)

# 新客跨站去重计算
order_refund_map = {}
for rf in confirmed_refunds:
    order_refund_map[rf["oid"]] = r2(Decimal(str(order_refund_map.get(rf["oid"], 0.0))) + Decimal(str(rf["ref_usd"])))

buyer_stats = {}
for r in valid_orders:
    bid = r["buyer_id"]
    b = buyer_stats.setdefault(bid, dict(hist=r["hist_n"], gross=0.0, ref=0.0, orders=0, sites=set()))
    b["gross"] = r2(Decimal(str(b["gross"])) + Decimal(str(r["amt_usd"])))
    b["ref"] = r2(Decimal(str(b["ref"])) + Decimal(str(order_refund_map.get(r["oid"], 0.0))))
    b["orders"] += 1
    b["sites"].add(r["site"])

valid_new_buyers = {}
disqualified_full_refund_new = []
for bid, b in buyer_stats.items():
    b["net"] = r2(Decimal(str(b["gross"])) - Decimal(str(b["ref"])))
    if b["hist"] == 0:
        if b["net"] > 0:
            valid_new_buyers[bid] = b
        else:
            disqualified_full_refund_new.append(bid)

new_paying_customers = len(valid_new_buyers)
naive_new_order_rows = sum(1 for r in order_rows if r["hist_n"] == 0)  # 未去重、未剔除取消/测试/全额退款的首单行数
blended_cac_usd = div2(total_acq_cost_usd, new_paying_customers)
blended_cac_cny = float(usd_to_cny_dec(blended_cac_usd))
new_cust_net_sales_usd = float(d_sum(b["net"] for b in valid_new_buyers.values()))
new_cust_net_sales_cny = float(usd_to_cny_dec(new_cust_net_sales_usd))
new_cust_gmv_share_pct = pct2(new_cust_net_sales_usd, channel_net_sales_usd)

# 分站点汇总
site_stats = {}
for scode, (sname, scurr, sregion, snote) in SITES.items():
    scamps = [r for r in camp_rows if r["site"] == scode and r["status"] == "正常投放"]
    screat = [r for r in creator_rows if r["site"] == scode and r["status"] == "已履约验收"]
    sorders = [r for r in valid_orders if r["site"] == scode]
    srefs = [r for r in confirmed_refunds if r["site"] == scode]
    sp_usd = float(d_sum(r["net_usd"] for r in scamps))
    cr_usd = float(d_sum(r["fee_usd"] for r in screat))
    gr_usd = float(d_sum(r["amt_usd"] for r in sorders))
    rf_usd = float(d_sum(r["ref_usd"] for r in srefs))
    ns_usd = r2(Decimal(str(gr_usd)) - Decimal(str(rf_usd)))
    a7_usd = float(d_sum(r["amt_usd"] for r in sorders if r["in_7d"]))
    a14_usd = float(d_sum(r["amt_usd"] for r in sorders if r["in_14d"]))
    simp = sum(r["imp"] for r in scamps)
    sclk = sum(r["clicks"] for r in scamps)
    # 该站点有效新客（按站点首次有效净实付>0）
    site_new_buyers = len({
        r["buyer_id"] for r in sorders if r["buyer_id"] in valid_new_buyers
    })
    site_stats[scode] = dict(
        name=sname, curr=scurr, region=sregion,
        ad_spend_usd=sp_usd, ad_spend_cny=float(usd_to_cny_dec(sp_usd)),
        creator_fee_usd=cr_usd, gross_valid_gmv_usd=gr_usd,
        confirmed_refund_usd=rf_usd, net_sales_usd=ns_usd,
        net_sales_cny=float(usd_to_cny_dec(ns_usd)),
        attr_7d_usd=a7_usd, attr_14d_usd=a14_usd,
        uplift_14d_pct=pct2(r2(Decimal(str(a14_usd)) - Decimal(str(a7_usd))), a7_usd),
        roas_7d=div2(a7_usd, sp_usd), acos_7d_pct=pct2(sp_usd, a7_usd),
        tacos_pct=pct2(sp_usd, ns_usd),
        imp=simp, clicks=sclk, ctr_pct=pct2(sclk, simp), cpc_usd=div2(sp_usd, sclk),
        valid_orders_n=len(sorders), site_new_buyers=site_new_buyers,
    )

# 验证分站加总一致性
assert r2(sum(Decimal(str(v["ad_spend_usd"])) for v in site_stats.values())) == net_ad_spend_usd
assert r2(sum(Decimal(str(v["net_sales_usd"])) for v in site_stats.values())) == channel_net_sales_usd
assert r2(sum(Decimal(str(v["attr_7d_usd"])) for v in site_stats.values())) == attr_7d_gmv_usd
assert r2(sum(Decimal(str(v["attr_14d_usd"])) for v in site_stats.values())) == attr_14d_gmv_usd

# ============ 8. Excel 写入工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 9. 生成附件01 营销获客候选指标申报清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件01 · 棉朵BloomBaby 跨境营销获客候选指标申报清单（2025-11-01）")
r = note(ws, r + 1, "覆盖业务域：品牌营销中心、海外运营中心、财务法务部、商品中心与数据治理组联合提报的 15 项跨境营销获客候选指标（REQ-01~15）。")
r = note(ws, r, "覆盖站点：Amazon US / Amazon EU / Shopify 独立站 / TikTok Shop US / TikTok Shop UK / Mercado Libre MX。")
r = note(ws, r, "工作要求：请先依据附件02 GOV-01~08 及附件05数仓物理表完备性对15项申报执行准入筛选，再为立项指标裁定唯一 V1.0 口径。")

ws2 = wb.create_sheet("候选指标申报表")
req_rows = [
    [x[0], x[1], x[3], x[4], x[5], x[6], x[7], x[8], x[9], x[10]]
    for x in CANDIDATES
]
put_table(
    ws2, 1,
    ["申报ID", "候选指标名称", "申报部门", "所属数据域", "候选口径A(投放组)", "候选口径B(运营组)", "候选口径C(财务/治理组)", "业务决策绑定", "数仓物理表就绪", "重复/冲突提示"],
    req_rows,
    widths=[9, 20, 14, 13, 30, 30, 34, 22, 18, 22],
)
wb.save(os.path.join(ATT, "附件01_营销获客候选指标申报清单.xlsx"))

# ============ 10. 生成附件02 口径治理规则与汇率归因规范 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件02 · 跨境营销与获客指标治理规则、汇率及归因规范（V1.0 基线）")
r = note(ws, r + 1, "治理基准日：2025-11-01；样例验证基准月：2025-10 自然月（2025-10-01~2025-10-31，UTC+8）。")
r = note(ws, r, "币种基准：USD 主口径 + CNY 对照（USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41），不得擅自采用固定 EUR/USD 或未披露汇率。")

ws2 = wb.create_sheet("治理规则GOV")
put_table(ws2, 1, ["规则编号", "规则名称", "规则条款与执行边界", "适用范围"], GOV_RULES, widths=[10, 22, 92, 18])

ws3 = wb.create_sheet("汇率与站点口径")
fx_rows = [
    [k, v[0], v[1], FX_CNY[v[1]], f"ROUND(原币×{FX_CNY[v[1]]}÷7.10, 2)", v[2], v[3]]
    for k, v in SITES.items()
]
put_table(
    ws3, 1,
    ["站点编码", "平台站点", "原始账单币种", "对CNY基准汇率", "折USD公式", "区域", "历史差异与V1.0归因切换说明"],
    fx_rows,
    fmts={4: "0.00"},
    widths=[10, 18, 13, 14, 28, 16, 48],
)
wb.save(os.path.join(ATT, "附件02_口径治理规则与汇率归因规范.xlsx"))

# ============ 11. 生成附件03 多平台营销与订单样例数据2025-10 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = title(ws, 1, "附件03 · 2025-10 跨境多平台营销与订单原始样例数据（真实日志含噪）")
r = note(ws, r + 1, "本工作簿包含 4 张原始数据表：广告投放计划明细(18行)、达人合作投放明细(8行)、跨境订单与归因明细(58行)、退款确认明细(7行)。")
r = note(ws, r, "已知原始噪声与边界案例（须严格按 GOV-02~06 清洗）：①作废测试计划 AD-04/AD-16 与已解约达人 CR-04；②计划 AD-05/08/17 含平台赠送抵扣券；③订单含已取消/内部测试/刷单测评；④含仅浏览归因及 8~14d/>14d 点击归因；⑤含9月跨月原单10月确认退款、10月处理中未确认退款、首单全额退款及跨站同客户ID。")

ws2 = wb.create_sheet("广告投放计划明细")
put_table(
    ws2, 1,
    ["计划ID", "站点编码", "广告类型", "币种", "计划状态", "账单花费(原币)", "平台赠送抵扣券(原币)", "曝光量", "点击量", "备注"],
    AD_CAMPAIGNS,
    fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0", 9: "#,##0"},
    widths=[9, 10, 22, 8, 11, 15, 19, 11, 10, 28],
)

ws3 = wb.create_sheet("达人合作投放明细")
put_table(
    ws3, 1,
    ["合作ID", "站点编码", "达人ID", "合作状态", "币种", "固定坑位费(原币)", "主推SKU", "备注"],
    CREATOR_SEEDING,
    fmts={6: "#,##0.00"},
    widths=[9, 10, 16, 13, 8, 16, 11, 32],
)

ws4 = wb.create_sheet("跨境订单与归因明细")
put_table(
    ws4, 1,
    ["订单ID", "下单日期", "站点编码", "币种", "全局客户ID", "历史已成交订单数", "SKU编码", "件数", "实付金额(原币)", "订单状态", "关联计划ID", "归因类型", "点击至下单天数", "备注"],
    ORDERS,
    fmts={9: "#,##0.00"},
    widths=[10, 11, 10, 8, 12, 16, 10, 8, 14, 11, 12, 12, 14, 38],
)

ws5 = wb.create_sheet("退款确认明细")
put_table(
    ws5, 1,
    ["退款单ID", "关联订单ID", "原订单日期", "退款确认日期", "站点编码", "币种", "退款金额(原币)", "退款状态", "退款类型", "全局客户ID", "备注"],
    REFUNDS,
    fmts={7: "#,##0.00"},
    widths=[10, 11, 12, 13, 10, 8, 14, 12, 11, 12, 42],
)
wb.save(os.path.join(ATT, "附件03_多平台营销与订单样例数据2025-10.xlsx"))

# ============ 12. 生成附件04 历史口径冲突与下游看板清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "历史版本台账"
r = title(ws, 1, "附件04 · 历史口径冲突记录、版本演进与下游BI看板消费清单")
VER_ROWS = [
    ["V0.8", "2024-11-01", "已归档(停用)", "品牌投放看板初版：14d+1d浏览归因、含抵扣券且按站点原币统计，ROAS偏高无法与财务核对"],
    ["V0.9", "2025-05-01", "并存冲突中", "财务与站点运营双轨口径：财务用CNY按确认退款扣净额，运营用7d点击+店铺首单，口径持续打架"],
    ["V1.0", "2025-11-01", "本次统一发布目标", "全渠道跨境营销获客唯一基线：USD主口径+CNY对照、7d点击主口径+14d敏度、跨站新客去重、净销售额分母"],
]
put_table(ws, 3, ["版本号", "发布日期", "版本状态", "口径特征与历史遗留问题"], VER_ROWS, widths=[10, 13, 18, 86])

ws2 = wb.create_sheet("历史冲突记录")
c_rows = [[x[0], x[1], x[2], x[3], x[4], "待本次治理裁定并锁入V1.0"] for x in CONFLICTS]
put_table(ws2, 1, ["冲突编号", "冲突主题", "涉及指标", "历史分歧表现", "对应GOV规则", "治理动作"], c_rows, widths=[10, 26, 16, 62, 14, 24])

ws3 = wb.create_sheet("下游BI看板清单")
bi_rows = [
    ["BI-01", "品牌增长驾驶舱", "管理层/品牌营销中心", "MK-01, MK-02, MK-03, MK-04, MK-06, MK-09, MK-10, MK-11", "高（黑五前完成统一改造）"],
    ["BI-02", "跨平台投放ROI看板", "投放组/站点运营", "MK-01, MK-03, MK-04, MK-05, MK-07, MK-08, MK-12", "高（切换7d主口径+14d扩窗面板）"],
    ["BI-03", "海外财务经营月报", "财务法务部", "MK-01, MK-02, MK-06, MK-10（输出USD+7.10折CNY双栏）", "高（严格对接净销售额与达人费）"],
    ["BI-04", "站点新客留存看板", "海外运营/CRM/商品中心", "MK-09, MK-10, MK-11", "中（接入global_buyer_id跨站去重）"],
]
put_table(ws3, 1, ["看板编号", "看板名称", "主要使用部门", "消费指标编号", "改造优先级"], bi_rows, widths=[10, 22, 22, 54, 28])
wb.save(os.path.join(ATT, "附件04_历史口径冲突与下游看板清单.xlsx"))

# ============ 13. 生成附件05 数仓血缘映射与验收标准 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单与规则基线"
r = title(ws, 1, "附件05 · 跨境营销获客指标口径定义任务单、核心公式阈值与验收标准")
CHARTER = [
    ("任务背景", "棉朵BloomBaby 海外业务高速增长，现需在 2025-11-01（黑五大促备战前）统一 Amazon US/EU、Shopify 独立站、TikTok Shop US/UK、Mercado Libre MX 六大跨平台营销与获客指标口径。"),
    ("汇率与主口径", "主口径统一 USD，CNY 对照锚点：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41（TikTok Shop UK 跨境店账单直接按 USD 计价）。逐笔折算=ROUND(原币×对CNY汇率÷7.10, 2)；汇总CNY对照=ROUND(汇总USD×7.10, 2)。"),
    ("时间窗与退款", "样例核验基准月：2025-10 自然月（UTC+8）。订单按支付成功日归属；退款按「退款确认完成日」扣减全渠道净销售额（跨月原单于10月确认亦扣减，「退款处理中」不扣减）。"),
    ("归因窗口基线", "主口径（MK-03/04/05）统一「7d点击归因（0~7天）」，剔除「仅浏览归因」及「>7天」转化；MK-12 核算「14d扩窗归因敏感度」=(14d点击GMV-7d点击GMV)÷7d点击GMV×100%。"),
    ("清洗与去重阈值", "剔除作废测试广告计划、扣除平台赠送抵扣券、剔除已解约达人合作、剔除已取消/内部测试/刷单测评订单；有效新客按 global_buyer_id 跨6站去重，须满足「历史已成交=0 且 当月净实付>0」（首单全额退款剔除）。"),
    ("关键公式清单", "ROAS=7d归因GMV÷净广告花费；ACoS=净广告花费÷7d归因GMV×100%；TACoS=净广告花费÷全渠道净销售额×100%；CTR=有效点击÷有效曝光×100%；CPC=净广告花费÷有效点击；新客CAC=(净广告花费+有效达人固定坑位费)÷去重有效新客数；新客占比=有效新客净成交额÷全渠道净销售额×100%。"),
]
rr = 3
for k, v in CHARTER:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("数仓资产与血缘映射")
DW_ASSETS = [
    ["AS-01", "Ads API", "ods_mkt_ad_campaign_d", "dwd_mkt_ad_spend_clean_d", "dws_mkt_site_spend_m", "正常投放标识/账单花费/抵扣券/曝光/点击", "已上线", "MK-01,04,05,06,07,08,10"],
    ["AS-02", "Meta/Google API", "ods_mkt_shop_ads_d", "dwd_mkt_ad_spend_clean_d", "dws_mkt_site_spend_m", "Shopify站外Meta与Google花费/抵扣券/点击", "已上线", "MK-01,04,05,06,07,08,10"],
    ["AS-03", "TT/Mercado Ads", "ods_mkt_tt_ml_ads_d", "dwd_mkt_ad_spend_clean_d", "dws_mkt_site_spend_m", "TT US/UK(USD)与ML MX(MXN)投放消耗", "已上线", "MK-01,04,05,06,07,08,10"],
    ["AS-04~06", "达人合作台账", "ods_mkt_creator_coop_d", "dwd_mkt_creator_fee_d", "dws_crm_cac_m", "合作状态(已履约/解约)/固定坑位费/USD折算", "已上线", "MK-10"],
    ["AS-07~10", "OMS订单与退款", "ods_trd_order_d / refund_d", "dwd_trd_valid_order_fx_d", "dws_trd_channel_net_sales_m", "订单状态/退款确认日/退款状态/多币种折USD", "已上线", "MK-02,03,06,09,11,12"],
    ["AS-11~14", "归因回传日志", "ods_mkt_attr_log_d", "dwd_mkt_click_attr_7d_d / 14d_d", "dws_mkt_attr_channel_m", "归因类型(点击/浏览)/点击至下单间隔天数", "已上线", "MK-03,04,05,12"],
    ["AS-15", "CRM OneID主数据", "ods_crm_buyer_id_map", "dwd_crm_new_buyer_dedup_d", "dws_crm_growth_m", "global_buyer_id跨6站映射与历史首单标记", "已上线", "MK-09,10,11"],
    ["AS-21~36", "指标数据集市ADS", "dws_mkt_* / dws_crm_*", "ads_mkt_core_metrics_m", "BI-01~04看板模型", "V1.0 12项正式指标汇总快照(USD+CNY双栏)", "已上线", "MK-01~MK-12"],
    ["AS-GAP01", "品牌搜索声量表", "（缺失）", "（缺失）", "（未建表）", "缺Amazon Brand Analytics与Google Trends自然搜索物理表", "未采集上线", "REQ-15(退回补数仓)"],
]
put_table(ws2, 1, ["资产编号", "源系统", "ODS表", "DWD表", "DWS/ADS层", "关键物理字段支撑", "状态", "支撑指标"], DW_ASSETS,
          widths=[11, 15, 24, 28, 26, 46, 12, 22])

ws3 = wb.create_sheet("责任部门与Owner映射")
owner_rows = [[x[0], x[1], x[2], x[3], x[4], x[6]] for x in LINEAGE]
put_table(ws3, 1, ["指标编号", "指标名称", "责任部门", "指标Owner", "消费看板", "关联资产编号"], owner_rows,
          widths=[10, 22, 15, 11, 20, 22])

ws4 = wb.create_sheet("验收标准AC")
AC_ROWS = [
    ["AC-01", "候选受理筛选完整", "15项候选申报全部给出受理状态与依据：12项正式立项（MK-01~12），REQ-13驳回、REQ-14合并归档、REQ-15退回补数仓（引用AS-GAP01）。"],
    ["AC-02", "V1.0口径与GOV规则合规", "12项指标全部明确公式、显式分子分母、剔除边界、GOV规则编号与V1.0生效日，无多口径并存。"],
    ["AC-03", "多币种折算精准一致", "严格按USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41逐笔ROUND折USD并输出CNY对照；TikTok UK按USD直算。"],
    ["AC-04", "归因窗口与敏感度量化", "7d点击归因（0~7d）剔除仅浏览与>7d单并关联订单剔除取消/测评单；单列14d扩窗敏感度MK-12。"],
    ["AC-05", "清洗边界与跨站新客去重", "剔除作废计划/抵扣券/解约达人/取消测试测评单/处理中退款；扣减跨月确认退款；按global_buyer_id跨站去重且剔除首单全额退款。"],
    ["AC-06", "6项历史冲突裁定完整", "C-01~06逐项裁定，引用GOV规则并给出样例定量影响对比。"],
    ["AC-07", "样例数据逐笔可复算", "12项指标主口径USD、比率与CNY对照及分6站点拆解均可由附件03四表100%独立重算。"],
    ["AC-08", "血缘映射与交付完整", "交付物6个sheet齐全，完整链路 源系统→ODS→DWD→DWS→ADS/BI 及Owner映射可追溯。"],
]
put_table(ws4, 1, ["验收编号", "验收项", "验收标准"], AC_ROWS, widths=[10, 24, 92])
wb.save(os.path.join(ATT, "附件05_数仓血缘映射与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 14. 生成交付物《跨境营销获客指标字典与血缘映射表.xlsx》 ============
wb = openpyxl.Workbook()

# Sheet 1: 候选受理与合规筛选
ws = wb.active
ws.title = "候选受理与合规筛选"
r = title(ws, 1, "跨境营销获客候选指标受理筛选与GOV合规判定（15项申报→12项立项+3项筛除）")
r = note(ws, r + 1, "依据附件01候选申报清单、附件02 GOV-01~08 治理规则与附件05数仓物理表完备性进行准入判定。")
s1_rows = [[x[0], x[1], x[3], x[4], x[11], x[2], x[12], x[13]] for x in CANDIDATES]
put_table(ws, 3, ["申报ID", "候选指标名称", "申报部门", "数据域", "受理判定", "映射正式编号", "引用规则", "筛选与采纳依据"],
          s1_rows, widths=[9, 22, 14, 13, 15, 13, 14, 62])

# Sheet 2: V1.0指标口径定义表
ws = wb.create_sheet("V1.0指标口径定义表")
r = title(ws, 1, "棉朵BloomBaby 跨境营销获客指标口径定义表（V1.0，2025-11-01生效）")
r = note(ws, r + 1, "主口径=USD（精确至0.01）；比率/百分比保留2位小数且显式分母；CNY对照按 ROUND(USD×7.10, 2)。")
DEF_ROWS = [
    ["MK-01", "净广告花费", "Net_Ad_Spend_USD", "广告投放域", "Σ ROUND((账单花费-平台抵扣券)×对CNY汇率÷7.10, 2)", "有效计划净现金消耗(USD)", "—（绝对值）", "剔除作废测试(AD-04/16)及赠送券", "GOV-03/05", f"${net_ad_spend_usd:,.2f}", f"¥{net_ad_spend_cny:,.2f}", "V1.0", "2025-11-01"],
    ["MK-02", "全渠道净销售额", "Channel_Net_Sales_USD", "交易订单域", "Σ有效成交实付USD - Σ当月已确认退款USD", "有效成交额-已确认退款", "—（绝对值）", "剔除取消/测试/测评及处理中退款；含跨月确认退款", "GOV-02/03/05", f"${channel_net_sales_usd:,.2f}", f"¥{channel_net_sales_cny:,.2f}", "V1.0", "2025-11-01"],
    ["MK-03", "7d点击归因GMV", "Attr_7d_GMV_USD", "归因交易域", "Σ(点击归因且0≤天≤7且有效状态)订单实付USD", "7d点击归因有效成交额", "—（绝对值）", "剔除仅浏览归因、>7d长尾及取消/测试/测评单", "GOV-03/04/05", f"${attr_7d_gmv_usd:,.2f}", f"¥{attr_7d_gmv_cny:,.2f}", "V1.0", "2025-11-01"],
    ["MK-04", "广告投资回报率 ROAS", "ROAS_7d", "营销效率域", "MK-03 ÷ MK-01", "7d点击归因GMV(USD)", "净广告花费(USD)", "分子分母均排除无效测试与抵扣券", "GOV-01/04", f"{roas_7d:.2f}", "—（倍数）", "V1.0", "2025-11-01"],
    ["MK-05", "广告销售成本比 ACoS", "ACoS_7d", "营销效率域", "MK-01 ÷ MK-03 × 100%", "净广告花费(USD)", "7d点击归因GMV(USD)", "不含达人固定坑位费", "GOV-01/04/05", f"{acos_7d_pct:.2f}%", "—（比率）", "V1.0", "2025-11-01"],
    ["MK-06", "综合费销比 TACoS", "TACoS", "经营综合域", "MK-01 ÷ MK-02 × 100%", "净广告花费(USD)", "全渠道净销售额(USD)", "分母必须扣减当月已确认退款", "GOV-01/02", f"{tacos_pct:.2f}%", "—（比率）", "V1.0", "2025-11-01"],
    ["MK-07", "广告点击率 CTR", "Ad_CTR", "流量投放域", "Σ有效点击量 ÷ Σ有效曝光量 × 100%", "有效计划点击量", "有效计划曝光量", "剔除作废测试计划曝光点击", "GOV-01/05", f"{ctr_pct:.2f}%", "—（比率）", "V1.0", "2025-11-01"],
    ["MK-08", "广告平均点击成本 CPC", "Ad_CPC_USD", "流量投放域", "MK-01 ÷ Σ有效点击量", "净广告花费(USD)", "有效计划点击量", "分母不含作废计划点击", "GOV-01/03/05", f"${cpc_usd:.2f}", f"¥{cpc_cny:,.2f}", "V1.0", "2025-11-01"],
    ["MK-09", "全渠道有效新客数", "New_Paying_Customers", "客户增长域", "COUNT(DISTINCT global_buyer_id | 历史=0且净实付>0)", "去重有效新客人数", "—（计数）", "跨6站去重；剔除首单全额退款及取消/测试/测评", "GOV-05/06", f"{new_paying_customers} 人", "—（人数）", "V1.0", "2025-11-01"],
    ["MK-10", "全渠道新客获客成本 CAC", "Blended_CAC_USD", "客户增长域", "(MK-01 + 有效达人固定坑位费) ÷ MK-09", "净广告费+有效达人坑位费(USD)", "全渠道有效新客数(人)", "剔除已解约达人合作CR-04", "GOV-01/05/06", f"${blended_cac_usd:.2f}", f"¥{blended_cac_cny:,.2f}", "V1.0", "2025-11-01"],
    ["MK-11", "新客成交额占比", "New_Cust_GMV_Share", "客户增长域", "Σ有效新客净成交额USD ÷ MK-02 × 100%", "有效新客当月净成交额(USD)", "全渠道净销售额(USD)", "分子分母均采用扣退款净口径", "GOV-01/02/06", f"{new_cust_gmv_share_pct:.2f}%", "—（比率）", "V1.0", "2025-11-01"],
    ["MK-12", "14d扩窗归因敏感度", "Attr_14d_Uplift_Pct", "归因治理域", "(14d点击GMV - MK-03) ÷ MK-03 × 100%", "8~14d点击归因增量GMV(USD)", "7d点击归因GMV(USD)", "独立观测8~14d长周期转换增幅，不并入主口径", "GOV-01/04", f"{attr_14d_uplift_pct:.2f}%", "—（比率）", "V1.0", "2025-11-01"],
]
put_table(ws, 3, ["指标编号", "指标名称", "英文标识", "数据域", "V1.0唯一计算公式", "分子口径", "分母口径", "边界与剔除规则", "GOV规则", "2025-10样例主口径", "CNY对照值", "版本", "生效日"],
          DEF_ROWS, widths=[9, 19, 21, 13, 36, 24, 22, 34, 13, 15, 14, 7, 11])

# Sheet 3: 历史冲突裁定记录
ws = wb.create_sheet("历史冲突裁定记录")
r = title(ws, 1, "历史口径冲突裁定与样例量化影响（C-01~C-06）")
QUANT_IMPACT = {
    "C-01": f"按2025-10锚点折算，净广告花费=${net_ad_spend_usd:,.2f}(¥{net_ad_spend_cny:,.2f})、全渠道净销售额=${channel_net_sales_usd:,.2f}(¥{channel_net_sales_cny:,.2f})，消除固定欧元/月末比索汇率差。",
    "C-02": f"剔除仅浏览归因(${view_attr_gmv_usd:,.2f})、8~14d扩窗(${attr_8_14d_delta_usd:,.2f})及>14d(${expired_attr_gmv_usd:,.2f})后，主口径7d归因=${attr_7d_gmv_usd:,.2f}，ROAS由14d下的{roas_14d:.2f}修正为{roas_7d:.2f}。",
    "C-03": f"扣减当月已确认退款(${confirmed_refund_usd:,.2f}，含跨月RF-06 ${cross_month_refund_usd:,.2f}，不扣处理中RF-07 ${pending_refund_usd:,.2f})并剔除无效单(${excl_order_gmv_usd:,.2f})，TACoS由毛口径{tacos_gross_naive_pct:.2f}%修正为{tacos_pct:.2f}%。",
    "C-04": f"未清洗/未去重首单行计{naive_new_order_rows}行；剔除取消/测试/测评、首单全额退款({','.join(disqualified_full_refund_new)})及跨站/同月复购去重(BUY-008/037)后，有效新客={new_paying_customers}人。",
    "C-05": f"剔除作废测试计划(${excl_test_spend_usd:,.2f})与抵扣券(${deducted_promo_usd:,.2f})得净广告花费=${net_ad_spend_usd:,.2f}；剔除解约达人(${excl_creator_fee_usd:,.2f})得有效达人费=${valid_creator_fee_usd:,.2f}，合计拉新成本=${total_acq_cost_usd:,.2f}。",
    "C-06": f"剔除已取消/内部测试/刷单测评无效单合计${excl_order_gmv_usd:,.2f}；保留有效7d归因内含售后全额退款原单ORD-1012(${order_rows[11]['amt_usd']:,.2f})，确保平台归因可对账。",
}
conf_rows = [[x[0], x[1], x[2], x[3], x[4], x[5], QUANT_IMPACT[x[0]]] for x in CONFLICTS]
put_table(ws, 3, ["冲突编号", "冲突主题", "涉及指标", "历史分歧", "依据规则", "V1.0最终裁定", "2025-10样例量化影响"],
          conf_rows, widths=[10, 24, 16, 40, 12, 46, 52])

# Sheet 4: 2025-10样例逐笔复算与分站汇总
ws = wb.create_sheet("2025-10样例复算与分站汇总")
r = title(ws, 1, "2025-10 样例数据分站点汇总与逐项指标复算验证")
r = note(ws, r + 1, "第一部分：6站点核心指标汇总（USD主口径+CNY对照）；第二部分：12项指标全量复算过程；第三部分：清洗剔除边界明细。")

site_hdr = ["站点编码", "平台站点", "原始币种", "净广告花费USD", "净广告花费CNY", "有效达人费USD", "有效毛GMV(USD)", "已确认退款USD", "全渠道净销售额USD", "7d点击归因GMV", "14d点击归因GMV", "14d敏感度", "ROAS(7d)", "ACoS(7d)", "TACoS", "站点有效新客"]
site_tbl = []
for sc in ["AMZ-US", "AMZ-EU", "SHOP-US", "TT-US", "TT-UK", "ML-MX"]:
    v = site_stats[sc]
    site_tbl.append([sc, v["name"], v["curr"], v["ad_spend_usd"], v["ad_spend_cny"], v["creator_fee_usd"],
                     v["gross_valid_gmv_usd"], v["confirmed_refund_usd"], v["net_sales_usd"],
                     v["attr_7d_usd"], v["attr_14d_usd"], f"{v['uplift_14d_pct']:.2f}%",
                     v["roas_7d"], f"{v['acos_7d_pct']:.2f}%", f"{v['tacos_pct']:.2f}%", v["site_new_buyers"]])
site_tbl.append(["合计(全渠道去重)", "全6站", "USD(主)", net_ad_spend_usd, net_ad_spend_cny, valid_creator_fee_usd,
                 gross_valid_gmv_usd, confirmed_refund_usd, channel_net_sales_usd,
                 attr_7d_gmv_usd, attr_14d_gmv_usd, f"{attr_14d_uplift_pct:.2f}%",
                 roas_7d, f"{acos_7d_pct:.2f}%", f"{tacos_pct:.2f}%", f"{new_paying_customers}(去重)"])
end_r = put_table(ws, 3, site_hdr, site_tbl,
                  fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 13: "0.00"},
                  widths=[15, 16, 10, 14, 14, 13, 14, 13, 15, 14, 14, 11, 10, 10, 10, 14])

rr = end_r + 2
ws.cell(row=rr, column=1, value="第二部分：12项指标全量复算过程").font = SECT_FONT
recalc_rows = [
    ["MK-01 净广告花费", f"{len(valid_camps)}个正常计划净额折USD累加（剔除AD-04/16测试${excl_test_spend_usd:,.2f}，扣抵扣券${deducted_promo_usd:,.2f}）", f"${net_ad_spend_usd:,.2f}", f"¥{net_ad_spend_cny:,.2f}"],
    ["MK-02 全渠道净销售额", f"{len(valid_orders)}笔有效订单毛额${gross_valid_gmv_usd:,.2f} - {len(confirmed_refunds)}笔已确认退款${confirmed_refund_usd:,.2f}（含跨月RF-06 ${cross_month_refund_usd:,.2f}，未扣处理中RF-07 ${pending_refund_usd:,.2f}）", f"${channel_net_sales_usd:,.2f}", f"¥{channel_net_sales_cny:,.2f}"],
    ["MK-03 7d点击归因GMV", f"{len(attr_7d_orders)}笔0~7d点击归因有效单实付累加（剔除仅浏览${view_attr_gmv_usd:,.2f}、8~14d ${attr_8_14d_delta_usd:,.2f}、>14d ${expired_attr_gmv_usd:,.2f}）", f"${attr_7d_gmv_usd:,.2f}", f"¥{attr_7d_gmv_cny:,.2f}"],
    ["MK-04 ROAS(7d)", f"{attr_7d_gmv_usd:.2f} ÷ {net_ad_spend_usd:.2f}", f"{roas_7d:.2f}", "—"],
    ["MK-05 ACoS(7d)", f"{net_ad_spend_usd:.2f} ÷ {attr_7d_gmv_usd:.2f} × 100%", f"{acos_7d_pct:.2f}%", "—"],
    ["MK-06 TACoS", f"{net_ad_spend_usd:.2f} ÷ {channel_net_sales_usd:.2f} × 100%", f"{tacos_pct:.2f}%", "—"],
    ["MK-07 广告点击率 CTR", f"有效点击 {total_clicks:,} ÷ 有效曝光 {total_imp:,} × 100%", f"{ctr_pct:.2f}%", "—"],
    ["MK-08 广告平均点击成本 CPC", f"{net_ad_spend_usd:.2f} ÷ {total_clicks:,}", f"${cpc_usd:.2f}", f"¥{cpc_cny:,.2f}"],
    ["MK-09 全渠道有效新客数", f"跨6站去重且净实付>0（剔除取消/测试/测评、首单全额退款{','.join(disqualified_full_refund_new)}及BUY-008/037重复计数）", f"{new_paying_customers} 人", "—"],
    ["MK-10 全渠道新客 CAC", f"({net_ad_spend_usd:.2f} + 有效达人坑位费{valid_creator_fee_usd:.2f} = {total_acq_cost_usd:.2f}) ÷ {new_paying_customers}", f"${blended_cac_usd:.2f}", f"¥{blended_cac_cny:,.2f}"],
    ["MK-11 新客成交额占比", f"有效新客净成交额${new_cust_net_sales_usd:,.2f} ÷ 全渠道净销售额${channel_net_sales_usd:,.2f} × 100%", f"{new_cust_gmv_share_pct:.2f}%", "—"],
    ["MK-12 14d扩窗归因敏感度", f"(14d归因${attr_14d_gmv_usd:,.2f} - 7d归因${attr_7d_gmv_usd:,.2f} = ${attr_8_14d_delta_usd:,.2f}) ÷ ${attr_7d_gmv_usd:,.2f} × 100%", f"{attr_14d_uplift_pct:.2f}%", "—"],
]
end_r2 = put_table(ws, rr + 1, ["指标", "分子/分母复算表达式", "主口径结果(USD/比率)", "CNY对照值"], recalc_rows, widths=[24, 86, 20, 16])

rr2 = end_r2 + 2
ws.cell(row=rr2, column=1, value="第三部分：异常剔除与边界核验清单").font = SECT_FONT
boundary_rows = [
    ["作废测试广告计划", "AD-04(AMZ-US), AD-16(TT-UK)", f"${excl_test_spend_usd:,.2f}（曝光{excl_imp:,}/点击{excl_clicks}）", "按GOV-05从MK-01/07/08全剔除"],
    ["平台赠送广告抵扣券", "AD-05(25EUR), AD-08(25USD), AD-17(355MXN)", f"${deducted_promo_usd:,.2f}", "按GOV-05从账单花费中扣除"],
    ["已解约达人合作", "CR-04(TT-US KOL-US-Cancel)", f"${excl_creator_fee_usd:,.2f}", "按GOV-05从MK-10达人费剔除"],
    ["无效订单状态", f"取消2笔(ORD-1010/1035)、测试2笔(1013/1045)、测评2笔(1023/1058)", f"${excl_order_gmv_usd:,.2f}（共{len(excl_orders)}笔）", "按GOV-05从MK-02/03/09/11全剔除"],
    ["仅浏览归因订单", "ORD-1011(AMZ-US), ORD-1030(SHOP-US), ORD-1042(TT-US)", f"${view_attr_gmv_usd:,.2f}（共{len(view_attr_orders)}笔）", "按GOV-04仅计MK-02，剔除MK-03/12"],
    ["8~14d扩窗点击订单", "ORD-1007(11d), 1019(10d), 1028(12d), 1029(9d), 1049(13d)", f"${attr_8_14d_delta_usd:,.2f}（共{len(attr_8_14d_orders)}笔）", "按GOV-04剔除MK-03，单列MK-12增量"],
    ["超14d点击订单", "ORD-1032(SHOP-US 18天)", f"${expired_attr_gmv_usd:,.2f}（共{len(expired_attr_orders)}笔）", "按GOV-04仅计MK-02自然大盘"],
    ["跨月确认/处理中退款", "跨月扣减RF-06(9月单10月确认)；处理中不扣RF-07", f"跨月已扣${cross_month_refund_usd:,.2f} / 未扣${pending_refund_usd:,.2f}", "按GOV-02按退款确认日归属"],
    ["新客全额退款与跨站去重", "BUY-020全额退款剔除；BUY-008跨站+BUY-037同月各去重1次", f"原始{naive_new_order_rows}行→有效{new_paying_customers}人", "按GOV-06跨6站去重且净实付>0"],
]
put_table(ws, rr2 + 1, ["边界类别", "涉及记录ID", "量化金额/数量", "治理处置依据"], boundary_rows, widths=[22, 46, 28, 34])

# Sheet 5: 数仓血缘与责任矩阵
ws = wb.create_sheet("数仓血缘与责任矩阵")
r = title(ws, 1, "指标端到端数仓血缘、责任部门与消费看板映射（V1.0）")
lin_rows = [[x[0], x[1], x[2], x[3], x[4], x[5], x[6]] for x in LINEAGE]
lin_rows.append(["REQ-15(暂缓)", "自然搜索品牌声量ROI", "品牌营销中心", "魏征", "暂未接入", "缺源表(AS-GAP01未上线) → 待数仓补采集", "AS-GAP01(缺失)"])
put_table(ws, 3, ["指标编号", "指标名称", "责任部门", "指标Owner", "消费BI看板", "端到端数据血缘链(源系统→ODS→DWD→DWS→ADS)", "物理资产编号"],
          lin_rows, widths=[13, 22, 15, 11, 20, 74, 22])

# Sheet 6: 核心指标汇总卡片
ws = wb.create_sheet("核心指标汇总卡片")
r = title(ws, 1, "棉朵BloomBaby 2025-10 跨境营销获客核心指标汇总卡片（V1.0）")
SUM_CARD = [
    ["候选指标受理筛选", f"申报{len(CANDIDATES)}项 → 正式立项{sum(1 for x in CANDIDATES if x[11]=='正式立项')}项 / 驳回1 / 合并1 / 退回补数仓1", "GOV-01/04/07/08"],
    ["历史冲突裁定", f"共{len(CONFLICTS)}项（C-01~C-06全部裁定完成）", "GOV-01~06"],
    ["有效广告计划 / 达人合作", f"广告{len(valid_camps)}个正常(剔除{len(excl_camps)}测试) / 达人{len(valid_creators)}个验收(剔除{len(excl_creators)}解约)", "GOV-05"],
    ["有效订单 / 已确认退款", f"订单{len(valid_orders)}笔有效(剔除{len(excl_orders)}无效) / 退款{len(confirmed_refunds)}笔确认(未扣{len(pending_refunds)}处理中)", "GOV-02/05"],
    ["MK-01 净广告花费", f"${net_ad_spend_usd:,.2f}（CNY对照 ¥{net_ad_spend_cny:,.2f}）", "USD主口径，汇率7.10/7.80/0.41"],
    ["有效达人固定坑位费", f"${valid_creator_fee_usd:,.2f}（CNY对照 ¥{float(usd_to_cny_dec(valid_creator_fee_usd)):,.2f}）", "单列计入MK-10分子"],
    ["MK-02 全渠道净销售额", f"${channel_net_sales_usd:,.2f}（CNY对照 ¥{channel_net_sales_cny:,.2f}）", f"毛有效${gross_valid_gmv_usd:,.2f}-确认退款${confirmed_refund_usd:,.2f}"],
    ["MK-03 7d点击归因GMV", f"${attr_7d_gmv_usd:,.2f}（CNY对照 ¥{attr_7d_gmv_cny:,.2f}）", f"{len(attr_7d_orders)}笔0~7d点击有效单"],
    ["14d点击归因GMV对照", f"${attr_14d_gmv_usd:,.2f}（8~14d增量 ${attr_8_14d_delta_usd:,.2f}）", f"{len(attr_14d_orders)}笔0~14d点击有效单"],
    ["MK-04 ROAS(7d)", f"{roas_7d:.2f}", f"7d归因${attr_7d_gmv_usd:,.2f}÷净花费${net_ad_spend_usd:,.2f}"],
    ["MK-05 ACoS(7d)", f"{acos_7d_pct:.2f}%", f"分母=MK-03 7d点击归因GMV(${attr_7d_gmv_usd:,.2f})"],
    ["MK-06 TACoS", f"{tacos_pct:.2f}%", f"分母=MK-02 全渠道净销售额(${channel_net_sales_usd:,.2f})"],
    ["MK-07 广告点击率 CTR", f"{ctr_pct:.2f}%", f"有效点击{total_clicks:,}÷有效曝光{total_imp:,}"],
    ["MK-08 广告平均点击成本 CPC", f"${cpc_usd:.2f}（CNY对照 ¥{cpc_cny:,.2f}）", f"分母=有效点击{total_clicks:,}"],
    ["MK-09 全渠道有效新客数", f"{new_paying_customers} 人", "跨6站global_buyer_id去重且净实付>0"],
    ["MK-10 全渠道新客 CAC", f"${blended_cac_usd:.2f}（CNY对照 ¥{blended_cac_cny:,.2f}）", f"总拉新投入${total_acq_cost_usd:,.2f}÷{new_paying_customers}人"],
    ["MK-11 新客成交额占比", f"{new_cust_gmv_share_pct:.2f}%", f"新客净额${new_cust_net_sales_usd:,.2f}÷净销售额${channel_net_sales_usd:,.2f}"],
    ["MK-12 14d扩窗归因敏感度", f"{attr_14d_uplift_pct:.2f}%", f"8~14d增量${attr_8_14d_delta_usd:,.2f}÷7d归因${attr_7d_gmv_usd:,.2f}"],
]
put_table(ws, 3, ["指标/事项", "核心结果", "口径与分母说明"], SUM_CARD, widths=[26, 48, 46])

wb.save(os.path.join(DEL, "跨境营销获客指标字典与血缘映射表.xlsx"))
print("deliverable written:", sorted(os.listdir(DEL)))

# ============ 15. 输出 stats.json ============
stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby",
        domain="跨境多平台营销与获客指标口径统一",
        asof=ASOF_DATE,
        sample_month=SAMPLE_MONTH,
        currency_primary="USD",
        fx_cny=FX_CNY,
        sites=list(SITES.keys()),
    ),
    intake=dict(
        total_requests=len(CANDIDATES),
        accepted=sum(1 for x in CANDIDATES if x[11] == "正式立项"),
        rejected=sum(1 for x in CANDIDATES if x[11] == "不予受理-驳回"),
        merged=sum(1 for x in CANDIDATES if x[11] == "合并归档"),
        deferred=sum(1 for x in CANDIDATES if x[11] == "退回补数仓"),
        rejected_ids=[x[0] for x in CANDIDATES if x[11] != "正式立项"],
    ),
    conflicts=dict(n=len(CONFLICTS), ids=[x[0] for x in CONFLICTS]),
    raw_counts=dict(
        campaigns_total=len(AD_CAMPAIGNS),
        campaigns_valid=len(valid_camps),
        campaigns_excluded=len(excl_camps),
        creators_total=len(CREATOR_SEEDING),
        creators_valid=len(valid_creators),
        creators_excluded=len(excl_creators),
        orders_total=len(ORDERS),
        orders_valid=len(valid_orders),
        orders_excluded=len(excl_orders),
        refunds_total=len(REFUNDS),
        refunds_confirmed=len(confirmed_refunds),
        refunds_pending=len(pending_refunds),
    ),
    metrics=dict(
        mk01_net_ad_spend_usd=net_ad_spend_usd,
        mk01_net_ad_spend_cny=net_ad_spend_cny,
        valid_creator_fee_usd=valid_creator_fee_usd,
        total_acq_cost_usd=total_acq_cost_usd,
        total_acq_cost_cny=total_acq_cost_cny,
        gross_valid_gmv_usd=gross_valid_gmv_usd,
        confirmed_refund_usd=confirmed_refund_usd,
        mk02_channel_net_sales_usd=channel_net_sales_usd,
        mk02_channel_net_sales_cny=channel_net_sales_cny,
        mk03_attr_7d_gmv_usd=attr_7d_gmv_usd,
        mk03_attr_7d_gmv_cny=attr_7d_gmv_cny,
        attr_14d_gmv_usd=attr_14d_gmv_usd,
        attr_8_14d_delta_usd=attr_8_14d_delta_usd,
        mk04_roas_7d=roas_7d,
        roas_14d=roas_14d,
        mk05_acos_7d_pct=acos_7d_pct,
        mk06_tacos_pct=tacos_pct,
        tacos_gross_naive_pct=tacos_gross_naive_pct,
        total_imp=total_imp,
        total_clicks=total_clicks,
        mk07_ctr_pct=ctr_pct,
        mk08_cpc_usd=cpc_usd,
        mk08_cpc_cny=cpc_cny,
        mk09_new_paying_customers=new_paying_customers,
        naive_new_order_rows=naive_new_order_rows,
        mk10_blended_cac_usd=blended_cac_usd,
        mk10_blended_cac_cny=blended_cac_cny,
        new_cust_net_sales_usd=new_cust_net_sales_usd,
        new_cust_net_sales_cny=new_cust_net_sales_cny,
        mk11_new_cust_gmv_share_pct=new_cust_gmv_share_pct,
        mk12_attr_14d_uplift_pct=attr_14d_uplift_pct,
    ),
    exclusions=dict(
        excl_test_spend_usd=excl_test_spend_usd,
        deducted_promo_usd=deducted_promo_usd,
        excl_creator_fee_usd=excl_creator_fee_usd,
        excl_order_gmv_usd=excl_order_gmv_usd,
        view_attr_gmv_usd=view_attr_gmv_usd,
        expired_attr_gmv_usd=expired_attr_gmv_usd,
        cross_month_refund_usd=cross_month_refund_usd,
        pending_refund_usd=pending_refund_usd,
        disqualified_full_refund_new=disqualified_full_refund_new,
        attr_7d_count=len(attr_7d_orders),
        attr_14d_count=len(attr_14d_orders),
        attr_8_14d_count=len(attr_8_14d_orders),
        view_attr_count=len(view_attr_orders),
        expired_attr_count=len(expired_attr_orders),
    ),
    site_stats=site_stats,
)

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("stats.json written:", os.path.join(TMP, "stats.json"))
print(json.dumps(stats["metrics"], ensure_ascii=False, indent=1))
print(json.dumps(stats["exclusions"], ensure_ascii=False, indent=1))
