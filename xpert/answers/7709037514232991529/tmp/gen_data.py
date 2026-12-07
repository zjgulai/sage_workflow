#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037514232991529 · 商业合同与争议工作流 > 识别商业合同风险（P1，meta_hit=true）
场景：2026 Q1 棉朵BloomBaby 跨境欧美海外仓 3PL 托管、头程货代及北美合作门店（LA-P01/NY-P01/SEA-P01）
      经销代销合同风险识别（共 10 份待审跨境合同 CB-2601~CB-2610）。
口径：USD 主核算口径 + EUR/CNY=7.80、USD/CNY=7.10 同步折算；
      聚焦货损丢失赔付上限、承运/仓储留置权、境外管辖法/仲裁地、多币种回款账期与汇兑风险，
      并与 T1（国内MCN/IP联营）及 T7（国内直营店物业租赁/装修/SaaS）彻底区隔。
产出：attachments/ 5份xlsx + deliverables/ 1份6-Sheet公式联动xlsx + tmp/stats.json
"""
import json
import os
import sys
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, write_title

TID = "7709037514232991529"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-15"
FX_USD_CNY = Decimal("7.10")
FX_EUR_CNY = Decimal("7.80")


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def convert_to_usd_cny(currency, orig_amt):
    amt = Decimal(str(orig_amt))
    if currency == "USD":
        usd = amt.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        cny = (amt * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    elif currency == "EUR":
        cny = (amt * FX_EUR_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        usd = (amt * FX_EUR_CNY / FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    else:
        raise ValueError(f"Unsupported currency: {currency}")
    return float(usd), float(cny)


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 风险识别规则（CR-01 ~ CR-10，附件02 源数据） ============
# (rule_id, 规则名称, 风险维度, 适用类别, 高风险条件, 中风险条件, 低风险条件, 通过条件, 公司标准基准, 高系数, 中系数, 低系数)
RULES_DEF = [
    ("CR-01", "货损丢失赔付上限", "货损赔付风险", "海外仓3PL/头程货代/门店代销（门店经销买断不适用豁免）",
     "货损赔付成本覆盖率 < 50%（含$2/kg、$500/件等低额限额或普通货损免责）",
     "50% <= 货损赔付成本覆盖率 < 100%（不足全额采购成本）",
     "货损赔付覆盖率 = 100%，但要求我方额外自购商业险或设起赔门槛",
     "按100%实际采购成本+头程运费足额赔付且无额外免责转嫁",
     "按100%实际采购成本足额赔付，禁止重量/件数低额限额封顶", 0.15, 0.08, 0.02),

    ("CR-02", "仓储盘点损耗与索赔时效", "仓储理赔风险", "海外仓3PL/头程货代/门店代销（门店经销买断不适用豁免）",
     "年免赔损耗率 > 1.0% 或 货损异议索赔窗口 < 7天",
     "0.5% < 年免赔损耗率 <= 1.0% 或 7天 <= 索赔窗口 < 15天",
     "0.2% < 年免赔损耗率 <= 0.5% 或 15天 <= 索赔窗口 < 30天",
     "年免赔损耗率 <= 0.2% 且 索赔通知窗口 >= 30天",
     "年免赔损耗率 <= 0.2%，货损/盘亏异议索赔窗口 >= 30天", 0.08, 0.04, 0.015),

    ("CR-03", "承运与仓储留置权", "货物留置风险", "海外仓3PL/头程货代/门店代销（门店经销买断不适用豁免）",
     "约定「总留置权(General Lien)」，可跨批/全仓扣押全部货物",
     "仅限当票「特定留置权」，但未约定书面催告宽限期（无催告宽限）",
     "限额特定留置权且有宽限期，但缺争议款保函/保证金置换放行权",
     "明确放弃留置权，或严格限于无争议到期当票+15工作日催告+保函置换放行",
     "禁止总留置权，仅可对当票无争议逾期款在15工作日催告且不可保函置换时限额留置", 0.20, 0.08, 0.02),

    ("CR-04", "境外管辖法与争议解决地", "管辖争议风险", "全部跨境合同",
     "对方指定境外排他法院诉讼且禁止我方申请财产保全",
     "对方所在地主流法院诉讼（加州/纽约/汉堡/鹿特丹等）或境外高成本单方仲裁",
     "第三地中立国际仲裁（如LCIA/HKIAC/SIAC）但适用对方实体法",
     "中立国际仲裁（HKIAC/SIAC）+ CISG/友好实体法 + 保留双方紧急保全权",
     "优先中立国际仲裁（HKIAC/SIAC）+ 适用CISG或友好法 + 保留保全救济权", 0.10, 0.05, 0.015),

    ("CR-05", "多币种回款账期与汇兑", "账期汇兑风险", "全部跨境合同（区分应收渠道类与应付服务类）",
     "应收类账期 > 90天；或应付类强制100%预付/3月高额押金/逾期日息 >= 0.10%",
     "应收类 60 < 账期 <= 90天或我方担汇兑；或应付类账期 < 15天/EUR未设±3%重议机制",
     "应收类 30 < 账期 <= 60天（USD直结）；或应付类 15 <= 账期 < 30天（无额外罚息）",
     "应收类 <= 30天回款；应付类 >= 30天月结且USD直结或设双向汇率重议",
     "应收账期 <= 30天、应付月结 >= 30天，EUR合同须设±3%汇率重议机制", 0.12, 0.05, 0.015),

    ("CR-06", "滞销退货账扣与最低价保", "渠道退换价保", "门店经销/门店代销（海外仓3PL与头程货代不适用豁免）",
     "100%无条件滞销退货，或允许无上限单方账扣市场费，或全渠道绝对最低价保",
     "滞销退货上限 15%~25%，或含跨渠道促销联动最低价保补差",
     "滞销换货上限 <= 10% 且仅限完好品等值置换，禁止单方账扣",
     "仅质量问题凭检退换，禁止滞销退货、禁止单方账扣及跨渠道价保",
     "无滞销退货与跨渠道价保，禁止单方账扣（最高仅接受<=10%完好品换货）", 0.18, 0.09, 0.025),

    ("CR-07", "违约金对等与赔偿上限", "违约赔偿风险", "全部跨境合同",
     "我方违约金 >= 对方2.0倍（或单方违约金），或我方赔偿上限 > 2.0倍合同额/无上限",
     "1.2倍 <= 违约金倍率 < 2.0倍或双方均未约定违约金；或赔偿上限在(1.0, 2.0]倍或未约定",
     "违约金对等(<1.2倍)且我方赔偿上限 <= 1.0倍合同额，但未明确互免间接损失",
     "违约金1:1对等、我方赔偿上限 <= 1.0倍合同额且明确互免间接/利润损失",
     "违约金严格对等（1.0倍），我方赔偿上限 <= 1.0倍合同额且互免间接损失", 0.15, 0.06, 0.02),

    ("CR-08", "合同期限续约与单方终止权", "期限退出风险", "全部跨境合同",
     "仅对方享有单方无因终止权，或自动续约解除通知期 < 15天",
     "长锁定期(>=24月)双方均无提前退出权，或 15天 <= 自动续约通知期 < 30天",
     "双方对等退出且 30天 <= 自动续约通知期 < 60天",
     "非自动续约或通知期 >= 60天，且双方享有对等解约与过渡配合义务",
     "禁止对方单方无因终止权，无自动续约或通知期 >= 60天，双方对等解约", 0.10, 0.04, 0.01),

    ("CR-09", "跨境合规召回与数据IP", "合规召回IP", "全部跨境合同",
     "对方操作/清关/温控过错罚金与召回全转嫁我方，或涉欧美缺失GDPR/CCPA",
     "产品召回费用分工模糊，或缺72小时数据泄露通报及IP授权用途边界",
     "过错与IP清晰，但缺退场后数据销毁/门头陈列物料撤除时限",
     "过错分明（对方失误对方担责）、IP归棉朵且涉欧美GDPR/CCPA完备",
     "过错责任各自承担，IP独家归棉朵，涉欧美须签GDPR/CCPA标准附录", 0.12, 0.05, 0.015),

    ("CR-10", "滞港附加费与不可抗力", "附加费不可抗力", "全部跨境合同",
     "对方延误滞港滞箱费(Demurrage)我方兜底，或附加费无上限单方调，或不可抗力不豁免断货罚金",
     "不可抗力未覆盖物流阻塞/海关查验，或附加费调价通知期 < 15天",
     "责任与不可抗力清晰，但缺免费用箱期(Free Time)或调价封顶具体数字",
     "明确Free Time>=14天、调价须>=30天协商设封顶、不可抗力完整互免",
     "对方延误滞港费由对方承担，Free Time>=14天，调价>=30天协商且不可抗力互免", 0.10, 0.04, 0.01),
]
RULE_MAP = {r[0]: {
    "rule_id": r[0], "rule_name": r[1], "domain": r[2], "scope": r[3],
    "cond_high": r[4], "cond_med": r[5], "cond_low": r[6], "cond_pass": r[7],
    "baseline": r[8], "coef_high": r[9], "coef_med": r[10], "coef_low": r[11]
} for r in RULES_DEF}


# ============ 2. 10 家合作方资信与履约台账（附件03 源数据） ============
PARTNERS_DEF = [
    ("CP-01", "PacificHub Logistics LLC", "美国加州洛杉矶", "海外仓3PL", "B+", 0.962, 1, "无未决争议",
     "美西LA仓合作2年，旺季峰值偶发库内拣货微差，历史1起索赔已全额赔付结案"),
    ("CP-02", "LibertyFulfill 3PL Inc.", "美国新泽西州", "海外仓3PL", "C", 0.885, 3, "高预警(1起货损争议未决)",
     "2025Q4曾因冷暖温控报警延迟致洗护货损并拒赔超重部分，存在单方强硬条款倾向"),
    ("CP-03", "RheinLogistik GmbH", "德国杜伊斯堡", "海外仓3PL", "B", 0.934, 2, "中预警(DPA合规待补)",
     "德仓清关转运稳定但对泛欧分拨数据合规态度保守，2025年曾拒签标准DPA附件"),
    ("CP-04", "ThamesBridge Fulfillment Ltd.", "英国费利克斯托", "海外仓3PL", "A", 0.988, 0, "低预警(优质履约)",
     "英国老牌母婴合规仓库，UK-GDPR与BRC仓储认证齐全，近12月零货损纠纷"),
    ("CP-05", "OceanLink Freight Forwarding Co.", "美国特拉华州/香港", "头程货代", "B", 0.910, 2, "高预警(曾发生留置扣柜纠纷)",
     "2025年黑五前因账单对账分歧一度威胁行使总留置权扣留FCL整柜，须严控留置与滞港条款"),
    ("CP-06", "EuroGate Cargo Services B.V.", "荷兰鹿特丹", "头程货代", "B+", 0.956, 0, "低预警(EUR结算稳定)",
     "中欧铁运/海运双清经验丰富，仅在欧元汇率波动期间沟通调价较多"),
    ("CP-07", "AeroSwift Global Logistics Ltd.", "新加坡/美国", "头程货代", "A", 0.979, 0, "低预警(优质履约)",
     "大促应急空运直签包板商，时效履约率97.9%，接受新加坡SIAC中立仲裁"),
    ("CP-08", "Angeleno Baby Boutique Corp.", "美国加州洛杉矶(LA-P01)", "门店经销", "A", 0.991, 0, "低预警(核心A级伙伴)",
     "北美LA-P01旗舰合作买断店，2025年回款准时率99.1%，陈列合规与动销均达标"),
    ("CP-09", "Hudson Kids Retail Group LLC", "美国纽约州(NY-P01)", "门店代销", "C", 0.820, 1, "高预警(近12月2次逾期>30天)",
     "NY-P01代销店2025年多次擅自账扣陈列改造费并拖延结算超100天，存在现金流与滞销退货转嫁风险"),
    ("CP-10", "Cascade Family Mart Inc.", "美国华盛顿州(SEA-P01)", "门店代销", "B+", 0.945, 0, "中预警(曾有1起账扣分歧已调解)",
     "SEA-P01自2025Q4新入驻合作店，整体动销良好但合同模板偏重门店保护条款"),
]
PARTNER_MAP = {p[0]: {
    "pid": p[0], "pname": p[1], "loc": p[2], "biz_type": p[3],
    "rating": p[4], "ontime_rate": p[5], "claim_cnt": p[6], "alert_flag": p[7], "note": p[8]
} for p in PARTNERS_DEF}


# ============ 3. 10 份待审跨境合同主数据（附件01 源数据） ============
# 严格由底层字段数值与枚举驱动全部 CR-01 ~ CR-10 规则判定
CONTRACTS_DEF = [
    {
        "cid": "CB-2601",
        "cname": "美西洛杉矶海外仓(US-W01) 3PL托管与一件代发续签协议",
        "biz_type": "海外仓3PL",
        "flow_dir": "应付服务类",
        "pid": "CP-01",
        "facility_store": "美西LA仓(US-W01)",
        "skus": "NB-DB01/FW-80/BF-150/BB-1000",
        "currency": "USD",
        "orig_amt": 480000.00,
        # CR-01
        "loss_cov_pct": 75.0,
        "loss_cond": "限额赔付不足成本",
        # CR-02
        "shrink_pct": 0.8,
        "claim_days": 10,
        # CR-03
        "lien_type": "特定留置权(无催告宽限)",
        # CR-04
        "juris_type": "对方所在地法院诉讼",
        "juris_detail": "美国加州洛杉矶县高等法院管辖，适用加州法",
        # CR-05
        "pay_days": 30,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "USD直结或设双向汇率重议",
        # CR-06
        "ret_price_clause": "不适用",
        # CR-07
        "our_pen_pct": 1.0,
        "opp_pen_pct": 1.0,
        "cap_mult": 1.0,
        "conseq_waiver": "是",
        # CR-08
        "term_owner": "双方对等享有",
        "auto_renew_days": 30,
        # CR-09
        "comp_ip_clause": "过错分明+IP归棉朵+GDPR/CCPA完备",
        # CR-10
        "demurrage_fm_clause": "不可抗力缺物流阻塞或调价通知<15天",
        "clause_note": "赔付设75%成本上限；年免赔0.8%且索赔仅10天；旺季操作附加费仅提前10天通知调价",
    },
    {
        "cid": "CB-2602",
        "cname": "美东新泽西海外仓(US-E01)大件存储与退件翻新协议",
        "biz_type": "海外仓3PL",
        "flow_dir": "应付服务类",
        "pid": "CP-02",
        "facility_store": "美东NJ仓(US-E01)",
        "skus": "BB-1000/CS-200/MB-300/CM-90",
        "currency": "USD",
        "orig_amt": 560000.00,
        "loss_cov_pct": 18.0,
        "loss_cond": "低额重量或运费限额",
        "shrink_pct": 1.5,
        "claim_days": 3,
        "lien_type": "总留置权(跨批全部货物)",
        "juris_type": "对方指定境外排他法院+禁保全",
        "juris_detail": "美国新泽西州法院排他管辖且禁止我方申请财产保全",
        "pay_days": 0,
        "prepay_penalty": "强制100%预付或日息>=0.10%",
        "fx_bearer": "USD直结或设双向汇率重议",
        "ret_price_clause": "不适用",
        "our_pen_pct": 3.0,
        "opp_pen_pct": 0.5,
        "cap_mult": 3.0,
        "conseq_waiver": "否",
        "term_owner": "仅对方享有",
        "auto_renew_days": 10,
        "comp_ip_clause": "对方过错罚金/召回全转嫁或涉欧美缺GDPR/CCPA",
        "demurrage_fm_clause": "对方延误滞港费我方兜底/附加费无上限单方调/不可抗力不豁免",
        "clause_note": "按$2/kg赔付仅覆BB-1000成本18%；总留置权；强制预付+3月押金+0.12%日息；6倍违约金；温控召回全转嫁",
    },
    {
        "cid": "CB-2603",
        "cname": "德国杜伊斯堡EU中心仓(EU-DE01) 3PL托管与泛欧分拨协议",
        "biz_type": "海外仓3PL",
        "flow_dir": "应付服务类",
        "pid": "CP-03",
        "facility_store": "德国杜伊斯堡仓(EU-DE01)",
        "skus": "CS-200/BF-150/FM-02/BS-300",
        "currency": "EUR",
        "orig_amt": 355000.00,
        "loss_cov_pct": 40.0,
        "loss_cond": "限额赔付不足成本",
        "shrink_pct": 0.8,
        "claim_days": 14,
        "lien_type": "总留置权(跨批全部货物)",
        "juris_type": "对方所在地法院诉讼",
        "juris_detail": "德国汉堡地方法院管辖，适用德国商法典HGB",
        "pay_days": 30,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "EUR未设3%重议机制",
        "ret_price_clause": "不适用",
        "our_pen_pct": 1.0,
        "opp_pen_pct": 1.0,
        "cap_mult": 2.5,
        "conseq_waiver": "否",
        "term_owner": "双方均无(长锁定期>=24月)",
        "auto_renew_days": 60,
        "comp_ip_clause": "对方过错罚金/召回全转嫁或涉欧美缺GDPR/CCPA",
        "demurrage_fm_clause": "责任清晰但缺免费用箱期或调价封顶数字",
        "clause_note": "€8/kg封顶仅覆40%货值；总留置权；2.5倍赔偿上限；36月锁定期无退出窗；涉欧缺GDPR DPA",
    },
    {
        "cid": "CB-2604",
        "cname": "英国费利克斯托保税备货仓(UK-01)履约服务协议",
        "biz_type": "海外仓3PL",
        "flow_dir": "应付服务类",
        "pid": "CP-04",
        "facility_store": "英国费利克斯托仓(UK-01)",
        "skus": "NB-DB01/FW-80/BF-150/SC-250",
        "currency": "USD",
        "orig_amt": 240000.00,
        "loss_cov_pct": 100.0,
        "loss_cond": "无额外转嫁",
        "shrink_pct": 0.2,
        "claim_days": 30,
        "lien_type": "放弃留置权或可保函置换",
        "juris_type": "中立国际仲裁(适用对方实体法)",
        "juris_detail": "LCIA伦敦国际仲裁院仲裁，适用英国实体法",
        "pay_days": 30,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "USD直结或设双向汇率重议",
        "ret_price_clause": "不适用",
        "our_pen_pct": 1.0,
        "opp_pen_pct": 1.0,
        "cap_mult": 1.0,
        "conseq_waiver": "是",
        "term_owner": "双方对等享有",
        "auto_renew_days": 45,
        "comp_ip_clause": "过错分明+IP归棉朵+GDPR/CCPA完备",
        "demurrage_fm_clause": "责任清晰但缺免费用箱期或调价封顶数字",
        "clause_note": "标准优质条款：100%采购成本赔付+0.2%免赔+放弃留置权+UK-GDPR完备，仅LCIA/45天续约/封顶数字提示",
    },
    {
        "cid": "CB-2605",
        "cname": "中美海运整柜FCL与美西口岸清关提柜年度货代框架协议",
        "biz_type": "头程货代",
        "flow_dir": "应付服务类",
        "pid": "CP-05",
        "facility_store": "中美海运头程(至LA/NJ)",
        "skus": "BB-1000/CS-200/MB-300/NB-DB01",
        "currency": "USD",
        "orig_amt": 640000.00,
        "loss_cov_pct": 22.0,
        "loss_cond": "低额重量或运费限额",
        "shrink_pct": 0.0,
        "claim_days": 5,
        "lien_type": "总留置权(跨批全部货物)",
        "juris_type": "对方指定境外排他法院+禁保全",
        "juris_detail": "美国特拉华州法院排他诉讼管辖且放弃临时禁令保全权",
        "pay_days": 15,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "USD直结或设双向汇率重议",
        "ret_price_clause": "不适用",
        "our_pen_pct": 2.0,
        "opp_pen_pct": 0.5,
        "cap_mult": 1.5,
        "conseq_waiver": "否",
        "term_owner": "双方对等享有",
        "auto_renew_days": 45,
        "comp_ip_clause": "对方过错罚金/召回全转嫁或涉欧美缺GDPR/CCPA",
        "demurrage_fm_clause": "对方延误滞港费我方兜底/附加费无上限单方调/不可抗力不豁免",
        "clause_note": "海牙$500/件限额覆成本22%；5天超短提赔；总留置权；4倍违约金；CBP错报罚金与货代延误滞港费全由我方兜底",
    },
    {
        "cid": "CB-2606",
        "cname": "中欧铁运/海运双清包税及EU EORI清关代理协议",
        "biz_type": "头程货代",
        "flow_dir": "应付服务类",
        "pid": "CP-06",
        "facility_store": "中欧双清头程(至EU-DE01)",
        "skus": "BF-150/FM-02/BS-300/TK-100",
        "currency": "EUR",
        "orig_amt": 284000.00,
        "loss_cov_pct": 80.0,
        "loss_cond": "限额赔付不足成本",
        "shrink_pct": 0.2,
        "claim_days": 30,
        "lien_type": "限额特定留置(有宽限无置换)",
        "juris_type": "对方所在地法院诉讼",
        "juris_detail": "荷兰鹿特丹海事地方法院管辖",
        "pay_days": 20,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "EUR未设3%重议机制",
        "ret_price_clause": "不适用",
        "our_pen_pct": 1.0,
        "opp_pen_pct": 1.0,
        "cap_mult": 1.5,
        "conseq_waiver": "是",
        "term_owner": "双方对等享有",
        "auto_renew_days": 0,
        "comp_ip_clause": "责任清晰但缺退场数据销毁/物料撤除期",
        "demurrage_fm_clause": "FreeTime>=14天+调价>=30天协商+不可抗力完整",
        "clause_note": "EUR结算未设±3%汇率重议；赔付上限80%成本；鹿特丹法院；我方赔偿上限1.5倍",
    },
    {
        "cid": "CB-2607",
        "cname": "欧美大促应急空运包板及加急清关服务协议",
        "biz_type": "头程货代",
        "flow_dir": "应付服务类",
        "pid": "CP-07",
        "facility_store": "欧美空运加急(LA/UK)",
        "skus": "NB-DB01/BF-150/CM-50/FM-02",
        "currency": "USD",
        "orig_amt": 260000.00,
        "loss_cov_pct": 100.0,
        "loss_cond": "需自购商业险或设起赔门槛",
        "shrink_pct": 0.2,
        "claim_days": 10,
        "lien_type": "放弃留置权或可保函置换",
        "juris_type": "中立国际仲裁+CISG/友好法+保全权",
        "juris_detail": "新加坡SIAC仲裁，适用新加坡法并保留紧急保全权",
        "pay_days": 20,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "USD直结或设双向汇率重议",
        "ret_price_clause": "不适用",
        "our_pen_pct": 0.0,
        "opp_pen_pct": 0.0,
        "cap_mult": "未约定",
        "conseq_waiver": "是",
        "term_owner": "双方对等享有",
        "auto_renew_days": 20,
        "comp_ip_clause": "过错分明+IP归棉朵+GDPR/CCPA完备",
        "demurrage_fm_clause": "不可抗力缺物流阻塞或调价通知<15天",
        "clause_note": "双方均未约定违约金与赔偿上限；空运理赔窗10天；自动续约通知20天；不可抗力缺机场/海关延误",
    },
    {
        "cid": "CB-2608",
        "cname": "北美洛杉矶合作门店(LA-P01)年度买断经销框架合同",
        "biz_type": "门店经销",
        "flow_dir": "应收渠道类",
        "pid": "CP-08",
        "facility_store": "LA-P01",
        "skus": "BB-1000/CS-200/BF-150/BS-4件",
        "currency": "USD",
        "orig_amt": 420000.00,
        "loss_cov_pct": "不适用",
        "loss_cond": "不适用",
        "shrink_pct": "不适用",
        "claim_days": "不适用",
        "lien_type": "不适用",
        "juris_type": "中立国际仲裁+CISG/友好法+保全权",
        "juris_detail": "HKIAC香港国际仲裁中心，适用CISG+香港法",
        "pay_days": 45,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "USD直结或设双向汇率重议",
        "ret_price_clause": "<=10%完好品换货无账扣",
        "our_pen_pct": 1.0,
        "opp_pen_pct": 1.0,
        "cap_mult": 1.0,
        "conseq_waiver": "否",
        "term_owner": "双方对等享有",
        "auto_renew_days": 60,
        "comp_ip_clause": "过错分明+IP归棉朵+GDPR/CCPA完备",
        "demurrage_fm_clause": "FreeTime>=14天+调价>=30天协商+不可抗力完整",
        "clause_note": "买断经销豁免CR-01~03；HKIAC仲裁；OA45天USD直结；仅<=10%完好品换货与未互免间接损失3项低风险",
    },
    {
        "cid": "CB-2609",
        "cname": "北美纽约都会合作门店(NY-P01)高端出行与喂养专柜代销协议",
        "biz_type": "门店代销",
        "flow_dir": "应收渠道类",
        "pid": "CP-09",
        "facility_store": "NY-P01",
        "skus": "BB-1000/CS-200/FM-02/CM-90",
        "currency": "USD",
        "orig_amt": 350000.00,
        "loss_cov_pct": 42.0,
        "loss_cond": "限额赔付不足成本",
        "shrink_pct": 1.2,
        "claim_days": 15,
        "lien_type": "总留置权(跨批全部货物)",
        "juris_type": "对方所在地法院诉讼",
        "juris_detail": "美国纽约州纽约县法院管辖",
        "pay_days": 105,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "USD直结或设双向汇率重议",
        "ret_price_clause": "100%无条件退货/无限账扣/绝对最低价保",
        "our_pen_pct": 0.0,
        "opp_pen_pct": 0.0,
        "cap_mult": "无上限",
        "conseq_waiver": "否",
        "term_owner": "仅对方享有",
        "auto_renew_days": 30,
        "comp_ip_clause": "召回边界模糊或缺72h通报/IP授权边界",
        "demurrage_fm_clause": "对方延误滞港费我方兜底/附加费无上限单方调/不可抗力不豁免",
        "clause_note": "在店寄售货损仅赔$100/件(覆42%)；盘亏免赔1.2%；对专柜货主张总留置权；OA105天；100%退货+无限账扣+无上限赔偿",
    },
    {
        "cid": "CB-2610",
        "cname": "北美西雅图合作门店(SEA-P01)全品类铺货代销与联合动销协议",
        "biz_type": "门店代销",
        "flow_dir": "应收渠道类",
        "pid": "CP-10",
        "facility_store": "SEA-P01",
        "skus": "NB-DB01/FW-80/BF-150/BS-300/TK-100",
        "currency": "USD",
        "orig_amt": 298000.00,
        "loss_cov_pct": 70.0,
        "loss_cond": "限额赔付不足成本",
        "shrink_pct": 0.4,
        "claim_days": 20,
        "lien_type": "放弃留置权或可保函置换",
        "juris_type": "对方所在地法院诉讼",
        "juris_detail": "美国华盛顿州金县法院管辖",
        "pay_days": 75,
        "prepay_penalty": "无额外预付罚息风险",
        "fx_bearer": "USD直结或设双向汇率重议",
        "ret_price_clause": "退货上限15%-25%/跨渠道联动价保",
        "our_pen_pct": 1.5,
        "opp_pen_pct": 1.0,
        "cap_mult": 2.0,
        "conseq_waiver": "否",
        "term_owner": "仅对方享有",
        "auto_renew_days": 30,
        "comp_ip_clause": "召回边界模糊或缺72h通报/IP授权边界",
        "demurrage_fm_clause": "对方延误滞港费我方兜底/附加费无上限单方调/不可抗力不豁免",
        "clause_note": "仅对方单方无因终止权；海运不可抗力断货不豁免罚金；OA75天；20%滞销退货+跨渠道价保；1.5倍违约金与2倍上限",
    },
]
assert len(CONTRACTS_DEF) == 10


# ============ 4. 历史跨境争议案例（附件05 佐证数据，不直接触发条款判定） ============
HIST_CASES = [
    ("CASE-01", "2025-11", "头程货代", "总留置权扣押整柜致黑五断货事件", "CR-03",
     "2025年美西货代因上一季度$12,000滞箱账单分歧行使总留置权扣留2条BB-1000整柜，致Amazon US与LA-P01断货11天",
     "CB-2602/CB-2603/CB-2605/CB-2609", "谈判须删除总留置权，严格限于当票无争议费用且支持保函置换"),
    ("CASE-02", "2025-09", "海外仓3PL", "美东仓库冷暖失控致BS-300损坏低额赔付事件", "CR-01/CR-02",
     "2025年夏末美东仓空调故障致洗护BS-300批量受热变质，但因合同按$2/kg限额且索赔期仅5天，最终获赔不足货值20%",
     "CB-2602/CB-2603/CB-2605/CB-2609", "大件与洗护高货值仓须按100%采购成本赔付，免赔损耗<=0.2%且索赔窗>=30天"),
    ("CASE-03", "2025-08", "门店代销", "代销渠道长账期叠加无上限账扣回退事件", "CR-05/CR-06",
     "2025年某美东合作门店以OA105天结算并单方扣除18%未协商推广费及全额退回临期NB-DB01，造成现金流与减值双重损失",
     "CB-2609/CB-2610", "OA控制在<=60天，禁止单方账扣，滞销换货封顶<=10%完好品；对C级客户加收L/C或定金"),
    ("CASE-04", "2025-07", "海外仓3PL", "欧洲站缺失GDPR DPA触发平台合规审查事件", "CR-09",
     "2025年Q3欧洲站放量期间因德国一件代发3PL未签标准GDPR数据处理附录DPA，被Amazon DE例行合规抽检限期14天整改",
     "CB-2602/CB-2603", "涉欧/英/美3PL与代销协议必须附带完整GDPR/UK-GDPR/CCPA附录并约定72h通报"),
    ("CASE-05", "2025-10", "头程货代", "港口拥堵与清关错报产生的Demurrage兜底争议", "CR-09/CR-10",
     "2025年货代将自身提单HBL品名错报引发海关查验的$28,500滞港滞箱费强行转嫁我方，并威胁暂停下一批提柜",
     "CB-2605/CB-2609/CB-2610", "明确过错归属：对方排期/申报过错导致的Demurrage与查验罚金由对方全额承担"),
    ("CASE-06", "2025-10", "头程货代", "EUR/USD汇率大幅波动未设重议触发损失事件", "CR-05",
     "2025年EUR计价欧洲运输与仓储合同未设汇率重议条款，欧元兑美元及人民币波动导致单季实际履约成本超预算6.4%",
     "CB-2603/CB-2606", "所有EUR计价合约须增设±3%双向汇率重议触发条款，明确基准锚点EUR/CNY=7.80对照"),
]


# ============ 5. 确定性规则判定引擎（100% 由附件01字段与附件02规则推导） ============
SEV_RANK = {"高风险": 3, "中风险": 2, "低风险": 1, "通过": 0, "不适用(豁免)": -1}


def eval_contract_rules(c):
    """返回 list of (rule_id, status_or_sev, declared_text, revision_note)"""
    res = []
    is_buyout = (c["biz_type"] == "门店经销")
    is_logistics = (c["biz_type"] in ("海外仓3PL", "头程货代"))

    # CR-01 货损丢失赔付上限
    if is_buyout:
        res.append(("CR-01", "不适用(豁免)", "门店买断经销(DDP交付转移风险)", "不适用豁免"))
    else:
        cov = float(c["loss_cov_pct"])
        cond = c["loss_cond"]
        decl = f"成本覆盖率{cov:.0f}%（{cond}）"
        if cov < 50.0:
            res.append(("CR-01", "高风险", decl, "取消低额重量/件数限额，修订为按100%实际采购成本+头程运费赔付"))
        elif cov < 100.0:
            res.append(("CR-01", "中风险", decl, "将赔付覆盖率由当前不足100%上调至100%实际采购成本"))
        elif cond == "需自购商业险或设起赔门槛":
            res.append(("CR-01", "低风险", decl, "确认商业险投保成本归属并明晰起赔免赔额上限"))
        else:
            res.append(("CR-01", "通过", decl, "符合标准"))

    # CR-02 仓储盘点损耗与索赔时效
    if is_buyout:
        res.append(("CR-02", "不适用(豁免)", "门店买断经销当场验收交付", "不适用豁免"))
    else:
        sh = float(c["shrink_pct"])
        cl = int(c["claim_days"])
        decl = f"年免赔损耗{sh:.1f}% / 索赔窗{cl}天"
        if sh > 1.0 or cl < 7:
            res.append(("CR-02", "高风险", decl, "将年免赔损耗率压降至<=0.2%（代销<=0.5%），索赔通知窗口延至>=30天"))
        elif sh > 0.5 or cl < 15:
            res.append(("CR-02", "中风险", decl, "下调年免赔损耗率至<=0.5%并将索赔窗口延长至>=15~30天"))
        elif sh > 0.2 or cl < 30:
            res.append(("CR-02", "低风险", decl, "提示运维与品控部门在索赔期限到期前完成开箱验货与盘点确认"))
        else:
            res.append(("CR-02", "通过", decl, "符合标准"))

    # CR-03 承运与仓储留置权
    if is_buyout:
        res.append(("CR-03", "不适用(豁免)", "门店买断经销无我方托管存货", "不适用豁免"))
    else:
        lt = c["lien_type"]
        if lt == "总留置权(跨批全部货物)":
            res.append(("CR-03", "高风险", lt, "删除总留置权，严限为当票无争议到期款项的等值特定留置+15工作日催告+保函置换"))
        elif lt == "特定留置权(无催告宽限)":
            res.append(("CR-03", "中风险", lt, "补充至少15工作日书面催告宽限期、争议款冻结及银行保函置换放行机制"))
        elif lt == "限额特定留置(有宽限无置换)":
            res.append(("CR-03", "低风险", lt, "建议增补保证金/保函置换放行权条款以防旺季货物被滞留"))
        else:
            res.append(("CR-03", "通过", lt, "符合标准"))

    # CR-04 境外管辖法与争议解决地
    jt = c["juris_type"]
    jd = c["juris_detail"]
    if jt == "对方指定境外排他法院+禁保全":
        res.append(("CR-04", "高风险", f"{jt}（{jd}）", "删除排他性法院及禁止保全约定，改谈HKIAC/SIAC中立国际仲裁并保留紧急保全权"))
    elif jt in ("对方所在地法院诉讼", "境外高成本单方仲裁地"):
        res.append(("CR-04", "中风险", f"{jt}（{jd}）", "优先争取改设中立第三地国际仲裁；若保留当地法院须预留跨境诉讼预算并明晰送达地址"))
    elif jt == "中立国际仲裁(适用对方实体法)":
        res.append(("CR-04", "低风险", f"{jt}（{jd}）", "可接受LCIA/中立仲裁机制，建议配套确认当地法务代理及紧急保全适用程序"))
    else:
        res.append(("CR-04", "通过", f"{jt}（{jd}）", "符合标准"))

    # CR-05 多币种回款账期与汇兑
    pdays = int(c["pay_days"])
    ppen = c["prepay_penalty"]
    fxb = c["fx_bearer"]
    decl5 = f"账期{pdays}天 / {ppen} / {fxb}"
    if c["flow_dir"] == "应收渠道类":
        if pdays > 90:
            res.append(("CR-05", "高风险", decl5, "回款账期由OA>90天压降至<=60天，并要求C级合作方提供备用信用证(SBLC)或30%定金"))
        elif pdays > 60 or fxb == "我方承担全额汇兑风险":
            res.append(("CR-05", "中风险", decl5, "压降回款账期至<=60天并设定逾期按日0.05%计息条款；锁定USD收款"))
        elif pdays > 30:
            res.append(("CR-05", "低风险", decl5, "OA31~60天在可控范围，建议配置信用保险并设月度对账逾期提醒"))
        else:
            res.append(("CR-05", "通过", decl5, "符合标准"))
    else:
        if ppen == "强制100%预付或日息>=0.10%":
            res.append(("CR-05", "高风险", decl5, "废除100%预付及3个月高额押金，改为月结30天对账付款并将逾期日息封顶至<=0.03%"))
        elif pdays < 15 or ppen == "日息0.05%-0.09%或押金偏高" or fxb in ("我方承担全额汇兑风险", "EUR未设3%重议机制"):
            res.append(("CR-05", "中风险", decl5, "EUR合同增设±3%汇率重议机制（锚定EUR/CNY=7.80）或将账期延长至30天"))
        elif pdays < 30:
            res.append(("CR-05", "低风险", decl5, "账期15~29天偏紧，提示财务安排双周快速核对通道以免误触逾期"))
        else:
            res.append(("CR-05", "通过", decl5, "符合标准"))

    # CR-06 滞销退货账扣与最低价保
    if is_logistics:
        res.append(("CR-06", "不适用(豁免)", "海外仓3PL/头程货代无商品退货与零售定价条款", "不适用豁免"))
    else:
        rp = c["ret_price_clause"]
        if rp == "100%无条件退货/无限账扣/绝对最低价保":
            res.append(("CR-06", "高风险", rp, "废除100%无条件退货及绝对低价倒挂赔付，严禁单方账扣，仅允许书面双方签字确认的对账抵扣"))
        elif rp == "退货上限15%-25%/跨渠道联动价保":
            res.append(("CR-06", "中风险", rp, "将滞销换货比例压降至<=10%完好品等值置换，豁免Amazon/TikTok大促期间跨渠道价保"))
        elif rp == "<=10%完好品换货无账扣":
            res.append(("CR-06", "低风险", rp, "换货<=10%且无账扣在可控区间，建议明确换货运费双方分摊及效期门槛"))
        else:
            res.append(("CR-06", "通过", rp, "符合标准"))

    # CR-07 违约金对等与赔偿上限
    op = float(c["our_pen_pct"])
    pp = float(c["opp_pen_pct"])
    cm = c["cap_mult"]
    cw = c["conseq_waiver"]
    # 子判定1：违约金
    if (pp == 0 and op > 0) or (pp > 0 and op / pp >= 2.0):
        s_pen = "高风险"
    elif (op == 0 and pp == 0) or (pp > 0 and op / pp >= 1.2):
        s_pen = "中风险"
    else:
        s_pen = "通过"
    # 子判定2：赔偿上限
    if cm == "无上限" or (isinstance(cm, (int, float)) and float(cm) > 2.0):
        s_cap = "高风险"
    elif cm == "未约定" or (isinstance(cm, (int, float)) and 1.0 < float(cm) <= 2.0):
        s_cap = "中风险"
    elif isinstance(cm, (int, float)) and float(cm) <= 1.0 and cw == "否":
        s_cap = "低风险"
    else:
        s_cap = "通过"
    sev7 = max([s_pen, s_cap], key=lambda x: SEV_RANK[x])
    cap_txt = f"{cm}倍" if isinstance(cm, (int, float)) else str(cm)
    decl7 = f"违约金 我方{op:.1f}% vs 对方{pp:.1f}% / 赔偿上限:{cap_txt} / 互免间接损失:{cw}"
    if sev7 == "高风险":
        res.append(("CR-07", "高风险", decl7, "修正违约金为双方1:1对等，将我方总赔偿责任上限锁定<=1.0倍合同额并互免间接损失"))
    elif sev7 == "中风险":
        res.append(("CR-07", "中风险", decl7, "补充明确对等违约金比例，将我方赔偿责任上限封顶至1.0倍合同额"))
    elif sev7 == "低风险":
        res.append(("CR-07", "低风险", decl7, "赔偿上限已封顶1.0倍，建议补充互免利润损失/间接损失(Consequential Damages)条款"))
    else:
        res.append(("CR-07", "通过", decl7, "符合标准"))

    # CR-08 合同期限续约与单方终止权
    to = c["term_owner"]
    ar = int(c["auto_renew_days"])
    decl8 = f"单方无因终止:{to} / 自动续约通知:{ar}天" if ar > 0 else f"单方无因终止:{to} / 无自动续约"
    if to == "仅对方享有" or (0 < ar < 15):
        res.append(("CR-08", "高风险", decl8, "删除对方单方无因解约权，改为双方提前60天书面通知对等退出；如自动续约通知期增至>=60天"))
    elif to == "双方均无(长锁定期>=24月)" or (15 <= ar < 30):
        res.append(("CR-08", "中风险", decl8, "增加年度服务SLA不达标退出触发器（解除长锁定期），并将自动续约通知窗延至>=30~60天"))
    elif 30 <= ar < 60:
        res.append(("CR-08", "低风险", decl8, "登记合同台账到期前45~60天提醒预警，防止错过自动续约解约窗口"))
    else:
        res.append(("CR-08", "通过", decl8, "符合标准"))

    # CR-09 跨境合规召回与数据IP
    ci = c["comp_ip_clause"]
    if ci == "对方过错罚金/召回全转嫁或涉欧美缺GDPR/CCPA":
        res.append(("CR-09", "高风险", ci, "明确清关/温控/仓储过错罚金与召回费由过错方承担，并强制补签GDPR/UK-GDPR/CCPA标准附录"))
    elif ci == "召回边界模糊或缺72h通报/IP授权边界":
        res.append(("CR-09", "中风险", ci, "书面界定产品质量召回 vs 存储运输失当召回分担比例，补充72h泄露通报与品牌IP限定用途"))
    elif ci == "责任清晰但缺退场数据销毁/物料撤除期":
        res.append(("CR-09", "低风险", ci, "补充合作终止后15日内个人订单数据安全销毁确认及门店物料撤除承诺"))
    else:
        res.append(("CR-09", "通过", ci, "符合标准"))

    # CR-10 滞港附加费与不可抗力
    df = c["demurrage_fm_clause"]
    if df == "对方延误滞港费我方兜底/附加费无上限单方调/不可抗力不豁免":
        res.append(("CR-10", "高风险", df, "明确承运/货代延误产生的Demurrage/Detention由对方全额承担，附加费调价设上限且海运不可抗力豁免断货罚金"))
    elif df == "不可抗力缺物流阻塞或调价通知<15天":
        res.append(("CR-10", "中风险", df, "不可抗力条款增列港口拥堵/航线中断/海关查验，旺季附加费调价须提前>=30天书面协商"))
    elif df == "责任清晰但缺免费用箱期或调价封顶数字":
        res.append(("CR-10", "低风险", df, "书面锁定目的港Free Time >= 14天及年度附加费涨幅<=5%封顶上限"))
    else:
        res.append(("CR-10", "通过", df, "符合标准"))

    return res


# ============ 6. 执行全量核验与风险敞口测算 ============
EVAL_CELLS = []     # 100 cells
HIT_DETAILS = []    # triggered risk rows
CONTRACT_SUMS = []  # 10 contract summaries

for c in CONTRACTS_DEF:
    usd_amt, cny_amt = convert_to_usd_cny(c["currency"], c["orig_amt"])
    p_info = PARTNER_MAP[c["pid"]]
    rules_res = eval_contract_rules(c)

    cnt_h = sum(1 for _, s, _, _ in rules_res if s == "高风险")
    cnt_m = sum(1 for _, s, _, _ in rules_res if s == "中风险")
    cnt_l = sum(1 for _, s, _, _ in rules_res if s == "低风险")
    cnt_pass = sum(1 for _, s, _, _ in rules_res if s == "通过")
    cnt_ex = sum(1 for _, s, _, _ in rules_res if s == "不适用(豁免)")

    if cnt_h > 0:
        c_grade = "高风险"
        sign_advice = "退回修订后复审"
        prio_tier = 0
    elif cnt_m > 0:
        c_grade = "中风险"
        sign_advice = "有条件签署"
        prio_tier = 1
    else:
        c_grade = "低风险"
        sign_advice = "可签署"
        prio_tier = 2

    c_nom_exp_usd = Decimal("0.00")
    c_hits = []
    for rid, sev, decl, rev in rules_res:
        EVAL_CELLS.append({
            "cid": c["cid"], "cname": c["cname"], "rule_id": rid, "status": sev,
            "decl": decl, "rev": rev
        })
        if sev in ("高风险", "中风险", "低风险"):
            rm = RULE_MAP[rid]
            coef = rm["coef_high"] if sev == "高风险" else (rm["coef_med"] if sev == "中风险" else rm["coef_low"])
            exp_usd = f2(Decimal(str(usd_amt)) * Decimal(str(coef)))
            exp_cny = usd_to_cny(exp_usd)
            c_nom_exp_usd += Decimal(str(exp_usd))
            hit_rec = {
                "cid": c["cid"],
                "cname": c["cname"],
                "biz_type": c["biz_type"],
                "rule_id": rid,
                "rule_name": rm["rule_name"],
                "domain": rm["domain"],
                "severity": sev,
                "declared": decl,
                "contract_usd": usd_amt,
                "coef": coef,
                "exp_usd": exp_usd,
                "exp_cny": exp_cny,
                "baseline": rm["baseline"],
                "revision": rev,
            }
            HIT_DETAILS.append(hit_rec)
            c_hits.append(hit_rec)

    nom_exp_usd = f2(c_nom_exp_usd)
    nom_exp_cny = usd_to_cny(nom_exp_usd)
    cap_exp_usd = min(usd_amt, nom_exp_usd)
    cap_exp_cny = usd_to_cny(cap_exp_usd)

    # 匹配历史案例佐证（来自附件05）
    linked_cases = [hc[0] for hc in HIST_CASES if c["cid"] in hc[6]]
    case_ref = "、".join(linked_cases) if linked_cases else "无直接历史负面案例（参照通用标准）"

    # 生成结合附件03资信与附件05案例的处置方案
    high_rules = [h["rule_id"] for h in c_hits if h["severity"] == "高风险"]
    med_rules = [h["rule_id"] for h in c_hits if h["severity"] == "中风险"]
    if c_grade == "高风险":
        credit_extra = ""
        if p_info["rating"] == "C":
            credit_extra = f"；因合作方资信仅C级（{p_info['alert_flag']}），须额外增加履约保函/30%保证金或SBLC信用证并引入母公司连带担保"
        elif "高预警" in p_info["alert_flag"]:
            credit_extra = f"；结合附件03（{p_info['alert_flag']}），须冻结历史未决争议解决后再放行新约"
        action_plan = f"退回修订以下{len(high_rules)}项红线高风险条款（{','.join(high_rules)}）并经法务总监复审后方可签署{credit_extra}（佐证：{case_ref}）。"
    elif c_grade == "中风险":
        action_plan = f"原则同意签署，但须书面确认修改/补充{len(med_rules)}项中风险项（{','.join(med_rules)}）及对应财务风控备案后方可盖章（{p_info['rating']}级，履约率{p_info['ontime_rate']*100:.1f}%）。"
    else:
        action_plan = f"无高/中风险命中，{cnt_l}项低风险提示纳入合同台账常规跟进（如到期提醒/换货统计）即可安排签署（{p_info['rating']}级优质合作方）。"

    CONTRACT_SUMS.append({
        "cid": c["cid"],
        "cname": c["cname"],
        "biz_type": c["biz_type"],
        "flow_dir": c["flow_dir"],
        "pid": c["pid"],
        "pname": p_info["pname"],
        "facility_store": c["facility_store"],
        "skus": c["skus"],
        "currency": c["currency"],
        "orig_amt": f2(c["orig_amt"]),
        "usd_amt": usd_amt,
        "cny_amt": cny_amt,
        "cnt_high": cnt_h,
        "cnt_med": cnt_m,
        "cnt_low": cnt_l,
        "cnt_hits": cnt_h + cnt_m + cnt_l,
        "cnt_pass": cnt_pass,
        "cnt_exempt": cnt_ex,
        "risk_grade": c_grade,
        "prio_tier": prio_tier,
        "nom_exp_usd": nom_exp_usd,
        "nom_exp_cny": nom_exp_cny,
        "cap_exp_usd": cap_exp_usd,
        "cap_exp_cny": cap_exp_cny,
        "sign_advice": sign_advice,
        "rating": p_info["rating"],
        "ontime_rate": p_info["ontime_rate"],
        "alert_flag": p_info["alert_flag"],
        "case_ref": case_ref,
        "action_plan": action_plan,
        "rules_res": rules_res,
    })

# 确定性谈判优先级排序：等级(高>中>低) -> 高风险数降序 -> 封顶敞口USD降序 -> 合同编号升序
PRIO_SORTED = sorted(
    CONTRACT_SUMS,
    key=lambda x: (x["prio_tier"], -x["cnt_high"], -x["cap_exp_usd"], x["cid"])
)
tier_seq = Counter()
for cs in PRIO_SORTED:
    t_lbl = f"P{cs['prio_tier']}"
    tier_seq[t_lbl] += 1
    cs["prio_code"] = f"{t_lbl}-{tier_seq[t_lbl]}"


# ============ 7. 公共样式助手 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOT_FILL = PatternFill("solid", fgColor="EAF1FB")
TOT_FONT = Font(bold=True, size=10, color="1F4E78")
HIGH_FILL = PatternFill("solid", fgColor="FCE4D6")
MED_FILL = PatternFill("solid", fgColor="FFF2CC")
LOW_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


def put_table(ws, start_row, headers, rows, fmts=None, widths=None, bold_last=False, freeze=True):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        rr = start_row + 1 + i
        is_last = bold_last and (i == len(rows) - 1)
        for j, v in enumerate(row, 1):
            c = ws.cell(row=rr, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if is_last:
                c.fill = TOT_FILL
                c.font = TOT_FONT
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


# ============ 8. 生成 5 份输入附件 ============
# --- 附件01：跨境待审合同条款明细表 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, "附件01 · 棉朵BloomBaby 2026 Q1 跨境待审商业合同条款明细表", 6)
r = put_note(ws1, 3, f"审查基准日：{ASOF} | 品牌主体：棉朵BloomBaby（棉朵（上海）母婴科技有限公司及海外区域运营主体）。")
r = put_note(ws1, r, "合同范围：共10份待审跨境合同（CB-2601~CB-2610），覆盖欧美海外仓3PL托管（4份）、头程海空运清关货代（3份）、北美合作门店LA-P01/NY-P01/SEA-P01经销代销（3份）。")
r = put_note(ws1, r, f"币种与汇率锚点：USD为主核算币种；EUR计价合约按EUR/CNY={FX_EUR_CNY}、USD/CNY={FX_USD_CNY}折算（USD=ROUND(EUR*{FX_EUR_CNY}/{FX_USD_CNY},2)）。")

ws1_tbl = wb1.create_sheet("待审合同条款主表")
h1 = [
    "合同编号", "合同名称", "业务类别", "结算方向", "合作方ID", "合作方名称", "涉及仓库或门店", "主营SKU族",
    "计价币种", "原币合同金额", "货损赔付覆盖率(%)", "理赔前置条件", "年免赔损耗率(%)", "货损索赔通知窗(天)",
    "留置权条款", "管辖与仲裁类型", "管辖地详述", "结算账期(天)", "预付或逾期罚息风险", "汇兑风险承担方",
    "滞销退货与账扣条款", "我方违约金(%)", "对方违约金(%)", "我方赔偿上限(倍)", "是否互免间接损失",
    "单方无因终止权", "自动续约通知期(天)", "合规召回与数据IP条款", "滞港附加费与不可抗力条款", "条款风险备注"
]
rows1 = []
for c in CONTRACTS_DEF:
    rows1.append([
        c["cid"], c["cname"], c["biz_type"], c["flow_dir"], c["pid"], PARTNER_MAP[c["pid"]]["pname"],
        c["facility_store"], c["skus"], c["currency"], c["orig_amt"],
        c["loss_cov_pct"], c["loss_cond"], c["shrink_pct"], c["claim_days"], c["lien_type"],
        c["juris_type"], c["juris_detail"], c["pay_days"], c["prepay_penalty"], c["fx_bearer"],
        c["ret_price_clause"], c["our_pen_pct"], c["opp_pen_pct"], c["cap_mult"], c["conseq_waiver"],
        c["term_owner"], c["auto_renew_days"], c["comp_ip_clause"], c["demurrage_fm_clause"], c["clause_note"]
    ])
put_table(ws1_tbl, 1, h1, rows1,
          fmts={10: "#,##0.00", 11: "0.0", 13: "0.0", 22: "0.0", 23: "0.0"},
          widths=[10, 34, 12, 12, 10, 26, 20, 24, 9, 15, 14, 20, 13, 14, 22, 24, 26, 11, 22, 22, 26, 12, 12, 13, 12, 20, 14, 30, 32, 38])
wb1.save(os.path.join(ATT, "附件01_跨境待审合同条款明细表.xlsx"))

# --- 附件02：跨境合同风险识别规则矩阵 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 跨境商业合同风险识别规则矩阵（CR-01 ~ CR-10）", 5)
r = put_note(ws2, 3, "判定原则：对10份合同逐份执行CR-01~CR-10全部10条规则；一份合同可同时命中多条规则。")
r = put_note(ws2, r, "豁免边界：门店买断经销（CB-2608）风险在DDP交付转移，豁免CR-01/CR-02/CR-03；海外仓3PL与头程货代不适用商品退货价保，豁免CR-06。")
r = put_note(ws2, r, "合同综合等级与签署映射：合同综合风险等级 = 命中规则最高等级（高>中>低）；高风险→退回修订后复审，中风险→有条件签署，低风险→可签署。")

ws2_r = wb2.create_sheet("风险识别规则(CR-01~CR-10)")
put_table(ws2_r, 1,
          ["规则编号", "规则名称", "风险维度", "适用范围与豁免边界", "高风险判定条件", "中风险判定条件",
           "低风险判定条件", "通过判定条件", "公司标准基准", "高风险敞口系数", "中风险敞口系数", "低风险敞口系数"],
          [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11]] for r in RULES_DEF],
          fmts={10: "0.0%", 11: "0.0%", 12: "0.0%"},
          widths=[9, 22, 14, 30, 36, 36, 32, 34, 36, 13, 13, 13])
wb2.save(os.path.join(ATT, "附件02_跨境合同风险识别规则矩阵.xlsx"))

# --- 附件03：合作方资信与历史履约台账 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, "附件03 · 跨境合作方资信评级与近12个月履约台账（CP-01 ~ CP-10）", 5)
r = put_note(ws3, 3, "口径说明：本附件反映10家合作方的资信评级（A/B+/B/C）、近12个月准时履约/回款率、历史索赔与未决预警情况。")
r = put_note(ws3, r, "作用边界：合作方资信与履约预警作为处置建议中增设保证金/SBLC/冻结争议前置条件的商业佐证，不直接改变CR-01~CR-10条款本身的风险等级判定。")

ws3_p = wb3.create_sheet("合作方资信与履约明细")
put_table(ws3_p, 1,
          ["合作方ID", "合作方名称", "注册地/主要运营地", "业务类别", "资信评级", "近12月准时履约/回款率", "历史索赔次数", "预警标记", "资信与历史履约备注"],
          [[p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7], p[8]] for p in PARTNERS_DEF],
          fmts={6: "0.0%"},
          widths=[10, 28, 22, 12, 10, 18, 12, 22, 50])
wb3.save(os.path.join(ATT, "附件03_合作方资信与历史履约台账.xlsx"))

# --- 附件04：跨境标准条款库与汇率敞口参数 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, "附件04 · 棉朵BloomBaby 跨境标准条款库与多币种汇率敞口参数", 5)
r = put_note(ws4, 3, f"汇率基准（2025-10均值锚点）：USD/CNY = {FX_USD_CNY}，EUR/CNY = {FX_EUR_CNY}。EUR合同折算USD公式：ROUND(EUR * 7.80 / 7.10, 2)。")
r = put_note(ws4, r, "风险敞口测算公式：单项名义敞口USD = ROUND(合同USD折算金额 × 对应规则及等级敞口系数, 2)；合同封顶最大敞口USD = MIN(合同USD折算金额, 合同名义累计敞口USD)。")

ws4_std = wb4.create_sheet("跨境标准条款库")
std_rows = []
for r_def in RULES_DEF:
    std_rows.append([r_def[0], r_def[1], r_def[3], r_def[8], r_def[7]])
put_table(ws4_std, 1,
          ["规则编号", "条款模块", "适用合同类别", "公司红线标准条款（V3.2）", "完全通过标准描述"],
          std_rows, widths=[10, 24, 30, 52, 46])

ws4_fx = wb4.create_sheet("汇率与敞口量化参数")
put_table(ws4_fx, 1,
          ["参数类别", "参数名称", "参数值", "公式与口径说明"],
          [
              ["汇率锚点", "USD/CNY", float(FX_USD_CNY), "USD计价合同 CNY = ROUND(USD * 7.10, 2)"],
              ["汇率锚点", "EUR/CNY", float(FX_EUR_CNY), "EUR计价合同 CNY = ROUND(EUR * 7.80, 2)"],
              ["汇率换算", "EUR -> USD", "7.80/7.10", "EUR计价合同 USD = ROUND(EUR * 7.80 / 7.10, 2)"],
              ["敞口规则", "单项名义敞口USD", "合同USD * 敞口系数", "按命中规则及风险等级取附件02/附件04系数，ROUND保留2位小数"],
              ["敞口规则", "合同封顶最大敞口USD", "MIN(合同USD, 累计名义敞口)", "单份合同最大实际本金暴露上限不超过合同总金额"],
              ["汇总口径", "高风险合同金额占比", "高风险USD / 全批10份USD总额", "分母必须严格取全部10份合同USD折算总额，并显式标注分母"],
          ],
          widths=[14, 22, 24, 62])
wb4.save(os.path.join(ATT, "附件04_跨境标准条款库与汇率敞口参数.xlsx"))

# --- 附件05：历史跨境争议案例与验收标准 ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, "附件05 · 棉朵历史跨境争议案例库与风险识别验收标准", 5)
r = put_note(ws5, 3, f"基准日：{ASOF} | 本附件包含6起棉朵BloomBaby 2024–2025年历史跨境争议案例（仅作谈判处置佐证）与8条权威验收标准（AC-01~AC-08）。")

ws5_case = wb5.create_sheet("历史跨境争议案例(CASE-01~06)")
put_table(ws5_case, 1,
          ["案例编号", "发生年月", "涉及业务类别", "历史争议事件名称", "关联规则", "事件经过与损失教训", "本次对应预警合同", "谈判处置佐证要求"],
          HIST_CASES, widths=[10, 10, 12, 30, 12, 54, 26, 44])

ws5_ac = wb5.create_sheet("评审口径与验收标准(AC-01~AC-08)")
ACCS = [
    ("AC-01", "全量合同与规则覆盖", "10份合同（CB-2601~CB-2610）× 10条规则（CR-01~CR-10）= 100个评估单元须全部给出「高/中/低/通过/不适用(豁免)」结论，不可漏合同或漏规则。"),
    ("AC-02", "豁免边界严格执行", "门店买断经销（CB-2608 LA-P01）风险在DDP交付转移，对CR-01/CR-02/CR-03须判定「不适用(豁免)」；7份3PL/货代对CR-06判定「不适用(豁免)」，合计10项豁免。"),
    ("AC-03", "双币精准折算", "EUR计价合同（CB-2603 €355,000、CB-2606 €284,000）须按EUR/CNY=7.80、USD/CNY=7.10折算为USD $390,000与$312,000，全批总额$3,950,000.00（¥28,045,000.00）。"),
    ("AC-04", "合同等级与签署三档映射", "合同等级取命中规则最高等级（高>中>低）；严格对应三档建议：高风险→退回修订后复审、中风险→有条件签署、低风险→可签署，严禁出现高风险判可签署等矛盾。"),
    ("AC-05", "分母标注与占比精准", "高风险合同占比分母必须明确标注为「全部10份合同USD折算总额（$3,950,000.00）」，高风险合同金额$2,238,000.00占比56.66%（约56.7%）。"),
    ("AC-06", "名义敞口与封顶敞口量化", "按附件02/04规则敞口系数逐项计算名义风险敞口（=ROUND(合同USD×系数,2)），并对单份合同同时计算名义累计敞口与封顶最大敞口（=MIN(合同USD, 累计敞口)）。"),
    ("AC-07", "资信与案例佐证融合", "须结合附件03资信预警（如CP-02/CP-09 C级预警、CP-05留置预警）与附件05 CASE-01~06为至少5份高风险合同提出具体可执行的红线改写及担保/SBLC加严方案。"),
    ("AC-08", "交付物公式联动与可复算", "交付物《跨境商业合同风险识别报告.xlsx》包含6个互相勾稽的Sheet，关键汇总、计数、敞口与折算均采用真实Excel公式（=IF/=ROUND/=SUM/=SUMIFS/=COUNTIFS/=MIN），与附件零误差。"),
]
put_table(ws5_ac, 1, ["验收编号", "验收项", "验收标准与公式口径"], ACCS, widths=[10, 24, 96])
wb5.save(os.path.join(ATT, "附件05_历史跨境争议案例与验收标准.xlsx"))


# ============ 9. 生成多 Sheet 含真实 Excel 公式的交付工作簿 ============
wb_del = openpyxl.Workbook()

# 提前准备各 Sheet 行号锚点（确保公式精准无误）
# Sheet 4 (风险明细清单): 表头行=3, 数据行=4 .. 3+len(HIT_DETAILS), 合计行=4+len(HIT_DETAILS)
r_det_hdr = 3
r_det_start = 4
r_det_end = r_det_start + len(HIT_DETAILS) - 1
r_det_tot = r_det_end + 1

# Sheet 2 (风险识别总表): 表头行=3, 数据行=4 .. 13, 合计行=14
r_tot_hdr = 3
r_tot_start = 4
r_tot_end = 13
r_tot_tot = 14

# Sheet 3 (条款核验矩阵): 表头行=3, 合同行=4 .. 13, 规则维度汇总行=14 .. 19
r_mat_hdr = 3
r_mat_start = 4
r_mat_end = 13

# --- Sheet 1: 汇总指标 (先建占位，最后填充跨表公式) ---
ws_kpi = wb_del.active
ws_kpi.title = "汇总指标"

# --- Sheet 2: 风险识别总表 ---
ws_sum = wb_del.create_sheet("风险识别总表")
write_title(ws_sum, f"棉朵BloomBaby 2026 Q1 跨境待审合同风险识别总表（基准{ASOF} · USD主口径）", 20)
put_note(ws_sum, 2, "本表所有汇总数、多币折算、命中计数、风险等级、风险敞口与签署建议均通过Excel公式联动「风险明细清单」与「条款核验矩阵」。")
h_sum = [
    "合同编号", "合同名称", "业务类别", "结算方向", "合作方名称", "计价币种", "原币合同金额",
    "USD折算金额", "CNY折算金额", "高风险命中", "中风险命中", "低风险命中", "总命中项",
    "适用通过数", "不适用豁免数", "合同综合风险等级", "名义累计风险敞口(USD)",
    "封顶最大风险敞口(USD)", "封顶最大风险敞口(CNY)", "签署建议结论"
]
rows_sum = []
for idx, cs in enumerate(CONTRACT_SUMS):
    rr = r_tot_start + idx
    rows_sum.append([
        cs["cid"], cs["cname"], cs["biz_type"], cs["flow_dir"], cs["pname"], cs["currency"], cs["orig_amt"],
        f'=IF(F{rr}="USD",G{rr},ROUND(G{rr}*7.80/7.10,2))',
        f'=IF(F{rr}="USD",ROUND(G{rr}*7.10,2),ROUND(G{rr}*7.80,2))',
        f'=COUNTIFS(\'风险明细清单\'!$A${r_det_start}:$A${r_det_end},A{rr},\'风险明细清单\'!$G${r_det_start}:$G${r_det_end},"高风险")',
        f'=COUNTIFS(\'风险明细清单\'!$A${r_det_start}:$A${r_det_end},A{rr},\'风险明细清单\'!$G${r_det_start}:$G${r_det_end},"中风险")',
        f'=COUNTIFS(\'风险明细清单\'!$A${r_det_start}:$A${r_det_end},A{rr},\'风险明细清单\'!$G${r_det_start}:$G${r_det_end},"低风险")',
        f'=SUM(J{rr}:L{rr})',
        f'=COUNTIF(\'条款核验矩阵\'!C{rr}:L{rr},"通过")',
        f'=COUNTIF(\'条款核验矩阵\'!C{rr}:L{rr},"不适用(豁免)")',
        f'=IF(J{rr}>0,"高风险",IF(K{rr}>0,"中风险","低风险"))',
        f'=SUMIFS(\'风险明细清单\'!$K${r_det_start}:$K${r_det_end},\'风险明细清单\'!$A${r_det_start}:$A${r_det_end},A{rr})',
        f'=MIN(H{rr},Q{rr})',
        f'=ROUND(R{rr}*7.10,2)',
        f'=IF(P{rr}="高风险","退回修订后复审",IF(P{rr}="中风险","有条件签署","可签署"))',
    ])
rows_sum.append([
    "合计", "10份跨境合同全盘合计", "全类别", "全部", "10家合作方", "USD主口径", "—",
    f"=SUM(H{r_tot_start}:H{r_tot_end})", f"=SUM(I{r_tot_start}:I{r_tot_end})",
    f"=SUM(J{r_tot_start}:J{r_tot_end})", f"=SUM(K{r_tot_start}:K{r_tot_end})", f"=SUM(L{r_tot_start}:L{r_tot_end})",
    f"=SUM(M{r_tot_start}:M{r_tot_end})", f"=SUM(N{r_tot_start}:N{r_tot_end})", f"=SUM(O{r_tot_start}:O{r_tot_end})",
    "—", f"=SUM(Q{r_tot_start}:Q{r_tot_end})", f"=SUM(R{r_tot_start}:R{r_tot_end})", f"=SUM(S{r_tot_start}:S{r_tot_end})",
    "5退回/3有条件/2可签"
])
put_table(ws_sum, r_tot_hdr, h_sum, rows_sum,
          fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00", 19: "#,##0.00"},
          widths=[10, 32, 11, 11, 24, 9, 14, 15, 16, 10, 10, 10, 10, 11, 12, 14, 18, 18, 18, 16],
          bold_last=True)

# --- Sheet 3: 条款核验矩阵 ---
ws_mat = wb_del.create_sheet("条款核验矩阵")
write_title(ws_mat, "10份跨境合同 × 10条规则（CR-01~CR-10）全量逐条核验矩阵（100评估单元）", 17)
put_note(ws_mat, 2, "单元格显示各合同在对应规则下的确定性判定结论；右侧及底部汇总栏全部采用=COUNTIF/=SUM公式复算。")
h_mat = ["合同编号", "业务类别"] + [r[0] for r in RULES_DEF] + ["高风险", "中风险", "低风险", "通过", "不适用(豁免)"]
rows_mat = []
for idx, cs in enumerate(CONTRACT_SUMS):
    rr = r_mat_start + idx
    statuses = [s for _, s, _, _ in cs["rules_res"]]
    rows_mat.append(
        [cs["cid"], cs["biz_type"]] + statuses + [
            f'=COUNTIF(C{rr}:L{rr},"高风险")',
            f'=COUNTIF(C{rr}:L{rr},"中风险")',
            f'=COUNTIF(C{rr}:L{rr},"低风险")',
            f'=COUNTIF(C{rr}:L{rr},"通过")',
            f'=COUNTIF(C{rr}:L{rr},"不适用(豁免)")',
        ]
    )
# 底部各规则维度统计行（14..19）
for lbl in ["高风险", "中风险", "低风险", "通过", "不适用(豁免)"]:
    r_vals = [lbl, "分规则统计"]
    for col_i in range(3, 13):
        col_let = get_column_letter(col_i)
        r_vals.append(f'=COUNTIF({col_let}${r_mat_start}:{col_let}${r_mat_end},"{lbl}")')
    for col_i in range(13, 18):
        col_let = get_column_letter(col_i)
        r_vals.append(f"=SUM({col_let}{r_mat_start}:{col_let}{r_mat_end})" if lbl == "高风险" else "")
    rows_mat.append(r_vals)
# Row 19: 规则检查单元总数校验行
check_row = ["合计校验", "10份合同/规则"]
for col_i in range(3, 13):
    col_let = get_column_letter(col_i)
    check_row.append(f"=SUM({col_let}14:{col_let}18)")
check_row += [
    f"=SUM(M{r_mat_start}:M{r_mat_end})",
    f"=SUM(N{r_mat_start}:N{r_mat_end})",
    f"=SUM(O{r_mat_start}:O{r_mat_end})",
    f"=SUM(P{r_mat_start}:P{r_mat_end})",
    f"=SUM(Q{r_mat_start}:Q{r_mat_end})",
]
rows_mat.append(check_row)
put_table(ws_mat, r_mat_hdr, h_mat, rows_mat,
          widths=[11, 13] + [13] * 10 + [9, 9, 9, 9, 13], bold_last=True)

# 矩阵上色增强可读性
for r_i in range(r_mat_start, r_mat_end + 1):
    for c_i in range(3, 13):
        cell = ws_mat.cell(row=r_i, column=c_i)
        if cell.value == "高风险":
            cell.fill = HIGH_FILL
        elif cell.value == "中风险":
            cell.fill = MED_FILL
        elif cell.value == "低风险":
            cell.fill = LOW_FILL

# --- Sheet 4: 风险明细清单 ---
ws_det = wb_del.create_sheet("风险明细清单")
write_title(ws_det, f"跨境合同风险命中明细清单（共{len(HIT_DETAILS)}项触发明细，逐条含申报值vs标准基准与敞口公式）", 14)
put_note(ws_det, 2, "本表列出全部触发高/中/低风险的规则明细；合同USD金额、单项名义敞口USD/CNY均由公式自动关联计算。")
h_det = [
    "合同编号", "合同名称", "业务类别", "规则编号", "规则名称", "风险维度", "风险等级",
    "合同申报条款值", "合同USD折算金额", "敞口系数", "单项名义敞口(USD)", "单项名义敞口(CNY)",
    "公司标准基准", "修改与谈判方向"
]
rows_det = []
for idx, h in enumerate(HIT_DETAILS):
    rr = r_det_start + idx
    rows_det.append([
        h["cid"], h["cname"], h["biz_type"], h["rule_id"], h["rule_name"], h["domain"], h["severity"],
        h["declared"],
        f"=SUMIFS('风险识别总表'!$H${r_tot_start}:$H${r_tot_end},'风险识别总表'!$A${r_tot_start}:$A${r_tot_end},A{rr})",
        h["coef"],
        f"=ROUND(I{rr}*J{rr},2)",
        f"=ROUND(K{rr}*7.10,2)",
        h["baseline"], h["revision"]
    ])
rows_det.append([
    "合计", f"共{len(HIT_DETAILS)}项风险命中明细", "全部", "—", "—", "全维度", "全部等级",
    "—", "—", "—", f"=SUM(K{r_det_start}:K{r_det_end})", f"=SUM(L{r_det_start}:L{r_det_end})",
    "—", "全部高/中风险项须在签署前完成修订或书面豁免确认"
])
put_table(ws_det, r_det_hdr, h_det, rows_det,
          fmts={9: "#,##0.00", 10: "0.0%", 11: "#,##0.00", 12: "#,##0.00"},
          widths=[10, 30, 11, 9, 20, 13, 10, 34, 15, 10, 16, 16, 36, 42], bold_last=True)

# --- Sheet 5: 风险分级与维度汇总 ---
ws_agg = wb_del.create_sheet("风险分级与维度汇总")
write_title(ws_agg, "风险分级汇总、规则分布及业务类别/币种多维剖析（全公式自动汇总）", 9)
put_note(ws_agg, 2, "全部占比均明确标注分母（合同金额占比分母=全部10份合同USD折算总额；单元占比分母=100个评估单元或70个命中项）。")

# 表5A: 按合同风险等级汇总 (hdr=4, data=5..7, total=8)
ws_agg.cell(row=3, column=1, value="表5A：按合同综合风险等级与签署建议汇总（分母=全部10份合同）").font = SECT_FONT
r_5a_hdr = 4
r_5a_start = 5
r_5a_end = 7
r_5a_tot = 8
rows_5a = []
for idx, (g_lbl, s_lbl) in enumerate([("高风险", "退回修订后复审"), ("中风险", "有条件签署"), ("低风险", "可签署")]):
    rr = r_5a_start + idx
    rows_5a.append([
        g_lbl,
        f"=COUNTIF('风险识别总表'!$P${r_tot_start}:$P${r_tot_end},A{rr})",
        f"=B{rr}/$B${r_5a_tot}",
        f"=SUMIFS('风险识别总表'!$H${r_tot_start}:$H${r_tot_end},'风险识别总表'!$P${r_tot_start}:$P${r_tot_end},A{rr})",
        f"=D{rr}/$D${r_5a_tot}",
        f"=SUMIFS('风险识别总表'!$I${r_tot_start}:$I${r_tot_end},'风险识别总表'!$P${r_tot_start}:$P${r_tot_end},A{rr})",
        f"=SUMIFS('风险识别总表'!$Q${r_tot_start}:$Q${r_tot_end},'风险识别总表'!$P${r_tot_start}:$P${r_tot_end},A{rr})",
        f"=SUMIFS('风险识别总表'!$R${r_tot_start}:$R${r_tot_end},'风险识别总表'!$P${r_tot_start}:$P${r_tot_end},A{rr})",
        s_lbl
    ])
rows_5a.append([
    "全批合计",
    f"=SUM(B{r_5a_start}:B{r_5a_end})", f"=SUM(C{r_5a_start}:C{r_5a_end})",
    f"=SUM(D{r_5a_start}:D{r_5a_end})", f"=SUM(E{r_5a_start}:E{r_5a_end})",
    f"=SUM(F{r_5a_start}:F{r_5a_end})", f"=SUM(G{r_5a_start}:G{r_5a_end})",
    f"=SUM(H{r_5a_start}:H{r_5a_end})", "5退回/3有条件/2可签"
])
end_5a = put_table(ws_agg, r_5a_hdr,
                   ["合同风险等级", "合同份数", "占总份数比", "合同USD总额", "占总金额比(分母=全批10份)",
                    "合同CNY总额", "名义累计敞口(USD)", "封顶最大敞口(USD)", "对应签署建议"],
                   rows_5a,
                   fmts={3: "0.0%", 4: "#,##0.00", 5: "0.00%", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"},
                   widths=[14, 10, 12, 16, 22, 16, 18, 18, 22], bold_last=True)

# 表5B: 按风险命中项等级汇总
r_5b_title = end_5a + 2
ws_agg.cell(row=r_5b_title, column=1, value="表5B：100个评估单元（10合同×10规则）判定分布与名义敞口汇总").font = SECT_FONT
r_5b_hdr = r_5b_title + 1
r_5b_start = r_5b_hdr + 1
r_5b_tot_hit = r_5b_start + 3
r_5b_tot_all = r_5b_start + 6
rows_5b = []
for idx, sev_lbl in enumerate(["高风险", "中风险", "低风险"]):
    rr = r_5b_start + idx
    rows_5b.append([
        sev_lbl,
        f"=COUNTIF('风险明细清单'!$G${r_det_start}:$G${r_det_end},A{rr})",
        f"=B{rr}/$B${r_5b_tot_hit}",
        f"=B{rr}/$B${r_5b_tot_all}",
        f"=SUMIFS('风险明细清单'!$K${r_det_start}:$K${r_det_end},'风险明细清单'!$G${r_det_start}:$G${r_det_end},A{rr})",
        f"=SUMIFS('风险明细清单'!$L${r_det_start}:$L${r_det_end},'风险明细清单'!$G${r_det_start}:$G${r_det_end},A{rr})",
        f"=E{rr}/$E${r_5b_tot_hit}",
        "触发修订/条件签署项"
    ])
rows_5b.append([
    "风险命中合计", f"=SUM(B{r_5b_start}:B{r_5b_start+2})", f"=SUM(C{r_5b_start}:C{r_5b_start+2})",
    f"=SUM(D{r_5b_start}:D{r_5b_start+2})", f"=SUM(E{r_5b_start}:E{r_5b_start+2})",
    f"=SUM(F{r_5b_start}:F{r_5b_start+2})", f"=SUM(G{r_5b_start}:G{r_5b_start+2})",
    "分母=70项风险命中"
])
rows_5b.append([
    "适用通过", f"='风险识别总表'!N{r_tot_tot}", "—", f"=B{r_5b_start+4}/$B${r_5b_tot_all}", 0, 0, 0, "完全符合公司标准"
])
rows_5b.append([
    "不适用(豁免)", f"='风险识别总表'!O{r_tot_tot}", "—", f"=B{r_5b_start+5}/$B${r_5b_tot_all}", 0, 0, 0, "买断免CR-01~03 / 物流免CR-06"
])
rows_5b.append([
    "全量评估单元合计", f"=B{r_5b_tot_hit}+B{r_5b_start+4}+B{r_5b_start+5}", "—",
    f"=B{r_5b_tot_all}/$B${r_5b_tot_all}", f"=E{r_5b_tot_hit}", f"=F{r_5b_tot_hit}", 1.0, "10合同×10规则=100单元"
])
end_5b = put_table(ws_agg, r_5b_hdr,
                   ["核验判定等级", "项数", "占命中70项比", "占全量100单元比", "名义敞口USD", "名义敞口CNY", "占总名义敞口比", "说明"],
                   rows_5b,
                   fmts={3: "0.0%", 4: "0.0%", 5: "#,##0.00", 6: "#,##0.00", 7: "0.0%"}, bold_last=True)

# 表5C: 按规则维度 (CR-01~CR-10) 汇总
r_5c_title = end_5b + 2
ws_agg.cell(row=r_5c_title, column=1, value="表5C：按风险规则维度（CR-01 ~ CR-10）命中分布与敞口汇总").font = SECT_FONT
r_5c_hdr = r_5c_title + 1
r_5c_start = r_5c_hdr + 1
r_5c_end = r_5c_start + len(RULES_DEF) - 1
r_5c_tot = r_5c_end + 1
rows_5c = []
for idx, r_def in enumerate(RULES_DEF):
    rr = r_5c_start + idx
    mat_col = get_column_letter(3 + idx)
    rows_5c.append([
        r_def[0], r_def[1],
        f"=COUNTIFS('风险明细清单'!$D${r_det_start}:$D${r_det_end},A{rr},'风险明细清单'!$G${r_det_start}:$G${r_det_end},\"高风险\")",
        f"=COUNTIFS('风险明细清单'!$D${r_det_start}:$D${r_det_end},A{rr},'风险明细清单'!$G${r_det_start}:$G${r_det_end},\"中风险\")",
        f"=COUNTIFS('风险明细清单'!$D${r_det_start}:$D${r_det_end},A{rr},'风险明细清单'!$G${r_det_start}:$G${r_det_end},\"低风险\")",
        f"=SUM(C{rr}:E{rr})",
        f"='条款核验矩阵'!{mat_col}17",
        f"='条款核验矩阵'!{mat_col}18",
        f"=SUMIFS('风险明细清单'!$K${r_det_start}:$K${r_det_end},'风险明细清单'!$D${r_det_start}:$D${r_det_end},A{rr})",
    ])
rows_5c.append([
    "合计", "CR-01~CR-10 全部规则",
    f"=SUM(C{r_5c_start}:C{r_5c_end})", f"=SUM(D{r_5c_start}:D{r_5c_end})", f"=SUM(E{r_5c_start}:E{r_5c_end})",
    f"=SUM(F{r_5c_start}:F{r_5c_end})", f"=SUM(G{r_5c_start}:G{r_5c_end})", f"=SUM(H{r_5c_start}:H{r_5c_end})",
    f"=SUM(I{r_5c_start}:I{r_5c_end})"
])
end_5c = put_table(ws_agg, r_5c_hdr,
                   ["规则编号", "规则名称", "高风险命中", "中风险命中", "低风险命中", "总命中数", "通过数", "豁免数", "名义风险敞口(USD)"],
                   rows_5c, fmts={9: "#,##0.00"}, bold_last=True)

# 表5D: 按业务类别与币种拆分
r_5d_title = end_5c + 2
ws_agg.cell(row=r_5d_title, column=1, value="表5D：按业务类别与计价币种拆分汇总").font = SECT_FONT
r_5d_hdr = r_5d_title + 1
r_5d_start = r_5d_hdr + 1
biz_list = ["海外仓3PL", "头程货代", "门店经销", "门店代销"]
rows_5d = []
for idx, bz in enumerate(biz_list):
    rr = r_5d_start + idx
    rows_5d.append([
        "业务类别", bz,
        f"=COUNTIF('风险识别总表'!$C${r_tot_start}:$C${r_tot_end},B{rr})",
        f"=COUNTIFS('风险识别总表'!$C${r_tot_start}:$C${r_tot_end},B{rr},'风险识别总表'!$P${r_tot_start}:$P${r_tot_end},\"高风险\")",
        f"=SUMIFS('风险识别总表'!$H${r_tot_start}:$H${r_tot_end},'风险识别总表'!$C${r_tot_start}:$C${r_tot_end},B{rr})",
        f"=SUMIFS('风险识别总表'!$I${r_tot_start}:$I${r_tot_end},'风险识别总表'!$C${r_tot_start}:$C${r_tot_end},B{rr})",
        f"=SUMIFS('风险识别总表'!$R${r_tot_start}:$R${r_tot_end},'风险识别总表'!$C${r_tot_start}:$C${r_tot_end},B{rr})",
        f"=E{rr}/'风险识别总表'!$H${r_tot_tot}",
    ])
for idx_c, cur in enumerate(["USD", "EUR"]):
    rr = r_5d_start + 4 + idx_c
    rows_5d.append([
        "计价币种", cur,
        f"=COUNTIF('风险识别总表'!$F${r_tot_start}:$F${r_tot_end},B{rr})",
        f"=COUNTIFS('风险识别总表'!$F${r_tot_start}:$F${r_tot_end},B{rr},'风险识别总表'!$P${r_tot_start}:$P${r_tot_end},\"高风险\")",
        f"=SUMIFS('风险识别总表'!$H${r_tot_start}:$H${r_tot_end},'风险识别总表'!$F${r_tot_start}:$F${r_tot_end},B{rr})",
        f"=SUMIFS('风险识别总表'!$I${r_tot_start}:$I${r_tot_end},'风险识别总表'!$F${r_tot_start}:$F${r_tot_end},B{rr})",
        f"=SUMIFS('风险识别总表'!$R${r_tot_start}:$R${r_tot_end},'风险识别总表'!$F${r_tot_start}:$F${r_tot_end},B{rr})",
        f"=E{rr}/'风险识别总表'!$H${r_tot_tot}",
    ])
put_table(ws_agg, r_5d_hdr,
          ["分类维度", "分项名称", "合同份数", "高风险份数", "合同USD金额", "合同CNY金额", "封顶最大敞口(USD)", "占全批USD比"],
          rows_5d, fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00%"})

# --- Sheet 6: 处置建议与谈判优先级 ---
ws_act = wb_del.create_sheet("处置建议与谈判优先级")
write_title(ws_act, "处置建议、资信案例佐证与谈判优先级队列（P0→P1→P2）", 11)
put_note(ws_act, 2, "排序依据：风险等级（高>中>低）→ 高风险命中数降序 → 封顶最大敞口USD降序 → 合同编号升序；融合附件03合作方资信与附件05历史争议案例。")
h_act = [
    "优先级", "合同编号", "合同名称", "合作方及资信评级", "近12月履约与预警(附件03)",
    "合同USD金额", "风险等级", "高/中/低命中", "封顶最大敞口(USD)", "关联历史案例(附件05)", "签署结论与可执行修订/加严方案"
]
rows_act = []
for idx, cs in enumerate(PRIO_SORTED):
    rr = 4 + idx
    rows_act.append([
        cs["prio_code"], cs["cid"], cs["cname"],
        f"{cs['pname']}（{cs['rating']}级）",
        f"准时率{cs['ontime_rate']*100:.1f}% / {cs['alert_flag']}",
        f"=SUMIFS('风险识别总表'!$H${r_tot_start}:$H${r_tot_end},'风险识别总表'!$A${r_tot_start}:$A${r_tot_end},B{rr})",
        f"=INDEX('风险识别总表'!$P${r_tot_start}:$P${r_tot_end},MATCH(B{rr},'风险识别总表'!$A${r_tot_start}:$A${r_tot_end},0))",
        f"{cs['cnt_high']}/{cs['cnt_med']}/{cs['cnt_low']}",
        f"=SUMIFS('风险识别总表'!$R${r_tot_start}:$R${r_tot_end},'风险识别总表'!$A${r_tot_start}:$A${r_tot_end},B{rr})",
        cs["case_ref"],
        f"【{cs['sign_advice']}】{cs['action_plan']}"
    ])
put_table(ws_act, 3, h_act, rows_act,
          fmts={6: "#,##0.00", 9: "#,##0.00"},
          widths=[9, 10, 32, 26, 26, 15, 11, 12, 17, 22, 64])

# --- 回填 Sheet 1: 汇总指标 (全部跨表公式链接) ---
write_title(ws_kpi, f"棉朵BloomBaby 2026 Q1 跨境合同风险识别汇总指标（基准{ASOF}）", 4)
put_note(ws_kpi, 2, f"主核算币种USD；汇率锚点 USD/CNY={FX_USD_CNY}、EUR/CNY={FX_EUR_CNY}。本表数值均通过公式动态引用下游明细与汇总表。")
kpi_rows = [
    ["待审跨境合同总份数", f"=COUNT('风险识别总表'!G{r_tot_start}:G{r_tot_end})", "—", "海外仓3PL(4)+头程货代(3)+北美合作店经销代销(3)"],
    ["合同USD折算总额", f"='风险识别总表'!H{r_tot_tot}", f"='风险识别总表'!I{r_tot_tot}", "USD 8份 + EUR 2份按7.80/7.10实时折算"],
    ["高风险合同份数（退回修订后复审）", f"='风险分级与维度汇总'!B{r_5a_start}", "—", "CB-2602/CB-2603/CB-2605/CB-2609/CB-2610"],
    ["中风险合同份数（有条件签署）", f"='风险分级与维度汇总'!B{r_5a_start+1}", "—", "CB-2601/CB-2606/CB-2607"],
    ["低风险合同份数（可签署）", f"='风险分级与维度汇总'!B{r_5a_start+2}", "—", "CB-2604(英国仓) / CB-2608(LA-P01买断)"],
    ["高风险合同USD总额", f"='风险分级与维度汇总'!D{r_5a_start}", f"='风险分级与维度汇总'!F{r_5a_start}", "退回修订合同涉及的总签约标的额"],
    ["高风险合同金额占比（分母=全批10份）", f"='风险分级与维度汇总'!E{r_5a_start}", "—", "分母=全部10份合同USD总额($3,950,000.00)"],
    ["规则核验总单元数（10×10）", f"='风险分级与维度汇总'!B{r_5b_tot_all}", "—", "含70命中 + 20适用通过 + 10不适用豁免"],
    ["风险命中总数", f"='风险分级与维度汇总'!B{r_5b_tot_hit}", "—", "1份合同可命中多条规则（不含通过与豁免）"],
    ["高风险规则命中数", f"='风险分级与维度汇总'!B{r_5b_start}", "—", "触发红线修订条款数"],
    ["中风险规则命中数", f"='风险分级与维度汇总'!B{r_5b_start+1}", "—", "触发有条件书面确认条款数"],
    ["低风险规则命中数", f"='风险分级与维度汇总'!B{r_5b_start+2}", "—", "触发台账提示监控条款数"],
    ["名义累计风险敞口总额", f"='风险识别总表'!Q{r_tot_tot}", f"=ROUND(B16*7.10,2)", "各单项命中规则名义敞口直接累加"],
    ["封顶最大实际敞口总额", f"='风险识别总表'!R{r_tot_tot}", f"='风险识别总表'!S{r_tot_tot}", "单份合同按MIN(合同USD, 累计敞口)封顶后汇总"],
]
put_table(ws_kpi, 3, ["核心指标", "USD / 计数 / 比率", "CNY等值(7.10)", "口径与业务解读"], kpi_rows,
          widths=[34, 20, 20, 56])
for rr in (5, 9, 16, 17):
    ws_kpi.cell(row=rr, column=2).number_format = "#,##0.00"
    if rr in (5, 9, 16, 17):
        ws_kpi.cell(row=rr, column=3).number_format = "#,##0.00"
for rr in (4, 6, 7, 8, 11, 12, 13, 14, 15):
    ws_kpi.cell(row=rr, column=2).number_format = "#,##0"
ws_kpi.cell(row=10, column=2).number_format = "0.00%"

del_path = os.path.join(DEL, "跨境商业合同风险识别报告.xlsx")
wb_del.save(del_path)


# ============ 10. 独立回读验证（从磁盘附件重算并检验交付物公式） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_跨境待审合同条款明细表.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_跨境合同风险识别规则矩阵.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_合作方资信与历史履约台账.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_跨境标准条款库与汇率敞口参数.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_历史跨境争议案例与验收标准.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=False)

    # 1. 回读附件01并独立复算金额与全部10条规则
    c_rows = list(w1["待审合同条款主表"].iter_rows(min_row=2, values_only=True))
    assert len(c_rows) == 10
    r_rows = list(w2["风险识别规则(CR-01~CR-10)"].iter_rows(min_row=2, values_only=True))
    assert len(r_rows) == 10
    p_rows = list(w3["合作方资信与履约明细"].iter_rows(min_row=2, values_only=True))
    assert len(p_rows) == 10
    assert len(list(w4["跨境标准条款库"].iter_rows(min_row=2, values_only=True))) == 10
    assert len(list(w5["历史跨境争议案例(CASE-01~06)"].iter_rows(min_row=2, values_only=True))) == 6

    disk_coef = {r[0]: {"高风险": r[9], "中风险": r[10], "低风险": r[11]} for r in r_rows}
    disk_total_usd = Decimal("0.00")
    disk_high_usd = Decimal("0.00")
    disk_hits = Counter()
    disk_nom_exp = Decimal("0.00")

    for row in c_rows:
        cid, _, biz, fdir, pid, _, _, _, cur, orig_amt = row[:10]
        u, _ = convert_to_usd_cny(cur, orig_amt)
        disk_total_usd += Decimal(str(u))
        c_dict = {
            "cid": cid, "biz_type": biz, "flow_dir": fdir,
            "loss_cov_pct": row[10], "loss_cond": row[11],
            "shrink_pct": row[12], "claim_days": row[13],
            "lien_type": row[14], "juris_type": row[15], "juris_detail": row[16],
            "pay_days": row[17], "prepay_penalty": row[18], "fx_bearer": row[19],
            "ret_price_clause": row[20], "our_pen_pct": row[21], "opp_pen_pct": row[22],
            "cap_mult": row[23], "conseq_waiver": row[24],
            "term_owner": row[25], "auto_renew_days": row[26],
            "comp_ip_clause": row[27], "demurrage_fm_clause": row[28]
        }
        r_res = eval_contract_rules(c_dict)
        has_high = any(s == "高风险" for _, s, _, _ in r_res)
        if has_high:
            disk_high_usd += Decimal(str(u))
        for rid, s, _, _ in r_res:
            disk_hits[s] += 1
            if s in ("高风险", "中风险", "低风险"):
                disk_nom_exp += Decimal(str(f2(Decimal(str(u)) * Decimal(str(disk_coef[rid][s])))))

    assert f2(disk_total_usd) == sum2(x["usd_amt"] for x in CONTRACT_SUMS)
    assert f2(disk_high_usd) == sum2(x["usd_amt"] for x in CONTRACT_SUMS if x["risk_grade"] == "高风险")
    assert disk_hits["高风险"] == sum(x["cnt_high"] for x in CONTRACT_SUMS)
    assert disk_hits["中风险"] == sum(x["cnt_med"] for x in CONTRACT_SUMS)
    assert disk_hits["低风险"] == sum(x["cnt_low"] for x in CONTRACT_SUMS)
    assert disk_hits["通过"] == sum(x["cnt_pass"] for x in CONTRACT_SUMS)
    assert disk_hits["不适用(豁免)"] == sum(x["cnt_exempt"] for x in CONTRACT_SUMS)
    assert f2(disk_nom_exp) == sum2(x["nom_exp_usd"] for x in CONTRACT_SUMS)

    # 2. 检查交付物6个Sheet都真实存在且含Excel公式
    assert wd.sheetnames == ["汇总指标", "风险识别总表", "条款核验矩阵", "风险明细清单", "风险分级与维度汇总", "处置建议与谈判优先级"]
    f_counts = {}
    for sname in wd.sheetnames:
        ws = wd[sname]
        cnt = 0
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    assert not any(err in val for err in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!")), f"Bad formula in {sname}: {val}"
                    cnt += 1
        assert cnt > 0, f"Sheet {sname} has no Excel formulas!"
        f_counts[sname] = cnt
    return f_counts


formula_counts = verify_from_disk()


# ============ 11. 汇总统计写入 tmp/stats.json ============
tot_usd = sum2(x["usd_amt"] for x in CONTRACT_SUMS)
tot_cny = sum2(x["cny_amt"] for x in CONTRACT_SUMS)
grade_stats = {}
for g in ["高风险", "中风险", "低风险"]:
    sub = [x for x in CONTRACT_SUMS if x["risk_grade"] == g]
    g_usd = sum2(x["usd_amt"] for x in sub)
    grade_stats[g] = {
        "count": len(sub),
        "cids": [x["cid"] for x in sub],
        "usd": g_usd,
        "cny": sum2(x["cny_amt"] for x in sub),
        "pct_of_total_usd": round(g_usd / tot_usd * 100, 2),
        "nom_exp_usd": sum2(x["nom_exp_usd"] for x in sub),
        "cap_exp_usd": sum2(x["cap_exp_usd"] for x in sub),
    }

hit_counts = {
    "高风险": sum(x["cnt_high"] for x in CONTRACT_SUMS),
    "中风险": sum(x["cnt_med"] for x in CONTRACT_SUMS),
    "低风险": sum(x["cnt_low"] for x in CONTRACT_SUMS),
    "总命中": len(HIT_DETAILS),
    "适用通过": sum(x["cnt_pass"] for x in CONTRACT_SUMS),
    "不适用豁免": sum(x["cnt_exempt"] for x in CONTRACT_SUMS),
    "全量评估单元": len(EVAL_CELLS),
}

tot_nom_exp_usd = sum2(x["nom_exp_usd"] for x in CONTRACT_SUMS)
tot_nom_exp_cny = usd_to_cny(tot_nom_exp_usd)
tot_cap_exp_usd = sum2(x["cap_exp_usd"] for x in CONTRACT_SUMS)
tot_cap_exp_cny = sum2(x["cap_exp_cny"] for x in CONTRACT_SUMS)

rule_stats = {}
for r_def in RULES_DEF:
    rid = r_def[0]
    rh = [h for h in HIT_DETAILS if h["rule_id"] == rid]
    ex_cnt = sum(1 for e in EVAL_CELLS if e["rule_id"] == rid and e["status"] == "不适用(豁免)")
    ps_cnt = sum(1 for e in EVAL_CELLS if e["rule_id"] == rid and e["status"] == "通过")
    rule_stats[rid] = {
        "rule_name": r_def[1],
        "high": sum(1 for h in rh if h["severity"] == "高风险"),
        "med": sum(1 for h in rh if h["severity"] == "中风险"),
        "low": sum(1 for h in rh if h["severity"] == "低风险"),
        "total_hits": len(rh),
        "pass": ps_cnt,
        "exempt": ex_cnt,
        "nom_exp_usd": sum2(h["exp_usd"] for h in rh),
        "nom_exp_cny": sum2(h["exp_cny"] for h in rh),
    }

biz_stats = {}
for bz in ["海外仓3PL", "头程货代", "门店经销", "门店代销"]:
    sub = [x for x in CONTRACT_SUMS if x["biz_type"] == bz]
    b_usd = sum2(x["usd_amt"] for x in sub)
    biz_stats[bz] = {
        "count": len(sub),
        "high_count": sum(1 for x in sub if x["risk_grade"] == "高风险"),
        "usd": b_usd,
        "cny": sum2(x["cny_amt"] for x in sub),
        "cap_exp_usd": sum2(x["cap_exp_usd"] for x in sub),
        "pct_of_total_usd": round(b_usd / tot_usd * 100, 2),
    }

cur_stats = {}
for cur in ["USD", "EUR"]:
    sub = [x for x in CONTRACT_SUMS if x["currency"] == cur]
    c_usd = sum2(x["usd_amt"] for x in sub)
    cur_stats[cur] = {
        "count": len(sub),
        "orig_amt": sum2(x["orig_amt"] for x in sub),
        "usd": c_usd,
        "cny": sum2(x["cny_amt"] for x in sub),
        "cap_exp_usd": sum2(x["cap_exp_usd"] for x in sub),
        "pct_of_total_usd": round(c_usd / tot_usd * 100, 2),
    }

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "fx_usd_cny": float(FX_USD_CNY),
        "fx_eur_cny": float(FX_EUR_CNY),
        "contracts_total": len(CONTRACTS_DEF),
        "rules_total": len(RULES_DEF),
        "eval_cells_total": len(EVAL_CELLS),
        "portfolio_usd": tot_usd,
        "portfolio_cny": tot_cny,
    },
    "hit_counts": hit_counts,
    "grade_stats": grade_stats,
    "exposure_totals": {
        "nom_exp_usd": tot_nom_exp_usd,
        "nom_exp_cny": tot_nom_exp_cny,
        "cap_exp_usd": tot_cap_exp_usd,
        "cap_exp_cny": tot_cap_exp_cny,
    },
    "rule_stats": rule_stats,
    "biz_stats": biz_stats,
    "cur_stats": cur_stats,
    "contracts": [
        {
            "cid": cs["cid"], "cname": cs["cname"], "biz_type": cs["biz_type"],
            "facility_store": cs["facility_store"], "currency": cs["currency"], "orig_amt": cs["orig_amt"],
            "usd_amt": cs["usd_amt"], "cny_amt": cs["cny_amt"],
            "cnt_high": cs["cnt_high"], "cnt_med": cs["cnt_med"], "cnt_low": cs["cnt_low"],
            "cnt_hits": cs["cnt_hits"], "cnt_pass": cs["cnt_pass"], "cnt_exempt": cs["cnt_exempt"],
            "risk_grade": cs["risk_grade"], "sign_advice": cs["sign_advice"],
            "nom_exp_usd": cs["nom_exp_usd"], "cap_exp_usd": cs["cap_exp_usd"],
            "prio_code": cs["prio_code"], "rating": cs["rating"], "alert_flag": cs["alert_flag"],
            "case_ref": cs["case_ref"],
        }
        for cs in PRIO_SORTED
    ],
    "deliverable_formula_counts": formula_counts,
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", [(fn, os.path.getsize(os.path.join(ATT, fn))) for fn in sorted(os.listdir(ATT))])
print("Deliverables:", [(fn, os.path.getsize(os.path.join(DEL, fn))) for fn in sorted(os.listdir(DEL))])
print("Portfolio USD:", tot_usd, "CNY:", tot_cny)
print("Hits:", hit_counts)
print("Grades:", grade_stats)
print("Exposure totals:", stats["exposure_totals"])
print("Formula counts:", formula_counts)
