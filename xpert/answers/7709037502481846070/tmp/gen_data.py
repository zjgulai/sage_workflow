#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037502481846070 商业合同与争议工作流 > 跟踪合同审批状态（P1，meta_hit=true）
场景：2026 Q2 618 与 Prime Day 双大促前夕（基准日 2026-05-10）棉朵BloomBaby 20 份在审商业合同
      （MCN 营销 / 跨境海外仓物流 / 直营门店 SH-S01·CD-S01 工程 / IT SaaS）全链路审批状态跟踪、
      节点 SLA 超时分级督办、审批人瓶颈分析与未签金额敞口报告（CNY 统一折算含 USD/CNY=7.10、EUR/CNY=7.80）。
产出：attachments/ 5 份 .xlsx + deliverables/ 1 份多 Sheet 含真实 Excel 公式 .xlsx + tmp/stats.json
"""
import datetime
import json
import os
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import HDR_FONT, autowidth, pct, style_header, wrap_all, write_title

TID = "7709037502481846070"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF_DATE = datetime.date(2026, 5, 10)
ASOF_STR = ASOF_DATE.strftime("%Y-%m-%d")

FX_RATES = {
    "CNY": Decimal("1.00"),
    "USD": Decimal("7.10"),
    "EUR": Decimal("7.80"),
}


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def to_cny(orig_amt, currency):
    rate = FX_RATES[currency]
    return float((Decimal(str(orig_amt)) * rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def dt(y, m, d):
    return datetime.date(y, m, d)


# ============ 1. 审批节点、SLA、层级矩阵与审批人资源池（附件03 源数据） ============
NODES = ["部门负责人初审", "财务BP核算", "法务合规审查", "分管VP审批", "总经理终批"]
NODE_SLA = {
    "部门负责人初审": 3,
    "财务BP核算": 4,
    "法务合规审查": 6,
    "分管VP审批": 5,
    "总经理终批": 4,
}

TIERS = [
    ("T1", "常规小额", "CNY <= 100,000.00", 0.0, 100000.0, ["部门负责人初审", "财务BP核算", "法务合规审查"], "标准3节点审批链"),
    ("T2", "中额重点", "100,000.00 < CNY <= 500,000.00", 100000.0, 500000.0, ["部门负责人初审", "财务BP核算", "法务合规审查", "分管VP审批"], "标准4节点审批链"),
    ("T3", "大额重大", "500,000.00 < CNY <= 1,500,000.00", 500000.0, 1500000.0, ["部门负责人初审", "财务BP核算", "法务合规审查", "分管VP审批", "总经理终批"], "标准5节点审批链"),
    ("T4", "战略特批", "CNY > 1,500,000.00", 1500000.0, float("inf"), ["部门负责人初审", "财务BP核算", "法务合规审查", "分管VP审批", "总经理终批"], "5节点+战略特批会签标识"),
]
TIER_CHAINS = {t[0]: t[5] for t in TIERS}

APPROVERS = [
    ("APR-01", "陈志远(营销总监)", "部门负责人初审", "品牌内容营销中心", 4, "正常在岗", "负责MCN达人及内容营销初审"),
    ("APR-02", "陆建国(供应链总监)", "部门负责人初审", "跨境商品与供应链中心", 4, "正常在岗", "负责跨境海外仓物流及补货协议初审"),
    ("APR-03", "孙文静(新零售与IT总监)", "部门负责人初审", "国内新零售门店部 / 数智技术与信息部", 4, "正常在岗", "负责SH-S01/CD-S01工程及IT SaaS初审"),
    ("APR-04", "林婉清(财务BP)", "财务BP核算", "全公司（国内+跨境双线统筹）", 3, "高负荷兼任", "同时承担618及Prime Day专项预算审核，周产能仅3件"),
    ("APR-05", "周明哲(资深法务)", "法务合规审查", "MCN营销 / 直营门店工程", 3, "高负荷排队", "兼审肖像权转授权与门店消防施工条款，积压严重"),
    ("APR-06", "赵一鸣(供应链法务)", "法务合规审查", "跨境海外仓物流 / IT SaaS", 3, "正常在岗", "专注跨境3PL清关与SaaS数据合规"),
    ("APR-07", "吴俊杰(分管VP)", "分管VP审批", "全公司T2~T4合同", 3, "正常在岗(近期外巡)", "5月初短暂巡检北美合作店LA-P01，偶发批复延迟"),
    ("APR-08", "郑宇航(总经理)", "总经理终批", "全公司T3~T4合同", 2, "正常在岗", "把关大促大额与战略特批合同终审"),
]

# ============ 2. 合同类别与大促时效政策（附件04 源数据） ============
CATEGORIES = [
    ("MCN营销", "品牌内容营销中心", "肖像授权链路、ROI保量对赌、坑位费阶梯与平台违规连带责任", "618须5月下旬前锁档，Prime Day须5月底前确认达人排期"),
    ("跨境海外仓物流", "跨境商品与供应链中心", "货损赔付上限、留置权豁免、海空运延误免责与清关合规", "Prime Day美西/欧洲仓补货与头程舱位须5月中旬锁定"),
    ("直营门店工程", "国内新零售门店部", "SH-S01/CD-S01商场进场许可、消防环保验收、工期违约与质保金", "暑期及618体验区改造须按商场施工窗口提前签约进场"),
    ("IT SaaS", "数智技术与信息部", "高并发SLA可用性、PIPL/GDPR跨境数据合规、自动续约限制", "618/Prime Day系统压测扩容须于5月底前上线"),
]

SENSITIVE_EVENTS = {"618大促", "Prime Day", "双大促联动", "门店改造节点"}

# ============ 3. 20 份商业合同主数据与逐节点流转史（附件01 & 附件02 源数据） ============
# 每份合同严格构造完整的流转序列，确保附件01与附件02日期100%自洽！
# step tuple: (node, approver, arrive_date, done_date_or_None, action, note)
# 注意：所有耗时 = (done_date - arrive_date).days + 1；在办已耗时 = (ASOF_DATE - arrive_date).days + 1
CONTRACTS_RAW = [
    # ---- Category 1: MCN营销 (5) ----
    {
        "cid": "CT-2026-001",
        "name": "2026 618天猫/抖音头部母婴MCN联合直播坑位协议",
        "cat": "MCN营销",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "星途母婴文化传媒有限公司",
        "dept": "品牌内容营销中心",
        "currency": "CNY",
        "orig_amt": 620000.00,
        "event": "618大促",
        "must_sign": dt(2026, 5, 15),
        "owner": "张雨桐",
        "status": "审批中",
        "cur_node": "财务BP核算",
        "return_origin": "",
        "history": [
            ("发起提交", "张雨桐(经办)", dt(2026, 4, 26), dt(2026, 4, 26), "提交", "618头部达人专场坑位及佣金方案提交"),
            ("部门负责人初审", "陈志远(营销总监)", dt(2026, 4, 26), dt(2026, 4, 28), "通过", "核定GMV保量与退佣梯度，同意推进"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 29), None, "待审批", "待核对618预算池余额及阶梯返点税率"),
        ],
    },
    {
        "cid": "CT-2026-002",
        "name": "2026 Prime Day TikTok Shop US/UK 达人矩阵带货推广框架",
        "cat": "MCN营销",
        "entity": "棉朵科技有限公司",
        "counterparty": "Lumina Creator Agency LLC",
        "dept": "品牌内容营销中心",
        "currency": "USD",
        "orig_amt": 45000.00,  # * 7.10 = 319,500.00 (T2)
        "event": "Prime Day",
        "must_sign": dt(2026, 5, 24),
        "owner": "李浩然",
        "status": "审批中",
        "cur_node": "法务合规审查",
        "return_origin": "",
        "history": [
            ("发起提交", "李浩然(经办)", dt(2026, 4, 18), dt(2026, 4, 18), "提交", "TikTok Shop US/UK达人种草包月协议"),
            ("部门负责人初审", "陈志远(营销总监)", dt(2026, 4, 18), dt(2026, 4, 20), "通过", "达人粉丝结构与佣金比例符合出海口径"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 21), dt(2026, 4, 25), "通过", "预算复核通过（实际耗时5天>SLA4天）"),
            ("法务合规审查", "周明哲(资深法务)", dt(2026, 4, 26), None, "待审批", "待审FTC披露条款与跨境代扣税责任"),
        ],
    },
    {
        "cid": "CT-2026-003",
        "name": "2026 Q2 小红书母婴KOC种草矩阵投放代理协议",
        "cat": "MCN营销",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "微光内容数字营销有限公司",
        "dept": "品牌内容营销中心",
        "currency": "CNY",
        "orig_amt": 180000.00,  # T2
        "event": "618大促",
        "must_sign": dt(2026, 5, 18),
        "owner": "王嘉怡",
        "status": "审批中",
        "cur_node": "部门负责人初审",
        "return_origin": "",
        "history": [
            ("发起提交", "王嘉怡(经办)", dt(2026, 5, 7), dt(2026, 5, 7), "提交", "NB-DB01纸尿裤与BS-300洗护618种草笔记采购"),
            ("部门负责人初审", "陈志远(营销总监)", dt(2026, 5, 7), None, "待审批", "待确认KOC爆文率考核指标"),
        ],
    },
    {
        "cid": "CT-2026-004",
        "name": "棉朵BloomBaby 2026 618 抖音专场达人肖像与直播切片授权协议",
        "cat": "MCN营销",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "杭州麦浪红人孵化有限公司",
        "dept": "品牌内容营销中心",
        "currency": "CNY",
        "orig_amt": 260000.00,  # T2
        "event": "618大促",
        "must_sign": dt(2026, 5, 22),
        "owner": "张雨桐",
        "status": "审批中",
        "cur_node": "法务合规审查",
        "return_origin": "",
        "history": [
            ("发起提交", "张雨桐(经办)", dt(2026, 4, 19), dt(2026, 4, 19), "提交", "初次提交抖音达人直播切片投流授权合同"),
            ("部门负责人初审", "陈志远(营销总监)", dt(2026, 4, 19), dt(2026, 4, 21), "退回补件", "缺少直播切片二次投流ROI最低保障条款"),
            ("发起提交", "张雨桐(经办)", dt(2026, 4, 22), dt(2026, 4, 22), "重新提交", "已补充切片投流ROI>=2.5保底承诺附件"),
            ("部门负责人初审", "陈志远(营销总监)", dt(2026, 4, 22), dt(2026, 4, 23), "通过", "复核补正条款齐备，同意流转"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 24), dt(2026, 4, 28), "通过", "确认618信息流预算列支（耗时5天>SLA4天）"),
            ("法务合规审查", "周明哲(资深法务)", dt(2026, 4, 29), None, "待审批", "正在核查达人肖像与背景音乐商业授权期限"),
        ],
    },
    {
        "cid": "CT-2026-005",
        "name": "2026 Q2 天猫官方旗舰店达人短视频授权采购补充协议",
        "cat": "MCN营销",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "杭州青禾视觉传媒有限公司",
        "dept": "品牌内容营销中心",
        "currency": "CNY",
        "orig_amt": 85000.00,  # T1
        "event": "618大促",
        "must_sign": dt(2026, 5, 20),
        "owner": "王嘉怡",
        "status": "退回待补件",
        "cur_node": "待业务补件",
        "return_origin": "法务合规审查",
        "history": [
            ("发起提交", "王嘉怡(经办)", dt(2026, 4, 28), dt(2026, 4, 28), "提交", "天猫详情页短视频授权采购"),
            ("部门负责人初审", "陈志远(营销总监)", dt(2026, 4, 28), dt(2026, 4, 29), "通过", "业务需求明确"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 30), dt(2026, 5, 2), "通过", "T1常规营销费项通过"),
            ("法务合规审查", "周明哲(资深法务)", dt(2026, 5, 3), dt(2026, 5, 6), "退回补件", "缺少达人本人签字肖像转授权链证明及天猫白名单截图"),
        ],
    },

    # ---- Category 2: 跨境海外仓物流 (5) ----
    {
        "cid": "CT-2026-006",
        "name": "2026 Prime Day 美西3PL海外仓大件婴儿车一件代发扩容协议",
        "cat": "跨境海外仓物流",
        "entity": "棉朵科技有限公司",
        "counterparty": "Pacific Crest Logistics Inc.",
        "dept": "跨境商品与供应链中心",
        "currency": "USD",
        "orig_amt": 75000.00,  # * 7.10 = 532,500.00 (FX crosses 500k -> T3!)
        "event": "Prime Day",
        "must_sign": dt(2026, 5, 19),
        "owner": "周子轩",
        "status": "审批中",
        "cur_node": "财务BP核算",
        "return_origin": "",
        "history": [
            ("发起提交", "周子轩(经办)", dt(2026, 4, 28), dt(2026, 4, 28), "提交", "BB-1000/CS-200美西库容旺季扩容及大件派送费率"),
            ("部门负责人初审", "陆建国(供应链总监)", dt(2026, 4, 28), dt(2026, 4, 30), "通过", "旺季库容紧缺，同意按阶梯库租率推进"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 5, 1), None, "待审批", "待复核美西仓储附加费与Prime Day单票履约成本"),
        ],
    },
    {
        "cid": "CT-2026-007",
        "name": "Amazon DE/UK 欧洲站2026下半年海运头程与清关代理协议",
        "cat": "跨境海外仓物流",
        "entity": "棉朵科技有限公司",
        "counterparty": "RheinBridge Freight GmbH",
        "dept": "跨境商品与供应链中心",
        "currency": "EUR",
        "orig_amt": 42000.00,  # * 7.80 = 327,600.00 (T2)
        "event": "Prime Day",
        "must_sign": dt(2026, 5, 28),
        "owner": "周子轩",
        "status": "审批中",
        "cur_node": "法务合规审查",
        "return_origin": "",
        "history": [
            ("发起提交", "周子轩(经办)", dt(2026, 4, 23), dt(2026, 4, 23), "提交", "欧洲DE/UK海运包柜与VAT递延清关代理"),
            ("部门负责人初审", "陆建国(供应链总监)", dt(2026, 4, 23), dt(2026, 4, 25), "通过", "舱位锁价合理，同意流转"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 26), dt(2026, 5, 1), "通过", "EUR汇率预算核定通过（耗时6天>SLA4天）"),
            ("法务合规审查", "赵一鸣(供应链法务)", dt(2026, 5, 2), None, "待审批", "正在核查留置权豁免条款及欧盟清关查验滞港费分担"),
        ],
    },
    {
        "cid": "CT-2026-008",
        "name": "2026 欧洲DE站本地仓质检与退货逆向拆检托管补充协议",
        "cat": "跨境海外仓物流",
        "entity": "棉朵科技有限公司",
        "counterparty": "EuroCare Fulfillment B.V.",
        "dept": "跨境商品与供应链中心",
        "currency": "EUR",
        "orig_amt": 14500.00,  # * 7.80 = 113,100.00 (FX crosses 100k -> T2!)
        "event": "常规运营",
        "must_sign": dt(2026, 6, 15),
        "owner": "刘承泽",
        "status": "审批中",
        "cur_node": "财务BP核算",
        "return_origin": "",
        "history": [
            ("发起提交", "刘承泽(经办)", dt(2026, 4, 30), dt(2026, 4, 30), "提交", "欧洲站大件退回拆检翻新服务补充协议"),
            ("部门负责人初审", "陆建国(供应链总监)", dt(2026, 4, 30), dt(2026, 5, 2), "通过", "符合逆向物流降本目标"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 5, 3), None, "待审批", "待核定单件质检工时计费标准（常规运营队列积压）"),
        ],
    },
    {
        "cid": "CT-2026-009",
        "name": "2026 北美LA-P01与NY-P01合作店干线调拨物流协议",
        "cat": "跨境海外仓物流",
        "entity": "棉朵科技有限公司",
        "counterparty": "WestCoast Direct Freight Corp.",
        "dept": "跨境商品与供应链中心",
        "currency": "USD",
        "orig_amt": 28000.00,  # * 7.10 = 198,800.00 (T2)
        "event": "Prime Day",
        "must_sign": dt(2026, 5, 26),
        "owner": "刘承泽",
        "status": "审批中",
        "cur_node": "法务合规审查",
        "return_origin": "",
        "history": [
            ("发起提交", "刘承泽(经办)", dt(2026, 4, 28), dt(2026, 4, 28), "提交", "美西仓至LA-P01/NY-P01门店卡派干线协议"),
            ("部门负责人初审", "陆建国(供应链总监)", dt(2026, 4, 28), dt(2026, 4, 30), "通过", "干线时效与货损赔付比例合理"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 5, 1), dt(2026, 5, 4), "通过", "燃油附加费封顶条款核验通过"),
            ("法务合规审查", "赵一鸣(供应链法务)", dt(2026, 5, 5), None, "待审批", "审理承运商责任险保单与美国州际管辖条款"),
        ],
    },
    {
        "cid": "CT-2026-010",
        "name": "2026 618+Prime Day 双大促全球空运应急补货框架协议",
        "cat": "跨境海外仓物流",
        "entity": "棉朵科技有限公司",
        "counterparty": "SkyLink Global Express Ltd.",
        "dept": "跨境商品与供应链中心",
        "currency": "USD",
        "orig_amt": 235000.00,  # * 7.10 = 1,668,500.00 (>1.5M -> T4!)
        "event": "双大促联动",
        "must_sign": dt(2026, 5, 16),
        "owner": "周子轩",
        "status": "审批中",
        "cur_node": "总经理终批",
        "return_origin": "",
        "history": [
            ("发起提交", "周子轩(经办)", dt(2026, 4, 15), dt(2026, 4, 15), "提交", "双大促爆款断货应急空运包板框架（T4战略特批）"),
            ("部门负责人初审", "陆建国(供应链总监)", dt(2026, 4, 15), dt(2026, 4, 17), "通过", "战略运力锁定"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 18), dt(2026, 4, 23), "通过", "测算应急空运毛利红线（耗时6天>SLA4天）"),
            ("法务合规审查", "赵一鸣(供应链法务)", dt(2026, 4, 24), dt(2026, 4, 30), "通过", "完成大额违约金与不可抗力修订（耗时7天>SLA6天）"),
            ("分管VP审批", "吴俊杰(分管VP)", dt(2026, 5, 1), dt(2026, 5, 5), "通过", "同意T4战略特批并报总经理终批"),
            ("总经理终批", "郑宇航(总经理)", dt(2026, 5, 6), None, "待审批", "待签批双大促应急运力额度封顶条款"),
        ],
    },

    # ---- Category 3: 直营门店工程 (5) ----
    {
        "cid": "CT-2026-011",
        "name": "上海静安旗舰店（SH-S01）618亲子体验区装修及消防改造总包合同",
        "cat": "直营门店工程",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "上海筑美商业空间工程有限公司",
        "dept": "国内新零售门店部",
        "currency": "CNY",
        "orig_amt": 500000.00,  # Exact 500,000.00 boundary -> T2!
        "event": "门店改造节点",
        "must_sign": dt(2026, 5, 17),
        "owner": "林思琪",
        "status": "审批中",
        "cur_node": "法务合规审查",
        "return_origin": "",
        "history": [
            ("发起提交", "林思琪(经办)", dt(2026, 4, 18), dt(2026, 4, 18), "提交", "SH-S01旗舰店618前互动区升级总包工程"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 4, 18), dt(2026, 4, 20), "通过", "工期倒排紧凑，初审同意"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 21), dt(2026, 4, 26), "通过", "核定工程分期付款与5%质保金（耗时6天>SLA4天）"),
            ("法务合规审查", "周明哲(资深法务)", dt(2026, 4, 27), None, "待审批", "待审施工消防二次验收责任及商场夜间施工违约条款"),
        ],
    },
    {
        "cid": "CT-2026-012",
        "name": "成都春熙旗舰店（CD-S01）暑期母婴护理区机电暖通增容工程合同",
        "cat": "直营门店工程",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "成都锦城机电安装工程有限公司",
        "dept": "国内新零售门店部",
        "currency": "CNY",
        "orig_amt": 280000.00,  # T2
        "event": "门店改造节点",
        "must_sign": dt(2026, 5, 25),
        "owner": "林思琪",
        "status": "审批中",
        "cur_node": "分管VP审批",
        "return_origin": "",
        "history": [
            ("发起提交", "林思琪(经办)", dt(2026, 4, 17), dt(2026, 4, 17), "提交", "CD-S01暑期体验区新风与哺乳室恒温机电改造"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 4, 17), dt(2026, 4, 19), "通过", "工程方案与物业批复匹配"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 20), dt(2026, 4, 23), "通过", "预算审核通过"),
            ("法务合规审查", "周明哲(资深法务)", dt(2026, 4, 24), dt(2026, 4, 30), "通过", "补充安全施工意外险条款（耗时7天>SLA6天）"),
            ("分管VP审批", "吴俊杰(分管VP)", dt(2026, 5, 1), None, "待审批", "因VP北美巡店日程导致积压待签（恰好满2倍SLA=10天）"),
        ],
    },
    {
        "cid": "CT-2026-013",
        "name": "上海静安旗舰店（SH-S01）婴儿车BB-1000定制陈列展柜制作合同",
        "cat": "直营门店工程",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "苏州匠心商业道具制造有限公司",
        "dept": "国内新零售门店部",
        "currency": "CNY",
        "orig_amt": 92000.00,  # T1
        "event": "618大促",
        "must_sign": dt(2026, 5, 14),
        "owner": "林思琪",
        "status": "已终审待用印",
        "cur_node": "用印签署台",
        "return_origin": "",
        "history": [
            ("发起提交", "林思琪(经办)", dt(2026, 4, 27), dt(2026, 4, 27), "提交", "618门店主推婴儿车BB-1000与安全座椅CS-200定制展柜"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 4, 27), dt(2026, 4, 28), "通过", "展柜陈列规范审核通过"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 29), dt(2026, 5, 2), "通过", "T1工程道具款项核准"),
            ("法务合规审查", "周明哲(资深法务)", dt(2026, 5, 3), dt(2026, 5, 8), "通过", "环保阻燃材质违约条款确认，准予用印"),
            ("用印签署台", "行政用印专员", dt(2026, 5, 8), None, "待用印", "已终审待盖章寄出（距5-14须签署日仅剩4天！）"),
        ],
    },
    {
        "cid": "CT-2026-014",
        "name": "成都春熙旗舰店（CD-S01）儿童游乐设施安全护栏与环保地胶施工合同",
        "cat": "直营门店工程",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "四川博安建筑装饰有限公司",
        "dept": "国内新零售门店部",
        "currency": "CNY",
        "orig_amt": 165000.00,  # T2
        "event": "门店改造节点",
        "must_sign": dt(2026, 5, 21),
        "owner": "林思琪",
        "status": "退回待补件",
        "cur_node": "待业务补件",
        "return_origin": "法务合规审查",
        "history": [
            ("发起提交", "林思琪(经办)", dt(2026, 4, 22), dt(2026, 4, 22), "提交", "CD-S01儿童游乐安全区防护改造"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 4, 22), dt(2026, 4, 24), "通过", "初审通过"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 25), dt(2026, 4, 28), "退回补件", "第1次退回：工程量清单未拆分9%施工专票与3%材料税率"),
            ("发起提交", "林思琪(经办)", dt(2026, 4, 29), dt(2026, 4, 29), "重新提交", "补齐分税率报价清单重新提交"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 29), dt(2026, 5, 1), "通过", "财务税率拆分核验通过"),
            ("法务合规审查", "周明哲(资深法务)", dt(2026, 5, 2), dt(2026, 5, 5), "退回补件", "第2次退回：缺少母婴地胶TVOC国标检测证明及意外伤害连带赔付条款"),
        ],
    },
    {
        "cid": "CT-2026-015",
        "name": "直营门店SH-S01与CD-S01暑期陈列巡检维保年度补充协议",
        "cat": "直营门店工程",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "上海沪星设施运维服务有限公司",
        "dept": "国内新零售门店部",
        "currency": "CNY",
        "orig_amt": 68000.00,  # T1
        "event": "常规运营",
        "must_sign": dt(2026, 6, 8),
        "owner": "林思琪",
        "status": "审批中",
        "cur_node": "部门负责人初审",
        "return_origin": "",
        "history": [
            ("发起提交", "林思琪(经办)", dt(2026, 5, 8), dt(2026, 5, 8), "提交", "双旗舰店季度维保与应急维修响应协议"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 5, 8), None, "待审批", "核定门店夜间响应时效（恰好3天=SLA3）"),
        ],
    },

    # ---- Category 4: IT SaaS (5) ----
    {
        "cid": "CT-2026-016",
        "name": "2026-2027 全渠道OMS与618大促高并发订单中台云扩容订阅合同",
        "cat": "IT SaaS",
        "entity": "棉朵科技有限公司",
        "counterparty": "杭州云翼智能软件科技有限公司",
        "dept": "数智技术与信息部",
        "currency": "CNY",
        "orig_amt": 760000.00,  # T3
        "event": "双大促联动",
        "must_sign": dt(2026, 5, 23),
        "owner": "陈文博",
        "status": "审批中",
        "cur_node": "分管VP审批",
        "return_origin": "",
        "history": [
            ("发起提交", "陈文博(经办)", dt(2026, 4, 21), dt(2026, 4, 21), "提交", "支持618与Prime Day峰值QPS扩容及O2O即时零售对接"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 4, 21), dt(2026, 4, 24), "通过", "压测架构与弹性扩容指标核定（耗时4天>SLA3天）"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 25), dt(2026, 4, 30), "通过", "IT资本化/费用化分摊确认（耗时6天>SLA4天）"),
            ("法务合规审查", "赵一鸣(供应链法务)", dt(2026, 5, 1), dt(2026, 5, 7), "通过", "完成99.95% SLA赔付及数据脱敏条款审核（耗时7天>SLA6天）"),
            ("分管VP审批", "吴俊杰(分管VP)", dt(2026, 5, 8), None, "待审批", "待批复T3大促系统扩容总预算"),
        ],
    },
    {
        "cid": "CT-2026-017",
        "name": "Shopify Plus 独立站及多语种AI VOC客服洞察SaaS年度续费协议",
        "cat": "IT SaaS",
        "entity": "棉朵科技有限公司",
        "counterparty": "InsightFlow AI Technologies Inc.",
        "dept": "数智技术与信息部",
        "currency": "USD",
        "orig_amt": 82000.00,  # * 7.10 = 582,200.00 (T3)
        "event": "常规运营",
        "must_sign": dt(2026, 6, 12),
        "owner": "陈文博",
        "status": "审批中",
        "cur_node": "财务BP核算",
        "return_origin": "",
        "history": [
            ("发起提交", "陈文博(经办)", dt(2026, 5, 1), dt(2026, 5, 1), "提交", "英/西/德多语种AI工单标签与Shopify结账增强模块续约"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 5, 1), dt(2026, 5, 4), "通过", "续费调用量预测与上年对比合理（耗时4天>SLA3天）"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 5, 5), None, "待审批", "待审USD年度预付款折算与软件跨境代扣税（恰好6天=1.5×SLA4）"),
        ],
    },
    {
        "cid": "CT-2026-018",
        "name": "2026-2027 跨境ERP及全球多仓WMS库存协同SaaS升级合同",
        "cat": "IT SaaS",
        "entity": "棉朵科技有限公司",
        "counterparty": "NexCloud SupplyTech Pte. Ltd.",
        "dept": "数智技术与信息部",
        "currency": "USD",
        "orig_amt": 36000.00,  # * 7.10 = 255,600.00 (T2)
        "event": "Prime Day",
        "must_sign": dt(2026, 5, 30),
        "owner": "陈文博",
        "status": "审批中",
        "cur_node": "财务BP核算",
        "return_origin": "",
        "history": [
            ("发起提交", "陈文博(经办)", dt(2026, 5, 4), dt(2026, 5, 4), "提交", "美西/欧洲/墨西哥海外仓实时安全库存API模块升级"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 5, 4), dt(2026, 5, 6), "通过", "接口研发排期对齐Prime Day备货"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 5, 7), None, "待审批", "核对里程碑付款节点（恰好4天=SLA4）"),
        ],
    },
    {
        "cid": "CT-2026-019",
        "name": "2026 直营门店及小程序私域会员SCRM数据中台扩容服务协议",
        "cat": "IT SaaS",
        "entity": "棉朵（上海）母婴科技有限公司",
        "counterparty": "上海数聚云联科技有限公司",
        "dept": "数智技术与信息部",
        "currency": "CNY",
        "orig_amt": 100000.00,  # Exact 100,000.00 boundary -> T1!
        "event": "618大促",
        "must_sign": dt(2026, 5, 27),
        "owner": "徐梦琪",
        "status": "审批中",
        "cur_node": "部门负责人初审",
        "return_origin": "",
        "history": [
            ("发起提交", "徐梦琪(经办)", dt(2026, 5, 9), dt(2026, 5, 9), "提交", "微信小程序私域与SH-S01/CD-S01会员标签打通扩容"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 5, 9), None, "待审批", "正评估618会员并发短信与企微触达配额"),
        ],
    },
    {
        "cid": "CT-2026-020",
        "name": "2026 年度企业云安全态势监测与PIPL合规审计服务合同",
        "cat": "IT SaaS",
        "entity": "棉朵科技有限公司",
        "counterparty": "北京安盾网络科技有限公司",
        "dept": "数智技术与信息部",
        "currency": "CNY",
        "orig_amt": 140000.00,  # T2
        "event": "常规运营",
        "must_sign": dt(2026, 6, 5),
        "owner": "徐梦琪",
        "status": "已终审待用印",
        "cur_node": "用印签署台",
        "return_origin": "",
        "history": [
            ("发起提交", "徐梦琪(经办)", dt(2026, 4, 20), dt(2026, 4, 20), "提交", "全渠道会员隐私合规评估与年度渗透测试服务"),
            ("部门负责人初审", "孙文静(新零售与IT总监)", dt(2026, 4, 20), dt(2026, 4, 21), "通过", "年度安全审计必选项目"),
            ("财务BP核算", "林婉清(财务BP)", dt(2026, 4, 22), dt(2026, 4, 25), "通过", "在年度安全预算内"),
            ("法务合规审查", "赵一鸣(供应链法务)", dt(2026, 4, 26), dt(2026, 5, 2), "通过", "审核保密与渗透测试授权免责条款（耗时7天>SLA6天）"),
            ("分管VP审批", "吴俊杰(分管VP)", dt(2026, 5, 3), dt(2026, 5, 7), "通过", "T2终审签批完成，转行政用印"),
            ("用印签署台", "行政用印专员", dt(2026, 5, 7), None, "待用印", "正常排队待用印（余量26天充足）"),
        ],
    },
]

assert len(CONTRACTS_RAW) == 20


# ============ 4. 程序化推演所有规则 AP-01 ~ AP-09 ============
def get_tier(cny_amt):
    if cny_amt <= 100000.0:
        return "T1"
    elif cny_amt <= 500000.0:
        return "T2"
    elif cny_amt <= 1500000.0:
        return "T3"
    return "T4"


def get_downstream_sla(tier, status, cur_node, return_origin):
    chain = TIER_CHAINS[tier]
    if status == "已终审待用印":
        return 0
    if status == "退回待补件":
        idx = chain.index(return_origin)
        # 退回重提需完整重走退回节点及其后续全部节点 + 2天补件缓冲
        return sum(NODE_SLA[n] for n in chain[idx:])
    # 审批中：当前节点之后尚未进入的节点 SLA 之和
    idx = chain.index(cur_node)
    return sum(NODE_SLA[n] for n in chain[idx + 1:])


FLOW_LOGS = []
log_seq = 0
PROCESSED = []

for c in CONTRACTS_RAW:
    cny_amt = to_cny(c["orig_amt"], c["currency"])
    fx_rate = float(FX_RATES[c["currency"]])
    tier = get_tier(cny_amt)
    sensitive = "是" if c["event"] in SENSITIVE_EVENTS else "否"

    # 从历史流转明细自动推算：发起日期、当前节点到达日期、当前指派人、历史退回次数
    submit_date = c["history"][0][2]
    last_step = c["history"][-1]
    cur_arrived = last_step[2]
    if c["status"] == "退回待补件":
        # 退回待补件的当前到达日期取退回动作发生日期（即 last_step 的完成/退回日）
        cur_arrived = last_step[3]
        cur_approver = f"{c['owner']}(业务补件·退回自{last_step[1]})"
    else:
        cur_approver = last_step[1]

    return_cnt = sum(1 for h in c["history"] if h[4] == "退回补件")

    # 展开流转日志到 FLOW_LOGS
    for idx_h, (hnode, happr, h_arr, h_done, h_act, h_note) in enumerate(c["history"], 1):
        log_seq += 1
        actual_days = ((h_done - h_arr).days + 1) if h_done is not None else None
        sla_ref = NODE_SLA.get(hnode, 0)
        sla_over = None
        if actual_days is not None and sla_ref > 0 and h_act in ("通过", "退回补件"):
            sla_over = "是" if actual_days > sla_ref else "否"
        FLOW_LOGS.append({
            "log_id": f"LOG-{log_seq:03d}",
            "cid": c["cid"],
            "seq": idx_h,
            "node": hnode,
            "approver": happr,
            "arrive_date": h_arr,
            "done_date": h_done,
            "action": h_act,
            "actual_days": actual_days,
            "sla_ref": sla_ref if sla_ref > 0 else "",
            "hist_over_sla": sla_over or "",
            "note": h_note,
        })

    # AP-02 & AP-03 计时与超时分级
    stay_days = (ASOF_DATE - cur_arrived).days + 1
    sla_days = NODE_SLA[c["cur_node"]] if c["status"] == "审批中" else 0
    if c["status"] == "审批中":
        overdue_days = max(0, stay_days - sla_days)
        if stay_days <= sla_days:
            overdue_level = "正常"
        elif stay_days <= 1.5 * sla_days:
            overdue_level = "普通超时(L1催办)"
        elif stay_days <= 2.0 * sla_days:
            overdue_level = "升级催办(L2升级)"
        else:
            overdue_level = "督办强推(L3督办)"
    elif c["status"] == "退回待补件":
        overdue_days = 0
        overdue_level = "不计SLA(退回待补件)"
    else:
        overdue_days = 0
        overdue_level = "已终审(待用印)"

    # AP-06 时效与最小所需天数
    window_left = (c["must_sign"] - ASOF_DATE).days
    downstream_sla = get_downstream_sla(tier, c["status"], c["cur_node"], c["return_origin"])
    if c["status"] == "已终审待用印":
        min_needed_days = 2
    elif c["status"] == "退回待补件":
        # downstream_sla 已含 return_origin 节点及其后节点 SLA
        min_needed_days = downstream_sla + 2
    else:
        min_needed_days = max(0, sla_days - stay_days) + downstream_sla

    is_inverted = "是" if window_left < min_needed_days else "否"
    is_near_due = "是" if (sensitive == "是" and window_left <= 7) else "否"
    is_multi_ret = "是" if return_cnt >= 2 else "否"

    # AP-07 高风险合同判定
    cond_a = (c["status"] == "审批中") and (overdue_days > 0) and (sensitive == "是" or tier in ("T3", "T4"))
    cond_b = (c["status"] == "退回待补件") and (return_cnt >= 2)
    cond_c = (c["status"] == "已终审待用印") and (window_left <= 5)
    is_high_risk = "是" if (cond_a or cond_b or cond_c) else "否"

    # 差异化处置动作建议
    if overdue_level == "督办强推(L3督办)":
        action_sop = f"【L3红牌督办】分管VP直接介入，24h内约谈{cur_approver}完成审批并压缩后续流转"
    elif overdue_level == "升级催办(L2升级)":
        action_sop = f"【L2升级催办】抄送中心负责人及法务主管，48h内书面反馈审批意见"
    elif overdue_level == "普通超时(L1催办)":
        action_sop = f"【L1节点催办】通知{cur_approver}24h内处理，紧盯大促排期"
    elif c["status"] == "退回待补件" and return_cnt >= 2:
        action_sop = f"【AP-05退回升级复核】法务主管+门店负责人联合会审一次补齐（已停滞{stay_days}天，排期倒挂）"
    elif c["status"] == "退回待补件":
        action_sop = f"【补件滞留催办】督促{c['owner']}24h内补齐肖像授权证明重提（已等待{stay_days}天>3天时限）"
    elif c["status"] == "已终审待用印" and window_left <= 5:
        action_sop = f"【临期加急用印】今日绿色通道优先盖章寄出（距须签署日仅剩{window_left}天）"
    elif c["status"] == "已终审待用印":
        action_sop = "【常规用印】按行政用印批次48h内完成盖章归档"
    else:
        action_sop = "【正常跟踪】仍在SLA窗口内，按标准节点推进"

    # 退回待补件重提入口节点的下游SLA（剔除退回源节点本身，供交付物公式直接列示）
    if c["status"] == "退回待补件":
        ret_chain = TIER_CHAINS[tier]
        ret_idx = ret_chain.index(c["return_origin"])
        ret_origin_sla = NODE_SLA[c["return_origin"]]
        future_after_ret = sum(NODE_SLA[n] for n in ret_chain[ret_idx + 1:])
    else:
        ret_origin_sla = 0
        future_after_ret = downstream_sla

    PROCESSED.append({
        **c,
        "fx_rate": fx_rate,
        "cny_amt": cny_amt,
        "tier": tier,
        "sensitive": sensitive,
        "submit_date": submit_date,
        "cur_arrived": cur_arrived,
        "cur_approver": cur_approver,
        "return_cnt": return_cnt,
        "sla_days": sla_days,
        "stay_days": stay_days,
        "overdue_days": overdue_days,
        "overdue_level": overdue_level,
        "window_left": window_left,
        "future_sla": future_after_ret,
        "ret_origin_sla": ret_origin_sla,
        "min_needed_days": min_needed_days,
        "is_inverted": is_inverted,
        "is_near_due": is_near_due,
        "is_multi_ret": is_multi_ret,
        "is_high_risk": is_high_risk,
        "action_sop": action_sop,
    })


# ============ 5. 聚合核验统计（供 stats.json 与 盘点校验） ============
ACTIVE = [p for p in PROCESSED if p["status"] == "审批中"]
RETURNED = [p for p in PROCESSED if p["status"] == "退回待补件"]
PENDING_SEAL = [p for p in PROCESSED if p["status"] == "已终审待用印"]
OVERDUE = [p for p in ACTIVE if p["overdue_days"] > 0]
NORMAL_ACTIVE = [p for p in ACTIVE if p["overdue_days"] == 0]
L3_LIST = [p for p in OVERDUE if p["overdue_level"] == "督办强推(L3督办)"]
L2_LIST = [p for p in OVERDUE if p["overdue_level"] == "升级催办(L2升级)"]
L1_LIST = [p for p in OVERDUE if p["overdue_level"] == "普通超时(L1催办)"]
HIGH_RISK_LIST = [p for p in PROCESSED if p["is_high_risk"] == "是"]
INVERTED_LIST = [p for p in PROCESSED if p["is_inverted"] == "是"]
MULTI_RET_LIST = [p for p in PROCESSED if p["is_multi_ret"] == "是"]

total_cny = sum2(p["cny_amt"] for p in PROCESSED)
active_cny = sum2(p["cny_amt"] for p in ACTIVE)
overdue_cny = sum2(p["cny_amt"] for p in OVERDUE)
l3_cny = sum2(p["cny_amt"] for p in L3_LIST)
l2_cny = sum2(p["cny_amt"] for p in L2_LIST)
l1_cny = sum2(p["cny_amt"] for p in L1_LIST)
normal_cny = sum2(p["cny_amt"] for p in NORMAL_ACTIVE)
returned_cny = sum2(p["cny_amt"] for p in RETURNED)
seal_cny = sum2(p["cny_amt"] for p in PENDING_SEAL)
high_risk_cny = sum2(p["cny_amt"] for p in HIGH_RISK_LIST)
inverted_cny = sum2(p["cny_amt"] for p in INVERTED_LIST)

# 节点维度统计（在办 + 历史已完成）
node_stats = {}
for nd in NODES:
    cur_p = [p for p in ACTIVE if p["cur_node"] == nd]
    cur_ov = [p for p in cur_p if p["overdue_days"] > 0]
    hist_done = [lg for lg in FLOW_LOGS if lg["node"] == nd and lg["action"] == "通过"]
    hist_ret = [lg for lg in FLOW_LOGS if lg["node"] == nd and lg["action"] == "退回补件"]
    hist_ov = [lg for lg in hist_done if lg["actual_days"] > NODE_SLA[nd]]
    avg_stay = f2(sum(p["stay_days"] for p in cur_p) / len(cur_p)) if cur_p else 0.0
    avg_hist = f2(sum(lg["actual_days"] for lg in hist_done) / len(hist_done)) if hist_done else 0.0
    is_bn = (len(cur_ov) >= 2 and avg_stay > NODE_SLA[nd])
    node_stats[nd] = {
        "sla": NODE_SLA[nd],
        "pending_cnt": len(cur_p),
        "overdue_cnt": len(cur_ov),
        "overdue_rate": f2(len(cur_ov) / len(cur_p) * 100) if cur_p else 0.0,
        "avg_stay_days": avg_stay,
        "pending_cny": sum2(p["cny_amt"] for p in cur_p),
        "hist_done_cnt": len(hist_done),
        "hist_avg_days": avg_hist,
        "hist_over_cnt": len(hist_ov),
        "hist_return_cnt": len(hist_ret),
        "is_bottleneck": is_bn,
    }

# 审批人维度统计
approver_stats = {}
for aid, aname, anode, ascope, wcap, astatus, anote in APPROVERS:
    cur_p = [p for p in ACTIVE if p["cur_approver"] == aname]
    cur_ov = [p for p in cur_p if p["overdue_days"] > 0]
    l3_c = sum(1 for p in cur_ov if p["overdue_level"] == "督办强推(L3督办)")
    l2_c = sum(1 for p in cur_ov if p["overdue_level"] == "升级催办(L2升级)")
    avg_stay = f2(sum(p["stay_days"] for p in cur_p) / len(cur_p)) if cur_p else 0.0
    load_pct = f2(len(cur_p) / wcap * 100) if wcap else 0.0
    hist_ret_cnt = sum(1 for lg in FLOW_LOGS if lg["approver"] == aname and lg["action"] == "退回补件")
    hist_done_cnt = sum(1 for lg in FLOW_LOGS if lg["approver"] == aname and lg["action"] == "通过")
    is_bn = (load_pct >= 100.0 or len(cur_ov) >= 2)
    approver_stats[aname] = {
        "approver_id": aid, "node": anode, "weekly_cap": wcap, "status": astatus,
        "pending_cnt": len(cur_p), "overdue_cnt": len(cur_ov),
        "l3_cnt": l3_c, "l2_cnt": l2_c, "avg_stay_days": avg_stay,
        "load_pct": load_pct, "pending_cny": sum2(p["cny_amt"] for p in cur_p),
        "hist_done_cnt": hist_done_cnt, "hist_return_cnt": hist_ret_cnt,
        "is_bottleneck": is_bn,
    }

# 类别/层级/币种/大促维度统计
cat_stats = {}
for cat_name, *_ in CATEGORIES:
    cp = [p for p in PROCESSED if p["cat"] == cat_name]
    cov = [p for p in cp if p["overdue_days"] > 0]
    chr_ = [p for p in cp if p["is_high_risk"] == "是"]
    cat_stats[cat_name] = {
        "count": len(cp), "cny": sum2(p["cny_amt"] for p in cp),
        "overdue_cnt": len(cov), "overdue_cny": sum2(p["cny_amt"] for p in cov),
        "high_risk_cnt": len(chr_), "high_risk_cny": sum2(p["cny_amt"] for p in chr_),
    }

tier_stats = {}
for tcode, *_ in TIERS:
    tp = [p for p in PROCESSED if p["tier"] == tcode]
    tov = [p for p in tp if p["overdue_days"] > 0]
    tier_stats[tcode] = {
        "count": len(tp), "cny": sum2(p["cny_amt"] for p in tp),
        "overdue_cnt": len(tov), "overdue_cny": sum2(p["cny_amt"] for p in tov),
    }

event_stats = {}
for ev in ["618大促", "Prime Day", "双大促联动", "门店改造节点", "常规运营"]:
    ep = [p for p in PROCESSED if p["event"] == ev]
    eov = [p for p in ep if p["overdue_days"] > 0]
    ehr = [p for p in ep if p["is_high_risk"] == "是"]
    event_stats[ev] = {
        "count": len(ep), "cny": sum2(p["cny_amt"] for p in ep),
        "overdue_cnt": len(eov), "high_risk_cnt": len(ehr),
    }

curr_stats = {}
for cur in ["CNY", "USD", "EUR"]:
    cp = [p for p in PROCESSED if p["currency"] == cur]
    curr_stats[cur] = {
        "count": len(cp),
        "orig_sum": sum2(p["orig_amt"] for p in cp),
        "cny_sum": sum2(p["cny_amt"] for p in cp),
    }


# ============ 6. 公共样式辅助 ============
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
SECT_FONT = Font(bold=True, size=11, color="1F4E79")
SUB_FILL = PatternFill("solid", fgColor="F2F5FA")
ALERT_FILL = PatternFill("solid", fgColor="FCE4D6")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")


def apply_table(ws, start_row, headers, rows, widths=None, fmts=None):
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.border = BORDER
    style_header(ws, start_row, len(headers))
    r_idx = start_row + 1
    for rdata in rows:
        for c, val in enumerate(rdata, 1):
            cell = ws.cell(row=r_idx, column=c, value=val)
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            if fmts and c in fmts:
                cell.number_format = fmts[c]
        r_idx += 1
    if widths:
        autowidth(ws, widths)
    return r_idx - 1


def write_att_sheet(wb, title, headers, rows, widths=None, fmts=None, is_active=False):
    ws = wb.active if is_active else wb.create_sheet(title)
    if is_active:
        ws.title = title
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.border = BORDER
    style_header(ws, 1, len(headers))
    for r_i, rdata in enumerate(rows, 2):
        for c_i, val in enumerate(rdata, 1):
            cell = ws.cell(row=r_i, column=c_i, value=val)
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            if fmts and c_i in fmts:
                cell.number_format = fmts[c_i]
    if widths:
        autowidth(ws, widths)
    return ws


# ============ 7. 生成 5 份原始输入附件 ============

# 附件01_合同审批台账.xlsx
wb1 = openpyxl.Workbook()
att1_rows = []
for p in PROCESSED:
    att1_rows.append([
        p["cid"], p["name"], p["cat"], p["entity"], p["counterparty"], p["dept"],
        p["currency"], p["orig_amt"], p["event"], p["must_sign"],
        p["submit_date"], p["status"], p["cur_node"], p["return_origin"] or "-",
        p["cur_approver"], p["cur_arrived"], p["return_cnt"], p["owner"]
    ])
write_att_sheet(
    wb1, "合同审批台账",
    ["合同编号", "合同名称", "合同类别", "签约主体", "相对方名称", "业务部门",
     "原币种", "原币合同金额", "大促/业务关联", "最迟须签署日",
     "发起提交日期", "台账状态", "当前节点", "退回重提入口节点",
     "当前指派审批人/经办人", "当前节点到达日期", "历史退回次数", "经办人"],
    att1_rows,
    widths=[14, 44, 15, 24, 28, 20, 8, 15, 14, 14, 14, 14, 16, 18, 28, 16, 12, 10],
    fmts={8: "#,##0.00", 10: "YYYY-MM-DD", 11: "YYYY-MM-DD", 16: "YYYY-MM-DD"},
    is_active=True,
)
wb1.save(os.path.join(ATT, "附件01_合同审批台账.xlsx"))

# 附件02_审批节点流转明细.xlsx
wb2 = openpyxl.Workbook()
att2_rows = []
for lg in FLOW_LOGS:
    att2_rows.append([
        lg["log_id"], lg["cid"], lg["seq"], lg["node"], lg["approver"],
        lg["arrive_date"], lg["done_date"] if lg["done_date"] else "",
        lg["action"], lg["actual_days"] if lg["actual_days"] is not None else "",
        lg["sla_ref"], lg["hist_over_sla"], lg["note"]
    ])
write_att_sheet(
    wb2, "审批流转明细",
    ["流转ID", "合同编号", "节点序号", "审批节点", "审批人/经办人",
     "到达日期", "处理完成日期", "流转动作", "已闭环耗时(天)",
     "节点SLA参考(天)", "已完成是否超SLA", "审批备注/退回原因"],
    att2_rows,
    widths=[10, 14, 9, 16, 22, 13, 13, 11, 14, 14, 15, 48],
    fmts={6: "YYYY-MM-DD", 7: "YYYY-MM-DD"},
    is_active=True,
)
wb2.save(os.path.join(ATT, "附件02_审批节点流转明细.xlsx"))

# 附件03_审批人资源负荷与节点SLA.xlsx
wb3 = openpyxl.Workbook()
write_att_sheet(
    wb3, "节点SLA与审批链矩阵",
    ["层级编码", "层级名称", "CNY折算金额区间", "审批节点数量", "审批链路径", "特殊标识"],
    [[t[0], t[1], t[2], len(t[5]), " → ".join(t[5]), t[6]] for t in TIERS],
    widths=[10, 12, 30, 13, 56, 24],
    is_active=True,
)
ws3_b = wb3.create_sheet("节点标准SLA参数")
for c, h in enumerate(["节点序号", "审批节点名称", "节点标准SLA(天)", "1.5倍升级阈值(天)", "2.0倍督办阈值(天)", "计时口径说明"], 1):
    ws3_b.cell(row=1, column=c, value=h).border = BORDER
style_header(ws3_b, 1, 6)
for idx_n, nd in enumerate(NODES, 1):
    sla = NODE_SLA[nd]
    row_vals = [idx_n, nd, sla, 1.5 * sla, 2.0 * sla, "自然日连续计时，到达当日计第1天；<=SLA为正常"]
    for c, v in enumerate(row_vals, 1):
        cell = ws3_b.cell(row=idx_n + 1, column=c, value=v)
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
autowidth(ws3_b, [10, 18, 16, 18, 18, 46])

ws3_c = wb3.create_sheet("审批人资源池与周上限")
for c, h in enumerate(["资源ID", "审批人", "所属节点", "覆盖范围", "周标准处理上限(件)", "当前状态", "资源负载说明"], 1):
    ws3_c.cell(row=1, column=c, value=h).border = BORDER
style_header(ws3_c, 1, 7)
for idx_a, ap in enumerate(APPROVERS, 2):
    for c, v in enumerate(ap, 1):
        cell = ws3_c.cell(row=idx_a, column=c, value=v)
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
autowidth(ws3_c, [10, 22, 16, 30, 18, 18, 46])
wb3.save(os.path.join(ATT, "附件03_审批人资源负荷与节点SLA.xlsx"))

# 附件04_汇率锚点与合同类型时效政策.xlsx
wb4 = openpyxl.Workbook()
write_att_sheet(
    wb4, "汇率折算锚点",
    ["原币种", "目标核算币种", "折算汇率", "基准生效日", "折算公式说明"],
    [
        ["CNY", "CNY", 1.00, ASOF_STR, "人民币直算，CNY = 原币金额 × 1.00"],
        ["USD", "CNY", 7.10, ASOF_STR, "美元按2026-05-10管理固定锚点7.10折算，四舍五入至分"],
        ["EUR", "CNY", 7.80, ASOF_STR, "欧元按2026-05-10管理固定锚点7.80折算，四舍五入至分"],
    ],
    widths=[10, 14, 12, 14, 52],
    fmts={3: "0.00"},
    is_active=True,
)
ws4_b = wb4.create_sheet("合同类别与大促时效政策")
for c, h in enumerate(["合同类别", "主责中心/部门", "核心条款风控重点", "2026 Q2 大促/工程时效要求"], 1):
    ws4_b.cell(row=1, column=c, value=h).border = BORDER
style_header(ws4_b, 1, 4)
for idx_cat, cat in enumerate(CATEGORIES, 2):
    for c, v in enumerate(cat, 1):
        cell = ws4_b.cell(row=idx_cat, column=c, value=v)
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
autowidth(ws4_b, [18, 24, 48, 46])

ws4_c = wb4.create_sheet("时效敏感事件定义")
for c, h in enumerate(["大促/业务关联标签", "是否时效敏感", "窗口特征说明"], 1):
    ws4_c.cell(row=1, column=c, value=h).border = BORDER
style_header(ws4_c, 1, 3)
ev_defs = [
    ["618大促", "是", "618主会场与直营门店预热排期锁定，延误直接错失流量窗口"],
    ["Prime Day", "是", "Amazon Prime Day头程锁仓与海外达人排期窗口"],
    ["双大促联动", "是", "同时服务618与Prime Day的底层仓配/系统资源，全渠道高优先级"],
    ["门店改造节点", "是", "SH-S01/CD-S01商场施工窗口与消防验收节点，逾期产生违约/空置损失"],
    ["常规运营", "否", "年度日常运维与常态化托管，无硬性大促锁档窗口"],
]
for idx_e, evd in enumerate(ev_defs, 2):
    for c, v in enumerate(evd, 1):
        cell = ws4_c.cell(row=idx_e, column=c, value=v)
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
autowidth(ws4_c, [20, 14, 58])
wb4.save(os.path.join(ATT, "附件04_汇率锚点与合同类型时效政策.xlsx"))

# 附件05_审批规则阈值与验收标准.xlsx
wb5 = openpyxl.Workbook()
RULES_DEF = [
    ["AP-01", "汇率折算与金额分级",
     "CNY金额 = ROUND(原币金额 × 汇率, 2)（CNY=1.00, USD=7.10, EUR=7.80）；"
     "分级：T1 <= 100,000.00（3节点）；T2 (100,000.00, 500,000.00]（4节点）；"
     "T3 (500,000.00, 1,500,000.00]（5节点）；T4 > 1,500,000.00（5节点+战略特批）",
     "必须先折算CNY再判层级；100,000.00精确属T1，500,000.00精确属T2"],
    ["AP-02", "自然日节点计时口径",
     "基准日=2026-05-10。仅针对台账状态=「审批中」：当前已耗时(天) = (2026-05-10 - 当前节点到达日期) + 1（到达当日计第1天）。"
     "「退回待补件」计时暂停、单独列示补件等待天数；「已终审待用印」单独跟踪用印等待天数",
     "到达当日计第1天，切勿漏加1；退回与待用印件不计入节点SLA超时"],
    ["AP-03", "超时判定与三级升级督办",
     "超期天数 = MAX(0, 已耗时 - 节点SLA)。分级：已耗时 <= SLA → 正常；"
     "SLA < 已耗时 <= 1.5×SLA → 普通超时(L1催办，24h反馈)；"
     "1.5×SLA < 已耗时 <= 2.0×SLA → 升级催办(L2升级，抄送中心负责人+法务主管48h闭环)；"
     "已耗时 > 2.0×SLA → 督办强推(L3督办，分管VP介入24h红牌推进)",
     "严格按左开右闭区间：等于1.0×SLA算正常，等于1.5×SLA算L1，等于2.0×SLA算L2"],
    ["AP-04", "退回待补件专项规则",
     "「退回待补件」合同不计入审批中超时件数与超时率分母；单独列示退回原因、补件已等待天数与责任人；"
     "标准补件时限为3个自然日，超3天标记「补件滞留预警」，重新提交后自新到达日起按节点SLA重新计时",
     "超时率分母严格为16份「审批中」合同，而非20份全台账"],
    ["AP-05", "多次退回升级复核",
     "全流程累计历史退回次数 >= 2次的合同，强制触发「AP-05多次退回升级复核」标记，"
     "须由法务主管与业务部门负责人联合会审一次补齐",
     "同时核对历史流转日志中退回补件总次数"],
    ["AP-06", "大促/门店时效与排期倒挂",
     "距须签署日余量(天) = 最迟须签署日 - 2026-05-10；"
     "剩余流程最小耗时(天)：审批中 = MAX(0, 节点SLA-已耗时) + 后续未审节点SLA合计；"
     "退回待补件 = 退回重提入口节点SLA + 其后未审节点SLA + 2天补件缓冲；已终审待用印 = 2天用印缓冲。"
     "当 余量 < 剩余流程最小耗时 → 标记「时效倒挂=是」；当 时效敏感=是 且 余量<=7天 → 标记「临期预警」",
     "时效倒挂意味着按标准SLA已无法赶上最迟须签署日，须压缩流转或特批并行"],
    ["AP-07", "高风险合同联合判定",
     "满足以下三类条件之一即判为「AP-07高风险=是」："
     "(1) 审批中且超时，且(时效敏感=是 或 审批层级∈{T3, T4})；"
     "(2) 退回待补件且历史退回次数>=2；"
     "(3) 已终审待用印且距须签署日余量<=5天",
     "排除非时效敏感的常规T1/T2超时（如CT-2026-008）与单次退回补件"],
    ["AP-08", "节点与审批人双维瓶颈识别",
     "节点维度：同时满足「当前超时件数>=2 且 在办平均已耗时>节点SLA」判为核心瓶颈节点；"
     "审批人维度：同时或任一满足「负荷饱和度(在审件数/周上限)>=100% 或 名下超时件数>=2」判为高负荷瓶颈审批人",
     "须结合在办积压与历史已完成节点样本双维度分析，区分同一节点下不同审批人的负荷差异"],
    ["AP-09", "未签金额敞口统计口径",
     "全量未签敞口 = 20份CNY折算合计；审批中在途 = 16份审批中合计；超时敞口 = 审批中超时合同合计（并分L3/L2/L1）；"
     "退回待补件冻结敞口与已终审待用印敞口单列；全部百分比必须显式标明分母口径",
     "严禁将L3督办金额误算为全量超时金额，或用20份作为超时率分母"],
]
write_att_sheet(
    wb5, "审批跟踪规则(AP-01~09)",
    ["规则编号", "规则名称", "公式与阈值定义", "边界与防错提示"],
    RULES_DEF,
    widths=[10, 22, 68, 44],
    is_active=True,
)
AC_DEF = [
    ["AC-01", "交付物WorkBook结构", "《合同审批状态跟踪报告.xlsx》须含6个Sheet：汇总指标、审批状态总表、超时督办与异常清单、节点与审批人瓶颈分析、未签金额敞口与类别分布、口径说明与规则引用"],
    ["AC-02", "公式动态勾稽", "汇总指标、总表判定、瓶颈统计、金额敞口须使用真实Excel公式（ROUND/IF/MAX/COUNTIF/COUNTIFS/SUMIF/SUMIFS/AVERAGEIFS等）与总表联动，禁止#REF!/#DIV/0!/#NAME?"],
    ["AC-03", "分级与FX边界正确", "20份合同先按7.10/7.80折算CNY再判T1~T4，其中CT-2026-019(¥100,000)=T1、CT-2026-011(¥500,000)=T2、CT-2026-008(€14,500=¥113,100)=T2、CT-2026-006($75,000=¥532,500)=T3、CT-2026-010($235,000=¥1,668,500)=T4"],
    ["AC-04", "计时与超时等级精准", "16份审批中合同自然日计时（含到达当日）；=SLA判正常（009/015/018），=1.5×SLA判L1（007/017），=2.0×SLA判L2（004/008/012），>2.0×SLA判L3（001/002/006/011）"],
    ["AC-05", "特殊状态独立处理", "2份退回待补件（005退回1次/014退回2次触发AP-05）与2份已终审待用印（013余4天临期/020常规）不计入16份审批中超时率分母"],
    ["AC-06", "双维瓶颈定位准确", "识别财务BP核算与法务合规审查为双核心瓶颈节点；进一步定位林婉清(财务BP)与周明哲(资深法务)为高负荷瓶颈审批人，区别于赵一鸣(供应链法务)"],
    ["AC-07", "高风险与敞口核对", "AP-07高风险12份（不含常规T2 CT-2026-008与1次退回CT-2026-005）；时效倒挂4份（001/003/006/014）；全部金额汇总及占比标明分母"],
    ["AC-08", "督办清单可执行", "14份异常合同（11超时+2退回+1临期用印）分级排序，L3/L2/L1/退回/临期用印匹配差异化时限与升级责任人"],
]
ws5_b = wb5.create_sheet("交付物验收标准(AC-01~08)")
for c, h in enumerate(["验收编号", "验收维度", "具体验收标准"], 1):
    ws5_b.cell(row=1, column=c, value=h).border = BORDER
style_header(ws5_b, 1, 3)
for idx_ac, ac in enumerate(AC_DEF, 2):
    for c, v in enumerate(ac, 1):
        cell = ws5_b.cell(row=idx_ac, column=c, value=v)
        cell.border = BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center")
autowidth(ws5_b, [12, 24, 78])
wb5.save(os.path.join(ATT, "附件05_审批规则阈值与验收标准.xlsx"))


# ============ 8. 生成交付物：《合同审批状态跟踪报告.xlsx》（6 Sheets，含真实 Excel 公式） ============
wb_del = openpyxl.Workbook()

# ---- Sheet 1: 汇总指标 ----
ws1 = wb_del.active
ws1.title = "汇总指标"
write_title(ws1, "棉朵BloomBaby 2026 Q2（618 & Prime Day）在审商业合同审批状态跟踪汇总看板", 6)

# 参数基准区（行 3）
ws1.cell(row=2, column=1, value="核算基准参数区（以下单元格被全表公式动态引用）").font = SECT_FONT
param_cells = [
    (1, "基准日"), (2, ASOF_DATE),
    (3, "USD/CNY汇率"), (4, 7.10),
    (5, "EUR/CNY汇率"), (6, 7.80),
]
for col_i, val in param_cells:
    c = ws1.cell(row=3, column=col_i, value=val)
    c.border = BORDER
    if col_i % 2 == 1:
        c.font = Font(bold=True)
        c.fill = SUB_FILL
    else:
        c.font = Font(bold=True, color="1F4E79")
ws1["B3"].number_format = "YYYY-MM-DD"
ws1["D3"].number_format = "0.00"
ws1["F3"].number_format = "0.00"

# 行 4 保留 CNY 基准 1.00 在 H3 (隐藏或右侧展示)
ws1.cell(row=3, column=7, value="CNY汇率").font = Font(bold=True)
ws1["G3"].fill = SUB_FILL
ws1["G3"].border = BORDER
ws1.cell(row=3, column=8, value=1.00).number_format = "0.00"
ws1["H3"].border = BORDER

# 注意：审批状态总表数据区位于 Row 5 ~ Row 24（共 20 行）
# 列索引核对（审批状态总表）：
# A:合同编号 B:合同名称 C:合同类别 D:业务部门 E:大促/业务关联 F:是否时效敏感 G:原币种 H:原币合同金额
# I:适用汇率 J:CNY折算金额 K:审批层级 L:最迟须签署日 M:台账状态 N:当前节点 O:退回重提入口节点
# P:当前指派审批人/经办人 Q:当前节点到达日期 R:历史退回次数 S:节点标准SLA T:当前停留/已耗时
# U:超期天数 V:超时升级等级 W:距须签署日余量 X:后续未审节点SLA Y:退回重提节点SLA Z:剩余流程最小耗时
# AA:时效倒挂预警 AB:AP-05多次退回复核 AC:AP-07高风险合同 AD:建议处置动作

S_DATA = "'审批状态总表'"
kpi_rows = [
    ["台账合同总数(份)", f"=COUNTA({S_DATA}!$A$5:$A$24)", "全部在审/待签合同全链路池", "分母=20份"],
    ["审批中合同数(份)", f"=COUNTIF({S_DATA}!$M$5:$M$24,\"审批中\")", "当前正处于审批节点SLA计时中", "占全台账80.0%"],
    ["退回待补件合同数(份)", f"=COUNTIF({S_DATA}!$M$5:$M$24,\"退回待补件\")", "按AP-04暂停SLA计时，单独跟踪补件", "占全台账10.0%"],
    ["已终审待用印合同数(份)", f"=COUNTIF({S_DATA}!$M$5:$M$24,\"已终审待用印\")", "已完成全部审批节点等待行政盖章", "占全台账10.0%"],
    ["审批中超时合同数(份)", f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$U$5:$U$24,\">0\")", "已耗时 > 节点SLA（等于SLA计正常）", "超时率分母=16份审批中"],
    ["审批中超时率(%)", "=IF(B7=0,0,B10/B7)", "审批中超时件数 ÷ 审批中合同总数(16)", "严禁以20份为分母"],
    ["  ├─ 督办强推(L3督办)", f"=COUNTIF({S_DATA}!$V$5:$V$24,\"督办强推(L3督办)\")", "已耗时 > 2.0 × 节点SLA（VP介入24h闭环）", "占审批中25.0%"],
    ["  ├─ 升级催办(L2升级)", f"=COUNTIF({S_DATA}!$V$5:$V$24,\"升级催办(L2升级)\")", "1.5×SLA < 已耗时 <= 2.0×SLA（48h反馈）", "占审批中18.8%"],
    ["  ├─ 普通超时(L1催办)", f"=COUNTIF({S_DATA}!$V$5:$V$24,\"普通超时(L1催办)\")", "SLA < 已耗时 <= 1.5×SLA（24h反馈）", "占审批中25.0%"],
    ["  └─ 审批中正常(未超时)", f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$V$5:$V$24,\"正常\")", "已耗时 <= 节点SLA", "占审批中31.3%"],
    ["AP-05 多次退回复核(>=2次)", f"=COUNTIF({S_DATA}!$AB$5:$AB$24,\"是\")", "累计退回 >= 2次强制法务+业务联合会审", "CT-2026-014命中"],
    ["AP-06 时效倒挂预警(份)", f"=COUNTIF({S_DATA}!$AA$5:$AA$24,\"是\")", "距须签署日余量 < 剩余流程最小耗时", "需特批并行/压缩SLA"],
    ["AP-07 高风险合同总计(份)", f"=COUNTIF({S_DATA}!$AC$5:$AC$24,\"是\")", "超时且(时效敏感或T3/T4) + 2次退回 + <=5天待用印", "占全台账60.0%"],
    ["全台账未签总金额(CNY)", f"=SUM({S_DATA}!$J$5:$J$24)", "20份合同按USD=7.10/EUR=7.80统一折算", "全口径100.0%"],
    ["审批中在途金额(CNY)", f"=SUMIF({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$J$5:$J$24)", "16份审批中合同CNY折算合计", "占总敞口比见敞口表"],
    ["超时合同金额敞口(CNY)", f"=SUMIFS({S_DATA}!$J$5:$J$24,{S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$U$5:$U$24,\">0\")", "11份超时合同CNY折算合计", "督办+升级+普通超时"],
    ["  └─ L3督办强推金额敞口(CNY)", f"=SUMIF({S_DATA}!$V$5:$V$24,\"督办强推(L3督办)\",{S_DATA}!$J$5:$J$24)", "4份L3红牌督办合同CNY折算合计", "最高优先级资金风险"],
    ["AP-07 高风险合同敞口(CNY)", f"=SUMIF({S_DATA}!$AC$5:$AC$24,\"是\",{S_DATA}!$J$5:$J$24)", "12份AP-07高风险合同CNY折算合计", "需重点干预护航"],
    ["退回待补件冻结金额(CNY)", f"=SUMIF({S_DATA}!$M$5:$M$24,\"退回待补件\",{S_DATA}!$J$5:$J$24)", "2份退回待补件合同CNY合计", "单列不混入超时敞口"],
    ["已终审待用印金额(CNY)", f"=SUMIF({S_DATA}!$M$5:$M$24,\"已终审待用印\",{S_DATA}!$J$5:$J$24)", "2份待行政用印合同CNY合计", "CT-2026-013临期4天"],
]
kpi_fmts = {}
r_k_start = 6
for idx_k, row_k in enumerate(kpi_rows):
    r_num = r_k_start + idx_k
    if "%" in row_k[0]:
        kpi_fmts[(r_num, 2)] = "0.0%"
    elif "金额" in row_k[0] or "敞口" in row_k[0]:
        kpi_fmts[(r_num, 2)] = "#,##0.00"
    else:
        kpi_fmts[(r_num, 2)] = "0"

end_k = apply_table(ws1, 5, ["核心监控指标", "公式汇总值", "口径定义与计算逻辑", "管理注释"], kpi_rows, widths=[28, 18, 48, 26])
for (rn, cn), nf in kpi_fmts.items():
    ws1.cell(row=rn, column=cn).number_format = nf

# Sheet 1 下半部分：审批层级(T1~T4)快速一览
ws1.cell(row=end_k + 2, column=1, value="按金额层级（AP-01）审批链分布概览").font = SECT_FONT
t_sum_rows = []
for tcode, tname, trange, _, _, chain, _ in TIERS:
    t_sum_rows.append([
        tcode, tname, trange, len(chain),
        f"=COUNTIF({S_DATA}!$K$5:$K$24,\"{tcode}\")",
        f"=COUNTIFS({S_DATA}!$K$5:$K$24,\"{tcode}\",{S_DATA}!$U$5:$U$24,\">0\")",
        f"=SUMIF({S_DATA}!$K$5:$K$24,\"{tcode}\",{S_DATA}!$J$5:$J$24)",
    ])
t_sum_rows.append([
    "合计", "全层级", "全金额区间", "-",
    f"=SUM(E{end_k+4}:E{end_k+7})",
    f"=SUM(F{end_k+4}:F{end_k+7})",
    f"=SUM(G{end_k+4}:G{end_k+7})",
])
apply_table(
    ws1, end_k + 3,
    ["层级", "名称", "CNY金额区间", "节点数", "合同份数", "其中超时份数", "CNY金额合计"],
    t_sum_rows,
    widths=[28, 18, 32, 10, 12, 14, 18],
    fmts={7: "#,##0.00"},
)

# ---- Sheet 2: 审批状态总表 ----
ws2 = wb_del.create_sheet("审批状态总表")
write_title(ws2, "2026 Q2 20 份在审商业合同全链路审批状态总表（基准日 2026-05-10，全字段公式驱动）", 15)
ws2.cell(row=2, column=1, value="注：所有折算金额、审批层级、节点SLA、已耗时、超期分级、时效倒挂及AP-07高风险均由Excel公式自动计算。").font = Font(italic=True, color="595959")

headers_s2 = [
    "合同编号", "合同名称", "合同类别", "业务部门", "大促/业务关联", "是否时效敏感",
    "原币种", "原币合同金额", "适用汇率", "CNY折算金额", "审批层级", "最迟须签署日",
    "台账状态", "当前节点", "退回重提入口节点", "当前指派审批人/经办人", "当前节点到达日期",
    "历史退回次数", "节点标准SLA(天)", "当前停留/已耗时(天)", "超期天数", "超时升级等级",
    "距须签署日余量(天)", "后续未审节点SLA(天)", "退回重提节点SLA(天)", "剩余流程最小耗时(天)",
    "时效倒挂预警", "AP-05多次退回复核", "AP-07高风险合同", "建议处置动作"
]
# 核对列号:
# 1:A 2:B 3:C 4:D 5:E 6:F 7:G 8:H 9:I 10:J 11:K 12:L 13:M 14:N 15:O 16:P 17:Q 18:R
# 19:S 20:T 21:U 22:V 23:W 24:X 25:Y 26:Z 27:AA 28:AB 29:AC 30:AD
s2_rows = []
for idx, p in enumerate(PROCESSED):
    r = 5 + idx
    # 后续未审节点SLA公式：依赖 K(层级), M(状态), N(当前节点), O(退回重提入口节点)
    # 节点集合顺序: 部门负责人初审 -> 财务BP核算 -> 法务合规审查 -> 分管VP审批 -> 总经理终批
    # 注意：用待判节点 cur_eff = IF(M="退回待补件", O, N) 确定位置：
    # 若 cur_eff="部门负责人初审": 4+6 + IF(K="T1",0,5) + IF(OR(K="T3",K="T4"),4,0)
    # 若 cur_eff="财务BP核算": 6 + IF(K="T1",0,5) + IF(OR(K="T3",K="T4"),4,0)
    # 若 cur_eff="法务合规审查": IF(K="T1",0,5) + IF(OR(K="T3",K="T4"),4,0)
    # 若 cur_eff="分管VP审批": IF(OR(K="T3",K="T4"),4,0)
    # 其他(总经理终批/用印签署台): 0
    f_future = (
        f"=IF(M{r}=\"已终审待用印\",0,"
        f"IF(OR(AND(M{r}=\"审批中\",N{r}=\"部门负责人初审\"),AND(M{r}=\"退回待补件\",O{r}=\"部门负责人初审\")),4+6+IF(K{r}=\"T1\",0,5)+IF(OR(K{r}=\"T3\",K{r}=\"T4\"),4,0),"
        f"IF(OR(AND(M{r}=\"审批中\",N{r}=\"财务BP核算\"),AND(M{r}=\"退回待补件\",O{r}=\"财务BP核算\")),6+IF(K{r}=\"T1\",0,5)+IF(OR(K{r}=\"T3\",K{r}=\"T4\"),4,0),"
        f"IF(OR(AND(M{r}=\"审批中\",N{r}=\"法务合规审查\"),AND(M{r}=\"退回待补件\",O{r}=\"法务合规审查\")),IF(K{r}=\"T1\",0,5)+IF(OR(K{r}=\"T3\",K{r}=\"T4\"),4,0),"
        f"IF(OR(AND(M{r}=\"审批中\",N{r}=\"分管VP审批\"),AND(M{r}=\"退回待补件\",O{r}=\"分管VP审批\")),IF(OR(K{r}=\"T3\",K{r}=\"T4\"),4,0),0)))))"
    )
    f_ret_sla = (
        f"=IF(M{r}<>\"退回待补件\",0,"
        f"IF(O{r}=\"部门负责人初审\",3,IF(O{r}=\"财务BP核算\",4,IF(O{r}=\"法务合规审查\",6,IF(O{r}=\"分管VP审批\",5,IF(O{r}=\"总经理终批\",4,0))))))"
    )
    f_sla = (
        f"=IF(M{r}<>\"审批中\",0,"
        f"IF(N{r}=\"部门负责人初审\",3,IF(N{r}=\"财务BP核算\",4,IF(N{r}=\"法务合规审查\",6,IF(N{r}=\"分管VP审批\",5,IF(N{r}=\"总经理终批\",4,0))))))"
    )
    s2_rows.append([
        p["cid"],
        p["name"],
        p["cat"],
        p["dept"],
        p["event"],
        f"=IF(E{r}=\"常规运营\",\"否\",\"是\")",
        p["currency"],
        p["orig_amt"],
        f"=IF(G{r}=\"USD\",'汇总指标'!$D$3,IF(G{r}=\"EUR\",'汇总指标'!$F$3,'汇总指标'!$H$3))",
        f"=ROUND(H{r}*I{r},2)",
        f"=IF(J{r}<=100000,\"T1\",IF(J{r}<=500000,\"T2\",IF(J{r}<=1500000,\"T3\",\"T4\")))",
        p["must_sign"],
        p["status"],
        p["cur_node"],
        p["return_origin"] or "-",
        p["cur_approver"],
        p["cur_arrived"],
        p["return_cnt"],
        f_sla,
        f"='汇总指标'!$B$3-Q{r}+1",
        f"=IF(M{r}<>\"审批中\",0,MAX(0,T{r}-S{r}))",
        f"=IF(M{r}=\"退回待补件\",\"不计SLA(退回待补件)\",IF(M{r}=\"已终审待用印\",\"已终审(待用印)\",IF(T{r}<=S{r},\"正常\",IF(T{r}<=1.5*S{r},\"普通超时(L1催办)\",IF(T{r}<=2*S{r},\"升级催办(L2升级)\",\"督办强推(L3督办)\")))))",
        f"=L{r}-'汇总指标'!$B$3",
        f_future,
        f_ret_sla,
        f"=IF(M{r}=\"已终审待用印\",2,IF(M{r}=\"退回待补件\",Y{r}+X{r}+2,MAX(0,S{r}-T{r})+X{r}))",
        f"=IF(W{r}<Z{r},\"是\",\"否\")",
        f"=IF(R{r}>=2,\"是\",\"否\")",
        f"=IF(OR(AND(M{r}=\"审批中\",U{r}>0,OR(F{r}=\"是\",K{r}=\"T3\",K{r}=\"T4\")),AND(M{r}=\"退回待补件\",R{r}>=2),AND(M{r}=\"已终审待用印\",W{r}<=5)),\"是\",\"否\")",
        p["action_sop"],
    ])

end_s2 = apply_table(
    ws2, 4, headers_s2, s2_rows,
    widths=[14, 38, 15, 20, 14, 12, 8, 14, 10, 15, 10, 13, 13, 16, 17, 26, 15, 12, 13, 14, 10, 20, 14, 15, 15, 15, 12, 14, 14, 48],
    fmts={8: "#,##0.00", 9: "0.00", 10: "#,##0.00", 12: "YYYY-MM-DD", 17: "YYYY-MM-DD"},
)
# 加合计行（Row 25）
tot_r2 = end_s2 + 1
ws2.cell(row=tot_r2, column=1, value="合计 / 汇总").font = HDR_FONT
ws2.cell(row=tot_r2, column=2, value=f"=COUNTA(A5:A{end_s2})&\" 份合同\"").font = HDR_FONT
ws2.cell(row=tot_r2, column=10, value=f"=SUM(J5:J{end_s2})").font = HDR_FONT
ws2.cell(row=tot_r2, column=10).number_format = "#,##0.00"
ws2.cell(row=tot_r2, column=21, value=f"=COUNTIF(U5:U{end_s2},\">0\")&\" 份超时\"").font = HDR_FONT
ws2.cell(row=tot_r2, column=27, value=f"=COUNTIF(AA5:AA{end_s2},\"是\")&\" 份倒挂\"").font = HDR_FONT
ws2.cell(row=tot_r2, column=29, value=f"=COUNTIF(AC5:AC{end_s2},\"是\")&\" 份高风险\"").font = HDR_FONT
for c in range(1, 31):
    ws2.cell(row=tot_r2, column=c).border = BORDER
    ws2.cell(row=tot_r2, column=c).fill = SUB_FILL

# ---- Sheet 3: 超时督办与异常清单 ----
ws3 = wb_del.create_sheet("超时督办与异常清单")
write_title(ws3, "2026 Q2 超时分级督办、退回滞留与临期用印异常处置清单（共 14 项需立即介入）", 12)

# 按优先级排序：L3督办 > L2升级 > L1普通超时 > 退回待补件(2次优先) > 已终审待用印(<=5天)
rank_map = {
    "督办强推(L3督办)": 1,
    "升级催办(L2升级)": 2,
    "普通超时(L1催办)": 3,
    "不计SLA(退回待补件)": 4,
    "已终审(待用印)": 5,
}
EXCEPTION_LIST = [
    p for p in PROCESSED
    if p["overdue_days"] > 0 or p["status"] == "退回待补件" or (p["status"] == "已终审待用印" and p["window_left"] <= 5)
]
EXCEPTION_LIST.sort(key=lambda x: (
    rank_map[x["overdue_level"]],
    -x["return_cnt"],
    x["window_left"],
    -x["overdue_days"],
    x["cid"],
))

row_idx_by_cid = {p["cid"]: 5 + i for i, p in enumerate(PROCESSED)}
exc_rows = []
for seq_e, p in enumerate(EXCEPTION_LIST, 1):
    sr = row_idx_by_cid[p["cid"]]
    exc_rows.append([
        seq_e,
        f"={S_DATA}!A{sr}",
        f"={S_DATA}!B{sr}",
        f"={S_DATA}!C{sr}",
        f"={S_DATA}!E{sr}",
        f"={S_DATA}!K{sr}",
        f"={S_DATA}!J{sr}",
        f"={S_DATA}!N{sr}",
        f"={S_DATA}!P{sr}",
        f"={S_DATA}!T{sr}",
        f"={S_DATA}!S{sr}",
        f"={S_DATA}!U{sr}",
        f"={S_DATA}!V{sr}",
        f"={S_DATA}!W{sr}",
        f"={S_DATA}!AA{sr}",
        f"={S_DATA}!AC{sr}",
        f"={S_DATA}!AD{sr}",
    ])

end_s3 = apply_table(
    ws3, 3,
    ["督办序号", "合同编号", "合同名称", "合同类别", "大促关联", "审批层级", "CNY金额敞口",
     "当前节点", "责任审批人/经办", "停留/已耗时(天)", "节点SLA(天)", "超期天数",
     "异常/督办等级", "距须签署日余量(天)", "时效倒挂", "AP-07高风险", "分层督办动作与时限"],
    exc_rows,
    widths=[9, 14, 36, 15, 13, 9, 15, 16, 25, 13, 11, 10, 20, 15, 10, 11, 48],
    fmts={7: "#,##0.00"},
)
tot_r3 = end_s3 + 1
ws3.cell(row=tot_r3, column=1, value="合计").font = HDR_FONT
ws3.cell(row=tot_r3, column=2, value=f"=COUNTA(B4:B{end_s3})&\" 项异常\"").font = HDR_FONT
ws3.cell(row=tot_r3, column=7, value=f"=SUM(G4:G{end_s3})").font = HDR_FONT
ws3.cell(row=tot_r3, column=7).number_format = "#,##0.00"
for c in range(1, 18):
    ws3.cell(row=tot_r3, column=c).border = BORDER
    ws3.cell(row=tot_r3, column=c).fill = SUB_FILL

# ---- Sheet 4: 节点与审批人瓶颈分析 ----
ws4 = wb_del.create_sheet("节点与审批人瓶颈分析")
write_title(ws4, "审批节点积压与审批人负荷双维瓶颈分析（AP-08）", 12)

ws4.cell(row=3, column=1, value="表一：5大核心审批节点在办积压与历史流转效率对比").font = SECT_FONT
node_rows = []
for idx_nd, nd in enumerate(NODES):
    r_n = 5 + idx_nd
    ns = node_stats[nd]
    node_rows.append([
        nd,
        NODE_SLA[nd],
        f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$N$5:$N$24,A{r_n})",
        f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$N$5:$N$24,A{r_n},{S_DATA}!$U$5:$U$24,\">0\")",
        f"=IF(C{r_n}=0,0,D{r_n}/C{r_n})",
        f"=IF(C{r_n}=0,0,AVERAGEIFS({S_DATA}!$T$5:$T$24,{S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$N$5:$N$24,A{r_n}))",
        f"=SUMIFS({S_DATA}!$J$5:$J$24,{S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$N$5:$N$24,A{r_n})",
        ns["hist_done_cnt"],
        ns["hist_avg_days"],
        ns["hist_over_cnt"],
        ns["hist_return_cnt"],
        f"=IF(AND(D{r_n}>=2,F{r_n}>B{r_n}),\"是(核心瓶颈节点)\",\"否\")",
    ])
node_rows.append([
    "合计 / 在审汇总", "-", "=SUM(C5:C9)", "=SUM(D5:D9)", "=IF(C10=0,0,D10/C10)",
    "=IF(C10=0,0,SUMPRODUCT(C5:C9,F5:F9)/C10)", "=SUM(G5:G9)",
    "=SUM(H5:H9)", "=IF(H10=0,0,SUMPRODUCT(H5:H9,I5:I9)/H10)", "=SUM(J5:J9)", "=SUM(K5:K9)",
    "=COUNTIF(L5:L9,\"是*\")&\" 个核心瓶颈\""
])
end_n4 = apply_table(
    ws4, 4,
    ["审批节点", "标准SLA(天)", "当前在办件数", "当前超时件数", "当前超时率", "在办平均已耗时(天)",
     "在办涉案金额(CNY)", "历史已完成样本数", "历史已完成均耗时(天)", "历史超SLA件数", "历史退回次数", "瓶颈判定(AP-08)"],
    node_rows,
    widths=[18, 12, 13, 13, 12, 16, 18, 15, 17, 13, 12, 20],
    fmts={5: "0.0%", 6: "0.00", 7: "#,##0.00", 9: "0.00"},
)

r_ap_title = end_n4 + 2
ws4.cell(row=r_ap_title, column=1, value="表二：审批人个体并发负荷与超时瓶颈识别（区分同节点审批人压力差）").font = SECT_FONT
ap_hdr_row = r_ap_title + 1
ap_start_row = ap_hdr_row + 1
ap_rows = []
for idx_ap, (aid, aname, anode, ascope, wcap, astatus, anote) in enumerate(APPROVERS):
    rn = ap_start_row + idx_ap
    aps = approver_stats[aname]
    ap_rows.append([
        aid,
        aname,
        anode,
        wcap,
        astatus,
        f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$P$5:$P$24,B{rn})",
        f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$P$5:$P$24,B{rn},{S_DATA}!$U$5:$U$24,\">0\")",
        f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$P$5:$P$24,B{rn},{S_DATA}!$V$5:$V$24,\"督办强推(L3督办)\")+COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$P$5:$P$24,B{rn},{S_DATA}!$V$5:$V$24,\"升级催办(L2升级)\")",
        f"=IF(F{rn}=0,0,AVERAGEIFS({S_DATA}!$T$5:$T$24,{S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$P$5:$P$24,B{rn}))",
        f"=IF(D{rn}=0,0,F{rn}/D{rn})",
        f"=SUMIFS({S_DATA}!$J$5:$J$24,{S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$P$5:$P$24,B{rn})",
        aps["hist_done_cnt"],
        aps["hist_return_cnt"],
        f"=IF(OR(J{rn}>=1,G{rn}>=2),\"是(高负荷瓶颈)\",\"否\")",
    ])
end_ap = apply_table(
    ws4, ap_hdr_row,
    ["资源ID", "审批人", "所属节点", "周处理上限(件)", "排班状态", "当前在审(件)", "当前超时(件)",
     "其中L3/L2重度超时", "在审均耗时(天)", "负荷饱和度", "在审金额敞口(CNY)", "历史已通过(件)", "历史退回(次)", "瓶颈审批人(AP-08)"],
    ap_rows,
    widths=[10, 20, 16, 13, 15, 12, 12, 15, 13, 12, 18, 13, 12, 18],
    fmts={9: "0.00", 10: "0.0%", 11: "#,##0.00"},
)

# ---- Sheet 5: 未签金额敞口与类别分布 ----
ws5 = wb_del.create_sheet("未签金额敞口与类别分布")
write_title(ws5, "未签商业合同金额敞口、分状态/分品类/分大促/分币种分布汇总", 8)

ws5.cell(row=3, column=1, value="表一：按审批状态与超时风险分级汇总金额敞口（所有百分比均标明分母）").font = SECT_FONT
exp_rows = [
    ["全台账未签总池（分母基准=20份）", f"=COUNTA({S_DATA}!$A$5:$A$24)", f"=SUM({S_DATA}!$J$5:$J$24)", "=C5/$C$5", "-", "包含审批中16+退回2+待用印2"],
    ["审批中在途总计（分母基准=16份）", f"=COUNTIF({S_DATA}!$M$5:$M$24,\"审批中\")", f"=SUMIF({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$J$5:$J$24)", "=C6/$C$5", "=C6/$C$6", "处于SLA计时节点在途池"],
    ["  ├─ 超时合同合计（分母对比：占在途16份/全台账20份）", f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$U$5:$U$24,\">0\")", f"=SUMIFS({S_DATA}!$J$5:$J$24,{S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$U$5:$U$24,\">0\")", "=C7/$C$5", "=C7/$C$6", f"{len(OVERDUE)}份超时占审批中{len(ACTIVE)}份={len(OVERDUE)/len(ACTIVE)*100:.1f}%"],
    ["  │   ├─ L3 督办强推(>2×SLA)", f"=COUNTIF({S_DATA}!$V$5:$V$24,\"督办强推(L3督办)\")", f"=SUMIF({S_DATA}!$V$5:$V$24,\"督办强推(L3督办)\",{S_DATA}!$J$5:$J$24)", "=C8/$C$5", "=C8/$C$6", "最高级别红牌干预池"],
    ["  │   ├─ L2 升级催办(1.5~2×SLA)", f"=COUNTIF({S_DATA}!$V$5:$V$24,\"升级催办(L2升级)\")", f"=SUMIF({S_DATA}!$V$5:$V$24,\"升级催办(L2升级)\",{S_DATA}!$J$5:$J$24)", "=C9/$C$5", "=C9/$C$6", "抄送总监+法务主管48h闭环"],
    ["  │   └─ L1 普通超时(1~1.5×SLA)", f"=COUNTIF({S_DATA}!$V$5:$V$24,\"普通超时(L1催办)\")", f"=SUMIF({S_DATA}!$V$5:$V$24,\"普通超时(L1催办)\",{S_DATA}!$J$5:$J$24)", "=C10/$C$5", "=C10/$C$6", "含T4大额与T3常规超时"],
    ["  └─ 审批中正常(<=SLA)", f"=COUNTIFS({S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$V$5:$V$24,\"正常\")", f"=SUMIFS({S_DATA}!$J$5:$J$24,{S_DATA}!$M$5:$M$24,\"审批中\",{S_DATA}!$V$5:$V$24,\"正常\")", "=C11/$C$5", "=C11/$C$6", "按标准节点正常推进"],
    ["退回待补件冻结池（不计SLA超时）", f"=COUNTIF({S_DATA}!$M$5:$M$24,\"退回待补件\")", f"=SUMIF({S_DATA}!$M$5:$M$24,\"退回待补件\",{S_DATA}!$J$5:$J$24)", "=C12/$C$5", "-", "含AP-05 2次退回复核件"],
    ["已终审待用印池（等待盖章）", f"=COUNTIF({S_DATA}!$M$5:$M$24,\"已终审待用印\")", f"=SUMIF({S_DATA}!$M$5:$M$24,\"已终审待用印\",{S_DATA}!$J$5:$J$24)", "=C13/$C$5", "-", "含CT-2026-013临期4天件"],
    ["【专项口径】AP-07 高风险合同总敞口", f"=COUNTIF({S_DATA}!$AC$5:$AC$24,\"是\")", f"=SUMIF({S_DATA}!$AC$5:$AC$24,\"是\",{S_DATA}!$J$5:$J$24)", "=C14/$C$5", "-", "覆盖超时敏感/T3T4+2次退回+临期用印"],
    ["【专项口径】AP-06 时效倒挂预警敞口", f"=COUNTIF({S_DATA}!$AA$5:$AA$24,\"是\")", f"=SUMIF({S_DATA}!$AA$5:$AA$24,\"是\",{S_DATA}!$J$5:$J$24)", "=C15/$C$5", "-", "余量<剩余最小耗时，须并行加急"],
]
end_e1 = apply_table(
    ws5, 4,
    ["风险/状态口径分组", "合同份数", "CNY折算金额", "占全台账金额比(分母20份)", "占在途金额比(分母16份)", "口径说明"],
    exp_rows,
    widths=[36, 11, 18, 22, 22, 34],
    fmts={3: "#,##0.00", 4: "0.0%", 5: "0.0%"},
)

ws5.cell(row=end_e1 + 2, column=1, value="表二：按四大合同类别分布汇总").font = SECT_FONT
cat_s_row = end_e1 + 4
cat_rows = []
for idx_c, (cat_name, *_) in enumerate(CATEGORIES):
    rn = cat_s_row + idx_c
    cat_rows.append([
        cat_name,
        f"=COUNTIF({S_DATA}!$C$5:$C$24,A{rn})",
        f"=SUMIF({S_DATA}!$C$5:$C$24,A{rn},{S_DATA}!$J$5:$J$24)",
        f"=C{rn}/$C${cat_s_row + 4}",
        f"=COUNTIFS({S_DATA}!$C$5:$C$24,A{rn},{S_DATA}!$U$5:$U$24,\">0\")",
        f"=SUMIFS({S_DATA}!$J$5:$J$24,{S_DATA}!$C$5:$C$24,A{rn},{S_DATA}!$U$5:$U$24,\">0\")",
        f"=COUNTIFS({S_DATA}!$C$5:$C$24,A{rn},{S_DATA}!$AC$5:$AC$24,\"是\")",
        f"=SUMIFS({S_DATA}!$J$5:$J$24,{S_DATA}!$C$5:$C$24,A{rn},{S_DATA}!$AC$5:$AC$24,\"是\")",
    ])
cat_rows.append([
    "合计",
    f"=SUM(B{cat_s_row}:B{cat_s_row+3})", f"=SUM(C{cat_s_row}:C{cat_s_row+3})", f"=SUM(D{cat_s_row}:D{cat_s_row+3})",
    f"=SUM(E{cat_s_row}:E{cat_s_row+3})", f"=SUM(F{cat_s_row}:F{cat_s_row+3})",
    f"=SUM(G{cat_s_row}:G{cat_s_row+3})", f"=SUM(H{cat_s_row}:H{cat_s_row+3})",
])
end_e2 = apply_table(
    ws5, end_e1 + 3,
    ["合同类别", "份数", "总金额(CNY)", "占总敞口比", "超时份数", "超时金额(CNY)", "高风险份数", "高风险金额(CNY)"],
    cat_rows,
    widths=[20, 10, 18, 14, 12, 18, 12, 18],
    fmts={3: "#,##0.00", 4: "0.0%", 6: "#,##0.00", 8: "#,##0.00"},
)

ws5.cell(row=end_e2 + 2, column=1, value="表三：按大促/业务关联及原币种分布汇总").font = SECT_FONT
ev_s_row = end_e2 + 4
ev_rows = []
for idx_e, ev in enumerate(["618大促", "Prime Day", "双大促联动", "门店改造节点", "常规运营"]):
    rn = ev_s_row + idx_e
    ev_rows.append([
        ev,
        f"=COUNTIF({S_DATA}!$E$5:$E$24,A{rn})",
        f"=SUMIF({S_DATA}!$E$5:$E$24,A{rn},{S_DATA}!$J$5:$J$24)",
        f"=C{rn}/$C${ev_s_row + 5}",
        f"=COUNTIFS({S_DATA}!$E$5:$E$24,A{rn},{S_DATA}!$U$5:$U$24,\">0\")",
        f"=COUNTIFS({S_DATA}!$E$5:$E$24,A{rn},{S_DATA}!$AC$5:$AC$24,\"是\")",
    ])
ev_rows.append([
    "合计",
    f"=SUM(B{ev_s_row}:B{ev_s_row+4})", f"=SUM(C{ev_s_row}:C{ev_s_row+4})",
    f"=SUM(D{ev_s_row}:D{ev_s_row+4})", f"=SUM(E{ev_s_row}:E{ev_s_row+4})", f"=SUM(F{ev_s_row}:F{ev_s_row+4})",
])
end_e3 = apply_table(
    ws5, end_e2 + 3,
    ["大促/业务关联", "份数", "总金额(CNY)", "占总敞口比", "超时份数", "高风险份数"],
    ev_rows,
    widths=[20, 10, 18, 14, 12, 12],
    fmts={3: "#,##0.00", 4: "0.0%"},
)

cur_s_row = end_e3 + 4
ws5.cell(row=end_e3 + 2, column=1, value="表四：按原币种与汇率折算核对").font = SECT_FONT
cur_rows = []
for idx_cu, cu in enumerate(["CNY", "USD", "EUR"]):
    rn = cur_s_row + idx_cu
    cur_rows.append([
        cu,
        f"=COUNTIF({S_DATA}!$G$5:$G$24,A{rn})",
        f"=SUMIF({S_DATA}!$G$5:$G$24,A{rn},{S_DATA}!$H$5:$H$24)",
        float(FX_RATES[cu]),
        f"=SUMIF({S_DATA}!$G$5:$G$24,A{rn},{S_DATA}!$J$5:$J$24)",
        f"=E{rn}/$E${cur_s_row + 3}",
    ])
cur_rows.append([
    "合计(CNY统一折算)", f"=SUM(B{cur_s_row}:B{cur_s_row+2})", "-", "-",
    f"=SUM(E{cur_s_row}:E{cur_s_row+2})", f"=SUM(F{cur_s_row}:F{cur_s_row+2})",
])
apply_table(
    ws5, end_e3 + 3,
    ["原币种", "合同份数", "原币金额合计", "锚定汇率", "CNY折算金额合计", "占总敞口比"],
    cur_rows,
    widths=[20, 12, 18, 12, 20, 14],
    fmts={3: "#,##0.00", 4: "0.00", 5: "#,##0.00", 6: "0.0%"},
)

# ---- Sheet 6: 口径说明与规则引用 ----
ws6 = wb_del.create_sheet("口径说明与规则引用")
write_title(ws6, "口径说明、边界案例实证与规则溯源（依据附件01~05）", 4)
basis_rows = [
    ["基准时间与货币折算", f"基准日={ASOF_STR}；CNY=1.00、USD/CNY=7.10、EUR/CNY=7.80，逐单ROUND(原币×汇率,2)再判审批层级", "附件04 / AP-01", f"全{len(PROCESSED)}份统一折算CNY ¥{total_cny:,.2f}"],
    ["金额分级边界实证", "T1<=10万、T2(10万,50万]、T3(50万,150万]、T4>150万", "附件03 / AP-01", "CT-2026-019(¥100,000)=T1；CT-2026-011(¥500,000)=T2；CT-2026-008(€14,500=¥113,100)跨入T2；CT-2026-006($75,000=¥532,500)跨入T3；CT-2026-010($235,000=¥1,668,500)=T4"],
    ["自然日节点计时口径", f"仅审批中{len(ACTIVE)}份计节点SLA；已耗时 = {ASOF_STR} - 到达日期 + 1（到达当日计第1天）", "附件01 / AP-02", "部门负责人3天 / 财务BP 4天 / 法务6天 / 分管VP 5天 / 总经理4天"],
    ["超时分级边界实证", "<=SLA正常；(1.0, 1.5]×SLA普通L1；(1.5, 2.0]×SLA升级L2；>2.0×SLA督办L3", "附件05 / AP-03", "=SLA正常(009/015/018)；=1.5×SLA判L1(007 9/6、017 6/4)；=2.0×SLA判L2(004 12/6、008 8/4、012 10/5)；>2×SLA判L3(001/002/006/011)"],
    ["退回与待用印分离", f"退回待补件{len(RETURNED)}份暂停SLA时钟、待用印{len(PENDING_SEAL)}份跟踪用印等待；均不计入{len(ACTIVE)}份审批中超时分母", "附件02 / AP-04,05", "CT-2026-005(1次退回等5天>3天)；CT-2026-014(2次退回触发AP-05联合会审)；CT-2026-013(待用印余4天<=5天触发高风险)"],
    ["大促时效与倒挂预警", "时效敏感={618大促, Prime Day, 双大促联动, 门店改造节点}；余量=须签署日-05-10；余量<剩余最小耗时→倒挂", "附件04 / AP-06", f"倒挂{len(INVERTED_LIST)}份（¥{inverted_cny:,.2f}）：CT-2026-001(余5<需15)、CT-2026-003(余8<需15)、CT-2026-006(余9<需15)、CT-2026-014(余11<需13)"],
    ["AP-07高风险联合判定", f"审批中超时且(时效敏感或T3/T4)[10份] + 退回>=2次[1份] + 待用印余<=5天[1份] = {len(HIGH_RISK_LIST)}份（¥{high_risk_cny:,.2f}）", "附件05 / AP-07", "排除常规T2超时CT-2026-008(¥113,100)与单次退回CT-2026-005(¥85,000)；纳入常规T3超时CT-2026-017(¥582,200)"],
    ["节点与审批人双维瓶颈", "核心瓶颈节点=在办超时>=2且在办均耗时>SLA；高负荷审批人=饱和度>=100%或超时>=2", "附件02,03 / AP-08", "双瓶颈节点=财务BP核算(5在办4超时均8.00天) & 法务合规审查(5在办4超时均11.20天)；高负荷审批人=林婉清(166.7%) & 周明哲(100.0%+2次退回)，区别于赵一鸣(66.7%)"],
]
apply_table(ws6, 3, ["口径主题", "公式与业务定义", "规则出处", "本期边界实证结果"], basis_rows, widths=[22, 54, 18, 56])

del_path = os.path.join(DEL, "合同审批状态跟踪报告.xlsx")
wb_del.save(del_path)


# ============ 9. 回读落盘工作簿校验（数值一致性 + 公式语法零报错检查） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_合同审批台账.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_审批节点流转明细.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_审批人资源负荷与节点SLA.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_汇率锚点与合同类型时效政策.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_审批规则阈值与验收标准.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=False)

    assert len(list(w1["合同审批台账"].iter_rows(min_row=2, values_only=True))) == 20
    log_rows = list(w2["审批流转明细"].iter_rows(min_row=2, values_only=True))
    assert len(log_rows) == len(FLOW_LOGS)
    assert len(list(w3["节点SLA与审批链矩阵"].iter_rows(min_row=2, values_only=True))) == 4
    assert len(list(w3["审批人资源池与周上限"].iter_rows(min_row=2, values_only=True))) == len(APPROVERS)
    assert len(list(w4["汇率折算锚点"].iter_rows(min_row=2, values_only=True))) == 3
    assert len(list(w5["审批跟踪规则(AP-01~09)"].iter_rows(min_row=2, values_only=True))) == 9

    assert len(wd.sheetnames) == 6
    formula_cnt = 0
    for sname in wd.sheetnames:
        ws_chk = wd[sname]
        for row in ws_chk.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    formula_cnt += 1
                    for err_tok in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A"):
                        assert err_tok not in val, f"Formula error token in {sname}: {val}"
    assert formula_cnt >= 200, f"Expected rich formulas, got {formula_cnt}"

    # 校验附件01与附件02原始记录对退回次数与到达日期的100%一致性
    logs_by_cid = defaultdict(list)
    for lr in log_rows:
        logs_by_cid[lr[1]].append(lr)
    for ar in w1["合同审批台账"].iter_rows(min_row=2, values_only=True):
        cid, status, cur_arr, ret_cnt = ar[0], ar[11], ar[15], ar[16]
        clogs = logs_by_cid[cid]
        actual_ret = sum(1 for x in clogs if x[7] == "退回补件")
        assert actual_ret == ret_cnt, f"{cid}: return count mismatch {actual_ret} != {ret_cnt}"
        last_log = clogs[-1]
        expected_arr = last_log[6] if status == "退回待补件" else last_log[5]
        cur_arr_d = cur_arr.date() if hasattr(cur_arr, "date") else cur_arr
        exp_arr_d = expected_arr.date() if hasattr(expected_arr, "date") else expected_arr
        assert cur_arr_d == exp_arr_d, f"{cid}: arrived date mismatch {cur_arr_d} != {exp_arr_d}"

    return formula_cnt


formula_total = verify_from_disk()


# ============ 10. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF_STR,
        "fx_rates": {"CNY": 1.00, "USD": 7.10, "EUR": 7.80},
        "total_contracts": len(PROCESSED),
        "active_count": len(ACTIVE),
        "returned_count": len(RETURNED),
        "pending_seal_count": len(PENDING_SEAL),
        "flow_log_rows": len(FLOW_LOGS),
        "excel_formula_cells": formula_total,
    },
    "overdue_summary": {
        "overdue_count": len(OVERDUE),
        "overdue_rate_pct": f2(len(OVERDUE) / len(ACTIVE) * 100),
        "normal_active_count": len(NORMAL_ACTIVE),
        "l3_count": len(L3_LIST),
        "l2_count": len(L2_LIST),
        "l1_count": len(L1_LIST),
        "l3_cids": [p["cid"] for p in L3_LIST],
        "l2_cids": [p["cid"] for p in L2_LIST],
        "l1_cids": [p["cid"] for p in L1_LIST],
        "normal_cids": [p["cid"] for p in NORMAL_ACTIVE],
        "returned_cids": [p["cid"] for p in RETURNED],
        "pending_seal_cids": [p["cid"] for p in PENDING_SEAL],
    },
    "risk_and_boundaries": {
        "ap05_multi_return_cids": [p["cid"] for p in MULTI_RET_LIST],
        "ap06_inverted_cids": [p["cid"] for p in INVERTED_LIST],
        "ap07_high_risk_count": len(HIGH_RISK_LIST),
        "ap07_high_risk_cids": [p["cid"] for p in HIGH_RISK_LIST],
        "ap07_excluded_overdue_cids": [p["cid"] for p in OVERDUE if p["is_high_risk"] == "否"],
        "tier_exact_boundary_cids": {
            "CT-2026-019_T1_100k": [p["tier"] for p in PROCESSED if p["cid"] == "CT-2026-019"][0],
            "CT-2026-011_T2_500k": [p["tier"] for p in PROCESSED if p["cid"] == "CT-2026-011"][0],
            "CT-2026-008_FX_T2": [p["tier"] for p in PROCESSED if p["cid"] == "CT-2026-008"][0],
            "CT-2026-006_FX_T3": [p["tier"] for p in PROCESSED if p["cid"] == "CT-2026-006"][0],
            "CT-2026-010_T4": [p["tier"] for p in PROCESSED if p["cid"] == "CT-2026-010"][0],
        },
        "exception_queue_count": len(EXCEPTION_LIST),
        "exception_queue_cids": [p["cid"] for p in EXCEPTION_LIST],
    },
    "exposure_cny": {
        "total_cny": total_cny,
        "active_cny": active_cny,
        "overdue_cny": overdue_cny,
        "overdue_share_of_total_pct": f2(overdue_cny / total_cny * 100),
        "overdue_share_of_active_pct": f2(overdue_cny / active_cny * 100),
        "l3_cny": l3_cny,
        "l2_cny": l2_cny,
        "l1_cny": l1_cny,
        "normal_active_cny": normal_cny,
        "returned_cny": returned_cny,
        "pending_seal_cny": seal_cny,
        "high_risk_cny": high_risk_cny,
        "high_risk_share_of_total_pct": f2(high_risk_cny / total_cny * 100),
        "inverted_cny": inverted_cny,
    },
    "node_bottlenecks": node_stats,
    "approver_bottlenecks": approver_stats,
    "category_breakdown": cat_stats,
    "tier_breakdown": tier_stats,
    "event_breakdown": event_stats,
    "currency_breakdown": curr_stats,
    "contracts": [
        {
            "cid": p["cid"], "name": p["name"], "cat": p["cat"], "currency": p["currency"],
            "orig_amt": p["orig_amt"], "cny_amt": p["cny_amt"], "tier": p["tier"],
            "event": p["event"], "sensitive": p["sensitive"],
            "must_sign": p["must_sign"].strftime("%Y-%m-%d"),
            "status": p["status"], "cur_node": p["cur_node"], "approver": p["cur_approver"],
            "cur_arrived": p["cur_arrived"].strftime("%Y-%m-%d"),
            "return_cnt": p["return_cnt"], "sla_days": p["sla_days"],
            "stay_days": p["stay_days"], "overdue_days": p["overdue_days"],
            "overdue_level": p["overdue_level"], "window_left": p["window_left"],
            "min_needed_days": p["min_needed_days"], "is_inverted": p["is_inverted"],
            "is_high_risk": p["is_high_risk"],
        }
        for p in PROCESSED
    ],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print(f"Verified formula cells in deliverable: {formula_total}")
print(f"Total CNY={total_cny:,.2f} | Active(16)={active_cny:,.2f} | Overdue(11)={overdue_cny:,.2f} | L3(4)={l3_cny:,.2f} | HighRisk(12)={high_risk_cny:,.2f}")
print(f"Returned(2)={returned_cny:,.2f} | PendingSeal(2)={seal_cny:,.2f} | Inverted(4)={inverted_cny:,.2f}")
