#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037456607907647 组织与零售人力规划工作流 > 分析组织能力缺口（P1，meta_hit=true）
场景：2026 H1 棉朵BloomBaby 跨境内容电商升级（TikTok Shop US/UK 直播矩阵，场景A）
      + 拉美新市场深化（Mercado Libre MX 本地运营与客服合规，场景B）双场景组织能力缺口分析。
组织规模：出海4大中心共28个岗位（23个存量在岗岗位96名员工 + 5个新设战略岗位0在岗），
          叠加14个新增扩展编制（6个存量岗位扩编 + 8个新设岗位建制，目标总编制110人）。
双币口径：USD 主核算，按汇率锚点 USD/CNY = 7.10 同步折算 CNY。
与 T5（国内新零售+AI数字化，CNY口径，30岗104人+12新增）彻底区隔。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet xlsx + tmp/stats.json
"""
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
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037456607907647"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-05"
FX_USD_CNY = Decimal("7.10")


# ============ 精度与货币工具 ============
def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 1. 能力词典与两场景 Uplift（附件03 源数据） ============
# (cap_id, 能力名称, 能力域, 获取属性, 单级培训费USD, Uplift_A, Uplift_B, 1级锚定, 3级锚定, 5级锚定)
CAPABILITIES = [
    ("C-01", "TikTok直播矩阵调度与实时转化运营", "内容电商域", "可内部培养", 350.0, 1.0, 0.0,
     "了解直播基础流程", "独立完成单场英美直播场控与排品", "统筹US/UK多矩阵号联动直播、峰值流量承接与ROI闭环"),
    ("C-02", "母婴短视频内容策划与爆款脚本编导", "内容电商域", "可内部培养", 300.0, 1.0, 0.0,
     "能按模板剪辑图文视频", "独立编写BB-1000/NB-DB01种草脚本并拍剪", "打造跨市场爆款母婴内容方法论并高产转化"),
    ("C-03", "海外达人矩阵建联与佣金议价管理", "内容电商域", "可内部培养", 320.0, 1.0, 0.0,
     "完成基础邮件建联发样", "维护百人级TikTok母婴达人池并完成佣金谈判", "搭建分层达人MCN护城河与直播专场分销体系"),
    ("C-04", "跨境付费投流算法与大促ROI实时优化", "增长投放域", "外招/外聘优先", 450.0, 1.0, 0.5,
     "会操作基础广告后台建组", "独立跑通TikTok GMV Max与Amazon/ML广告归因调优", "掌控千万级大促多平台跨币种智能竞价与边际ROI模型"),
    ("C-05", "Mercado Libre拉美站点运营与本地定价", "拉美本地化域", "外招/外聘优先", 420.0, 0.0, 1.0,
     "了解ML平台基本入驻规则", "独立负责ML MX站点Listing、Full仓活动与MXN定价", "精通拉美多站点流量机制、大促爆单与汇率对冲定价"),
    ("C-06", "拉美西语母婴本地化沟通与客服处理", "拉美本地化域", "外招/外聘优先", 400.0, 0.0, 1.0,
     "依赖机翻处理简单西语问询", "独立用地道墨西哥西语完成母婴产品售前答疑与客诉安抚", "主导西语母语级品牌声调建设与复杂纠纷零升级闭环"),
    ("C-07", "拉美NOM认证、RFC税务与关务合规", "合规风控域", "外招/外聘优先", 500.0, 0.0, 1.0,
     "了解基础跨境清关单证", "独立跟进母婴品NOM认证贴标、RFC税号及清关预审", "构建拉美税务合规防火墙与高敏感出行/喂养品零扣关体系"),
    ("C-08", "跨平台内容合规与母婴安全宣传风控", "合规风控域", "可内部培养", 280.0, 0.5, 0.5,
     "知晓基础禁用词清单", "熟练审核英/西语母婴安全座椅CS-200及洗护BS-300合规宣称", "建立TikTok/ML/Amazon全平台实时违禁预警与召回应急预案"),
    ("C-09", "多仓柔性补货与大促脉冲库存协同", "供应链域", "可内部培养", 320.0, 0.5, 1.0,
     "能看懂单仓静态库存报表", "统筹杭州仓至美西/欧洲/墨西哥海外仓安全库存与补货调拨", "构建直播脉冲爆单+拉美长船期下的动态安全库存与零断货协同"),
    ("C-10", "大件母婴品逆向物流、质检与客诉闭环", "履约体验域", "可内部培养", 260.0, 0.5, 0.5,
     "按标准流程登记退货工单", "统筹婴儿车BB-1000/安全提篮MB-300海外仓退件拆检与二次翻新", "打通多国退货SOP、残损定责与VOC反向改进闭环"),
    ("C-11", "多语种VOC数据分析与AI提效工具应用", "数智洞察域", "可内部培养", 300.0, 0.5, 0.5,
     "手动汇总Excel评论与工单", "运用AI标签脚本分析英/西语评论痛点并输出SKU改进建议", "建设多语种VOC实时预警看板并驱动内容与选品迭代"),
    ("C-12", "跨文化组织协同与跨境财税结算基础", "组织支撑域", "可内部培养", 220.0, 0.0, 0.0,
     "完成本职常规跨境沟通对接", "顺畅协同杭州总部与美西/欧洲/拉美团队及多币种对账", "驱动跨时区高效组织运作与USD/EUR/MXN全链路合规结算"),
]
CAP_MAP = {c[0]: {
    "cap_id": c[0], "cap_name": c[1], "domain": c[2], "acquire_mode": c[3],
    "unit_train_usd": c[4], "uplift_a": c[5], "uplift_b": c[6],
    "anchor_1": c[7], "anchor_3": c[8], "anchor_5": c[9]
} for c in CAPABILITIES}


# ============ 2. 4大中心 & 28个岗位 & 能力要求（附件01 源数据） ============
# (role_id, 中心, 岗位名称, 职级, 状态, 现状人数, 新增编制, 主责渠道, 场景归属, [(cap_id, base_req, target_mean_or_None, spread_pattern), ...])
# 注意：target_mean 仅用于构建附件02中 96 名员工的原始打分明细；所有统计均由附件02原始打分真实聚合重算！
ROLES_DEF = [
    # 一、海外运营中心（8岗：6存量28人 + 2新设0人；新增编制5）
    ("R-01", "海外运营中心", "Amazon US/EU 资深运营专员", "P6", "存量在岗", 6, 0, "Amazon US/EU", "双场景共享",
     [("C-04", 3.5, 3.67, "normal"), ("C-09", 3.5, 3.67, "high_spread"), ("C-08", 3.0, 3.75, "surplus"), ("C-12", 3.0, 3.83, "surplus")]),
    ("R-02", "海外运营中心", "Shopify 独立站运营专员", "P6", "存量在岗", 4, 0, "Shopify 独立站", "双场景共享",
     [("C-04", 3.5, 3.00, "normal"), ("C-02", 3.0, 3.13, "normal"), ("C-08", 3.5, 3.38, "normal"), ("C-11", 3.0, 2.75, "normal")]),
    ("R-03", "海外运营中心", "TikTok Shop US/UK 店铺运营专员", "P6", "存量在岗", 5, 1, "TikTok Shop US/UK", "场景A重点",
     [("C-01", 4.0, 2.80, "normal"), ("C-03", 3.5, 2.60, "normal"), ("C-08", 3.5, 3.20, "normal"), ("C-09", 3.0, 3.10, "normal")]),
    ("R-04", "海外运营中心", "TikTok 跨境直播场控与主播运营", "P5", "存量在岗", 4, 2, "TikTok Shop US/UK", "场景A重点",
     [("C-01", 4.5, 3.00, "high_spread"), ("C-02", 3.5, 2.88, "normal"), ("C-08", 3.5, 3.13, "normal"), ("C-10", 3.0, 3.25, "normal")]),
    ("R-05", "海外运营中心", "跨境广告投放与ROI优化师", "P6", "存量在岗", 5, 0, "TikTok/Meta/Amazon", "双场景共享",
     [("C-04", 4.0, 3.20, "normal"), ("C-02", 3.0, 3.00, "normal"), ("C-11", 3.5, 3.10, "normal"), ("C-12", 3.0, 3.40, "surplus")]),
    ("R-06", "海外运营中心", "拉美电商渠道开拓专员", "P6", "存量在岗", 4, 0, "Mercado Libre MX", "场景B重点",
     [("C-05", 4.0, 2.50, "normal"), ("C-06", 3.5, 2.13, "normal"), ("C-07", 3.5, 2.38, "normal"), ("C-09", 3.0, 3.25, "normal")]),
    ("R-07", "海外运营中心", "TikTok US 直播运营主管", "M2", "2026H1新设", 0, 1, "TikTok Shop US", "场景A重点",
     [("C-01", 4.5, None, "vacant"), ("C-03", 4.0, None, "vacant"), ("C-04", 4.0, None, "vacant"), ("C-08", 4.0, None, "vacant")]),
    ("R-08", "海外运营中心", "Mercado Libre MX 本地运营专家", "P7", "2026H1新设", 0, 1, "Mercado Libre MX", "场景B重点",
     [("C-05", 4.5, None, "vacant"), ("C-06", 4.0, None, "vacant"), ("C-07", 3.5, None, "vacant"), ("C-09", 3.5, None, "vacant")]),

    # 二、品牌内容营销中心（7岗：6存量24人 + 1新设0人；新增编制3）
    ("R-09", "品牌内容营销中心", "母婴短视频编导与脚本策划", "P6", "存量在岗", 5, 1, "TikTok Shop US/UK", "场景A重点",
     [("C-02", 4.0, 3.00, "normal"), ("C-01", 3.5, 2.40, "normal"), ("C-08", 3.5, 3.00, "high_spread"), ("C-11", 3.0, 3.30, "normal")]),
    ("R-10", "品牌内容营销中心", "海外达人矩阵BD专员", "P6", "存量在岗", 4, 0, "TikTok/INS", "场景A重点",
     [("C-03", 4.0, 2.75, "normal"), ("C-01", 3.0, 2.25, "normal"), ("C-08", 3.0, 3.13, "normal"), ("C-12", 3.5, 3.75, "surplus")]),
    ("R-11", "品牌内容营销中心", "跨境视觉设计与A+页面美工", "P5", "存量在岗", 5, 0, "全跨境平台", "双场景共享",
     [("C-02", 3.0, 3.30, "normal"), ("C-08", 3.5, 3.40, "normal"), ("C-05", 2.5, 2.30, "normal"), ("C-12", 3.0, 3.50, "surplus")]),
    ("R-12", "品牌内容营销中心", "英美社媒社群运营专员", "P5", "存量在岗", 4, 0, "TikTok/INS US/UK", "场景A重点",
     [("C-03", 3.0, 2.88, "normal"), ("C-02", 3.5, 3.00, "normal"), ("C-08", 3.5, 3.25, "normal"), ("C-11", 3.0, 3.13, "normal")]),
    ("R-13", "品牌内容营销中心", "品牌本地化文案与母婴种草编辑", "P6", "存量在岗", 3, 0, "US/EU/MX全渠道", "场景B重点",
     [("C-06", 3.5, 2.00, "normal"), ("C-02", 3.5, 3.67, "normal"), ("C-08", 3.5, 3.83, "normal"), ("C-05", 3.0, 2.33, "normal")]),
    ("R-14", "品牌内容营销中心", "海外内容数据分析师", "P6", "存量在岗", 3, 0, "全跨境平台", "双场景共享",
     [("C-11", 4.0, 3.17, "normal"), ("C-04", 3.5, 3.00, "normal"), ("C-01", 3.0, 2.83, "normal"), ("C-12", 3.0, 3.67, "surplus")]),
    ("R-15", "品牌内容营销中心", "TikTok UK 达人矩阵买手", "P6", "2026H1新设", 0, 2, "TikTok Shop UK", "场景A重点",
     [("C-03", 4.0, None, "vacant"), ("C-01", 3.5, None, "vacant"), ("C-08", 3.5, None, "vacant"), ("C-12", 3.0, None, "vacant")]),

    # 三、跨境商品与供应链中心（7岗：6存量24人 + 1新设0人；新增编制3）
    ("R-16", "跨境商品与供应链中心", "跨境母婴选品与产品开发专员", "P6", "存量在岗", 4, 0, "全跨境平台", "双场景共享",
     [("C-11", 3.5, 3.13, "normal"), ("C-08", 3.5, 3.75, "normal"), ("C-05", 3.0, 2.75, "normal"), ("C-09", 3.5, 3.63, "normal")]),
    ("R-17", "跨境商品与供应链中心", "海外仓补货与库存计划专员", "P6", "存量在岗", 4, 1, "美西/欧洲/墨西哥仓", "双场景共享",
     [("C-09", 4.0, 3.00, "normal"), ("C-11", 3.0, 3.13, "normal"), ("C-07", 3.0, 2.38, "normal"), ("C-12", 3.5, 3.88, "surplus")]),
    ("R-18", "跨境商品与供应链中心", "跨境头程物流与关务协调专员", "P6", "存量在岗", 4, 0, "美西/欧洲/墨西哥仓", "场景B重点",
     [("C-07", 3.5, 2.38, "normal"), ("C-09", 3.5, 3.38, "normal"), ("C-10", 3.0, 3.38, "normal"), ("C-12", 3.5, 3.63, "normal")]),
    ("R-19", "跨境商品与供应链中心", "包装合规与多语种标签工程师", "P6", "存量在岗", 3, 0, "US/EU/MX全渠道", "场景B重点",
     [("C-07", 4.0, 2.67, "normal"), ("C-08", 4.0, 3.83, "normal"), ("C-06", 3.0, 2.17, "normal"), ("C-12", 3.0, 3.50, "surplus")]),
    ("R-20", "跨境商品与供应链中心", "供应链质检与安全认证专员", "P6", "存量在岗", 4, 0, "全跨境平台", "双场景共享",
     [("C-08", 4.0, 4.38, "surplus"), ("C-10", 4.0, 4.13, "normal"), ("C-07", 3.5, 3.25, "normal"), ("C-12", 3.5, 4.25, "surplus")]),
    ("R-21", "跨境商品与供应链中心", "跨境商品定价与毛利测算专员", "P6", "存量在岗", 5, 0, "全跨境平台", "双场景共享",
     [("C-05", 3.0, 2.70, "normal"), ("C-04", 3.0, 3.10, "normal"), ("C-09", 3.0, 3.20, "normal"), ("C-12", 4.0, 4.30, "surplus")]),
    ("R-22", "跨境商品与供应链中心", "墨西哥海外仓与清关协调专员", "P6", "2026H1新设", 0, 2, "墨西哥海外仓", "场景B重点",
     [("C-07", 4.0, None, "vacant"), ("C-09", 4.0, None, "vacant"), ("C-06", 3.5, None, "vacant"), ("C-10", 3.0, None, "vacant")]),

    # 四、全球客户体验与合规支持中心（6岗：5存量20人 + 1新设0人；新增编制3）
    ("R-23", "全球客户体验与合规支持中心", "多语种跨境客服专员", "P5", "存量在岗", 6, 1, "US/EU/MX全渠道", "双场景共享",
     [("C-06", 3.5, 2.08, "normal"), ("C-10", 3.5, 3.42, "high_spread"), ("C-08", 3.0, 3.17, "normal"), ("C-11", 3.0, 2.67, "normal")]),
    ("R-24", "全球客户体验与合规支持中心", "海外售后退换与客诉专家", "P6", "存量在岗", 4, 0, "US/EU/MX全渠道", "双场景共享",
     [("C-10", 4.0, 3.63, "normal"), ("C-06", 3.0, 2.25, "normal"), ("C-08", 3.5, 3.75, "normal"), ("C-11", 3.0, 3.00, "normal")]),
    ("R-25", "全球客户体验与合规支持中心", "VOC客户洞察与退货分析师", "P6", "存量在岗", 3, 0, "全跨境平台", "双场景共享",
     [("C-11", 4.0, 3.17, "normal"), ("C-10", 3.5, 3.33, "normal"), ("C-06", 2.5, 2.00, "normal"), ("C-12", 3.0, 3.50, "surplus")]),
    ("R-26", "全球客户体验与合规支持中心", "跨境电商财务与汇兑核算专员", "P6", "存量在岗", 4, 0, "总部/多币种结算", "常规基线",
     [("C-12", 3.5, 4.25, "surplus"), ("C-07", 3.0, 3.13, "normal"), ("C-05", 2.5, 2.63, "normal"), ("C-11", 3.0, 3.13, "normal")]),
    ("R-27", "全球客户体验与合规支持中心", "出海组织HRBP与外包协调专员", "P6", "存量在岗", 3, 0, "全球支持", "常规基线",
     [("C-12", 4.0, 4.17, "surplus"), ("C-08", 3.0, 3.33, "normal"), ("C-06", 2.5, 2.33, "normal"), ("C-11", 3.0, 3.17, "normal")]),
    ("R-28", "全球客户体验与合规支持中心", "拉美合规与NOM税务法务专员", "P7", "2026H1新设", 0, 2, "Mercado Libre MX", "场景B重点",
     [("C-07", 4.5, None, "vacant"), ("C-08", 4.0, None, "vacant"), ("C-06", 3.5, None, "vacant"), ("C-12", 3.5, None, "vacant")]),
]

# 校验组织总数约束
assert len(ROLES_DEF) == 28
assert sum(r[5] for r in ROLES_DEF) == 96
assert sum(r[6] for r in ROLES_DEF) == 14


# ============ 3. 生成 96 名员工与 384 条原始评估记录（附件02 源数据） ============
SURNAMES = ["陈", "林", "张", "李", "王", "刘", "周", "吴", "徐", "孙", "朱", "胡", "郭", "高", "罗", "何", "郑", "谢", "沈", "韩"]
GIVEN = ["思琪", "宇航", "嘉怡", "子轩", "雨桐", "浩然", "语嫣", "俊杰", "欣怡", "明哲",
         "若曦", "致远", "婉清", "承泽", "舒涵", "梓豪", "诗涵", "景行", "悦然", "博远",
         "可馨", "天宇", "安琪", "一鸣", "心怡", "文博", "梦琪", "瑞霖", "婧怡", "旭东"]

# 确定性构造一组均值为 target_mean 且分值为 0.5 步长的评分序列
def build_scores(n, target_mean, pattern):
    total_half = round(target_mean * n * 2)  # 整数半星总和
    base_h = total_half // n
    rem = total_half % n
    vals = [base_h + (1 if i < rem else 0) for i in range(n)]
    # 仅在显式标记为 high_spread 的边界单元构造 >= 1.50 的极差断层；普通单元保持 <= 1.00 温和波动
    if pattern == "high_spread" and n >= 4:
        # 刻意形成老员工高分与新员工低分断层（极差 >= 1.50）
        vals[0] = min(10, vals[0] + 2)
        vals[-1] = max(2, vals[-1] - 2)
        if n >= 5:
            vals[1] = min(10, vals[1] + 1)
            vals[-2] = max(2, vals[-2] - 1)
    elif rem == 0 and n >= 3:
        # 当完全均分时制造温和 +/-0.5 波动（极差 1.00），不产生 >=1.50 虚假高极差
        if vals[0] < 10 and vals[-1] > 2:
            vals[0] += 1
            vals[-1] -= 1
    # 确保全部落在 [1.0, 5.0] 对应 half in [2, 10]
    for i in range(n):
        vals[i] = max(2, min(10, vals[i]))
    return [v / 2.0 for v in vals]


EMPLOYEES = []     # 96 行员工名录
EMP_SCORES = []    # 384 行个体评分明细
emp_idx = 0
rec_idx = 0

for r in ROLES_DEF:
    rid, center, rname, level, status, hc_cur, hc_new, channel, sc_tag, cap_specs = r
    if hc_cur == 0:
        continue
    role_emps = []
    for k in range(hc_cur):
        emp_idx += 1
        eid = f"EMP-{emp_idx:03d}"
        name = SURNAMES[(emp_idx * 3 + k) % len(SURNAMES)] + GIVEN[(emp_idx * 5 + k) % len(GIVEN)]
        # 混合工龄与绩效，确保有老带新结构
        tenure_m = 28 - k * 4 if k < 2 else max(4, 16 - k * 3)
        perf = "A" if k == 0 else ("B+" if k == 1 else "B")
        lang = "英语C1/西语A2" if rid in ("R-06", "R-13", "R-23") and k == 0 else ("英语B2/西语无" if rid in ("R-23", "R-24", "R-19") else "英语B2+")
        EMPLOYEES.append({
            "emp_id": eid, "name": name, "center": center, "role_id": rid, "role_name": rname,
            "level": level, "tenure_m": tenure_m, "perf_2025": perf, "lang_tag": lang
        })
        role_emps.append((eid, name))

    for cid, base_req, t_mean, pat in cap_specs:
        sc_list = build_scores(hc_cur, t_mean, pat)
        for idx_k, (eid, ename) in enumerate(role_emps):
            rec_idx += 1
            EMP_SCORES.append({
                "rec_id": f"EV-{rec_idx:03d}",
                "emp_id": eid,
                "emp_name": ename,
                "center": center,
                "role_id": rid,
                "role_name": rname,
                "level": level,
                "cap_id": cid,
                "cap_name": CAP_MAP[cid]["cap_name"],
                "score": sc_list[idx_k],
                "eval_cycle": "2025Q4盘点(基准2026-01-05)",
                "eval_note": "主管60%+HRBP校准40%"
            })

assert len(EMPLOYEES) == 96
assert len(EMP_SCORES) == 23 * 4 * 0 + sum(r[5] * 4 for r in ROLES_DEF)  # 96 * 4 = 384


# ============ 4. 14 个新增扩展编制（附件04 源数据） ============
# (exp_id, role_id, 编制性质, 主攻场景, 计划到岗月, 招聘渠道, 单人招募预算USD, 紧迫说明)
EXPANSIONS_DEF = [
    ("EXP-01", "R-07", "新设战略岗位", "场景A", "2026-02", "高端猎头", 4200.0, "US直播矩阵开播前必须到岗的总控负责人"),
    ("EXP-02", "R-08", "新设战略岗位", "场景B", "2026-02", "跨境猎头(拉美背景)", 4000.0, "Mercado Libre MX本地化操盘第一负责人"),
    ("EXP-03", "R-28", "新设战略岗位", "场景B", "2026-02", "高端猎头(法务合规)", 4500.0, "墨西哥RFC税号与NOM母婴安全认证合规守门人"),
    ("EXP-04", "R-28", "新设战略岗位", "场景B", "2026-03", "跨境同行直招", 3200.0, "拉美税务与包装标签复核专项法务"),
    ("EXP-05", "R-15", "新设战略岗位", "场景A", "2026-03", "跨境同行直招", 2600.0, "TikTok UK母婴垂类达人BD与专场买手"),
    ("EXP-06", "R-15", "新设战略岗位", "场景A", "2026-03", "跨境同行直招", 2600.0, "TikTok UK中腰部达人矩阵建联与寄样转化"),
    ("EXP-07", "R-22", "新设战略岗位", "场景B", "2026-03", "跨境同行直招", 2400.0, "墨西哥城Full仓头程清关与转运驻点协调"),
    ("EXP-08", "R-22", "新设战略岗位", "场景B", "2026-04", "社招精准招募", 2200.0, "MX海外仓退货逆向质检与库存核对"),
    ("EXP-09", "R-04", "存量岗位扩编", "场景A", "2026-02", "社招精准招募", 1800.0, "支撑TikTok US日不落双班直播场控排班"),
    ("EXP-10", "R-04", "存量岗位扩编", "场景A", "2026-03", "社招精准招募", 1800.0, "支撑TikTok UK晚高峰直播场控排班"),
    ("EXP-11", "R-03", "存量岗位扩编", "场景A", "2026-03", "跨境同行直招", 2200.0, "承接TikTok Shop US/UK商城货架与活动同步"),
    ("EXP-12", "R-09", "存量岗位扩编", "场景A", "2026-03", "社招精准招募", 2000.0, "扩充母婴大件BB-1000/CS-200短视频日产产能"),
    ("EXP-13", "R-17", "存量岗位扩编", "双场景共享", "2026-03", "跨境同行直招", 2400.0, "应对直播脉冲爆单与MX拉美长链路协同补货"),
    ("EXP-14", "R-23", "存量岗位扩编", "双场景共享", "2026-04", "社招精准招募(西语)", 1500.0, "补充西语母婴售前售后坐席承接MX客诉"),
]
assert len(EXPANSIONS_DEF) == 14


# ============ 5. 规则常量（附件05 规则标准镜像） ============
GRADE_ORDER = {
    "空编阻塞": 0,
    "严重缺口": 1,
    "高度缺口": 2,
    "中度缺口": 3,
    "轻度缺口": 4,
    "无缺口": 5,
}
TRAIN_COEFF = {
    "严重缺口": 1.5,
    "高度缺口": 1.2,
    "中度缺口": 1.0,
    "轻度缺口": 0.0,   # 内部辅导，外部现金采购=0
    "无缺口": 0.0,
    "空编阻塞": 0.0,   # 空编计入招聘预算，不重复计提存量培训费
}


def grade_gap(gap_val, is_vacant):
    if is_vacant:
        return "空编阻塞"
    if gap_val >= 1.50:
        return "严重缺口"
    if gap_val >= 1.00:
        return "高度缺口"
    if gap_val >= 0.50:
        return "中度缺口"
    if gap_val > 0.00:
        return "轻度缺口"
    return "无缺口"


def disposal_for_unit(grade, cap_id, gap_val, is_vacant):
    acq = CAP_MAP[cap_id]["acquire_mode"]
    if is_vacant:
        return "外部精准社招建制", "2026-02~04按到岗月交付"
    if grade == "严重缺口":
        if acq == "外招/外聘优先":
            return "外部引进资深骨干/顾问+集训", "2026-02前完成导入"
        return "高强度专项训练营+外部导师带教", "2026-02内完成结业"
    if grade == "高度缺口":
        return "系统化课程培训+实战带教", "2026-03内达标验收"
    if grade == "中度缺口":
        return "在岗轮训+内部标杆复盘", "2026-04内闭环"
    if grade == "轻度缺口":
        return "在岗自学与月度辅导", "2026-05月度评估"
    # 无缺口
    if gap_val <= -0.50:
        return "内部导师复用（能力盈余）", "持续赋能"
    return "保持现状", "常规盘点"


# ============ 6. 写 5 份输入附件 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="EAF1FB")
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def put_table(ws, start_row, headers, rows, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP_TOP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(rows)


def put_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    return row + 1


# --- 附件01：出海组织架构与岗位编制表 ---
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "口径说明"
write_title(ws1, "附件01 · 棉朵BloomBaby 2026 H1 出海组织架构与岗位编制表", 6)
r = put_note(ws1, 3, f"基准时间：{ASOF} | 覆盖范围：棉朵BloomBaby 跨境出海4大中心共28个标准岗位（23个存量在岗岗位96名员工 + 5个2026 H1新设战略岗位0在岗）。")
r = put_note(ws1, r, "2026 H1 规划新增扩展编制共14个（6个存量岗位扩编 + 8个新设战略岗位建制），合并后目标总编制110人。具体14个编制逐条明细见附件04。")
r = put_note(ws1, r, "每岗位配置4项核心能力及基准需求等级（Base_Req，1~5分制）；2026 H1 两战略场景下的有效需求等级需叠加附件03 uplift 并以5.0封顶。")

ws1_roles = wb1.create_sheet("岗位编制台账")
role_rows = []
for ro in ROLES_DEF:
    rid, center, rname, lvl, status, cur, new, ch, sc, _ = ro
    role_rows.append([rid, center, rname, lvl, status, cur, new, cur + new, ch, sc])
put_table(ws1_roles, 1,
          ["岗位ID", "所属中心", "岗位名称", "职级", "编制状态", "现有在岗人数", "新增扩展编制", "2026H1目标编制", "主责平台/仓库", "场景关联标签"],
          role_rows, widths=[9, 26, 30, 7, 13, 13, 13, 14, 22, 13])

ws1_req = wb1.create_sheet("岗位核心能力要求矩阵")
req_rows = []
for ro in ROLES_DEF:
    rid, center, rname, lvl, status, cur, new, ch, sc, cap_specs = ro
    for idx, (cid, breq, _, _) in enumerate(cap_specs, 1):
        req_rows.append([rid, center, rname, status, cur, new, idx, cid, CAP_MAP[cid]["cap_name"], breq])
put_table(ws1_req, 1,
          ["岗位ID", "所属中心", "岗位名称", "编制状态", "现有在岗人数", "新增扩展编制", "能力序号", "能力ID", "能力名称", "基准需求等级"],
          req_rows, fmts={10: "0.0"}, widths=[9, 24, 28, 12, 12, 12, 9, 9, 32, 13])
wb1.save(os.path.join(ATT, "附件01_出海组织架构与岗位编制表.xlsx"))

# --- 附件02：员工能力评估明细 ---
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "口径说明"
write_title(ws2, "附件02 · 出海在岗员工能力评估明细（96人 / 384条评估记录）", 6)
r = put_note(ws2, 3, f"评估基准：{ASOF}（基于2025 Q4盘点校准结果）。评估采用1.0~5.0分制（0.5分步长），由直属主管评分（60%）与HRBP/跨中心校准评分（40%）加权生成。")
r = put_note(ws2, r, "本附件覆盖23个存量在岗岗位的全部96名员工（每名员工评估其所在岗位的4项核心能力，共384条明细）。5个2026 H1新设岗位当前在岗为0人，无个人记录。")
r = put_note(ws2, r, "提示：部分岗位内部存在新老员工断层（如极差Max-Min>=1.50），聚合分析时须同步输出最小值、最大值与极差，避免均值掩盖短板。")

ws2_emp = wb2.create_sheet("员工基础名录")
put_table(ws2_emp, 1,
          ["员工ID", "姓名", "所属中心", "岗位ID", "岗位名称", "职级", "司龄(月)", "2025绩效", "语种标签"],
          [[e["emp_id"], e["name"], e["center"], e["role_id"], e["role_name"], e["level"], e["tenure_m"], e["perf_2025"], e["lang_tag"]] for e in EMPLOYEES],
          widths=[10, 10, 26, 9, 30, 7, 10, 10, 16])

ws2_sc = wb2.create_sheet("员工能力评分明细")
put_table(ws2_sc, 1,
          ["评估记录ID", "员工ID", "员工姓名", "所属中心", "岗位ID", "岗位名称", "职级", "能力ID", "能力名称", "个人评估得分", "评估周期", "评估口径"],
          [[s["rec_id"], s["emp_id"], s["emp_name"], s["center"], s["role_id"], s["role_name"], s["level"],
            s["cap_id"], s["cap_name"], s["score"], s["eval_cycle"], s["eval_note"]] for s in EMP_SCORES],
          fmts={10: "0.0"}, widths=[11, 10, 10, 24, 9, 28, 7, 9, 32, 13, 24, 20])
wb2.save(os.path.join(ATT, "附件02_员工能力评估明细.xlsx"))

# --- 附件03：能力词典与两场景Uplift矩阵 ---
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "口径说明"
write_title(ws3, "附件03 · 组织能力词典与2026 H1双场景Uplift矩阵", 6)
r = put_note(ws3, 3, "场景A（2026 H1 跨境内容电商升级）：聚焦TikTok Shop US/UK 日不落直播矩阵、达人分销与合规投流转化。")
r = put_note(ws3, r, "场景B（2026 H1 拉美新市场深化）：聚焦Mercado Libre MX 墨西哥本土运营、西语母婴客服、NOM/RFC税务合规与墨西哥仓柔性补货。")
r = put_note(ws3, r, "强约束：场景A与场景B须各自独立计算有效需求等级（Effective_Req = min(5.0, Base_Req + Uplift_s)），严禁将Uplift_A与Uplift_B相加。")

ws3_dict = wb3.create_sheet("能力词典与Uplift")
dict_rows = []
for c in CAPABILITIES:
    cid, cname, dom, acq, train_u, ua, ub, a1, a3, a5 = c
    dict_rows.append([cid, cname, dom, acq, train_u, usd_to_cny(train_u), ua, ub, a1, a3, a5])
put_table(ws3_dict, 1,
          ["能力ID", "能力名称", "能力域", "获取属性", "单级培训单价USD", "单级培训单价CNY", "场景A_Uplift", "场景B_Uplift",
           "1级行为标准", "3级行为标准", "5级行为标准"],
          dict_rows, fmts={5: "#,##0.00", 6: "#,##0.00", 7: "0.0", 8: "0.0"},
          widths=[9, 30, 13, 15, 16, 16, 13, 13, 26, 36, 40])
wb3.save(os.path.join(ATT, "附件03_能力词典与两场景Uplift矩阵.xlsx"))

# --- 附件04：新增扩展编制与培训招募预算表 ---
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "口径说明"
write_title(ws4, "附件04 · 2026 H1 新增扩展编制清单与处置预算参数", 6)
r = put_note(ws4, 3, f"汇率基准：USD/CNY = {FX_USD_CNY}（2025-10均值锚点）。本表列明2026 H1已立项的14个新增扩展编制（EXP-01~EXP-14），逐条计提招募预算。")
r = put_note(ws4, r, "14个编制包含：8个新设战略岗位编制（对应R-07/08/15/22/28，当前在岗=0）+ 6个存量岗位扩编（对应R-03/04/09/17/23，伴随场景能力升级要求）。")

ws4_exp = wb4.create_sheet("新增扩展编制明细")
ROLE_LOOKUP = {r[0]: r for r in ROLES_DEF}
exp_rows = []
for eid, rid, etype, sc_main, pmonth, chn, rec_usd, desc in EXPANSIONS_DEF:
    ro = ROLE_LOOKUP[rid]
    exp_rows.append([eid, ro[1], rid, ro[2], ro[3], etype, sc_main, pmonth, chn, rec_usd, usd_to_cny(rec_usd), desc])
put_table(ws4_exp, 1,
          ["编制ID", "所属中心", "目标岗位ID", "目标岗位名称", "职级", "编制性质", "主攻场景", "计划到岗月", "招聘渠道",
           "招募预算USD", "招募预算CNY", "业务迫切性说明"],
          exp_rows, fmts={10: "#,##0.00", 11: "#,##0.00"},
          widths=[9, 26, 11, 28, 7, 13, 12, 11, 18, 13, 13, 40])

ws4_par = wb4.create_sheet("培训预算系数参数")
par_rows = [
    ["严重缺口", "缺口值 >= 1.50", 1.5, "外部引进资深骨干/顾问+集训 或 高强度训练营+带教", "含外部顾问/专场集训溢价"],
    ["高度缺口", "1.00 <= 缺口值 < 1.50", 1.2, "系统化课程培训+实战带教", "含脱产课程与实战项目评审"],
    ["中度缺口", "0.50 <= 缺口值 < 1.00", 1.0, "在岗轮训+内部标杆复盘", "标准单级课程包采购"],
    ["轻度缺口", "0.00 < 缺口值 < 0.50", 0.0, "在岗自学与月度辅导", "内部导师月度辅导，现金采购=0"],
    ["无缺口", "缺口值 <= 0.00", 0.0, "保持现状 / 内部导师复用", "无现金采购预算"],
    ["空编阻塞", "在岗人数 = 0（新设岗）", 0.0, "外部精准社招建制", "不计培训费，按附件04逐编计提招募预算"],
]
put_table(ws4_par, 1, ["缺口等级", "判定区间", "培训强度系数", "标准处置方式", "预算口径说明"],
          par_rows, fmts={3: "0.0"}, widths=[12, 22, 14, 38, 36])
wb4.save(os.path.join(ATT, "附件04_新增扩展编制与培训招募预算表.xlsx"))

# --- 附件05：评估口径与规则标准（全部规则/公式/阈值权威定义） ---
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "口径说明"
write_title(ws5, "附件05 · 组织能力缺口分析评估口径与规则标准（R-01~R-08）", 5)
r = put_note(ws5, 3, f"基准时间：{ASOF} | 货币与汇率锚点：USD主核算，USD/CNY = {FX_USD_CNY}。本附件为全部计算公式、阈值分级、优先级排序与预算口径的唯一权威定义。")

ws5_rules = wb5.create_sheet("评估规则(R-01~R-08)")
RULES = [
    ("R-01", "组织与数据范围",
     "覆盖棉朵BloomBaby出海4大中心（海外运营中心/品牌内容营销中心/跨境商品与供应链中心/全球客户体验与合规支持中心）共28个岗位×4项核心能力=112个评估单元。"
     "其中23个存量在岗岗位共96名员工（384条个体评估记录，计92个存量能力单元）；5个2026 H1新设战略岗位当前在岗为0人（计20个空编能力单元）。"
     "另有14个新增扩展编制（EXP-01~EXP-14：6个存量扩编+8个新设建制），目标总编制=96+14=110人。",
     "全量岗位与编制"),
    ("R-02", "岗位能力得分聚合计算",
     "存量岗位（在岗人数>0）：岗位现状得分 = 该岗位全部在岗员工在该项能力个人评估得分的算术平均值，按四舍五入保留2位小数（ROUND_HALF_UP）。"
     "同时计算极差（Max-Min）与个人未达标人数（个人得分 < 场景有效需求等级）；若极差 >= 1.50，标记「高极差/内部分化警示=是」，提示均值可能掩盖新老断层。"
     "新设战略岗位（在岗人数=0）：岗位现状得分记为0.00（标注空编未配岗），不拉低存量在岗岗位均分，单独纳入新增编制建制缺口管理。",
     "附件02 -> 112评估单元"),
    ("R-03", "有效需求等级与Uplift",
     "各能力在两场景下的上调幅度见附件03：有效需求等级_s = min(5.0, 基准需求等级 + Uplift_s)，其中 s∈{A, B}，5.0分为能力模型最高封顶上限。"
     "双场景合并执行去重口径下，各(岗位, 能力)单元最终落地标准取有效需求_合并 = max(有效需求_A, 有效需求_B)。",
     "112评估单元 × A/B/合并"),
    ("R-04", "能力缺口值与等级判定",
     "能力缺口值_s = round(有效需求等级_s - 岗位现状得分, 2)。"
     "若岗位在岗人数=0（新设战略岗）：缺口等级统一归类为「空编阻塞」（缺口值等于有效需求等级，属P0级新增建制缺口）。"
     "若岗位在岗人数>0（存量岗）：按缺口值严格左闭右开分级——"
     "严重缺口（P0）：缺口值 >= 1.50；高度缺口（P1）：1.00 <= 缺口值 < 1.50；中度缺口（P2）：0.50 <= 缺口值 < 1.00；"
     "轻度缺口（P3）：0.00 < 缺口值 < 0.50；无缺口（OK）：缺口值 <= 0.00（其中缺口值 <= -0.50 标识为「能力盈余」，可抽调为内部导师）。",
     "缺口分级阈值"),
    ("R-05", "两场景独立缺口分析",
     "场景A（TikTok Shop US/UK直播矩阵）与场景B（Mercado Libre MX拉美深化）必须分别独立完成需求上调、缺口判定、受影响人数及预算测算，严禁将Uplift_A与Uplift_B直接相加。"
     "跨场景对比分为4类：场景A独有升级（Uplift_A>0且Uplift_B=0）、场景B独有升级（Uplift_B>0且Uplift_A=0）、双场景共振升级（Uplift_A>0且Uplift_B>0）、常规基线（Uplift均为0）。"
     "场景A独立总预算 = 场景A存量培训费 + 主攻场景A或双场景共享的新增编制招募费；场景B独立总预算同理；合并去重执行总预算 = 合并去重培训费 + 全部14个新增编制招募费。",
     "双场景独立与去重"),
    ("R-06", "新增编制缺口识别",
     "对附件04共14个新增扩展编制（EXP-01~EXP-14）逐编识别：①新设岗位建制（8个，在岗=0）：属于100%人员真空，必须外部招募且面试卡线按有效需求均分执行；"
     "②存量岗位扩编（6个，对应R-03/04/09/17/23）：检查该岗位是否存在高度/严重存量能力缺口（任意能力缺口>=1.00），若存在则标记「扩编+升级双赤字」，"
     "要求新招人员必须按场景有效需求等级入职（不可沿用旧基准），避免带病扩编，并优先引进高分骨干反哺老员工。",
     "14个新增扩展编制"),
    ("R-07", "处置建议与优先级排序",
     "处置映射：①空编阻塞→外部精准社招建制；②严重缺口且获取属性为「外招/外聘优先」→外部引进资深骨干/顾问+集训，否则→高强度专项训练营+外部导师带教；"
     "③高度缺口→系统化课程培训+实战带教；④中度缺口→在岗轮训+内部标杆复盘；⑤轻度缺口→在岗自学与月度辅导；⑥无缺口→保持现状（盈余者设为内部导师）。"
     "行动优先级排序规则（确定性多级排序）：第一键=严重度等级顺序（空编阻塞/严重缺口 > 高度缺口 > 中度缺口 > 轻度缺口）；"
     "第二键=是否双场景共振（是 > 否）；第三键=缺口值降序；第四键=受影响人数/编制数降序；第五键=岗位ID/编制ID升序。",
     "行动决策与排序"),
    ("R-08", "预算核算与双币折算",
     "存量培训预算（仅对存量岗且缺口值>=0.50计提）：培训预算_USD = round(在岗人数 × 缺口值 × 单级培训单价_USD × 培训强度系数, 2)，"
     "系数取严重缺口=1.5、高度缺口=1.2、中度缺口=1.0；轻度缺口（<0.50）与无缺口培训现金采购=0。"
     "招募预算（14个新增编制）：直接汇总附件04逐编招募预算_USD。"
     "双币折算口径：逐行计算 CNY = round(USD × 7.10, 2)（ROUND_HALF_UP）后分别汇总 USD 与 CNY 合计，确保明细与汇总逐分吻合。",
     "USD/CNY 核算口径"),
]
put_table(ws5_rules, 1, ["规则编号", "规则名称", "规则与公式全文", "适用范围"], RULES, widths=[9, 20, 115, 22])

ws5_acc = wb5.create_sheet("验收标准(AC-01~AC-08)")
ACCS = [
    ("AC-01", "组织基数一致", "4中心、28岗位（23存量96人 + 5新设0人）、14新增编制、110目标编制、384条个人评估与附件01~04完全一致"),
    ("AC-02", "聚合与极差准确", "92个存量单元现状得分由384条明细算术平均（2位小数）复算一致，同步输出Min/Max/极差及高极差(>=1.50)警示"),
    ("AC-03", "有效需求封顶", "两场景分别独立计算 min(5.0, Base+Uplift)，验证Base=4.5+Uplift=1.0封顶为5.0（R-04/C-01、R-08/C-05、R-28/C-07）"),
    ("AC-04", "缺口与空编分离", "92个存量单元按P0/P1/P2/P3/OK阈值准确分级；20个空编单元单列为空编阻塞，不污染存量均值"),
    ("AC-05", "两场景独立与去重", "场景A与场景B各自独立汇总缺口与预算，严禁Uplift叠加；同步核算合并去重预算及去重节省额"),
    ("AC-06", "14编制双赤字识别", "14个新增扩展编制逐条列明建制/扩编属性、有效需求卡线、双赤字标志（存量扩编岗同步存在P0/P1缺口）"),
    ("AC-07", "处置排序确定性", "处置方式与R-07映射100%一致；行动清单按等级→共振→缺口值→人数→ID确定性排序"),
    ("AC-08", "双币预算逐分一致", "所有USD与CNY（×7.10逐行四舍五入）在汇总页、分表与明细加总间零差异"),
]
put_table(ws5_acc, 1, ["验收编号", "验收项", "验收标准"], ACCS, widths=[10, 20, 96])
wb5.save(os.path.join(ATT, "附件05_评估口径与规则标准.xlsx"))


# ============ 7. 由原始附件数据真实计算全量指标 ============
# 从 EMP_SCORES 聚合得到每个 (role_id, cap_id) 的个人评分列表
raw_scores_by_rc = defaultdict(list)
for s in EMP_SCORES:
    raw_scores_by_rc[(s["role_id"], s["cap_id"])].append(s["score"])

# 构造 112 个基础单元记录
UNITS = []
for ro in ROLES_DEF:
    rid, center, rname, lvl, status, hc_cur, hc_new, ch, sc_tag, cap_specs = ro
    is_vacant = (hc_cur == 0)
    for cid, base_req, _, _ in cap_specs:
        cap = CAP_MAP[cid]
        scores = raw_scores_by_rc.get((rid, cid), [])
        assert len(scores) == hc_cur
        if is_vacant:
            cur_score = 0.0
            s_min, s_max, spread = 0.0, 0.0, 0.0
        else:
            cur_score = f2(sum(scores) / len(scores))
            s_min = min(scores)
            s_max = max(scores)
            spread = f2(s_max - s_min)
        high_spread = (not is_vacant) and (spread >= 1.50)

        eff_a = min(5.0, round(base_req + cap["uplift_a"], 2))
        eff_b = min(5.0, round(base_req + cap["uplift_b"], 2))
        eff_m = max(eff_a, eff_b)

        gap_base = f2(base_req - cur_score) if not is_vacant else f2(base_req)
        gap_a = f2(eff_a - cur_score) if not is_vacant else f2(eff_a)
        gap_b = f2(eff_b - cur_score) if not is_vacant else f2(eff_b)
        gap_m = f2(eff_m - cur_score) if not is_vacant else f2(eff_m)

        grade_a = grade_gap(gap_a, is_vacant)
        grade_b = grade_gap(gap_b, is_vacant)
        grade_m = grade_gap(gap_m, is_vacant)

        # 未达标在岗人数（个人得分 < 有效需求）
        below_a = sum(1 for v in scores if v < eff_a) if not is_vacant else 0
        below_b = sum(1 for v in scores if v < eff_b) if not is_vacant else 0
        below_m = sum(1 for v in scores if v < eff_m) if not is_vacant else 0

        # 场景触发类别
        ua, ub = cap["uplift_a"], cap["uplift_b"]
        if ua > 0 and ub > 0:
            sc_class = "双场景共振"
        elif ua > 0:
            sc_class = "场景A独有升级"
        elif ub > 0:
            sc_class = "场景B独有升级"
        else:
            sc_class = "常规基线"

        # 计算各口径培训预算（USD & CNY）
        def calc_train(grade, gap_v):
            if is_vacant or gap_v < 0.50:
                return 0.0, 0.0
            coef = TRAIN_COEFF[grade]
            u = f2(hc_cur * gap_v * cap["unit_train_usd"] * coef)
            return u, usd_to_cny(u)

        disp_a, ddl_a = disposal_for_unit(grade_a, cid, gap_a, is_vacant)
        disp_b, ddl_b = disposal_for_unit(grade_b, cid, gap_b, is_vacant)
        disp_m, ddl_m = disposal_for_unit(grade_m, cid, gap_m, is_vacant)

        tr_a_usd, tr_a_cny = calc_train(grade_a, gap_a)
        tr_b_usd, tr_b_cny = calc_train(grade_b, gap_b)
        tr_m_usd, tr_m_cny = calc_train(grade_m, gap_m)

        UNITS.append({
            "role_id": rid, "center": center, "role_name": rname, "level": lvl,
            "status": status, "is_vacant": is_vacant, "hc_cur": hc_cur, "hc_new": hc_new,
            "sc_tag": sc_tag, "cap_id": cid, "cap_name": cap["cap_name"], "domain": cap["domain"],
            "acquire_mode": cap["acquire_mode"], "unit_train_usd": cap["unit_train_usd"],
            "base_req": base_req, "uplift_a": ua, "uplift_b": ub,
            "eff_a": eff_a, "eff_b": eff_b, "eff_m": eff_m,
            "cap_hit_a": (base_req + ua > 5.0), "cap_hit_b": (base_req + ub > 5.0),
            "cur_score": cur_score, "s_min": s_min, "s_max": s_max, "spread": spread,
            "high_spread": high_spread, "gap_base": gap_base,
            "gap_a": gap_a, "grade_a": grade_a, "below_a": below_a,
            "disp_a": disp_a, "ddl_a": ddl_a, "tr_a_usd": tr_a_usd, "tr_a_cny": tr_a_cny,
            "gap_b": gap_b, "grade_b": grade_b, "below_b": below_b,
            "disp_b": disp_b, "ddl_b": ddl_b, "tr_b_usd": tr_b_usd, "tr_b_cny": tr_b_cny,
            "gap_m": gap_m, "grade_m": grade_m, "below_m": below_m,
            "disp_m": disp_m, "ddl_m": ddl_m, "tr_m_usd": tr_m_usd, "tr_m_cny": tr_m_cny,
            "sc_class": sc_class, "is_resonant": (ua > 0 and ub > 0),
        })

STAFFED_UNITS = [u for u in UNITS if not u["is_vacant"]]
VACANT_UNITS = [u for u in UNITS if u["is_vacant"]]
assert len(UNITS) == 112 and len(STAFFED_UNITS) == 92 and len(VACANT_UNITS) == 20

# 岗位维度汇总（28岗）
ROLE_SUM = {}
for ro in ROLES_DEF:
    rid = ro[0]
    ru = [u for u in UNITS if u["role_id"] == rid]
    is_vac = (ro[5] == 0)
    cur_avg = 0.0 if is_vac else f2(sum(u["cur_score"] for u in ru) / 4)
    eff_a_avg = f2(sum(u["eff_a"] for u in ru) / 4)
    eff_b_avg = f2(sum(u["eff_b"] for u in ru) / 4)
    eff_m_avg = f2(sum(u["eff_m"] for u in ru) / 4)
    gap_a_avg = f2(sum(u["gap_a"] for u in ru) / 4)
    gap_b_avg = f2(sum(u["gap_b"] for u in ru) / 4)
    worst_a = min(ru, key=lambda u: GRADE_ORDER[u["grade_a"]])["grade_a"]
    worst_b = min(ru, key=lambda u: GRADE_ORDER[u["grade_b"]])["grade_b"]
    worst_m = min(ru, key=lambda u: GRADE_ORDER[u["grade_m"]])["grade_m"]
    has_dual_deficit = (not is_vac) and (ro[6] > 0) and any(u["grade_m"] in ("严重缺口", "高度缺口") for u in ru)
    ROLE_SUM[rid] = {
        "role_id": rid, "center": ro[1], "role_name": ro[2], "level": ro[3],
        "status": ro[4], "is_vacant": is_vac, "hc_cur": ro[5], "hc_new": ro[6], "hc_tgt": ro[5] + ro[6],
        "sc_tag": ro[8], "base_avg": f2(sum(u["base_req"] for u in ru) / 4),
        "cur_avg": cur_avg, "eff_a_avg": eff_a_avg, "eff_b_avg": eff_b_avg, "eff_m_avg": eff_m_avg,
        "gap_a_avg": gap_a_avg, "gap_b_avg": gap_b_avg,
        "worst_a": worst_a, "worst_b": worst_b, "worst_m": worst_m,
        "has_dual_deficit": has_dual_deficit,
        "tr_a_usd": sum2(u["tr_a_usd"] for u in ru), "tr_a_cny": sum2(u["tr_a_cny"] for u in ru),
        "tr_b_usd": sum2(u["tr_b_usd"] for u in ru), "tr_b_cny": sum2(u["tr_b_cny"] for u in ru),
        "tr_m_usd": sum2(u["tr_m_usd"] for u in ru), "tr_m_cny": sum2(u["tr_m_cny"] for u in ru),
    }

# 14 个新增扩展编制（EXP-01~EXP-14）逐编计算
EXPANSIONS = []
for eid, rid, etype, sc_main, pmonth, chn, rec_usd, desc in EXPANSIONS_DEF:
    rs = ROLE_SUM[rid]
    rec_cny = usd_to_cny(rec_usd)
    if sc_main == "场景A":
        eff_req_avg = rs["eff_a_avg"]
    elif sc_main == "场景B":
        eff_req_avg = rs["eff_b_avg"]
    else:
        eff_req_avg = rs["eff_m_avg"]
    if etype == "新设战略岗位":
        risk_flag = "纯新设空编(100%建制缺口)"
    elif rs["has_dual_deficit"]:
        risk_flag = "扩编+升级双赤字(需按有效需求卡线)"
    else:
        risk_flag = "常规扩编(按有效需求卡线)"
    EXPANSIONS.append({
        "exp_id": eid, "center": rs["center"], "role_id": rid, "role_name": rs["role_name"],
        "level": rs["level"], "etype": etype, "sc_main": sc_main, "pmonth": pmonth,
        "channel": chn, "rec_usd": rec_usd, "rec_cny": rec_cny, "desc": desc,
        "cur_avg": rs["cur_avg"], "base_avg": rs["base_avg"], "eff_req_avg": eff_req_avg,
        "risk_flag": risk_flag, "is_dual_deficit": rs["has_dual_deficit"],
    })

# 场景招募预算（A=场景A+双场景共享；B=场景B+双场景共享；合并=全部14编制）
exp_a_list = [e for e in EXPANSIONS if e["sc_main"] in ("场景A", "双场景共享")]
exp_b_list = [e for e in EXPANSIONS if e["sc_main"] in ("场景B", "双场景共享")]
rec_a_usd = sum2(e["rec_usd"] for e in exp_a_list)
rec_a_cny = sum2(e["rec_cny"] for e in exp_a_list)
rec_b_usd = sum2(e["rec_usd"] for e in exp_b_list)
rec_b_cny = sum2(e["rec_cny"] for e in exp_b_list)
rec_m_usd = sum2(e["rec_usd"] for e in EXPANSIONS)
rec_m_cny = sum2(e["rec_cny"] for e in EXPANSIONS)

train_a_usd = sum2(u["tr_a_usd"] for u in UNITS)
train_a_cny = sum2(u["tr_a_cny"] for u in UNITS)
train_b_usd = sum2(u["tr_b_usd"] for u in UNITS)
train_b_cny = sum2(u["tr_b_cny"] for u in UNITS)
train_m_usd = sum2(u["tr_m_usd"] for u in UNITS)
train_m_cny = sum2(u["tr_m_cny"] for u in UNITS)

tot_a_usd = sum2([train_a_usd, rec_a_usd])
tot_a_cny = sum2([train_a_cny, rec_a_cny])
tot_b_usd = sum2([train_b_usd, rec_b_usd])
tot_b_cny = sum2([train_b_cny, rec_b_cny])
tot_m_usd = sum2([train_m_usd, rec_m_usd])
tot_m_cny = sum2([train_m_cny, rec_m_cny])

dedup_save_usd = f2(tot_a_usd + tot_b_usd - tot_m_usd)
dedup_save_cny = f2(tot_a_cny + tot_b_cny - tot_m_cny)


# 分级计数统计（存量92单元 vs 空编20单元）
def grade_counts(units, key):
    tiers = ["严重缺口", "高度缺口", "中度缺口", "轻度缺口", "无缺口"]
    return {t: sum(1 for u in units if u[key] == t) for t in tiers}


gc_a = grade_counts(STAFFED_UNITS, "grade_a")
gc_b = grade_counts(STAFFED_UNITS, "grade_b")
gc_m = grade_counts(STAFFED_UNITS, "grade_m")

# 行动优先级排序（合并去重执行视图：所有缺口>0的存量能力单元 + 14个新增扩展编制）
ACTIONS = []
for e in EXPANSIONS:
    # 新增编制：新设战略岗位 -> P0级空编阻塞(rank 0)；存量扩编 -> 若双赤字视为P1高度优先(rank 2)，否则P2(rank 3)
    if e["etype"] == "新设战略岗位":
        sev_label = "空编阻塞(P0-新增建制)"
        tier_rank = 0
        disp_act = "外部精准社招建制"
    elif e["is_dual_deficit"]:
        sev_label = "扩编+升级双赤字(P1)"
        tier_rank = 2
        disp_act = "按有效需求扩编+协同老员升级"
    else:
        sev_label = "常规扩编(P2)"
        tier_rank = 3
        disp_act = "按有效需求扩编招聘"
    is_res = (e["sc_main"] == "双场景共享")
    ACTIONS.append({
        "kind": "新增编制", "ref_id": e["exp_id"], "center": e["center"], "role_id": e["role_id"],
        "role_name": e["role_name"], "cap_or_slot": f"{e['etype']}（{e['pmonth']}到岗）",
        "sc_scope": e["sc_main"], "is_resonant": is_res,
        "eff_req": e["eff_req_avg"], "cur_val": e["cur_avg"],
        "gap_val": f2(e["eff_req_avg"] - e["cur_avg"]) if e["etype"] == "新设战略岗位" else f2(e["eff_req_avg"] - e["cur_avg"]),
        "sev_label": sev_label, "tier_rank": tier_rank, "hc_impact": 1,
        "disp": disp_act, "ddl": e["pmonth"],
        "budget_usd": e["rec_usd"], "budget_cny": e["rec_cny"],
    })

for u in STAFFED_UNITS:
    if u["gap_m"] <= 0:
        continue
    tier_rank = GRADE_ORDER[u["grade_m"]]
    ACTIONS.append({
        "kind": "存量能力提升", "ref_id": f"{u['role_id']}:{u['cap_id']}", "center": u["center"],
        "role_id": u["role_id"], "role_name": u["role_name"],
        "cap_or_slot": f"{u['cap_id']} {u['cap_name']}",
        "sc_scope": u["sc_class"], "is_resonant": u["is_resonant"],
        "eff_req": u["eff_m"], "cur_val": u["cur_score"], "gap_val": u["gap_m"],
        "sev_label": u["grade_m"], "tier_rank": tier_rank, "hc_impact": u["hc_cur"],
        "disp": u["disp_m"], "ddl": u["ddl_m"],
        "budget_usd": u["tr_m_usd"], "budget_cny": u["tr_m_cny"],
    })

# 确定性多级排序（R-07）
ACTIONS.sort(key=lambda a: (
    a["tier_rank"],
    0 if a["is_resonant"] else 1,
    -a["gap_val"],
    -a["hc_impact"],
    a["ref_id"],
))
for i, a in enumerate(ACTIONS, 1):
    a["act_id"] = f"ACT-{i:03d}"

# 处置方式汇总
disp_agg = defaultdict(lambda: {"n": 0, "hc": 0, "usd": 0.0, "cny": 0.0})
for a in ACTIONS:
    d = disp_agg[a["disp"]]
    d["n"] += 1
    d["hc"] += a["hc_impact"]
    d["usd"] = sum2([d["usd"], a["budget_usd"]])
    d["cny"] = sum2([d["cny"], a["budget_cny"]])
# 也加入「无缺口-内部导师复用/保持现状」统计
surplus_units = [u for u in STAFFED_UNITS if u["gap_m"] <= -0.50]
ok_normal_units = [u for u in STAFFED_UNITS if -0.50 < u["gap_m"] <= 0.0]

# 中心维度汇总
CENTERS = ["海外运营中心", "品牌内容营销中心", "跨境商品与供应链中心", "全球客户体验与合规支持中心"]
center_agg = {}
for cname in CENTERS:
    croles = [ro for ro in ROLES_DEF if ro[1] == cname]
    cunits = [u for u in UNITS if u["center"] == cname]
    cstaff = [u for u in STAFFED_UNITS if u["center"] == cname]
    cexp = [e for e in EXPANSIONS if e["center"] == cname]
    cexp_a = [e for e in cexp if e["sc_main"] in ("场景A", "双场景共享")]
    cexp_b = [e for e in cexp if e["sc_main"] in ("场景B", "双场景共享")]
    center_agg[cname] = {
        "roles": len(croles),
        "hc_cur": sum(ro[5] for ro in croles),
        "hc_new": sum(ro[6] for ro in croles),
        "hc_tgt": sum(ro[5] + ro[6] for ro in croles),
        "a_p0p1": sum(1 for u in cstaff if u["grade_a"] in ("严重缺口", "高度缺口")),
        "b_p0p1": sum(1 for u in cstaff if u["grade_b"] in ("严重缺口", "高度缺口")),
        "m_p0p1": sum(1 for u in cstaff if u["grade_m"] in ("严重缺口", "高度缺口")),
        "a_usd": sum2([sum2(u["tr_a_usd"] for u in cunits), sum2(e["rec_usd"] for e in cexp_a)]),
        "a_cny": sum2([sum2(u["tr_a_cny"] for u in cunits), sum2(e["rec_cny"] for e in cexp_a)]),
        "b_usd": sum2([sum2(u["tr_b_usd"] for u in cunits), sum2(e["rec_usd"] for e in cexp_b)]),
        "b_cny": sum2([sum2(u["tr_b_cny"] for u in cunits), sum2(e["rec_cny"] for e in cexp_b)]),
        "m_usd": sum2([sum2(u["tr_m_usd"] for u in cunits), sum2(e["rec_usd"] for e in cexp)]),
        "m_cny": sum2([sum2(u["tr_m_cny"] for u in cunits), sum2(e["rec_cny"] for e in cexp)]),
    }

# 双场景触发分类汇总
sc_class_agg = {}
for sc in ["场景A独有升级", "场景B独有升级", "双场景共振", "常规基线"]:
    su = [u for u in STAFFED_UNITS if u["sc_class"] == sc]
    sc_class_agg[sc] = {
        "staffed_units": len(su),
        "a_p0p1": sum(1 for u in su if u["grade_a"] in ("严重缺口", "高度缺口")),
        "b_p0p1": sum(1 for u in su if u["grade_b"] in ("严重缺口", "高度缺口")),
        "tr_a_usd": sum2(u["tr_a_usd"] for u in su),
        "tr_b_usd": sum2(u["tr_b_usd"] for u in su),
        "tr_m_usd": sum2(u["tr_m_usd"] for u in su),
        "tr_m_cny": sum2(u["tr_m_cny"] for u in su),
    }


# ============ 8. 写交付物：出海组织能力缺口分析报告.xlsx（7 Sheets） ============
wb_del = openpyxl.Workbook()

# Sheet 1: 汇总指标
ws = wb_del.active
ws.title = "汇总指标"
write_title(ws, f"棉朵BloomBaby 2026 H1 出海组织能力缺口分析汇总指标（基准{ASOF}，双币USD/CNY）", 4)
put_note(ws, 2, f"汇率锚点：USD/CNY = {FX_USD_CNY}。所有指标由附件01~04明细及附件05规则R-01~R-08复算生成。")
SUM_ROWS = [
    ["组织范围", "4大出海中心 / 28个岗位（23存量+5新设）", "96名在岗员工 + 14个新增编制 = 110目标编制"],
    ["评估单元规模", "112个（岗位×能力）单元", "92个存量评估单元（384条个人分）+ 20个新设空编单元"],
    ["5.0封顶边界触发", f"场景A {sum(1 for u in UNITS if u['cap_hit_a'])}项 / 场景B {sum(1 for u in UNITS if u['cap_hit_b'])}项", "R-03规则 min(5.0, Base+Uplift)"],
    ["高极差内部分化警示", f"{sum(1 for u in STAFFED_UNITS if u['high_spread'])}个存量能力单元", "极差 Max-Min >= 1.50（均值掩盖新老断层）"],
    ["场景A存量缺口分布", f"严重P0 {gc_a['严重缺口']} / 高度P1 {gc_a['高度缺口']} / 中度P2 {gc_a['中度缺口']} / 轻度P3 {gc_a['轻度缺口']} / 无缺口 {gc_a['无缺口']}", "分母=92存量单元（另含20空编单元）"],
    ["场景A独立预算", f"${tot_a_usd:,.2f}（¥{tot_a_cny:,.2f}）", f"培训${train_a_usd:,.2f} + 场景A/共享招募${rec_a_usd:,.2f}（{len(exp_a_list)}编制）"],
    ["场景B存量缺口分布", f"严重P0 {gc_b['严重缺口']} / 高度P1 {gc_b['高度缺口']} / 中度P2 {gc_b['中度缺口']} / 轻度P3 {gc_b['轻度缺口']} / 无缺口 {gc_b['无缺口']}", "分母=92存量单元（另含20空编单元）"],
    ["场景B独立预算", f"${tot_b_usd:,.2f}（¥{tot_b_cny:,.2f}）", f"培训${train_b_usd:,.2f} + 场景B/共享招募${rec_b_usd:,.2f}（{len(exp_b_list)}编制）"],
    ["合并去重缺口分布", f"严重P0 {gc_m['严重缺口']} / 高度P1 {gc_m['高度缺口']} / 中度P2 {gc_m['中度缺口']} / 轻度P3 {gc_m['轻度缺口']} / 无缺口 {gc_m['无缺口']}", "取两场景max有效需求等级，分母=92存量单元"],
    ["合并去重存量培训预算", f"${train_m_usd:,.2f}（¥{train_m_cny:,.2f}）", "仅缺口>=0.50计提（R-08系数1.5/1.2/1.0）"],
    ["14新增编制招募预算", f"${rec_m_usd:,.2f}（¥{rec_m_cny:,.2f}）", f"新设建制8个 + 存量扩编6个（其中扩编+升级双赤字{sum(1 for e in EXPANSIONS if e['is_dual_deficit'])}个）"],
    ["2026H1合并执行总预算", f"${tot_m_usd:,.2f}（¥{tot_m_cny:,.2f}）", "去重培训预算 + 14编制招募预算"],
    ["双场景去重节省额", f"${dedup_save_usd:,.2f}（¥{dedup_save_cny:,.2f}）", "场景A独立预算 + 场景B独立预算 - 合并执行总预算"],
    ["能力盈余可做导师池", f"{len(surplus_units)}个存量能力单元", "合并口径缺口值 <= -0.50（可抽调担任内部导师）"],
]
put_table(ws, 4, ["核心指标", "数值/分布", "口径说明"], SUM_ROWS, widths=[24, 54, 48])

# Sheet 2: 岗位能力得分汇总
ws2 = wb_del.create_sheet("岗位能力得分汇总")
write_title(ws2, "岗位能力得分聚合汇总（112个岗位-能力单元，由384条个体评分聚合）", 12)
put_table(ws2, 3,
          ["岗位ID", "所属中心", "岗位名称", "编制状态", "在岗人数", "新增编制", "能力ID", "能力名称",
           "基准需求", "岗位现状得分", "个体最低分", "个体最高分", "个体极差", "高极差警示", "基准缺口"],
          [[u["role_id"], u["center"], u["role_name"], u["status"], u["hc_cur"], u["hc_new"], u["cap_id"], u["cap_name"],
            u["base_req"], u["cur_score"], u["s_min"], u["s_max"], u["spread"],
            "是" if u["high_spread"] else "否", u["gap_base"]] for u in UNITS],
          fmts={9: "0.0", 10: "0.00", 11: "0.0", 12: "0.0", 13: "0.00", 15: "0.00"},
          widths=[9, 24, 28, 12, 9, 9, 8, 30, 10, 12, 10, 10, 10, 11, 10])


# Sheet 3 & 4 生成器（场景A / 场景B 独立明细）
def write_scenario_sheet(wb, sheet_name, title_txt, sc_key):
    ws_s = wb.create_sheet(sheet_name)
    write_title(ws_s, title_txt, 17)
    uplift_k = f"uplift_{sc_key}"
    eff_k = f"eff_{sc_key}"
    cap_k = f"cap_hit_{sc_key}"
    gap_k = f"gap_{sc_key}"
    grade_k = f"grade_{sc_key}"
    below_k = f"below_{sc_key}"
    disp_k = f"disp_{sc_key}"
    tr_u_k = f"tr_{sc_key}_usd"
    tr_c_k = f"tr_{sc_key}_cny"
    ordered = sorted(UNITS, key=lambda u: (GRADE_ORDER[u[grade_k]], -u[gap_k], -u["hc_cur"], u["role_id"], u["cap_id"]))
    rows = []
    for idx, u in enumerate(ordered, 1):
        rows.append([
            idx, u["center"], u["role_id"], u["role_name"], u["status"], u["hc_cur"], u["cap_id"], u["cap_name"],
            u["base_req"], u[uplift_k], u[eff_k], "是" if u[cap_k] else "否",
            u["cur_score"], u[gap_k], u[grade_k], u[below_k], u[disp_k], u[tr_u_k], u[tr_c_k]
        ])
    put_table(ws_s, 3,
              ["排序", "所属中心", "岗位ID", "岗位名称", "编制状态", "在岗人数", "能力ID", "能力名称",
               "基准需求", "场景Uplift", "有效需求", "5.0封顶", "岗位现状得分", "能力缺口值", "缺口等级",
               "个人未达标数", "处置建议", "培训预算USD", "培训预算CNY"],
              rows,
              fmts={9: "0.0", 10: "0.0", 11: "0.0", 13: "0.00", 14: "0.00", 18: "#,##0.00", 19: "#,##0.00"},
              widths=[6, 22, 8, 26, 11, 9, 8, 28, 9, 10, 9, 8, 12, 11, 11, 12, 26, 13, 13])


write_scenario_sheet(wb_del, "场景A_能力缺口明细",
                     f"场景A（TikTok Shop US/UK 直播矩阵内容电商升级）独立缺口明细（培训合计 ${train_a_usd:,.2f} / ¥{train_a_cny:,.2f}）", "a")
write_scenario_sheet(wb_del, "场景B_能力缺口明细",
                     f"场景B（Mercado Libre MX 拉美新市场深化与合规）独立缺口明细（培训合计 ${train_b_usd:,.2f} / ¥{train_b_cny:,.2f}）", "b")

# Sheet 5: 双场景对比与中心汇总
ws5_cmp = wb_del.create_sheet("双场景对比与中心汇总")
write_title(ws5_cmp, "双场景独立对比、4大中心汇总与28岗位画像", 11)
r_next = put_table(ws5_cmp, 3,
                   ["中心名称", "岗位数", "在岗人数", "新增编制", "目标编制",
                    "场景A_P0+P1", "场景B_P0+P1", "场景A总预算USD", "场景B总预算USD", "合并执行总预算USD", "合并执行总预算CNY"],
                   [[c, center_agg[c]["roles"], center_agg[c]["hc_cur"], center_agg[c]["hc_new"], center_agg[c]["hc_tgt"],
                     center_agg[c]["a_p0p1"], center_agg[c]["b_p0p1"],
                     center_agg[c]["a_usd"], center_agg[c]["b_usd"], center_agg[c]["m_usd"], center_agg[c]["m_cny"]]
                    for c in CENTERS] + [[
                       "合计", 28, 96, 14, 110,
                       gc_a["严重缺口"] + gc_a["高度缺口"], gc_b["严重缺口"] + gc_b["高度缺口"],
                       tot_a_usd, tot_b_usd, tot_m_usd, tot_m_cny
                   ]],
                   fmts={8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
                   widths=[26, 8, 9, 9, 9, 12, 12, 16, 16, 18, 18])

r_next += 2
ws5_cmp.cell(row=r_next, column=1, value="两场景升级触发分类对比（92个存量单元）").font = SECT_FONT
r_next = put_table(ws5_cmp, r_next + 1,
                   ["场景触发分类", "存量单元数", "场景A_P0+P1", "场景B_P0+P1", "场景A培训USD", "场景B培训USD", "去重培训USD", "去重培训CNY"],
                   [[k, sc_class_agg[k]["staffed_units"], sc_class_agg[k]["a_p0p1"], sc_class_agg[k]["b_p0p1"],
                     sc_class_agg[k]["tr_a_usd"], sc_class_agg[k]["tr_b_usd"], sc_class_agg[k]["tr_m_usd"], sc_class_agg[k]["tr_m_cny"]]
                    for k in ["场景A独有升级", "场景B独有升级", "双场景共振", "常规基线"]],
                   fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"})

r_next += 2
ws5_cmp.cell(row=r_next, column=1, value="28个岗位双场景能力与预算总览").font = SECT_FONT
put_table(ws5_cmp, r_next + 1,
          ["岗位ID", "中心", "岗位名称", "状态", "在岗", "新增", "现状均分", "场景A最高缺口", "场景B最高缺口", "去重培训USD", "去重培训CNY"],
          [[ROLE_SUM[ro[0]]["role_id"], ROLE_SUM[ro[0]]["center"], ROLE_SUM[ro[0]]["role_name"], ROLE_SUM[ro[0]]["status"],
            ROLE_SUM[ro[0]]["hc_cur"], ROLE_SUM[ro[0]]["hc_new"], ROLE_SUM[ro[0]]["cur_avg"],
            ROLE_SUM[ro[0]]["worst_a"], ROLE_SUM[ro[0]]["worst_b"], ROLE_SUM[ro[0]]["tr_m_usd"], ROLE_SUM[ro[0]]["tr_m_cny"]]
           for ro in ROLES_DEF],
          fmts={7: "0.00", 10: "#,##0.00", 11: "#,##0.00"})

# Sheet 6: 新增编制缺口识别
ws6 = wb_del.create_sheet("新增编制缺口识别")
write_title(ws6, f"2026 H1 14个新增扩展编制缺口识别与双赤字诊断（招募合计 ${rec_m_usd:,.2f} / ¥{rec_m_cny:,.2f}）", 12)
put_table(ws6, 3,
          ["编制ID", "所属中心", "岗位ID", "目标岗位名称", "职级", "编制性质", "主攻场景", "计划到岗月",
           "存量现状均分", "有效需求准入均分", "缺口与双赤字诊断", "招聘渠道", "招募预算USD", "招募预算CNY", "业务迫切性说明"],
          [[e["exp_id"], e["center"], e["role_id"], e["role_name"], e["level"], e["etype"], e["sc_main"], e["pmonth"],
            e["cur_avg"], e["eff_req_avg"], e["risk_flag"], e["channel"], e["rec_usd"], e["rec_cny"], e["desc"]]
           for e in EXPANSIONS],
          fmts={9: "0.00", 10: "0.00", 13: "#,##0.00", 14: "#,##0.00"},
          widths=[9, 24, 9, 28, 7, 13, 12, 11, 13, 16, 26, 18, 13, 13, 38])

# Sheet 7: 处置建议与优先级排序
ws7 = wb_del.create_sheet("处置建议与优先级排序")
write_title(ws7, f"2026 H1 组织能力缺口处置建议与优先级排序（合并去重执行总预算 ${tot_m_usd:,.2f} / ¥{tot_m_cny:,.2f}）", 12)
r7 = put_table(ws7, 3,
               ["行动编号", "行动类型", "关联ID", "所属中心", "岗位名称", "能力项/编制明细", "场景归属", "共振",
                "有效需求", "现状得分", "缺口值", "严重度等级", "受影响人/编", "处置方式", "完成时限", "预算USD", "预算CNY"],
               [[a["act_id"], a["kind"], a["ref_id"], a["center"], a["role_name"], a["cap_or_slot"], a["sc_scope"],
                 "是" if a["is_resonant"] else "否", a["eff_req"], a["cur_val"], a["gap_val"], a["sev_label"],
                 a["hc_impact"], a["disp"], a["ddl"], a["budget_usd"], a["budget_cny"]] for a in ACTIONS],
               fmts={9: "0.00", 10: "0.00", 11: "0.00", 16: "#,##0.00", 17: "#,##0.00"},
               widths=[9, 13, 13, 22, 26, 30, 13, 6, 9, 9, 8, 20, 11, 28, 18, 13, 13])

r7 += 2
ws7.cell(row=r7, column=1, value="分处置方式行动与预算汇总（含无缺口单元闭环口径）").font = SECT_FONT
disp_rows = [[k, v["n"], v["hc"], v["usd"], v["cny"], pct(v["usd"], tot_m_usd) if tot_m_usd else "0.0%"]
             for k, v in sorted(disp_agg.items(), key=lambda kv: (-kv[1]["usd"], -kv[1]["n"]))]
disp_rows.append(["合计（需行动92项=78缺口+14编制）", len(ACTIONS), sum(a["hc_impact"] for a in ACTIONS), tot_m_usd, tot_m_cny, "100.0%"])
disp_rows.append(["无缺口-内部导师复用（能力盈余<=-0.50）", len(surplus_units), sum(u["hc_cur"] for u in surplus_units), 0.0, 0.0, "0.0%"])
disp_rows.append(["无缺口-保持现状（达标[-0.49, 0.00]）", len(ok_normal_units), sum(u["hc_cur"] for u in ok_normal_units), 0.0, 0.0, "0.0%"])
put_table(ws7, r7 + 1, ["处置方式", "单元/行动数", "覆盖人次/编制", "预算USD", "预算CNY", "占总预算比"],
          disp_rows, fmts={4: "#,##0.00", 5: "#,##0.00"})

del_path = os.path.join(DEL, "出海组织能力缺口分析报告.xlsx")
wb_del.save(del_path)


# ============ 9. 独立回读验证（从刚落盘的 xlsx 复算，校验 0 误差） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_出海组织架构与岗位编制表.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_员工能力评估明细.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_能力词典与两场景Uplift矩阵.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_新增扩展编制与培训招募预算表.xlsx"), data_only=True)
    wd = openpyxl.load_workbook(del_path, data_only=True)

    r_rows = list(w1["岗位编制台账"].iter_rows(min_row=2, values_only=True))
    assert len(r_rows) == 28
    assert sum(x[5] for x in r_rows) == 96
    assert sum(x[6] for x in r_rows) == 14

    e_rows = list(w2["员工能力评分明细"].iter_rows(min_row=2, values_only=True))
    assert len(e_rows) == 384
    # 从落盘附件02重新聚合 (role_id, cap_id) 均分并逐一比对交付物 Sheet2
    disk_sc = defaultdict(list)
    for er in e_rows:
        disk_sc[(er[4], er[7])].append(float(er[9]))
    del_s2 = list(wd["岗位能力得分汇总"].iter_rows(min_row=4, max_row=115, values_only=True))
    assert len(del_s2) == 112
    for dr in del_s2:
        rid, hc_cur, cid, cur_sc = dr[0], dr[4], dr[6], dr[9]
        if hc_cur == 0:
            assert cur_sc == 0.0
        else:
            expected_sc = f2(sum(disk_sc[(rid, cid)]) / len(disk_sc[(rid, cid)]))
            assert cur_sc == expected_sc, f"{rid}:{cid} {cur_sc} != {expected_sc}"

    c_rows = list(w3["能力词典与Uplift"].iter_rows(min_row=2, values_only=True))
    assert len(c_rows) == 12

    x_rows = list(w4["新增扩展编制明细"].iter_rows(min_row=2, values_only=True))
    assert len(x_rows) == 14
    assert sum2(x[9] for x in x_rows) == rec_m_usd
    assert sum2(x[10] for x in x_rows) == rec_m_cny

    act_rows = list(wd["处置建议与优先级排序"].iter_rows(min_row=4, max_row=3 + len(ACTIONS), values_only=True))
    assert sum2(x[15] for x in act_rows) == tot_m_usd
    assert sum2(x[16] for x in act_rows) == tot_m_cny


verify_from_disk()


# ============ 10. 输出 stats.json ============
stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "fx_usd_cny": float(FX_USD_CNY),
        "scenario_a": "2026 H1 TikTok Shop US/UK 直播矩阵内容电商升级",
        "scenario_b": "2026 H1 Mercado Libre MX 拉美新市场深化与本地化合规",
        "centers": 4,
        "roles_total": 28,
        "roles_staffed": 23,
        "roles_vacant_new": 5,
        "headcount_current": 96,
        "headcount_expansion": 14,
        "headcount_exp_existing": 6,
        "headcount_exp_new": 8,
        "headcount_target": 110,
        "cap_dict_count": 12,
        "eval_units_total": 112,
        "eval_units_staffed": 92,
        "eval_units_vacant": 20,
        "emp_score_rows": 384,
    },
    "boundaries": {
        "cap_5_hit_a": [f"{u['role_id']}:{u['cap_id']}" for u in UNITS if u["cap_hit_a"]],
        "cap_5_hit_b": [f"{u['role_id']}:{u['cap_id']}" for u in UNITS if u["cap_hit_b"]],
        "high_spread_units": [
            {"role_id": u["role_id"], "role_name": u["role_name"], "cap_id": u["cap_id"],
             "cur_score": u["cur_score"], "s_min": u["s_min"], "s_max": u["s_max"], "spread": u["spread"]}
            for u in STAFFED_UNITS if u["high_spread"]
        ],
        "surplus_units": [
            {"role_id": u["role_id"], "role_name": u["role_name"], "cap_id": u["cap_id"],
             "cur_score": u["cur_score"], "eff_m": u["eff_m"], "gap_m": u["gap_m"]}
            for u in surplus_units
        ],
        "dual_deficit_expansions": [e["exp_id"] for e in EXPANSIONS if e["is_dual_deficit"]],
    },
    "scenario_a": {
        "staffed_grade_counts": gc_a,
        "vacant_units": len(VACANT_UNITS),
        "p0_p1_staffed": gc_a["严重缺口"] + gc_a["高度缺口"],
        "exp_count": len(exp_a_list),
        "train_usd": train_a_usd,
        "train_cny": train_a_cny,
        "recruit_usd": rec_a_usd,
        "recruit_cny": rec_a_cny,
        "total_usd": tot_a_usd,
        "total_cny": tot_a_cny,
        "top5_staffed": [
            {"role_id": u["role_id"], "role_name": u["role_name"], "cap_id": u["cap_id"],
             "cur": u["cur_score"], "eff": u["eff_a"], "gap": u["gap_a"], "grade": u["grade_a"],
             "train_usd": u["tr_a_usd"], "train_cny": u["tr_a_cny"]}
            for u in sorted(STAFFED_UNITS, key=lambda x: (-x["gap_a"], -x["hc_cur"], x["role_id"]))[:5]
        ],
    },
    "scenario_b": {
        "staffed_grade_counts": gc_b,
        "vacant_units": len(VACANT_UNITS),
        "p0_p1_staffed": gc_b["严重缺口"] + gc_b["高度缺口"],
        "exp_count": len(exp_b_list),
        "train_usd": train_b_usd,
        "train_cny": train_b_cny,
        "recruit_usd": rec_b_usd,
        "recruit_cny": rec_b_cny,
        "total_usd": tot_b_usd,
        "total_cny": tot_b_cny,
        "top5_staffed": [
            {"role_id": u["role_id"], "role_name": u["role_name"], "cap_id": u["cap_id"],
             "cur": u["cur_score"], "eff": u["eff_b"], "gap": u["gap_b"], "grade": u["grade_b"],
             "train_usd": u["tr_b_usd"], "train_cny": u["tr_b_cny"]}
            for u in sorted(STAFFED_UNITS, key=lambda x: (-x["gap_b"], -x["hc_cur"], x["role_id"]))[:5]
        ],
    },
    "merged_dedup": {
        "staffed_grade_counts": gc_m,
        "vacant_units": len(VACANT_UNITS),
        "p0_p1_staffed": gc_m["严重缺口"] + gc_m["高度缺口"],
        "train_usd": train_m_usd,
        "train_cny": train_m_cny,
        "recruit_usd": rec_m_usd,
        "recruit_cny": rec_m_cny,
        "total_usd": tot_m_usd,
        "total_cny": tot_m_cny,
        "dedup_save_usd": dedup_save_usd,
        "dedup_save_cny": dedup_save_cny,
        "actions_total": len(ACTIONS),
        "actions_p0_vacant": sum(1 for a in ACTIONS if a["tier_rank"] == 0),
        "actions_p0_staffed": sum(1 for a in ACTIONS if a["tier_rank"] == 1),
        "actions_p1": sum(1 for a in ACTIONS if a["tier_rank"] == 2),
        "actions_p2": sum(1 for a in ACTIONS if a["tier_rank"] == 3),
        "actions_p3": sum(1 for a in ACTIONS if a["tier_rank"] == 4),
        "top10_actions": [
            {"act_id": a["act_id"], "kind": a["kind"], "ref_id": a["ref_id"], "role_name": a["role_name"],
             "cap_or_slot": a["cap_or_slot"], "sev": a["sev_label"], "gap": a["gap_val"],
             "disp": a["disp"], "usd": a["budget_usd"], "cny": a["budget_cny"]}
            for a in ACTIONS[:10]
        ],
    },
    "center_agg": center_agg,
    "sc_class_agg": sc_class_agg,
    "disp_agg": dict(disp_agg),
    "expansions": EXPANSIONS,
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Summary totals:")
print(f"  Scenario A: train=${train_a_usd:,.2f} (¥{train_a_cny:,.2f}), rec=${rec_a_usd:,.2f} (¥{rec_a_cny:,.2f}), total=${tot_a_usd:,.2f} (¥{tot_a_cny:,.2f}), grades={gc_a}")
print(f"  Scenario B: train=${train_b_usd:,.2f} (¥{train_b_cny:,.2f}), rec=${rec_b_usd:,.2f} (¥{rec_b_cny:,.2f}), total=${tot_b_usd:,.2f} (¥{tot_b_cny:,.2f}), grades={gc_b}")
print(f"  Merged    : train=${train_m_usd:,.2f} (¥{train_m_cny:,.2f}), rec=${rec_m_usd:,.2f} (¥{rec_m_cny:,.2f}), total=${tot_m_usd:,.2f} (¥{tot_m_cny:,.2f}), save=${dedup_save_usd:,.2f} (¥{dedup_save_cny:,.2f})")
print(f"  Merged grades={gc_m}, actions={len(ACTIONS)}")
