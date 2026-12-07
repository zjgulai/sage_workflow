#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037531723845430 直播策划与排品工作流 > 编排直播商品顺序（P1，meta_hit=true）
场景：棉朵BloomBaby 抖音头部母婴达人「暖阳妈妈育儿」双12合作专场（2025-12-10 19:00~21:00，
  120min 高密度爆发场，16候选SKU，含固定坑位费¥120,000 + 分品类纯佣金 + 保底GMV¥1,800,000对赌）。
  基准筹备日：2025-12-07；币种：纯 CNY。
与同 s3 题差异：
  - T1 (7709037502481338166)：国内抖音日常4小时（240min）品牌自播双循环过品排品，24候选SKU，无坑位费与达人对赌；
  - 原参考包 7705057523473534739：TikTok US 双11 180min 自播，USD口径；
  - 本题（T3）：抖音头部达人双12单场120min爆发排品（16候选SKU），含坑位费分摊、保底GMV对赌、
    达人独家控价红线与黄金段1.3x库存安全系数降档/替补机制。
输入：附件01~05（5份xlsx）
产出：attachments/ 5份xlsx + deliverables/直播商品排品方案表.xlsx + tmp/stats.json
全部派生指标、淘汰/降档/替补判定、坑位费分摊、GMV对赌差额及ROI均由原始表独立复算得出。
"""
import json
import math
import os
import sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

TID = "7709037531723845430"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r1(x):
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def r4(x):
    return float(Decimal(str(x)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


# ============ 合同与规则核心参数（显式写入附件02/附件05） ============
PREP_DATE = "2025-12-07"
LIVE_DATE = "2025-12-10"
LIVE_WINDOW = "19:00-21:00"
TOTAL_MIN = 120
KOL_NAME = "暖阳妈妈育儿"
KOL_FANS = "680万（0-3岁精细育儿宝妈占比78%）"
FIXED_SLOT_FEE = 120000.00
GUARANTEED_GMV = 1800000.00
SAFETY_GMV_BUFFER = 0.05       # 建议至少保留5%对赌安全冗余（>=1,890,000）
PLAT_FEE_RATE = 0.05           # 抖音平台技术服务费5%
MIN_FIT_SCORE = 70.0           # KOL-02 最低粉丝契合度门槛
MIN_DISC_RATE = 0.05           # KOL-04 最低达人独家让利幅度 5.0%
MIN_ONAIR_STOCK = 100          # KOL-06 最低可售净库存门槛 100件
GOLD_SAFETY_MULT = 1.3         # KOL-06 黄金段/通用安全库存系数 1.3x
MIN_TAIL_QUOTA = 120           # KOL-06 尾段限流位最低可排配额 120件
MIN_NET_MARGIN_RATE = 0.08     # KOL-05 整场品牌净毛利率底线 8.0%

# 四段爆发节奏定义（附件04）
SEGMENTS = [
    ("前15min福利钩子段", "19:00-19:15", 15, 2, "7min+8min",
     "低价高频福利拉满开播在线峰值与互动停留，允许可控引流补贴亏损", "5%以内"),
    ("黄金45min双核爆品段", "19:15-20:00", 45, 4, "13min+10min+12min+10min",
     "双核高客单大件交替刚需囤货箱，承担保底对赌GMV主力冲刺", "≥58%"),
    ("中段40min高毛利利润段", "20:00-20:40", 40, 4, "10min×4",
     "高毛利洗护/喂养/家居/健康品拉平佣金与坑位费，完全覆盖前段福利亏损", "18%~25%"),
    ("尾段20min返场加仓段", "20:40-21:00", 20, 3, "7min+7min+6min",
     "承接黄金降档限流高客单品、高复购返购囤货与黄金爆品加仓返场", "12%~18%"),
]

# 规则明细 KOL-01 ~ KOL-08（附件05）
RULES = [
    ("KOL-01", "四段爆发节奏与时长",
     "专场时间2025-12-10 19:00-21:00共120min，坑位起止时间必须首尾衔接零重叠零留白。"
     "严格按「前15min福利钩子(2坑:7+8)→黄金45min双核爆品(4坑:13+10+12+10)→"
     "中段40min高毛利平衡(4坑:10×4)→尾段20min返场加仓(3坑:7+7+6)」分配。",
     "主排时间轴"),
    ("KOL-02", "达人粉丝契合度准入",
     "综合契合度 = 0.4×刚需匹配度 + 0.3×客单接受度 + 0.3×历史转化分（保留1位小数）。"
     "硬门槛：综合契合度 ≥ 70.0分方可进入正选或应急候补池；<70.0分直接淘汰。",
     "全部16候选SKU"),
    ("KOL-03", "保底GMV对赌达标",
     "保底总GMV对赌目标 = ¥1,800,000.00。单坑预估GMV = 拟定达播专场价 × 对应坑位预估销量。"
     "正选上播坑位预估GMV合计必须 ≥ ¥1,800,000.00（应急候补品不计入），且建议安全冗余 ≥ 5%（≥¥1,890,000）。",
     "整场主排方案"),
    ("KOL-04", "达人独家控价红线",
     "禁止价格倒挂且须保留独家让利差：拟定达播专场价必须严格 < 近30天自播最低到手价，"
     "且独家让利幅度 = (自播最低价 - 专场价) / 自播最低价 ≥ 5.0%。触犯任一条一票淘汰。",
     "全部16候选SKU"),
    ("KOL-05", "坑位费分摊与净ROI底线",
     "整场固定坑位费¥120,000.00按各正选坑位预估GMV占比分摊（四舍五入至分，尾差调入GMV最高坑位）。"
     "单坑分摊前贡献毛利 = 预估GMV - 供货成本×销量 - 达人佣金(GMV×佣金率) - 平台服务费(GMV×5%) - 单件履约运费×销量；"
     "分摊后品牌净贡献 = 分摊前贡献毛利 - 分摊坑位费。"
     "要求中段高毛利品贡献须完全覆盖前15min福利亏损，且整场品牌净贡献 > ¥0、品牌净毛利率 ≥ 8.0%。",
     "整场与分坑位盈利"),
    ("KOL-06", "库存硬约束与1.3x降档替补",
     "可用净库存 = 杭州总仓实物库存 - 已锁自播及天猫大促预占（2025-12-07盘点；12-10开播后到仓的在途库存一律不计入）。"
     "①可用净库存 < 100件直接淘汰；②黄金45min候选须满足 可用净库存 ≥ 预估销量 × 1.3；"
     "不足1.3x但按尾段限流配额 formula = floor(可用净库存 / 1.3 / 10) × 10 ≥ 120件者，强制降入尾段20min限流位，"
     "空出黄金位由合规候补大件替补转正；③跨段返场品须满足 可用净库存 ≥ 累计预估销量 × 1.3；"
     "④保留≥1款全合规应急候补品应对场中秒空切品。",
     "库存与替补机制"),
    ("KOL-07", "类目不连排与客单波形交替",
     "①相邻坑位的一级类目严禁相同（cat1[i] ≠ cat1[i+1]）；"
     "②黄金段高客单大件（达播价 > ¥500）严禁连排，中间须穿插高频刚需品/中客单品形成客单波浪交替；"
     "③讲品动作与合规提示须匹配单品属性（如二类医疗器械禁绝对化医疗宣称、婴童食品标明月龄）。",
     "13坑位排品顺序"),
    ("KOL-08", "交付物结构与审计一致",
     "交付《直播商品排品方案表.xlsx》须含6个Sheet：排品顺序表、候选池筛选与淘汰审计、四段节奏与品类交替校验、"
     "对赌GMV与坑位费ROI核算、库存安全与应急替补预案、核心汇总指标；所有金额CNY、百分比标明分母、数据与附件100%可复算。",
     "交付物验收"),
]

# ============ 16 候选 SKU 原始输入表 ============
# (sku, name, cat1, cat2, supply_cost, tag_price, self_low, kol_price, unit_ship,
#  init_role, fit_need, fit_aov, fit_conv, comm_rate, init_qty, adj_qty, adj_note,
#  phys_stock, locked_stock, transit_stock, transit_eta, wh_loc, selling_point)
RAW_SKUS = [
    ("FW-80", "婴儿湿巾80抽×2提福利装", "消耗品", "湿巾", 9.50, 44.70, 14.90, 9.90, 3.20,
     "前15min福利", 90, 92, 82, 0.10, 3000, None, "开播福利钩子，ID限购1单",
     5800, 800, 0, "—", "杭州A1区", "EDI纯水加厚无添加，9.9元开播钩子拉在线峰值"),
    ("FP-02", "婴儿米粉原味250g", "食品", "辅食", 16.00, 39.90, 29.90, 19.90, 3.50,
     "前15min福利", 88, 90, 80, 0.10, 1600, None, "新粉加购钩子，标明6月龄+适用",
     2900, 400, 0, "—", "杭州B2恒温区", "强化铁锌易冲泡，口播须标明6个月以上婴幼儿适用"),
    ("BB-1100", "双人折叠婴儿车", "出行", "婴儿车", 520.00, 1399.00, 1199.00, 1099.00, 35.00,
     "黄金45min", 92, 88, 94, 0.18, 380, None, "黄金双核爆品A，3C认证+一键收车实测",
     630, 80, 100, "2025-12-12", "杭州C1大件区", "双向可躺可坐双胞胎/二胎神器，现场承重与折叠演示"),
    ("NB-DB01", "纸尿裤日用NB囤货箱(4包)", "消耗品", "纸尿裤", 105.00, 276.00, 239.00, 219.00, 10.00,
     "黄金45min", 96, 94, 94, 0.15, 1350, None, "黄金大件间高频刚需插位，承接大件犹豫流量",
     2350, 350, 300, "2025-12-12", "杭州A2区", "0.2cm超薄透气不反渗，现场倒水吸水性实测"),
    ("BB-1000", "轻便婴儿车", "出行", "婴儿车", 360.00, 899.00, 799.00, 729.00, 28.00,
     "黄金45min", 95, 92, 94, 0.18, 420, 120, "黄金双核爆品B(420件)+尾段加仓返场(120件)",
     920, 120, 120, "2025-12-12", "杭州C1大件区", "5.8kg航空铝高景观可登机，单手秒收车对比演示"),
    ("CM-90", "护脊婴儿床垫90×190", "家居", "床垫", 158.00, 399.00, 359.00, 319.00, 22.00,
     "黄金候补", 88, 86, 86, 0.18, 580, 580, "黄金候补大件，若黄金位空出可直接顶替上播(580件)",
     1050, 150, 0, "—", "杭州C2区", "3D透气护脊可水洗，拆套展示内芯蜂窝结构"),
    ("BS-300", "二类婴儿洗发沐浴双瓶礼盒", "洗护", "洗护", 19.00, 79.80, 65.00, 59.00, 5.00,
     "中段40min", 90, 92, 88, 0.22, 1600, None, "中段高毛利利润核心品",
     2900, 300, 200, "2025-12-12", "杭州D1洗护区", "弱酸性氨基酸无泪配方，现场起泡与pH试纸实测"),
    ("FM-02", "辅食料理机", "喂养", "辅食电器", 88.00, 299.00, 249.00, 219.00, 12.00,
     "中段40min", 92, 88, 92, 0.22, 620, None, "中段高毛利中客单利润品",
     1250, 150, 0, "—", "杭州B1电器区", "蒸煮搅拌一体玻璃杯体，现场打泥细腻度演示"),
    ("BS-4P", "婴儿床品4件套", "家居", "床品", 46.00, 159.00, 129.00, 115.00, 7.00,
     "中段40min", 86, 88, 84, 0.22, 820, None, "中段高毛利复购家居品",
     1600, 200, 0, "—", "杭州D2家纺区", "A类母婴级60支精梳纯棉，水洗标与支数近景特写"),
    ("TP-02", "婴儿体温计额温枪", "健康", "监测", 28.00, 99.00, 79.00, 69.00, 4.50,
     "中段40min", 85, 86, 82, 0.22, 1050, None, "二类医疗器械，口播严禁绝对化/疗效宣称",
     2000, 200, 150, "2025-12-12", "杭州B3健康区", "1秒红外测温静音夜光模式（按二类械字号规范口播）"),
    ("CS-200", "提篮式安全座椅", "出行", "安全座椅", 245.00, 649.00, 569.00, 519.00, 24.00,
     "黄金45min", 90, 88, 88, 0.18, 300, None, "原拟排黄金45min(300件)，需校验1.3x库存决定去留或降档",
     325, 60, 180, "2025-12-12", "杭州C1大件区", "i-Size认证ISOFIX+车载提篮两用，新生儿0岁可用"),
    ("NB-Pull", "拉拉裤NB成长囤货箱(4包)", "消耗品", "纸尿裤", 115.00, 299.00, 259.00, 239.00, 10.00,
     "尾段20min", 94, 92, 92, 0.15, 500, None, "尾段老客返购囤货收尾款",
     1100, 150, 0, "—", "杭州A2区", "360度云柔弹力腰围防漏，衔接日用NB客户复购升码"),
    ("BF-150", "防胀气奶瓶150ml双只装", "喂养", "奶瓶", 22.00, 69.80, 59.00, 52.00, 4.50,
     "应急候补", 84, 84, 80, 0.22, 1200, None, "中段备用切品预案，单坑预计GMV低于已入围4款高毛利品",
     1800, 200, 0, "—", "杭州B1区", "PPSU材质防胀气导气管，任一中/黄金品秒空后3min顶替"),
    ("MB-300", "新生儿提篮", "出行", "提篮", 188.00, 469.00, 429.00, 439.00, 20.00,
     "黄金45min", 82, 80, 82, 0.18, 280, None, "待控价与库存审核",
     500, 50, 0, "—", "杭州C1大件区", "手提便携睡篮（报价高于近期自播价待核查）"),
    ("HT-01", "婴儿背带", "出行", "背带", 42.00, 119.00, 89.00, 88.00, 6.00,
     "中段40min", 80, 78, 78, 0.18, 650, None, "待控价让利幅度审核",
     1200, 100, 0, "—", "杭州D3出行区", "四季透气腰凳背带（报价让利差偏小待核查）"),
    ("TK-Xmas", "圣诞主题积木", "玩具", "益智玩具", 38.00, 109.00, 79.00, 72.00, 6.50,
     "尾段20min", 60, 70, 62, 0.22, 400, None, "季节大颗粒积木（粉丝主龄0-3岁契合度及现货待核查）",
     65, 20, 80, "2025-12-12", "杭州E1玩具区", "3岁+圣诞主题拼插积木，库存紧缺且与0-3岁粉丝偏离"),
]


# ============ 核心审核与排品计算引擎 ============
def evaluate_candidates():
    items = []
    by_sku = {}
    for row in RAW_SKUS:
        (sku, name, cat1, cat2, cost, tag_p, self_low, kol_p, ship,
         init_role, fn, fa, fc, comm, init_qty, adj_qty, adj_note,
         phys, locked, transit, eta, wh, sp) = row

        fit = r1(0.4 * fn + 0.3 * fa + 0.3 * fc)
        disc_amt = r2(self_low - kol_p)
        disc_rate = r4(disc_amt / self_low)
        net_stock = phys - locked
        req_init_13 = math.ceil(init_qty * GOLD_SAFETY_MULT)

        # 逐条规则检验
        fit_ok = fit >= MIN_FIT_SCORE
        price_not_inv = kol_p < self_low
        disc_ok = disc_rate >= MIN_DISC_RATE
        price_ok = price_not_inv and disc_ok
        min_stock_ok = net_stock >= MIN_ONAIR_STOCK

        reasons = []
        if not price_not_inv:
            reasons.append(f"违反KOL-04价格倒挂(达播¥{kol_p:.0f}>自播最低¥{self_low:.0f})")
        elif not disc_ok:
            reasons.append(f"违反KOL-04让利不足(让利{disc_rate*100:.1f}%<5.0%)")
        if not fit_ok:
            reasons.append(f"违反KOL-02契合度不足({fit:.1f}<{MIN_FIT_SCORE:.0f})")
        if not min_stock_ok:
            reasons.append(f"违反KOL-06净库存不足({net_stock}<{MIN_ONAIR_STOCK})")

        status = ""
        final_role = ""
        sched_qty = 0
        tail_quota = math.floor(net_stock / GOLD_SAFETY_MULT / 10) * 10

        if reasons:
            status = "淘汰"
            final_role = "不予排品"
            reason_str = "；".join(reasons)
        elif init_role == "应急候补":
            status = "应急候补"
            final_role = "1号应急替补(备用池)"
            reason_str = "全指标合规，因正选12款已满且预估GMV低于中段4款，列1号应急切品备选"
        elif init_role == "黄金候补":
            # 候补转正检测
            use_qty = adj_qty or init_qty
            if net_stock >= use_qty * GOLD_SAFETY_MULT:
                status = "候补转正"
                final_role = "黄金45min正选(替补升入)"
                sched_qty = use_qty
                reason_str = f"全指标合规且1.3x({math.ceil(use_qty*GOLD_SAFETY_MULT)}≤{net_stock})通过，顶替CS-200降档/MB-300淘汰所空黄金位"
            else:
                status = "淘汰"
                final_role = "不予排品"
                reason_str = "候补库存不足1.3x"
        elif init_role == "黄金45min":
            if net_stock >= init_qty * GOLD_SAFETY_MULT:
                status = "正选入排"
                final_role = "黄金45min正选"
                sched_qty = init_qty + (adj_qty or 0)
                reason_str = f"全指标合规；可用净库存{net_stock}≥1.3x需求{req_init_13}"
                if adj_qty:
                    tot_need_13 = math.ceil(sched_qty * GOLD_SAFETY_MULT)
                    reason_str += f"（含尾段加仓{adj_qty}件，累计{sched_qty}件×1.3={tot_need_13}≤{net_stock}）"
            elif tail_quota >= MIN_TAIL_QUOTA:
                status = "降档限流"
                final_role = "尾段20min限流位"
                sched_qty = tail_quota
                reason_str = (f"违反KOL-06黄金1.3x安全线(可用{net_stock}<{init_qty}×1.3={req_init_13}，"
                              f"在途{transit}件12-12到仓不可计)，按限流公式降入尾段限量{tail_quota}件(安全倍数{net_stock/tail_quota:.2f}x)")
            else:
                status = "淘汰"
                final_role = "不予排品"
                reason_str = "库存既不足黄金1.3x亦不足尾段120件限流"
        else:
            # 前15min福利 / 中段40min / 尾段20min
            if net_stock >= init_qty * GOLD_SAFETY_MULT:
                status = "正选入排"
                final_role = f"{init_role}正选"
                sched_qty = init_qty
                reason_str = f"全指标合规；可用净库存{net_stock}≥1.3x需求{req_init_13}"
            else:
                status = "淘汰"
                final_role = "不予排品"
                reason_str = f"库存不足1.3x({net_stock}<{req_init_13})"

        d = dict(
            sku=sku, name=name, cat1=cat1, cat2=cat2, cost=cost, tag_p=tag_p,
            self_low=self_low, kol_p=kol_p, ship=ship, init_role=init_role,
            fn=fn, fa=fa, fc=fc, fit=fit, comm=comm, init_qty=init_qty,
            adj_qty=adj_qty, adj_note=adj_note, phys=phys, locked=locked,
            net_stock=net_stock, transit=transit, eta=eta, wh=wh, sp=sp,
            disc_amt=disc_amt, disc_rate=disc_rate, req_init_13=req_init_13,
            fit_ok=fit_ok, price_ok=price_ok, min_stock_ok=min_stock_ok,
            status=status, final_role=final_role, sched_qty=sched_qty,
            tail_quota=tail_quota, reason=reason_str,
        )
        items.append(d)
        by_sku[sku] = d
    return items, by_sku


CANDS, CAND_MAP = evaluate_candidates()

# ============ 13 坑位 120min 精准编排时间轴 ============
# (slot_no, seg_name, start_hm, end_hm, dur_min, sku, qty, slot_role, pitch_focus)
SLOT_PLAN = [
    (1,  "前15min福利钩子段",  "19:00", "19:07", 7,  "FW-80",   3000, "开播福利钩子(引流亏损)",
     "7min极速过品：开播即发9.9元福利湿巾3000单，口播强调比自播省¥5且加厚无添加，ID限购1单拉满在线峰值与互动"),
    (2,  "前15min福利钩子段",  "19:07", "19:15", 8,  "FP-02",   1600, "新粉辅食钩子(引流拉新)",
     "8min拉新留存：¥19.9新粉辅食米粉锁客，明示6月龄+适用，预告19:15双胎/轻便婴儿车大额直降把流量留进黄金段"),
    (3,  "黄金45min双核爆品段", "19:15", "19:28", 13, "BB-1100", 380,  "双核爆品A(冲对赌主力)",
     "13min大件攻坚：专场独家¥1,099(直降¥100)，现场展示双人座舱切换+一键折叠+3C认证，冲刺首波大件对赌GMV"),
    (4,  "黄金45min双核爆品段", "19:28", "19:38", 10, "NB-DB01", 1350, "高频囤货插位(高低客单交替)",
     "10min刚需承接：在两辆婴儿车大件之间插播¥219纸尿裤4包大箱，现场吸水反渗实测，消除高客单犹豫并稳住转化率"),
    (5,  "黄金45min双核爆品段", "19:38", "19:50", 12, "BB-1000", 420,  "双核爆品B(首讲主推)",
     "12min主爆冲刺：轻便婴儿车¥729独家价(比自播省¥70)，单手收车+称重5.8kg实测，预留120件库存待尾段加仓返场"),
    (6,  "黄金45min双核爆品段", "19:50", "20:00", 10, "CM-90",   580,  "候补转正大件(顶替CS-200/MB-300)",
     "10min替补收口：由黄金候补转正顶位，¥319独家价(省¥40)，拆套展示3D护脊内芯，接力完成黄金45min GMV破120万"),
    (7,  "中段40min高毛利利润段", "20:00", "20:10", 10, "BS-300",  1600, "高毛利洗护利润品(ROI拉升)",
     "10min利润平衡1：¥59双瓶装高净毛利洗护，pH试纸+起泡实测，以高贡献毛利对冲前15min福利亏损"),
    (8,  "中段40min高毛利利润段", "20:10", "20:20", 10, "FM-02",   620,  "高毛利喂养电器利润品",
     "10min利润平衡2：¥219辅食料理机(省¥30)，现场蒸煮打泥演示+玻璃杯清洗示范，承接6月龄+宝妈连带下单"),
    (9,  "中段40min高毛利利润段", "20:20", "20:30", 10, "BS-4P",   820,  "高毛利家居床品利润品",
     "10min利润平衡3：¥115精梳棉4件套，近景展示A类安全水洗标，搭配CM-90床垫老客凑单提升客单价"),
    (10, "中段40min高毛利利润段", "20:30", "20:40", 10, "TP-02",   1050, "高毛利健康刚需利润品",
     "10min利润平衡4：¥69红外额温枪(省¥10)，演示静音夜光测温；【合规红线】严禁宣称医疗治愈效果，仅述常规测温功能"),
    (11, "尾段20min返场加仓段", "20:40", "20:47", 7,  "CS-200",  200,  "黄金降档限流位(限量200台)",
     "7min限流抢购：因库存265<黄金1.3x(390)强制降档至此，口播‘最后200台独家¥519售完即止’，严禁超卖"),
    (12, "尾段20min返场加仓段", "20:47", "20:54", 7,  "NB-Pull", 500,  "尾段高复购返购囤货位",
     "7min复购返单：¥239拉拉裤成长4包箱，触达已购日用NB与大件老客做升码复购锁单"),
    (13, "尾段20min返场加仓段", "20:54", "21:00", 6,  "BB-1000", 120,  "黄金爆品加仓返场位",
     "6min巅峰加仓收尾：释放BB-1000预留的120件返场库存(累计540件<800可用，安全1.48x)，收割全场观望客群锁定超额对赌GMV"),
]


def build_schedule():
    # 先校验时间轴连续性、时长、类目不连排、黄金高客单不连排
    assert len(SLOT_PLAN) == 13
    t_cur = datetime.strptime("19:00", "%H:%M")
    tot_gmv = 0.0
    rows = []
    for i, sp in enumerate(SLOT_PLAN):
        slot_no, seg_name, s_hm, e_hm, dur, sku, qty, role, focus = sp
        t_s = datetime.strptime(s_hm, "%H:%M")
        t_e = datetime.strptime(e_hm, "%H:%M")
        assert t_s == t_cur, f"slot {slot_no} start mismatch {s_hm} != {t_cur.strftime('%H:%M')}"
        assert int((t_e - t_s).total_seconds() // 60) == dur, f"slot {slot_no} dur mismatch"
        t_cur = t_e

        c = CAND_MAP[sku]
        assert c["status"] in ("正选入排", "候补转正", "降档限流"), f"invalid scheduled sku {sku} status {c['status']}"
        gmv = r2(qty * c["kol_p"])
        cogs = r2(qty * c["cost"])
        ship_fee = r2(qty * c["ship"])
        comm_fee = r2(gmv * c["comm"])
        plat_fee = r2(gmv * PLAT_FEE_RATE)
        pre_profit = r2(gmv - cogs - ship_fee - comm_fee - plat_fee)
        tot_gmv = r2(tot_gmv + gmv)

        rows.append(dict(
            slot_no=slot_no, seg_name=seg_name, start_hm=s_hm, end_hm=e_hm, dur=dur,
            sku=sku, name=c["name"], cat1=c["cat1"], cat2=c["cat2"],
            role=role, self_low=c["self_low"], kol_p=c["kol_p"],
            disc_amt=c["disc_amt"], disc_rate=c["disc_rate"], fit=c["fit"],
            net_stock=c["net_stock"], qty=qty, comm=c["comm"],
            gmv=gmv, cogs=cogs, ship_fee=ship_fee, comm_fee=comm_fee,
            plat_fee=plat_fee, pre_profit=pre_profit, focus=focus,
        ))
    assert t_cur == datetime.strptime("21:00", "%H:%M"), "timeline must end exactly at 21:00"
    assert sum(r["dur"] for r in rows) == TOTAL_MIN

    # 分摊固定坑位费（按GMV占比，尾差计入GMV最高坑位）
    allocs = [r2(FIXED_SLOT_FEE * r["gmv"] / tot_gmv) for r in rows]
    max_idx = max(range(len(rows)), key=lambda idx: rows[idx]["gmv"])
    tail_diff = r2(FIXED_SLOT_FEE - sum(allocs))
    allocs[max_idx] = r2(allocs[max_idx] + tail_diff)
    assert r2(sum(allocs)) == FIXED_SLOT_FEE

    # 按SKU累计销量校核库存安全倍数
    sku_cum_qty = {}
    for r in rows:
        sku_cum_qty[r["sku"]] = sku_cum_qty.get(r["sku"], 0) + r["qty"]

    adj_checks = []
    for i, r in enumerate(rows):
        r["alloc_fee"] = allocs[i]
        r["net_contrib"] = r2(r["pre_profit"] - r["alloc_fee"])
        r["pre_margin"] = r4(r["pre_profit"] / r["gmv"])
        r["net_margin"] = r4(r["net_contrib"] / r["gmv"])
        r["slot_safety"] = r2(r["net_stock"] / r["qty"])
        r["cum_qty"] = sku_cum_qty[r["sku"]]
        r["cum_safety"] = r2(r["net_stock"] / r["cum_qty"])
        assert r["cum_safety"] >= GOLD_SAFETY_MULT, f"{r['sku']} safety {r['cum_safety']} < 1.3"
        assert r["disc_rate"] >= MIN_DISC_RATE and r["kol_p"] < r["self_low"]

        if i > 0:
            prev = rows[i - 1]
            cat_ok = prev["cat1"] != r["cat1"]
            assert cat_ok, f"Adjacent category violation at Slot {prev['slot_no']} & {r['slot_no']}: {r['cat1']}"
            high_aov_adj = (prev["seg_name"] == "黄金45min双核爆品段" and r["seg_name"] == "黄金45min双核爆品段"
                            and prev["kol_p"] > 500 and r["kol_p"] > 500)
            assert not high_aov_adj, f"Gold high-AOV adjacent violation at Slot {prev['slot_no']} & {r['slot_no']}"
            def fmt_p(v):
                return f"¥{v:.2f}".rstrip("0").rstrip(".")
            adj_checks.append(dict(
                pair=f"Slot {prev['slot_no']:02d}→Slot {r['slot_no']:02d}",
                sku_pair=f"{prev['sku']}({prev['cat1']},{fmt_p(prev['kol_p'])}) → {r['sku']}({r['cat1']},{fmt_p(r['kol_p'])})",
                cat_check="PASS(类目不同)" if cat_ok else "FAIL",
                aov_check="PASS(高低交替)" if not (prev["kol_p"] > 500 and r["kol_p"] > 500) else "CHECK",
            ))

    return rows, adj_checks, tot_gmv, tail_diff, rows[max_idx]["slot_no"]


SLOTS, ADJ_CHECKS, TOT_GMV, TAIL_DIFF, MAX_SLOT_NO = build_schedule()

# ============ 汇总统计 ============
def compute_summary():
    tot_cogs = r2(sum(r["cogs"] for r in SLOTS))
    tot_ship = r2(sum(r["ship_fee"] for r in SLOTS))
    tot_comm = r2(sum(r["comm_fee"] for r in SLOTS))
    tot_plat = r2(sum(r["plat_fee"] for r in SLOTS))
    tot_pre = r2(sum(r["pre_profit"] for r in SLOTS))
    tot_alloc = r2(sum(r["alloc_fee"] for r in SLOTS))
    tot_net = r2(sum(r["net_contrib"] for r in SLOTS))
    tot_units = sum(r["qty"] for r in SLOTS)

    gmv_surplus = r2(TOT_GMV - GUARANTEED_GMV)
    gmv_surplus_pct = r4(gmv_surplus / GUARANTEED_GMV)
    net_margin = r4(tot_net / TOT_GMV)
    pre_margin = r4(tot_pre / TOT_GMV)
    slot_roi = r4(tot_net / FIXED_SLOT_FEE)
    spend_roi = r2(TOT_GMV / (FIXED_SLOT_FEE + tot_comm))

    # 分时段汇总
    seg_summary = {}
    for seg_name, win, dur, cnt, split, goal, guide in SEGMENTS:
        rs = [r for r in SLOTS if r["seg_name"] == seg_name]
        sgmv = r2(sum(x["gmv"] for x in rs))
        spre = r2(sum(x["pre_profit"] for x in rs))
        salloc = r2(sum(x["alloc_fee"] for x in rs))
        snet = r2(sum(x["net_contrib"] for x in rs))
        scomm = r2(sum(x["comm_fee"] for x in rs))
        seg_summary[seg_name] = dict(
            window=win, dur=dur, slots=len(rs), units=sum(x["qty"] for x in rs),
            gmv=sgmv, gmv_share=r4(sgmv / TOT_GMV),
            comm=scomm, pre_profit=spre, alloc_fee=salloc, net_contrib=snet,
            pre_margin=r4(spre / sgmv), net_margin=r4(snet / sgmv),
        )

    front_net = seg_summary["前15min福利钩子段"]["net_contrib"]
    mid_net = seg_summary["中段40min高毛利利润段"]["net_contrib"]
    mid_plus_front = r2(mid_net + front_net)
    assert mid_plus_front > 0, "Mid segment must cover front welfare loss"
    assert TOT_GMV >= GUARANTEED_GMV, "Must cross guaranteed GMV"
    assert net_margin >= MIN_NET_MARGIN_RATE, "Net margin must pass 8% floor"

    # 候选状态统计
    status_counts = {}
    for c in CANDS:
        status_counts[c["status"]] = status_counts.get(c["status"], 0) + 1

    unique_onair = sorted({r["sku"] for r in SLOTS})

    return dict(
        tot_gmv=TOT_GMV, tot_cogs=tot_cogs, tot_ship=tot_ship, tot_comm=tot_comm,
        tot_plat=tot_plat, tot_pre=tot_pre, tot_alloc=tot_alloc, tot_net=tot_net,
        tot_units=tot_units, gmv_surplus=gmv_surplus, gmv_surplus_pct=gmv_surplus_pct,
        net_margin=net_margin, pre_margin=pre_margin, slot_roi=slot_roi, spend_roi=spend_roi,
        seg_summary=seg_summary, front_net=front_net, mid_net=mid_net,
        mid_plus_front=mid_plus_front, status_counts=status_counts,
        unique_onair=unique_onair,
    )


SUMM = compute_summary()

# ============ XLSX 样式辅助 ============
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
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def add_title_notes(ws, title_text, notes, ncol=10):
    write_title(ws, title_text, ncol)
    ws.cell(row=1, column=1).font = TITLE_FONT
    r = 2
    for n in notes:
        c = ws.cell(row=r, column=1, value=n)
        c.font = NOTE_FONT
        c.alignment = WRAP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        r += 1
    return r + 1


# ============ 生成 5 份输入附件 ============
def write_att01():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    add_title_notes(ws, "附件01 · 棉朵BloomBaby 双12达人专场候选商品池与成本价格表", [
        f"筹备基准日：{PREP_DATE}；专场直播日期：{LIVE_DATE} {LIVE_WINDOW}（120min）；统一币种：CNY。",
        "供货成本为杭州仓出库采购成本；单件履约运费含快递包材；近30天自播最低到手价为2025-11-08至12-07品牌抖音自播成交最低价。",
        "拟定达播专场价为商务初拟机制价，须按附件05规则KOL-04核验是否触犯达人独家控价红线。",
    ], ncol=8)
    ws.column_dimensions["A"].width = 80

    ws2 = wb.create_sheet("候选商品池(16款)")
    hdr = ["SKU编码", "商品名称", "一级类目", "二级类目", "供货成本CNY", "日常吊牌价CNY",
           "近30天自播最低到手价CNY", "拟定达播专场价CNY", "单件履约运费CNY", "卖点与合规备注"]
    rows = [[c["sku"], c["name"], c["cat1"], c["cat2"], c["cost"], c["tag_p"],
             c["self_low"], c["kol_p"], c["ship"], c["sp"]] for c in CANDS]
    put_table(ws2, 1, hdr, rows,
              fmts={5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00"},
              widths=[11, 26, 10, 11, 13, 13, 18, 15, 14, 48])
    wb.save(os.path.join(ATT, "附件01_双12专场候选商品池与成本价格表.xlsx"))


def write_att02():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "达人画像与合同条款"
    r = add_title_notes(ws, f"附件02 · 抖音头部达人「{KOL_NAME}」双12专场合作协议与核算口径", [
        f"合作主体：棉朵BloomBaby × 抖音母婴头部达人「{KOL_NAME}」（粉丝{KOL_FANS}）。",
        "本表所有固定费率、保底GMV对赌目标及ROI计算口径均受附件05规则KOL-01~08约束。",
    ], ncol=6)
    terms = [
        ["场次日期与时段", f"{LIVE_DATE} {LIVE_WINDOW}（总计 {TOTAL_MIN} 分钟，单场高密度爆发）"],
        ["固定坑位费（整场打包）", f"¥{FIXED_SLOT_FEE:,.2f}（按各正选坑位预估GMV占比分摊）"],
        ["保底总GMV对赌目标", f"¥{GUARANTEED_GMV:,.2f}（建议安全冗余≥5%即≥¥{GUARANTEED_GMV*(1+SAFETY_GMV_BUFFER):,.2f}；未达标需补播或按差额比例退扣坑位费）"],
        ["平台技术服务费率", "5.0%（按预估成交GMV固定计提）"],
        ["达人纯佣金分级口径", "前15min福利钩子10%；消耗品囤货箱15%；出行与家居大件18%；高毛利洗护/喂养/健康/床品/玩具22%"],
        ["粉丝画像契合度权重", "综合契合度 = 0.4×刚需匹配度 + 0.3×客单接受度 + 0.3×历史转化分（满100分，≥70.0分准入）"],
    ]
    put_table(ws, r, ["协议条款", "具体约定与口径"], terms, widths=[24, 90])

    ws2 = wb.create_sheet("佣金与核算公式")
    formulas = [
        ["独家让利幅度", "(近30天自播最低价 - 拟定达播专场价) / 近30天自播最低价", "须>0且≥5.0%（KOL-04）"],
        ["单坑预估GMV", "拟定达播专场价 × 对应坑位预估销量", "备用候补品不计入保底GMV"],
        ["分摊前品牌贡献毛利", "单坑预估GMV - 供货成本×销量 - 达人佣金(GMV×佣金率) - 平台服务费(GMV×5%) - 单件运费×销量", "衡量单坑自带盈利能力"],
        ["单坑分摊坑位费", "¥120,000 × (单坑预估GMV / 整场总预估GMV)，四舍五入至分", "分位尾差调入GMV最高坑位以保总和严格=¥120,000.00"],
        ["分摊后品牌净贡献", "分摊前品牌贡献毛利 - 单坑分摊坑位费", "整场总和须>0且净毛利率≥8.0%（KOL-05）"],
        ["品牌坑位净回报率(ROI)", "整场品牌净贡献 / 固定坑位费(¥120,000)", "衡量固定坑位费投入净产出比"],
        ["直播综合费用投产比", "整场总预估GMV / (固定坑位费 + Σ达人佣金)", "衡量达播渠道总费效比"],
    ]
    put_table(ws2, 1, ["指标名称", "显式计算公式", "审计口径说明"], formulas, widths=[22, 62, 42])

    ws3 = wb.create_sheet("候选SKU达播预估与契合度")
    hdr3 = ["SKU编码", "商品名称", "初始申报角色", "刚需匹配度(40%)", "客单接受度(30%)",
            "历史转化分(30%)", "对应达人佣金率", "初始申报预估销量(件)", "转正/返场预估销量(件)", "补充说明"]
    rows3 = [[c["sku"], c["name"], c["init_role"], c["fn"], c["fa"], c["fc"],
              c["comm"], c["init_qty"], c["adj_qty"] if c["adj_qty"] is not None else "—", c["adj_note"]]
             for c in CANDS]
    put_table(ws3, 1, hdr3, rows3, fmts={7: "0.0%"}, widths=[11, 25, 13, 14, 14, 14, 14, 17, 17, 44])
    wb.save(os.path.join(ATT, "附件02_达人合作协议与对赌坑位核算口径.xlsx"))


def write_att03():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    add_title_notes(ws, "附件03 · 双12大促库存锁仓与安全库存明细（杭州总仓）", [
        f"盘点基准时间：{PREP_DATE} 18:00；可用净库存 = 杭州总仓实物库存 - 已锁自播及天猫大促预占。",
        f"12-10 19:00 开播前无法入库上架的在途补货（如预计 {LIVE_DATE} 后到仓）严禁计入可用净库存。",
        "黄金段及通用安全系数 = 1.3x（可用净库存 ≥ 预估销量 × 1.3）；尾段限流配额 = floor(可用净库存 / 1.3 / 10) × 10。",
    ], ncol=8)
    ws.column_dimensions["A"].width = 84

    ws2 = wb.create_sheet("库存锁仓明细(16款)")
    hdr2 = ["SKU编码", "商品名称", "一级类目", "杭州总仓实物库存(件)", "已锁自播及天猫预占(件)",
            "在途补货(件)", "在途预计到仓日", "是否赶得上12-10专场", "库位分区"]
    rows2 = [[c["sku"], c["name"], c["cat1"], c["phys"], c["locked"], c["transit"],
              c["eta"], "无在途" if c["transit"] == 0 else ("是" if c["eta"] < LIVE_DATE else "否(晚于开播，不计入)"),
              c["wh"]] for c in CANDS]
    put_table(ws2, 1, hdr2, rows2, fmts={4: "#,##0", 5: "#,##0", 6: "#,##0"},
              widths=[11, 26, 10, 18, 20, 13, 14, 22, 14])
    wb.save(os.path.join(ATT, "附件03_双12大促库存锁仓与安全库存明细.xlsx"))


def write_att04():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "四段节奏规划"
    r = add_title_notes(ws, f"附件04 · 120min 四段爆发节奏与讲品位序规划（{LIVE_DATE} {LIVE_WINDOW}）", [
        "目标：全长120分钟零重叠、零留白，按流量峰值曲线依次安排「拉峰值→冲对赌GMV→拉平ROI→返场加仓」。",
    ], ncol=7)
    put_table(ws, r,
              ["时段名称", "起止时间", "总时长(min)", "计划坑位数", "单品时长建议", "核心运营与财务目标", "GMV占比指引"],
              SEGMENTS, widths=[20, 14, 12, 11, 22, 48, 12])

    ws2 = wb.create_sheet("讲品模板与场控协同")
    templates = [
        ["前15min福利钩子", "1min痛点破冰→2min直观对比自播价差→3min限时限量上车逼单→1~2min预告黄金段大件抽奖留人",
         "中控卡点弹窗限购1单；助播刷屏引导关注进粉丝团；严禁超时占用19:15大件开讲节点"],
        ["黄金45min大件爆品", "2min育儿场景痛点→4min实物拆解/折叠/承重实测+3C安全背书→3min拆解专场独家机制→3~4min逼单锁单",
         "双核高客单之间必须插播消耗品囤货箱缓冲；中控实时报剩余库存制造紧迫感，严控1.3x库存不穿仓"],
        ["中段40min高毛利平衡", "2min科学育儿知识科普→3min安全材质/成分/试纸实测→2min算单次使用性价比→3min连带加购促单",
         "重点承接大件犹豫客与复购宝妈；二类医疗器械(TP-02)禁止宣称疗效/绝对化用语"],
        ["尾段20min限流与返场", "1min稀缺限量申明/返场回顾→3min核心卖点复述→2~3min倒计时下架锁单",
         "CS-200限流位设系统总库存上限200台售罄即下架；BB-1000加仓返场释放预留120台，收官播报总战绩"],
    ]
    put_table(ws2, 1, ["时段角色", "标准讲品时间与内容模板", "主控/助播/合规协同要求"], templates, widths=[20, 62, 54])
    wb.save(os.path.join(ATT, "附件04_120min四段爆发节奏与讲品位序规划.xlsx"))


def write_att05():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "排品规则KOL-01至08"
    r = add_title_notes(ws, "附件05 · 专场排品规则 KOL-01~08 与验收标准", [
        f"本附件为《{KOL_NAME}》双12专场排品与财务核算的唯一规则来源，全部硬阈值与公式见本表及第2页参数表。",
    ], ncol=4)
    put_table(ws, r, ["规则编号", "规则名称", "判定条件、公式与处理动作", "适用对象"], RULES,
              widths=[10, 20, 96, 18])

    ws2 = wb.create_sheet("关键参数与阈值总表")
    params = [
        ["直播总时长", "120 分钟", "2025-12-10 19:00~21:00 无缝衔接（KOL-01）"],
        ["固定坑位费", "¥120,000.00", "按正选坑位预估GMV占比分摊，尾差调入GMV最高坑位（KOL-05）"],
        ["保底总GMV对赌", "¥1,800,000.00", "主排总预估GMV ≥ ¥1,800,000（建议安全冗余≥5%即¥1,890,000）（KOL-03）"],
        ["平台技术服务费率", "5.0%", "统一按预估GMV的5.0%扣除（KOL-05）"],
        ["达人粉丝契合度下限", "70.0 分", "0.4×刚需 + 0.3×客单 + 0.3×历史转化（KOL-02）"],
        ["达人独家让利下限", "5.0% 且严禁倒挂", "(自播最低价 - 专场价) / 自播最低价 ≥ 5.0%（KOL-04）"],
        ["最低上播净库存", "100 件", "可用净库存 = 杭州实物 - 已锁预占（不含开播后到仓在途）（KOL-06）"],
        ["库存安全系数", "1.3x", "可用净库存 ≥ 预估销量 × 1.3（含黄金段及返场跨段累计）（KOL-06）"],
        ["尾段限流配额公式", "floor(净库存/1.3/10)×10", "黄金不足1.3x但尾段限流配额≥120件者强制降入尾段限流位（KOL-06）"],
        ["品类与客单交替", "cat1[i] ≠ cat1[i+1]", "相邻坑位一级类目禁相同；黄金段>¥500高客单大件禁连排（KOL-07）"],
        ["品牌净毛利率底线", "≥ 8.0% 且净贡献 > ¥0", "中段高毛利品净贡献须完全覆盖前15min福利亏损（KOL-05）"],
    ]
    put_table(ws2, 1, ["参数名称", "硬阈值/数值", "规则口径与出处"], params, widths=[22, 24, 72])

    ws3 = wb.create_sheet("交付物验收标准AC-01至08")
    ac = [
        ["AC-01", "候选全量审计", "16款候选SKU全部完成KOL-02/04/06核验；明确列出正选、候补转正、降档限流、应急候补与淘汰原因"],
        ["AC-02", "120min节奏零重叠", "排品顺序表13个坑位严格覆盖19:00~21:00共120min，四段时长15/45/40/20严格闭合"],
        ["AC-03", "控价与类目校验", "淘汰全部控价红线违规品(MB-300/HT-01)；全表12对相邻坑位一级类目与黄金高客单零连排"],
        ["AC-04", "1.3x库存与降档替补", "CS-200降入尾段限流位(200件)、CM-90候补转正升黄金段、BB-1000跨段累计(540件)满足1.3x、BF-150入应急备用池"],
        ["AC-05", "对赌GMV达标验证", "主排总预估GMV跨过¥1,800,000对赌线，且单品与分时段GMV可由单价×销量独立复算"],
        ["AC-06", "坑位费分摊与利润平衡", "¥120,000固定坑位费按GMV占比100%分摊无遗漏；中段高毛利利润完全覆盖前15min福利亏损并实现品牌净盈利"],
        ["AC-07", "交付物6表齐全", "《直播商品排品方案表.xlsx》含排品顺序表/候选池筛选与淘汰审计/四段节奏与品类交替校验/对赌GMV与坑位费ROI核算/库存安全与应急替补预案/核心汇总指标"],
        ["AC-08", "全链路数字一致", "交付物、stats.json、golden及rubrics全部数字与原始附件复算100%一致，百分比均标明分母"],
    ]
    put_table(ws3, 1, ["编号", "验收项", "验收标准"], ac, widths=[9, 22, 88])
    wb.save(os.path.join(ATT, "附件05_专场排品规则KOL-01至08与验收标准.xlsx"))


# ============ 生成交付物 直播商品排品方案表.xlsx ============
def write_deliverable():
    wb = openpyxl.Workbook()

    # Sheet 1: 排品顺序表
    ws1 = wb.active
    ws1.title = "排品顺序表"
    r = add_title_notes(ws1, f"棉朵BloomBaby × {KOL_NAME} 双12专场排品顺序表（{LIVE_DATE} {LIVE_WINDOW}）", [
        f"全长 {TOTAL_MIN} 分钟（13坑位，12款独特SKU），预估总GMV ¥{SUMM['tot_gmv']:,.2f}（超保底对赌 ¥{SUMM['gmv_surplus']:,.2f}），扣除固定坑位费 ¥120,000 后品牌净贡献 ¥{SUMM['tot_net']:,.2f}。",
        "注：BB-1000 占 Slot 05(黄金主推420件) + Slot 13(尾段加仓返场120件)，已通过累计1.3x库存校验。",
    ], ncol=18)
    hdr1 = ["坑位序号", "时段", "起止时间", "时长min", "SKU编码", "商品名称", "一级类目", "坑位角色",
            "自播最低价", "达播专场价", "让利幅度", "契合度", "可用净库存", "预估销量",
            "单坑库存倍数(净库存/本坑)", "预估GMV", "达人佣金", "分摊坑位费", "品牌净贡献", "讲品重点与场控协同"]
    rows1 = [[
        f"Slot {x['slot_no']:02d}", x["seg_name"], f"{x['start_hm']}-{x['end_hm']}", x["dur"],
        x["sku"], x["name"], x["cat1"], x["role"], x["self_low"], x["kol_p"],
        x["disc_rate"], x["fit"], x["net_stock"], x["qty"], f"{x['slot_safety']:.2f}x",
        x["gmv"], x["comm_fee"], x["alloc_fee"], x["net_contrib"], x["focus"]
    ] for x in SLOTS]
    rows1.append([
        "合计", "全4段13坑位", LIVE_WINDOW, TOTAL_MIN, "12款独特SKU", "—", "7类目交替", "全部合规通过",
        "—", "—", "—", "—", "—", SUMM["tot_units"], "≥1.30x",
        SUMM["tot_gmv"], SUMM["tot_comm"], SUMM["tot_alloc"], SUMM["tot_net"],
        f"总净毛利率 {SUMM['net_margin']*100:.2f}%（分母=预估GMV ¥{SUMM['tot_gmv']:,.2f}）"
    ])
    put_table(ws1, r, hdr1, rows1,
              fmts={9: "#,##0.00", 10: "#,##0.00", 11: "0.0%", 12: "0.0", 13: "#,##0", 14: "#,##0",
                    16: "#,##0.00", 17: "#,##0.00", 18: "#,##0.00", 19: "#,##0.00"},
              widths=[9, 18, 12, 8, 10, 24, 9, 22, 11, 11, 9, 8, 11, 9, 12, 13, 12, 12, 13, 52])

    # Sheet 2: 候选池筛选与淘汰审计
    ws2 = wb.create_sheet("候选池筛选与淘汰审计")
    r = add_title_notes(ws2, "16款候选SKU规则审查与筛选淘汰审计台账（KOL-02 / KOL-04 / KOL-06）", [
        f"审查结果汇总：正选入排 {SUMM['status_counts'].get('正选入排',0)} 款、候补转正 {SUMM['status_counts'].get('候补转正',0)} 款、"
        f"降档限流 {SUMM['status_counts'].get('降档限流',0)} 款、应急候补 {SUMM['status_counts'].get('应急候补',0)} 款、淘汰 {SUMM['status_counts'].get('淘汰',0)} 款（共16款）。",
    ], ncol=14)
    hdr2 = ["SKU编码", "商品名称", "一级类目", "初始申报角色", "契合度", "自播最低价", "达播专场价",
            "独家让利幅度", "控价校验", "可用净库存", "初始1.3x需求", "在途(不计入)", "最终归宿", "审计判定与规则依据"]
    rows2 = [[
        c["sku"], c["name"], c["cat1"], c["init_role"], c["fit"], c["self_low"], c["kol_p"],
        c["disc_rate"], "PASS" if c["price_ok"] else "FAIL", c["net_stock"], c["req_init_13"],
        f"{c['transit']}({c['eta']})" if c["transit"] else "0", f"{c['status']}｜{c['final_role']}", c["reason"]
    ] for c in CANDS]
    put_table(ws2, r, hdr2, rows2,
              fmts={5: "0.0", 6: "#,##0.00", 7: "#,##0.00", 8: "0.0%", 10: "#,##0", 11: "#,##0"},
              widths=[10, 24, 9, 13, 8, 11, 11, 11, 9, 11, 12, 15, 22, 56])

    # Sheet 3: 四段节奏与品类交替校验
    ws3 = wb.create_sheet("四段节奏与品类交替校验")
    r = add_title_notes(ws3, "四段爆发节奏指标汇总与相邻坑位品类/客单交替校验（KOL-01 / KOL-07）", [
        "四段节奏覆盖19:00-21:00共120min；相邻12对坑位全部满足一级类目不连排且黄金段>¥500大件不连排。",
    ], ncol=10)
    hdr3a = ["时段名称", "时间窗口", "时长min", "坑位数", "预估销量", "预估GMV", "占总GMV比(分母=¥1,973,720)",
             "分摊前贡献毛利", "分摊坑位费", "分摊后品牌净贡献", "净毛利率(分母=本段GMV)"]
    rows3a = []
    for seg_name, *_ in SEGMENTS:
        sv = SUMM["seg_summary"][seg_name]
        rows3a.append([
            seg_name, sv["window"], sv["dur"], sv["slots"], sv["units"], sv["gmv"],
            sv["gmv_share"], sv["pre_profit"], sv["alloc_fee"], sv["net_contrib"], sv["net_margin"]
        ])
    rows3a.append([
        "合计", LIVE_WINDOW, TOTAL_MIN, len(SLOTS), SUMM["tot_units"], SUMM["tot_gmv"],
        1.0, SUMM["tot_pre"], SUMM["tot_alloc"], SUMM["tot_net"], SUMM["net_margin"]
    ])
    end_r = put_table(ws3, r, hdr3a, rows3a,
                      fmts={5: "#,##0", 6: "#,##0.00", 7: "0.0%", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "0.0%"},
                      widths=[20, 12, 9, 8, 10, 14, 22, 15, 13, 16, 20])
    ws3.cell(row=end_r + 2, column=1, value="相邻坑位类目与客单波形交替校验（12对全检）").font = SECT_FONT
    put_table(ws3, end_r + 3, ["相邻坑位对", "SKU/类目/专场价衔接", "KOL-07类目不连排校验", "KOL-07客单波形交替校验"],
              [[a["pair"], a["sku_pair"], a["cat_check"], a["aov_check"]] for a in ADJ_CHECKS],
              widths=[16, 48, 20, 22])

    # Sheet 4: 对赌GMV与坑位费ROI核算
    ws4 = wb.create_sheet("对赌GMV与坑位费ROI核算")
    r = add_title_notes(ws4, "保底GMV对赌达成与固定坑位费盈利平衡核算（KOL-03 / KOL-05）", [
        f"注：Slot 03(BB-1100)含分摊坑位费四舍五入尾差 {TAIL_DIFF:+.2f} 元调整，保证13坑位分摊合计严格=¥120,000.00。",
    ], ncol=8)
    gamble_rows = [
        ["保底GMV对赌线（协议基数）", GUARANTEED_GMV, "合同硬底线"],
        ["主排13坑位总预估GMV", SUMM["tot_gmv"], "仅计正式上播13坑位，不含备用池"],
        ["对赌超额净增量", SUMM["gmv_surplus"], f"超保底线 +{SUMM['gmv_surplus_pct']*100:.2f}%（高于5%安全冗余线¥1,890,000）"],
        ["整场供货成本合计(COGS)", SUMM["tot_cogs"], f"占总GMV {SUMM['tot_cogs']/SUMM['tot_gmv']*100:.2f}%"],
        ["整场达人纯佣金合计", SUMM["tot_comm"], f"综合佣金率 {SUMM['tot_comm']/SUMM['tot_gmv']*100:.2f}%"],
        ["整场平台技术服务费(5%)", SUMM["tot_plat"], "按预估GMV的5.0%计提"],
        ["整场快递包材履约费合计", SUMM["tot_ship"], f"占总GMV {SUMM['tot_ship']/SUMM['tot_gmv']*100:.2f}%"],
        ["分摊前品牌贡献毛利", SUMM["tot_pre"], f"分摊前贡献毛利率 {SUMM['pre_margin']*100:.2f}%"],
        ["扣除固定坑位费", FIXED_SLOT_FEE, "整场固定打包费用（100%分摊至13坑位）"],
        ["整场品牌净贡献（扣坑位费后）", SUMM["tot_net"], f"品牌净毛利率 {SUMM['net_margin']*100:.2f}%（远高于8.0%底线）"],
        ["前15min福利钩子亏损(扣坑位费后)", SUMM["front_net"], "引流拉峰值策略性补贴亏损"],
        ["中段40min高毛利利润(扣坑位费后)", SUMM["mid_net"], f"完全对冲前15min亏损后仍净余 ¥{SUMM['mid_plus_front']:,.2f}"],
        ["品牌坑位投入净回报率(Net ROI)", SUMM["slot_roi"], "公式：品牌净贡献 / 固定坑位费（赚回坑位费后净赚2.98倍）"],
        ["直播综合费用投产比(GMV/总费用)", SUMM["spend_roi"], "公式：总GMV / (固定坑位费 + 达人佣金)"],
    ]
    end4 = put_table(ws4, r, ["核算项目", "数值(CNY/比率)", "口径与业务结论"], gamble_rows,
                     fmts={2: "#,##0.00"}, widths=[32, 18, 62])
    # 单独给比率行设百分比/倍数格式
    ws4.cell(row=r + 13, column=2).number_format = "0.00%"
    ws4.cell(row=r + 14, column=2).number_format = "0.00"

    ws4.cell(row=end4 + 2, column=1, value="分坑位成本与净贡献明细拆解").font = SECT_FONT
    hdr4b = ["坑位", "SKU编码", "时段", "预估GMV", "供货成本", "达人佣金", "平台费5%", "履约运费", "分摊前毛利", "分摊坑位费", "品牌净贡献"]
    rows4b = [[f"Slot {x['slot_no']:02d}", x["sku"], x["seg_name"], x["gmv"], x["cogs"],
               x["comm_fee"], x["plat_fee"], x["ship_fee"], x["pre_profit"], x["alloc_fee"], x["net_contrib"]]
              for x in SLOTS]
    rows4b.append(["合计", "13坑位", "全时段", SUMM["tot_gmv"], SUMM["tot_cogs"], SUMM["tot_comm"],
                   SUMM["tot_plat"], SUMM["tot_ship"], SUMM["tot_pre"], SUMM["tot_alloc"], SUMM["tot_net"]])
    put_table(ws4, end4 + 3, hdr4b, rows4b,
              fmts={i: "#,##0.00" for i in range(4, 12)},
              widths=[10, 10, 18, 13, 12, 12, 11, 11, 13, 12, 13])

    # Sheet 5: 库存安全与应急替补预案
    ws5 = wb.create_sheet("库存安全与应急替补预案")
    r = add_title_notes(ws5, "上播12款+应急候补1款库存安全校验与场中替补预案（KOL-06）", [
        "可用净库存 = 杭州实物 - 已锁预占；12-10开播后到仓的在途库存均已剔除；全员满足累计销量×1.3 ≤ 可用净库存。",
    ], ncol=10)
    onair_and_bak = [c for c in CANDS if c["status"] in ("正选入排", "候补转正", "降档限流", "应急候补")]
    hdr5 = ["SKU编码", "商品名称", "状态分类", "杭州实物", "已锁预占", "可用净库存",
            "在途(不计入)", "排期总预估销量", "1.3x安全库存需求", "实际安全倍数", "风控与切品预案"]
    rows5 = []
    for c in onair_and_bak:
        sched_q = sum(x["qty"] for x in SLOTS if x["sku"] == c["sku"]) if c["status"] != "应急候补" else c["init_qty"]
        req_13 = math.ceil(sched_q * GOLD_SAFETY_MULT)
        mult = c["net_stock"] / sched_q
        if c["sku"] == "CS-200":
            note_txt = f"原拟黄金300件(需390)不达标，降档尾段限流{sched_q}件(1.33x)，售完即下架不超卖"
        elif c["sku"] == "BB-1000":
            note_txt = "跨段总销量=黄金420+尾段返场120=540件，1.3x=702≤800，锁仓足额支持返场"
        elif c["sku"] == "CM-90":
            note_txt = "由黄金候补转正顶位黄金Slot 06，1.3x=754≤900，安全余量146件"
        elif c["sku"] == "BF-150":
            note_txt = "1号应急替补：若黄金/中段单品提前售罄，中控3min内切出BF-150双只装(1200件可用1600)"
        else:
            note_txt = f"库位{c['wh']}足额现货，售罄率达90%时由中控预警并准备接力下一坑位"
        rows5.append([
            c["sku"], c["name"], c["status"], c["phys"], c["locked"], c["net_stock"],
            f"{c['transit']}({c['eta']})" if c["transit"] else "0", sched_q, req_13, f"{mult:.2f}x", note_txt
        ])
    put_table(ws5, r, hdr5, rows5, fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 8: "#,##0", 9: "#,##0"},
              widths=[10, 24, 11, 10, 10, 11, 14, 14, 15, 12, 54])

    # Sheet 6: 核心汇总指标
    ws6 = wb.create_sheet("核心汇总指标")
    r = add_title_notes(ws6, f"棉朵BloomBaby × {KOL_NAME} 双12专场排品核心汇总指标", [
        f"筹备基准：{PREP_DATE}；专场时间：{LIVE_DATE} {LIVE_WINDOW}（{TOTAL_MIN}min）；全部口径与附件01~05一致。",
    ], ncol=3)
    kpis = [
        ["候选SKU总数", len(CANDS), "款（附件01/02/03全部候选）"],
        ["候选SKU处置分布", f"正选入排{SUMM['status_counts'].get('正选入排',0)}/候补转正{SUMM['status_counts'].get('候补转正',0)}/降档限流{SUMM['status_counts'].get('降档限流',0)}/应急候补{SUMM['status_counts'].get('应急候补',0)}/淘汰{SUMM['status_counts'].get('淘汰',0)}", "款（合计16款）"],
        ["正式上播SKU与坑位数", f"{len(SUMM['unique_onair'])}款独特SKU / {len(SLOTS)}个时间坑位", "BB-1000含黄金主推+尾段返场共占2坑"],
        ["直播总时长与覆盖校验", f"{TOTAL_MIN}分钟（19:00-21:00无缝闭合）", "前15+黄金45+中段40+尾段20=120min"],
        ["淘汰SKU明细", "MB-300（价格倒挂）、HT-01（让利1.1%<5%）、TK-Xmas（契合度63.6<70且库存45<100）", "共3款（均触发一票淘汰线）"],
        ["降档/替补/应急明细", "CS-200降档尾段限流200件；CM-90候补转正升黄金；BF-150列1号应急替补", "严格执行KOL-06 1.3x库存约束"],
        ["品类与客单交替校验", "12对相邻坑位100% PASS", "全13坑位相邻一级类目零相同、黄金>¥500大件零连排"],
        ["整场预估总销量", f"{SUMM['tot_units']:,} 件", "13个正选坑位预估销量加总"],
        ["整场预估总GMV", f"¥{SUMM['tot_gmv']:,.2f}", f"较保底对赌¥1,800,000超额 +¥{SUMM['gmv_surplus']:,.2f}（+{SUMM['gmv_surplus_pct']*100:.2f}%）"],
        ["黄金45min段预估GMV", f"¥{SUMM['seg_summary']['黄金45min双核爆品段']['gmv']:,.2f}", f"占总GMV {SUMM['seg_summary']['黄金45min双核爆品段']['gmv_share']*100:.1f}%（分母=¥{SUMM['tot_gmv']:,.2f}）"],
        ["前15min福利钩子净贡献", f"¥{SUMM['front_net']:,.2f}", "策略性拉峰值补贴亏损（分摊前-¥16,991.00）"],
        ["中段40min高毛利净贡献", f"¥{SUMM['mid_net']:,.2f}", f"完全对冲前15min福利亏损后仍净余 +¥{SUMM['mid_plus_front']:,.2f}"],
        ["整场供货成本/佣金/平台/运费", f"COGS ¥{SUMM['tot_cogs']:,.2f} / 佣金 ¥{SUMM['tot_comm']:,.2f} / 平台 ¥{SUMM['tot_plat']:,.2f} / 运费 ¥{SUMM['tot_ship']:,.2f}", "均按附件01/02明示口径复算"],
        ["分摊前品牌贡献毛利", f"¥{SUMM['tot_pre']:,.2f}", f"分摊前毛利率 {SUMM['pre_margin']*100:.2f}%（分母=总GMV）"],
        ["固定坑位费与分摊核对", f"¥{SUMM['tot_alloc']:,.2f}", f"13坑位按GMV占比100%分摊（Slot 03尾差调{TAIL_DIFF:+.2f}元）"],
        ["整场品牌净贡献（扣坑位费后）", f"¥{SUMM['tot_net']:,.2f}", f"品牌净毛利率 {SUMM['net_margin']*100:.2f}%（远超8.0%底线）"],
        ["品牌坑位投入净回报率(ROI)", f"{SUMM['slot_roi']*100:.2f}%（{SUMM['slot_roi']:.2f}x）", "品牌净贡献 / 固定坑位费¥120,000"],
        ["直播综合费用投产比", f"{SUMM['spend_roi']:.2f}", "总GMV / (固定坑位费 + 达人佣金)"],
    ]
    put_table(ws6, r, ["核心指标", "计算结果", "口径与说明"], kpis, widths=[28, 48, 56])
    wb.save(os.path.join(DEL, "直播商品排品方案表.xlsx"))


# ============ 执行生成与落盘 stats.json ============
write_att01()
write_att02()
write_att03()
write_att04()
write_att05()
write_deliverable()

stats = dict(
    scenario=dict(
        brand="棉朵BloomBaby", kol=KOL_NAME, prep_date=PREP_DATE, live_date=LIVE_DATE,
        live_window=LIVE_WINDOW, total_min=TOTAL_MIN, currency="CNY",
        fixed_slot_fee=FIXED_SLOT_FEE, guaranteed_gmv=GUARANTEED_GMV,
        candidates_n=len(CANDS), slots_n=len(SLOTS), unique_onair_n=len(SUMM["unique_onair"]),
    ),
    candidate_status=SUMM["status_counts"],
    eliminated=[dict(sku=c["sku"], name=c["name"], fit=c["fit"], self_low=c["self_low"],
                     kol_p=c["kol_p"], disc_rate=c["disc_rate"], net_stock=c["net_stock"],
                     reason=c["reason"]) for c in CANDS if c["status"] == "淘汰"],
    special_handling=dict(
        downgraded=dict(sku="CS-200", init_qty=CAND_MAP["CS-200"]["init_qty"],
                        init_req_13=CAND_MAP["CS-200"]["req_init_13"],
                        net_stock=CAND_MAP["CS-200"]["net_stock"],
                        tail_quota=CAND_MAP["CS-200"]["tail_quota"],
                        tail_safety=r2(CAND_MAP["CS-200"]["net_stock"] / CAND_MAP["CS-200"]["tail_quota"])),
        promoted=dict(sku="CM-90", slot=6, qty=580,
                      req_13=math.ceil(580 * GOLD_SAFETY_MULT),
                      net_stock=CAND_MAP["CM-90"]["net_stock"]),
        encore=dict(sku="BB-1000", gold_qty=420, tail_qty=120, cum_qty=540,
                    cum_req_13=math.ceil(540 * GOLD_SAFETY_MULT),
                    net_stock=CAND_MAP["BB-1000"]["net_stock"],
                    cum_safety=r2(CAND_MAP["BB-1000"]["net_stock"] / 540)),
        backup=dict(sku="BF-150", fit=CAND_MAP["BF-150"]["fit"],
                    net_stock=CAND_MAP["BF-150"]["net_stock"],
                    init_qty=CAND_MAP["BF-150"]["init_qty"],
                    est_gmv=r2(CAND_MAP["BF-150"]["init_qty"] * CAND_MAP["BF-150"]["kol_p"])),
    ),
    slots=[dict(slot=x["slot_no"], seg=x["seg_name"], time=f"{x['start_hm']}-{x['end_hm']}",
                dur=x["dur"], sku=x["sku"], cat1=x["cat1"], qty=x["qty"],
                kol_p=x["kol_p"], disc_rate=x["disc_rate"], fit=x["fit"],
                gmv=x["gmv"], pre_profit=x["pre_profit"], alloc_fee=x["alloc_fee"],
                net_contrib=x["net_contrib"], slot_safety=x["slot_safety"]) for x in SLOTS],
    segments=SUMM["seg_summary"],
    financials=dict(
        tot_units=SUMM["tot_units"], tot_gmv=SUMM["tot_gmv"],
        gmv_surplus=SUMM["gmv_surplus"], gmv_surplus_pct=SUMM["gmv_surplus_pct"],
        tot_cogs=SUMM["tot_cogs"], tot_comm=SUMM["tot_comm"],
        tot_plat=SUMM["tot_plat"], tot_ship=SUMM["tot_ship"],
        tot_pre=SUMM["tot_pre"], pre_margin=SUMM["pre_margin"],
        fixed_slot_fee=SUMM["tot_alloc"], tail_diff=TAIL_DIFF, tail_diff_slot=MAX_SLOT_NO,
        tot_net=SUMM["tot_net"], net_margin=SUMM["net_margin"],
        slot_roi=SUMM["slot_roi"], spend_roi=SUMM["spend_roi"],
        front_net=SUMM["front_net"], mid_net=SUMM["mid_net"], mid_plus_front=SUMM["mid_plus_front"],
    ),
    adj_checks=ADJ_CHECKS,
)

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverables:", sorted(os.listdir(DEL)))
print("Status counts:", SUMM["status_counts"])
print(f"Total GMV: ¥{SUMM['tot_gmv']:,.2f} (+¥{SUMM['gmv_surplus']:,.2f} / +{SUMM['gmv_surplus_pct']*100:.2f}%)")
print(f"Pre-slot Profit: ¥{SUMM['tot_pre']:,.2f} | Net Profit: ¥{SUMM['tot_net']:,.2f} | Net Margin: {SUMM['net_margin']*100:.2f}% | Slot ROI: {SUMM['slot_roi']*100:.2f}%")
print(f"Front Net: ¥{SUMM['front_net']:,.2f} | Mid Net: ¥{SUMM['mid_net']:,.2f} | Mid+Front: ¥{SUMM['mid_plus_front']:,.2f}")
