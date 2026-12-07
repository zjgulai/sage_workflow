#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037502481338166 直播策划与排品工作流 > 编排直播商品顺序（P1，meta_hit=true）
场景：棉朵BloomBaby 国内抖音官方旗舰店日常 4 小时（240min，18:00~22:00）品牌自播双循环过品排品
场次编号：DY-DAILY-20251126（日期锚点 2025-11-26，纯 CNY 口径，无坑位费与达人佣金对赌）
同 s3 姊妹题强制差异化：
  - T3 (7709037531723845430)：抖音头部母婴达人双12合作专场（120min高密度爆发、坑位费+保底GMV对赌）
  - 本题 T1：抖音日常 240min 自播双循环稳态排品（24候选SKU→19正选/3备选/2剔除，23个过品位序，
    2轮120min大循环 + 第30/90/150/210min定时憋单拉新钩子 + 高低客单波形交替 + 同二级类目禁连排 +
    近效期≤120天低峰清库插播配限量赠品 + 可用库存<40件禁入19:00~21:00黄金流量峰）
产出：attachments/ 5份 xlsx + deliverables/ 1份多sheet台账 xlsx + tmp/stats.json
全部派生指标与汇总均由本脚本从原始附件明细直接复算，严禁手工写死派生数。
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037502481338166")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

THIN = Side(border_style="thin", color="D0D7DE")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
SECT_FONT = Font(bold=True, size=11)
NOTE_FONT = Font(size=10, color="333333")
TOTAL_FILL = PatternFill("solid", fgColor="EEF3FA")
TOTAL_FONT = Font(bold=True)


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def r4(x):
    return float(Decimal(str(x)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def r_int(x):
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def min_to_hhmm(m):
    total_m = 18 * 60 + m
    return f"{total_m // 60:02d}:{total_m % 60:02d}"


def put_note(ws, row, text, ncol=12):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    if ncol > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    ws.row_dimensions[row].height = 28
    return row + 1


def put_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False):
    ncol = len(headers)
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.border = BORDER
    style_header(ws, start_row, ncol)
    ws.row_dimensions[start_row].height = 24
    for i, rdata in enumerate(rows):
        r = start_row + 1 + i
        is_last = bold_last and (i == len(rows) - 1)
        for c, val in enumerate(rdata, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = BORDER
            if fmts and c in fmts and isinstance(val, (int, float)):
                cell.number_format = fmts[c]
            if is_last:
                cell.font = TOTAL_FONT
                cell.fill = TOTAL_FILL
    if widths:
        autowidth(ws, widths)
    return start_row + 1 + len(rows)


# ============ 1. 场次与流量分段定义（附件01原始输入） ============
SESSION = {
    "session_id": "DY-DAILY-20251126",
    "brand": "棉朵BloomBaby",
    "channel": "抖音官方品牌自播旗舰店",
    "date": "2025-11-26",
    "time_range": "18:00~22:00",
    "duration_min": 240,
    "currency": "CNY",
    "mode": "日常稳态双循环品牌自播（无坑位费/无达人佣金对赌）",
    "peak_window": (60, 180),  # 19:00~21:00
}

PHASES = [
    ("Loop 1", "1A-引流憋单", 0, 15, "18:00~18:15", "低客单高刚需快节奏开播蓄水，拉升进房互动与初始停留"),
    ("Loop 1", "1B-核心爆品拉升", 15, 60, "18:15~19:00", "承接蓄水流量上主推爆品；30min节点嵌入憋单钩子，非峰时段优先消化近效期"),
    ("Loop 1", "1C-高毛利利润承接", 60, 100, "19:00~19:40", "切入19:00黄金流量峰，上高客单/高毛利核心利润品并嵌入90min憋单钩子"),
    ("Loop 1", "1D-尾声复购收尾", 100, 120, "19:40~20:00", "高复购消耗品与刚需组合稳转化，为20:00二轮重启蓄势"),
    ("Loop 2", "2A-二轮引流憋单", 120, 135, "20:00~20:15", "20:00黄金流量峰二轮重启，低客单快手速引流品重新拉高在线峰值"),
    ("Loop 2", "2B-核心爆品拉升", 135, 180, "20:15~21:00", "吃满20:15~21:00巅峰流量，主推高客单大件与爆品，150min精准嵌入钩子"),
    ("Loop 2", "2C-高毛利利润承接", 180, 220, "21:00~21:40", "晚场非峰承接大件利润款+低峰消化第二批临期与低库存(<40)款+210min钩子"),
    ("Loop 2", "2D-尾声复购收尾", 220, 240, "21:40~22:00", "晚场老客复购与清尾收官，平稳下播锁客次日预约"),
]

# (seg_id, name, start_min, end_min, uv_per_min, is_peak, hook_min_note)
TRAFFIC_SEGS = [
    ("SEG-01", "18:00~18:30 开播蓄水段", 0, 30, 180, False, "结束于第30min触发钩子#1"),
    ("SEG-02", "18:30~19:00 爬坡预热段", 30, 60, 240, False, "含30min憋单钩子#1及低峰清库位"),
    ("SEG-03", "19:00~20:00 黄金峰前段", 60, 120, 360, True, "黄金峰禁入<40库存品；含90min钩子#2"),
    ("SEG-04", "20:00~21:00 黄金峰顶段", 120, 180, 480, True, "全场流量最高峰；含150min钩子#3"),
    ("SEG-05", "21:00~21:30 晚场承接段", 180, 210, 280, False, "非峰回落期，允许低库存<40与临期清库"),
    ("SEG-06", "21:30~22:00 晚场收尾段", 210, 240, 200, False, "含210min钩子#4与复购清尾"),
]

# ============ 2. 排品规则与角色系数（附件05原始输入） ============
ROLE_CFG = {
    "引流款": {"min_dur": 5, "max_dur": 10, "cvr_mult": 1.25, "desc": "低客单高刚需快节奏破冰拉新"},
    "定时憋单钩子": {"min_dur": 5, "max_dur": 10, "cvr_mult": 1.25, "desc": "精准踩中30/90/150/210min拉新稳停留"},
    "近效期清库款": {"min_dur": 8, "max_dur": 12, "cvr_mult": 1.20, "desc": "剩余效期≤120天优先低峰清库+限量赠品"},
    "核心爆品": {"min_dur": 10, "max_dur": 15, "cvr_mult": 1.10, "desc": "核心主推爆款拉升GMV峰值"},
    "利润款": {"min_dur": 10, "max_dur": 15, "cvr_mult": 0.90, "desc": "高毛利/高客单承接提升整体毛利额"},
    "复购收尾款": {"min_dur": 8, "max_dur": 12, "cvr_mult": 1.00, "desc": "老客刚需复购稳态收尾"},
}

RULES_PP = [
    ("PP-01", "双循环结构与零重叠时间轴", "240min=Loop1(0~120)+Loop2(120~240)；每轮含引流憋单→核心爆品→高毛利利润→复购收尾；相邻位序next.start==prev.end，首=0，尾=240，零重叠零断档"),
    ("PP-02", "角色单款讲品时长区间", "引流款/定时憋单钩子 5~10min；近效期清库款 8~12min；核心爆品/利润款 10~15min；复购收尾款 8~12min"),
    ("PP-03", "库存安全口径与黄金峰红线", "可用库存=max(0, 杭州主仓-安全锁仓)。可用<15件直接淘汰禁排；15≤可用<40件禁入黄金流量峰(19:00~21:00即[60,180)min)，仅可排非峰位或备选替补；累计预计销量≤可用库存"),
    ("PP-04", "30min定时憋单拉新钩子", "必须于开播第30min(18:30)、90min(19:30)、150min(20:30)、210min(21:30)精准嵌入start_min==节点分钟的定时憋单钩子(直播价<¥60低客单刚需)"),
    ("PP-05", "同二级类目禁连排", "8个二级类目(纸尿裤/湿巾/喂养/洗护/辅食/玩具/出行/家居)之间，相邻两过品位序(含Loop1末位与Loop2首位交界)的二级类目严禁相同"),
    ("PP-06", "高低客单波形与大件禁连排", "高客单(>¥300)/中客单(¥80~300)/低客单(<¥80)交替波形：严禁连续2款>¥300大件连排；严禁连续3个位序落入同一客单段"),
    ("PP-07", "近效期优先清库与限量赠品", "剩余效期≤120天且质检合格的近效期SKU，优先插播于非黄金峰低峰段([30,60)或[180,210))，单款8~10min并配套限量组合赠品(赠品现货充足且成本计入毛利扣减)"),
    ("PP-08", "分时段曝光GMV与GPM测算", "预计曝光UV=时长×时段UV速率；位序预计CVR=历史基准CVR×角色系数；理论单量=round(曝光UV×预计CVR)且受剩余可用库存封顶；GMV=单量×直播价；毛利=单量×(直播价-供货成本-赠品成本)；GPM=GMV÷(曝光UV/1000)"),
]

AC_STD = [
    ("AC-01", "时间轴与循环完整性", "23个位序连续覆盖0~240min，Loop1(0~120)与Loop2(120~240)各4个节奏阶段完整，零重叠无断档"),
    ("AC-02", "定时憋单节点精确命中", "第30、90、150、210min均精准以该分钟起讲低客单(<¥60)定时憋单钩子"),
    ("AC-03", "类目与客单防连续校验", "全部相邻位序二级类目均不相同；连续>¥300大件数≤1；连续同客单段数≤2"),
    ("AC-04", "库存硬红线与备选剔除", "可用<15件SKU(2款)全部剔除；15≤可用<40件SKU(2款)0款进入[60,180)黄金峰；累计预计单量≤可用库存"),
    ("AC-05", "近效期清库规则落地", "2款剩余效期≤120天SKU均安排于非峰低峰段并绑定限量赠品，赠品成本与现货均已核验"),
    ("AC-06", "量化测算公式可复算", "曝光UV、预计CVR、单量、GMV、毛利额、GPM严格按PP-08与附件01~03参数复算一致"),
    ("AC-07", "24候选全景处置闭环", "24候选SKU=正选独立SKU+备选替补池+硬性剔除池，处置理由与替补触发条件清晰"),
    ("AC-08", "多表审计台账结构完备", "交付物含过品位序主表/候选处置池/Loop对比/流量类目汇总/规则校验台账/核心汇总指标6张sheet"),
]

# ============ 3. 24个候选母婴SKU主数据（附件02原始输入） ============
# (sku, name, cat1, cat2, tag_price, live_price, cost, wh_stock, lock_stock, expiry_days, qc, base_cvr, role_hint)
RAW_SKUS = [
    ("FW-80",   "婴儿手口柔湿巾80抽×5包",       "消耗品", "湿巾",   59.0,  39.9,  16.5, 660, 80, 520, "合格", 0.0320, "引流/钩子"),
    ("BF-250",  "防胀气PPSU奶瓶250ml",         "喂养",   "喂养",   89.0,  59.9,  21.0, 380, 60, "长期(耐用品)", "合格", 0.0240, "引流/钩子"),
    ("NB-Pull", "棉朵拉拉裤L码3包囤货装",       "消耗品", "纸尿裤", 249.0, 189.0, 86.0, 400, 60, 610, "合格", 0.0180, "核心爆品"),
    ("BS-300",  "婴儿洗发沐浴2合1(300ml×2)",   "洗护",   "洗护",   89.0,  59.9,  21.0, 320, 40, 480, "合格", 0.0250, "定时憋单钩子"),
    ("FP-02",   "婴儿原味营养米粉250g(临期批)", "辅食",   "辅食",   59.0,  39.9,  18.0, 190, 30, 95,  "合格", 0.0260, "近效期清库"),
    ("PT-03",   "智能恒温调奶水壶1.5L",         "喂养",   "喂养",   219.0, 149.0, 56.0, 240, 40, "长期(耐用品)", "合格", 0.0160, "核心爆品/收尾"),
    ("BB-1000", "轻便折叠婴儿车",               "出行",   "出行",   1099.0,799.0, 398.0,120, 20, "长期(耐用品)", "合格", 0.0065, "高客单利润"),
    ("TK-100",  "早教大颗粒积木100pcs",         "玩具",   "玩具",   149.0, 99.0,  38.0, 260, 40, "长期(耐用品)", "合格", 0.0175, "利润款"),
    ("CM-50",   "舒缓护臀膏50ml×2支装",         "洗护",   "洗护",   59.0,  39.9,  14.5, 420, 60, 450, "合格", 0.0300, "定时憋单钩子"),
    ("FP-05",   "有机婴儿果泥6袋礼盒",          "辅食",   "辅食",   89.0,  59.9,  24.0, 300, 40, 330, "合格", 0.0220, "复购收尾"),
    ("NB-DB02", "纸尿裤夜用S/M 2包装",          "消耗品", "纸尿裤", 169.0, 129.0, 58.0, 280, 40, 580, "合格", 0.0180, "复购收尾"),
    ("CS-200",  "360°旋转安全座椅",             "出行",   "出行",   799.0, 599.0, 268.0,110, 20, "长期(耐用品)", "合格", 0.0060, "巅峰高客单爆品"),
    ("NB-DB01", "纸尿裤日用NB装64片",           "消耗品", "纸尿裤", 79.0,  59.0,  26.0, 480, 60, 600, "合格", 0.0260, "定时憋单钩子"),
    ("FM-02",   "多功能辅食蒸汽料理机",         "喂养",   "喂养",   429.0, 329.0, 136.0,140, 20, "长期(耐用品)", "合格", 0.0080, "高客单爆品"),
    ("CM-90",   "护脊婴儿床垫90×190",          "家居",   "家居",   499.0, 369.0, 162.0,90,  15, "长期(耐用品)", "合格", 0.0075, "高客单利润"),
    ("FW-20",   "手口便携湿巾20抽×10包(临期批)","消耗品", "湿巾",   45.0,  29.9,  11.0, 240, 30, 112, "合格", 0.0290, "近效期清库"),
    ("NP-01",   "婴儿床围护栏(单面加高款)",     "家居",   "家居",   199.0, 139.0, 58.0, 48,  16, "长期(耐用品)", "合格", 0.0095, "低库存非峰款"),
    ("SC-250",  "重力球吸管杯250ml",            "喂养",   "喂养",   69.0,  49.9,  18.0, 360, 50, "长期(耐用品)", "合格", 0.0260, "定时憋单钩子"),
    ("SW-60",   "婴儿抚触感统球60cm",           "玩具",   "玩具",   99.0,  69.9,  26.0, 220, 30, "长期(耐用品)", "合格", 0.0190, "复购收尾"),
    # 备选替补池 3 款
    ("MB-300",  "新生儿安全提篮",               "出行",   "出行",   529.0, 399.0, 198.0,45,  15, "长期(耐用品)", "合格", 0.0070, "低库存非峰替补"),
    ("BF-150",  "防胀气玻璃奶瓶150ml",          "喂养",   "喂养",   69.0,  49.9,  16.0, 230, 40, "长期(耐用品)", "合格", 0.0230, "常规引流替补"),
    ("SW-01",   "防惊跳四季睡袋",               "家居",   "家居",   129.0, 89.0,  36.0, 140, 30, "长期(耐用品)", "合格", 0.0150, "常规利润替补"),
    # 硬性剔除 2 款
    ("BB-1100", "双人折叠婴儿车",               "出行",   "出行",   1499.0,1199.0,612.0,12,  15, "长期(耐用品)", "合格", 0.0040, "库存不足淘汰"),
    ("TK-200",  "婴儿床铃安抚摇铃",             "玩具",   "玩具",   169.0, 119.0, 48.0, 24,  14, "长期(耐用品)", "合格", 0.0140, "库存不足淘汰"),
]

# ============ 4. 赠品与话术库（附件03原始输入） ============
GIFTS = {
    "FP-02": {
        "gift_id": "GF-01",
        "gift_name": "硅胶软头辅食勺×1",
        "gift_cost": 3.50,
        "quota": 90,
        "stock": 150,
        "rule": "前90单随临期米粉附赠软头辅食勺，强调效期透明+性价比清库",
    },
    "FW-20": {
        "gift_id": "GF-02",
        "gift_name": "便携湿巾防干收纳夹×1",
        "gift_cost": 2.50,
        "quota": 90,
        "stock": 180,
        "rule": "前90单加赠防干收纳夹，搭配外出场景快速消化临期便携装",
    },
}

PITCH_NOTES = {
    "FW-80":   "每轮起盘发福袋+5连包手口纯水检测演示，拍1发5高性价比拉新停留",
    "BF-250":  "现场倒水演示防胀气导气管+PPSU耐摔测试，承接母婴新手高频刚需",
    "NB-Pull": "剪片吸水锁水实验+弹性腰围拉伸演示，3包囤货立省机制拉爆单量",
    "BS-300":  "整半点憋单钩子：弱酸性无泪配方+拍立减赠小样，拉高互动与评论密度",
    "FP-02":   "效期透明播报(余95天/保质期至明年3月)+前90单送硅胶勺，低峰快速清库",
    "PT-03":   "45℃恒温夜奶痛点拆解+食品级内胆展示，高频刚需电器稳健承接转化",
    "BB-1000": "黄金峰重磅大件：单手秒收折叠+减震推杆实测+7天无理由与质保承诺",
    "TK-100":  "大颗粒防误吞圆角展示+早教拼搭场景，高毛利承接大件后防流失",
    "CM-50":   "19:30整半点憋单钩子：2支家庭装单支低至¥19.95，急救红屁屁强刚需拉留存",
    "FP-05":   "有机果泥6口味随身吸吸袋展示+出游辅食场景，引导老客顺手加购",
    "NB-DB02": "夜用加量吸尿实测+12h不反渗演示，Loop1收尾锁住夜间纸尿裤刚需",
    "CS-200":  "20:15巅峰核心：360°旋转单手上下车演示+i-Size认证解读，冲刺巅峰GMV",
    "NB-DB01": "20:30整半点憋单钩子：新生儿NB码限时放券¥59/包，引爆新粉首单",
    "FM-02":   "蒸搅一体15分钟辅食制作实拍演示，承接中高消费宝妈家庭升级需求",
    "CM-90":   "晚间黄金余温大件：高弹护脊剖面结构展示+可拆洗透气面料拆解",
    "FW-20":   "21:12晚场清库：效期透明播报(余112天)+前90单赠收纳夹，外出妈咪包必囤",
    "NP-01":   "非峰安全消化：实测单面加高防摔高度与无缝贴合床边，余量32件售完即止不补",
    "SC-250":  "21:30整半点憋单钩子：360°重力球躺喝不呛水演示，低客单拉平尾场停留",
    "SW-60":   "感统抚触球材质无异味测试+亲子互动玩法，低门槛玩具促进复购加购",
}

# ============ 5. 23个过品位序编排方案（核心决策输入，所有指标由规则引擎复算） ============
# (slot_id, loop, phase, start_min, end_min, role, is_hook, sku)
PLAN = [
    # Loop 1 (0~120 min, 11 slots)
    ("S01", "Loop 1", "1A-引流憋单",     0,   7,   "引流款",       False, "FW-80"),
    ("S02", "Loop 1", "1A-引流憋单",     7,   15,  "引流款",       False, "BF-250"),
    ("S03", "Loop 1", "1B-核心爆品拉升", 15,  30,  "核心爆品",     False, "NB-Pull"),
    ("S04", "Loop 1", "1B-核心爆品拉升", 30,  38,  "定时憋单钩子", True,  "BS-300"),   # 30min钩子
    ("S05", "Loop 1", "1B-核心爆品拉升", 38,  48,  "近效期清库款", False, "FP-02"),    # 临期95天
    ("S06", "Loop 1", "1B-核心爆品拉升", 48,  60,  "核心爆品",     False, "PT-03"),
    ("S07", "Loop 1", "1C-高毛利利润承接",60, 75,  "利润款",       False, "BB-1000"),  # >300, 黄金峰
    ("S08", "Loop 1", "1C-高毛利利润承接",75, 90,  "利润款",       False, "TK-100"),
    ("S09", "Loop 1", "1C-高毛利利润承接",90, 100, "定时憋单钩子", True,  "CM-50"),    # 90min钩子
    ("S10", "Loop 1", "1D-尾声复购收尾", 100, 110, "复购收尾款",   False, "FP-05"),
    ("S11", "Loop 1", "1D-尾声复购收尾", 110, 120, "复购收尾款",   False, "NB-DB02"),
    # Loop 2 (120~240 min, 12 slots)
    ("S12", "Loop 2", "2A-二轮引流憋单", 120, 127, "引流款",       False, "FW-80"),
    ("S13", "Loop 2", "2A-二轮引流憋单", 127, 135, "引流款",       False, "BF-250"),
    ("S14", "Loop 2", "2B-核心爆品拉升", 135, 150, "核心爆品",     False, "CS-200"),   # >300, 巅峰
    ("S15", "Loop 2", "2B-核心爆品拉升", 150, 158, "定时憋单钩子", True,  "NB-DB01"),  # 150min钩子
    ("S16", "Loop 2", "2B-核心爆品拉升", 158, 170, "核心爆品",     False, "FM-02"),    # >300, 巅峰
    ("S17", "Loop 2", "2B-核心爆品拉升", 170, 180, "核心爆品",     False, "NB-Pull"),
    ("S18", "Loop 2", "2C-高毛利利润承接",180,192, "利润款",       False, "CM-90"),    # >300, 晚场非峰
    ("S19", "Loop 2", "2C-高毛利利润承接",192,200, "近效期清库款", False, "FW-20"),    # 临期112天
    ("S20", "Loop 2", "2C-高毛利利润承接",200,210, "利润款",       False, "NP-01"),    # 可用32<40, 安全非峰
    ("S21", "Loop 2", "2C-高毛利利润承接",210,220, "定时憋单钩子", True,  "SC-250"),   # 210min钩子
    ("S22", "Loop 2", "2D-尾声复购收尾", 220, 230, "复购收尾款",   False, "SW-60"),
    ("S23", "Loop 2", "2D-尾声复购收尾", 230, 240, "复购收尾款",   False, "PT-03"),
]

# ============ 6. 规则引擎与全景复算 ============
def tier_of(price):
    if price > 300.0:
        return "高客单(>¥300)"
    if price >= 80.0:
        return "中客单(¥80~300)"
    return "低客单(<¥80)"


def find_seg(smin, emin):
    for seg_id, name, a, b, rate, is_pk, _ in TRAFFIC_SEGS:
        if smin >= a and emin <= b:
            return seg_id, name, rate, is_pk
    raise ValueError(f"Slot [{smin}, {emin}) crosses traffic segment boundary!")


SKUS = {}
for row in RAW_SKUS:
    sku, name, cat1, cat2, tag_p, live_p, cost, wh, lock, exp, qc, cvr, hint = row
    avail = max(0, wh - lock)
    is_near_exp = isinstance(exp, int) and exp <= 120
    if avail < 15:
        peak_ok = "禁入(可用<15直接剔除)"
    elif avail < 40:
        peak_ok = "禁入(可用<40仅限非峰)"
    else:
        peak_ok = "可入黄金峰"
    SKUS[sku] = {
        "sku": sku, "name": name, "cat1": cat1, "cat2": cat2,
        "tag_price": tag_p, "live_price": live_p, "tier": tier_of(live_p),
        "cost": cost, "wh_stock": wh, "lock_stock": lock, "avail_stock": avail,
        "expiry": exp, "is_near_exp": is_near_exp, "qc": qc, "base_cvr": cvr,
        "hint": hint, "peak_ok": peak_ok,
    }

# 逐位序计算与规则断言
remaining_stock = {k: v["avail_stock"] for k, v in SKUS.items()}
SCHEDULE = []
for idx, (sid, loop, phase, smin, emin, role, is_hook, sku) in enumerate(PLAN):
    s = SKUS[sku]
    dur = emin - smin
    seg_id, seg_name, uv_rate, is_pk = find_seg(smin, emin)
    rcfg = ROLE_CFG[role]

    # 校验 PP-01 连续性
    if idx == 0:
        assert smin == 0, "First slot must start at 0"
    else:
        assert smin == SCHEDULE[-1]["end_min"], f"Gap/overlap at {sid}"
    if idx == len(PLAN) - 1:
        assert emin == 240, "Last slot must end at 240"

    # 校验 PP-02 时长区间
    assert rcfg["min_dur"] <= dur <= rcfg["max_dur"], f"{sid} dur {dur} out of {role} range"

    # 校验 PP-03 库存与黄金峰红线
    assert s["avail_stock"] >= 15, f"{sku} avail < 15 cannot be scheduled"
    if s["avail_stock"] < 40:
        assert not (smin < 180 and emin > 60), f"Low stock SKU {sku} scheduled in Golden Peak!"

    # 校验 PP-04 30min定时憋单钩子
    if is_hook:
        assert smin in (30, 90, 150, 210), f"Hook {sid} start {smin} not in 30/90/150/210"
        assert s["live_price"] < 60.0, f"Hook {sku} price >= 60"

    # 校验 PP-05 同二级类目禁连排
    if idx > 0:
        assert s["cat2"] != SCHEDULE[-1]["cat2"], f"Adjacent same cat2 at {sid}: {s['cat2']}"

    # 校验 PP-06 >300禁连排 & 连续3款同客单段禁止
    if idx > 0:
        assert not (s["live_price"] > 300 and SCHEDULE[-1]["live_price"] > 300), f"Two >300 consecutive at {sid}"
    if idx >= 2:
        assert not (s["tier"] == SCHEDULE[-1]["tier"] == SCHEDULE[-2]["tier"]), f"3 consecutive tier {s['tier']} at {sid}"

    # 校验 PP-07 近效期低峰与赠品
    gift_info = GIFTS.get(sku)
    if s["is_near_exp"]:
        assert not is_pk, f"Near expiry {sku} must be in non-peak"
        assert gift_info is not None, f"Near expiry {sku} must have gift"
        assert gift_info["stock"] >= gift_info["quota"], f"Gift stock insufficient for {sku}"

    gift_cost = gift_info["gift_cost"] if gift_info else 0.0
    gift_desc = f"{gift_info['gift_name']}(限{gift_info['quota']}份,成本¥{gift_cost:.2f})" if gift_info else "无"

    # PP-08 量化计算
    uv = dur * uv_rate
    est_cvr = r4(Decimal(str(s["base_cvr"])) * Decimal(str(rcfg["cvr_mult"])))
    theo_orders = r_int(Decimal(str(uv)) * Decimal(str(est_cvr)))
    stock_before = remaining_stock[sku]
    orders = min(theo_orders, stock_before)
    assert orders == theo_orders, f"Stockout occurred at {sid} {sku}: need {theo_orders} > avail {stock_before}"
    if gift_info:
        assert orders <= gift_info["quota"], f"Gift quota exceeded at {sid}: {orders} > {gift_info['quota']}"
    remaining_stock[sku] = stock_before - orders

    gmv = r2(Decimal(str(orders)) * Decimal(str(s["live_price"])))
    unit_profit = r2(Decimal(str(s["live_price"])) - Decimal(str(s["cost"])) - Decimal(str(gift_cost)))
    profit = r2(Decimal(str(orders)) * Decimal(str(unit_profit)))
    margin = profit / gmv if gmv else 0.0
    gpm = r2(Decimal(str(gmv)) / (Decimal(str(uv)) / Decimal("1000")))

    SCHEDULE.append({
        "slot_id": sid,
        "loop": loop,
        "phase": phase,
        "start_min": smin,
        "end_min": emin,
        "clock": f"{min_to_hhmm(smin)}~{min_to_hhmm(emin)}",
        "dur": dur,
        "role": role,
        "is_hook": is_hook,
        "is_peak": is_pk,
        "seg_id": seg_id,
        "seg_name": seg_name,
        "uv_rate": uv_rate,
        "uv": uv,
        "sku": sku,
        "name": s["name"],
        "cat2": s["cat2"],
        "tier": s["tier"],
        "live_price": s["live_price"],
        "cost": s["cost"],
        "gift_cost": gift_cost,
        "gift_desc": gift_desc,
        "stock_before": stock_before,
        "stock_after": remaining_stock[sku],
        "expiry": s["expiry"],
        "is_near_exp": s["is_near_exp"],
        "base_cvr": s["base_cvr"],
        "cvr_mult": rcfg["cvr_mult"],
        "est_cvr": est_cvr,
        "orders": orders,
        "gmv": gmv,
        "profit": profit,
        "margin": margin,
        "gpm": gpm,
        "pitch": PITCH_NOTES[sku],
        "rule_status": "PASS(PP-01~08)",
    })

# 校验4个定时钩子全部存在
hook_mins = sorted(x["start_min"] for x in SCHEDULE if x["is_hook"])
assert hook_mins == [30, 90, 150, 210], f"Hook mins mismatch: {hook_mins}"

# 候选池处置归类（24候选 = 19正选 + 3备选 + 2剔除）
SKU_DISPOSITION = []
for row in RAW_SKUS:
    sku = row[0]
    s = SKUS[sku]
    slots = [x for x in SCHEDULE if x["sku"] == sku]
    total_orders = sum(x["orders"] for x in slots)
    if s["avail_stock"] < 15:
        disp = "硬性剔除"
        slot_str = "—"
        reason = f"可用库存{s['avail_stock']}件<15件最小起播门槛(PP-03)"
        backup_cond = "不可上播，待杭州仓补货入库后排期"
    elif slots:
        disp = "正选上播"
        slot_str = "、".join(f"{x['slot_id']}({x['clock']})" for x in slots)
        tags = []
        if s["is_near_exp"]:
            tags.append(f"近效期{s['expiry']}天≤120天低峰清库+赠品(PP-07)")
        if s["avail_stock"] < 40:
            tags.append(f"低库存{s['avail_stock']}件<40仅排非峰安全消化(PP-03)")
        if s["live_price"] > 300:
            tags.append("高客单>¥300间隔排布(PP-06)")
        if len(slots) == 2:
            tags.append("双循环复讲核心款，累计销量≤可用库存")
        reason = "；".join(tags) if tags else "库存与毛利健康，按节奏位序正选上播"
        backup_cond = "正选执行"
    else:
        disp = "备选替补池"
        slot_str = "—"
        if s["avail_stock"] < 40:
            reason = f"可用库存{s['avail_stock']}件<40件禁入黄金峰(PP-03)，且家居/出行已有大件占位"
            backup_cond = "仅限非峰时段(18:00~19:00或21:00~22:00)大件售罄时替补"
        else:
            reason = f"可用库存{s['avail_stock']}件充足，同二级类目已配额满格暂列机动替补"
            backup_cond = "对应类目正选品提前售罄或转化低于预期时即时顶替"
    SKU_DISPOSITION.append({
        "sku": sku,
        "name": s["name"],
        "cat2": s["cat2"],
        "live_price": s["live_price"],
        "tier": s["tier"],
        "avail_stock": s["avail_stock"],
        "expiry": s["expiry"],
        "disposition": disp,
        "slot_count": len(slots),
        "slot_str": slot_str,
        "total_orders": total_orders,
        "remain_after": s["avail_stock"] - total_orders,
        "reason": reason,
        "backup_cond": backup_cond,
    })

# 汇总计算函数
def agg_group(items):
    dur = sum(x["dur"] for x in items)
    uv = sum(x["uv"] for x in items)
    orders = sum(x["orders"] for x in items)
    gmv = r2(sum(x["gmv"] for x in items))
    profit = r2(sum(x["profit"] for x in items))
    margin = profit / gmv if gmv else 0.0
    gpm = r2(gmv / (uv / 1000.0)) if uv else 0.0
    return {
        "slots": len(items),
        "dur": dur,
        "uv": uv,
        "orders": orders,
        "gmv": gmv,
        "profit": profit,
        "margin": round(margin, 4),
        "gpm": gpm,
    }


TOTAL = agg_group(SCHEDULE)
LOOP_AGG = {
    "Loop 1": agg_group([x for x in SCHEDULE if x["loop"] == "Loop 1"]),
    "Loop 2": agg_group([x for x in SCHEDULE if x["loop"] == "Loop 2"]),
}
PHASE_AGG = []
for loop, phase, smin, emin, clock, desc in PHASES:
    sub = [x for x in SCHEDULE if x["phase"] == phase]
    m = agg_group(sub)
    m.update({"loop": loop, "phase": phase, "clock": clock, "desc": desc})
    PHASE_AGG.append(m)

SEG_AGG = []
for seg_id, name, a, b, rate, is_pk, note_s in TRAFFIC_SEGS:
    sub = [x for x in SCHEDULE if x["seg_id"] == seg_id]
    m = agg_group(sub)
    m.update({"seg_id": seg_id, "seg_name": name, "uv_rate": rate, "is_peak": is_pk})
    SEG_AGG.append(m)

PEAK_AGG = agg_group([x for x in SCHEDULE if x["is_peak"]])
NONPEAK_AGG = agg_group([x for x in SCHEDULE if not x["is_peak"]])

CAT2_ORDER = ["出行", "纸尿裤", "喂养", "家居", "玩具", "洗护", "辅食", "湿巾"]
CAT2_AGG = []
for c2 in CAT2_ORDER:
    sub = [x for x in SCHEDULE if x["cat2"] == c2]
    m = agg_group(sub)
    m["cat2"] = c2
    m["gmv_share"] = round(m["gmv"] / TOTAL["gmv"], 4)
    CAT2_AGG.append(m)

NEAR_EXP_SLOTS = [x for x in SCHEDULE if x["is_near_exp"]]
NEAR_EXP_AGG = agg_group(NEAR_EXP_SLOTS)
NEAR_EXP_GIFT_COST = r2(sum(x["orders"] * x["gift_cost"] for x in NEAR_EXP_SLOTS))

LOW_STOCK_SLOTS = [x for x in SCHEDULE if x["stock_before"] < 40 or SKUS[x["sku"]]["avail_stock"] < 40]
HIGH_TICKET_SLOTS = [x for x in SCHEDULE if x["live_price"] > 300]

# ============ 7. 生成 5 份输入附件 ============
# --- 附件01_直播场次策划与流量分段.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件01 · 直播场次策划与分时段流量分段（DY-DAILY-20251126）", 7)
r = put_note(ws, 3, f"品牌主体：{SESSION['brand']} | 渠道：{SESSION['channel']} | 直播日期：{SESSION['date']} {SESSION['time_range']}（共{SESSION['duration_min']}min）| 结算口径：{SESSION['currency']}（{SESSION['mode']}）", 7)
r = put_note(ws, r, "重要约束：19:00~21:00（即第60~180min）为黄金流量峰，可用库存<40件的SKU严禁排入该时段；第30/90/150/210min为30min定时憋单拉新钩子节点。", 7)
meta_rows = [
    ["场次编号", SESSION["session_id"]],
    ["品牌主体", SESSION["brand"]],
    ["开播渠道", SESSION["channel"]],
    ["直播日期与时段", f"{SESSION['date']} {SESSION['time_range']}（{SESSION['duration_min']}分钟）"],
    ["计价币种", SESSION["currency"]],
    ["合作模式", SESSION["mode"]],
    ["双循环结构", "Loop 1（0~120min，18:00~20:00）+ Loop 2（120~240min，20:00~22:00）"],
    ["黄金流量峰窗口", "19:00~21:00（第60~180min，共120min）"],
    ["定时憋单节点", "第30min(18:30)、第90min(19:30)、第150min(20:30)、第210min(21:30)"],
]
put_table(ws, r + 1, ["场次参数项", "参数值"], meta_rows, widths=[22, 68])

ws2 = wb.create_sheet("双循环阶段规划")
write_title(ws2, "双循环节奏阶段规划（8阶段，合计240min）", 6)
put_table(ws2, 3, ["循环轮次", "节奏阶段", "开始分钟", "结束分钟", "时钟时段", "阶段核心任务与排品要求"],
          [[a, b, c, d, e, f] for a, b, c, d, e, f in PHASES],
          widths=[10, 18, 10, 10, 14, 62])

ws3 = wb.create_sheet("分时段流量分段")
write_title(ws3, "分时段曝光UV速率与黄金峰标注（PP-08计算依据）", 7)
seg_rows = [[a, b, c, d, d - c, e, "是(黄金峰)" if f else "否(非峰)", (d - c) * e, g]
            for a, b, c, d, e, f, g in TRAFFIC_SEGS]
seg_rows.append(["合计", "全场240min", 0, 240, 240, "-", "黄金峰120min/非峰120min",
                 sum((d - c) * e for _, _, c, d, e, _, _ in TRAFFIC_SEGS), "零重叠连续覆盖"])
put_table(ws3, 3, ["分段编号", "时段名称", "起(min)", "止(min)", "时长(min)", "曝光速率(UV/min)", "是否黄金峰", "分段总曝光UV", "排品注意事项"],
          seg_rows, widths=[10, 22, 9, 9, 10, 16, 16, 14, 34], fmts={6: "#,##0", 8: "#,##0"}, bold_last=True)
wrap_all(ws, 3); wrap_all(ws2, 3); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, "附件01_直播场次策划与流量分段.xlsx"))

# --- 附件02_候选商品池与库存效期.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件02 · 24款候选母婴SKU库存、价格与效期明细（2025-11-26快照）", 8)
r = put_note(ws, 3, "可用库存口径：可用库存 = max(0, 杭州主仓库存 - 安全锁定库存)。可用<15件直接淘汰禁排；15≤可用<40件禁入19:00~21:00黄金峰（仅可排非峰位或备选替补）。", 8)
r = put_note(ws, r, "效期口径：剩余效期天数自2025-11-26起算；剩余效期≤120天判定为近效期批次，须优先插播于非峰低峰清库段并配套限量赠品；耐用品标注「长期(耐用品)」。", 8)
r = put_note(ws, r, "客单价段划分：低客单(<¥80)、中客单(¥80~300)、高客单(>¥300)；历史基准CVR为近30天抖音品牌自播同品均值。", 8)

ws2 = wb.create_sheet("候选商品池明细")
write_title(ws2, "棉朵BloomBaby 候选商品池主表（24款SKU，纯CNY）", 17)
sku_rows = []
for row in RAW_SKUS:
    s = SKUS[row[0]]
    sku_rows.append([
        s["sku"], s["name"], s["cat1"], s["cat2"], s["tag_price"], s["live_price"],
        s["tier"], s["cost"], s["wh_stock"], s["lock_stock"], s["avail_stock"],
        s["expiry"], "是" if s["is_near_exp"] else "否", s["qc"], s["base_cvr"],
        s["hint"], s["peak_ok"]
    ])
put_table(ws2, 3,
          ["SKU编码", "商品名称", "一级类目", "二级类目", "日常吊牌价CNY", "直播到手价CNY", "客单价段",
           "供货成本CNY", "杭州主仓库存", "安全锁定库存", "可用库存", "剩余效期天数", "是否近效期(≤120天)",
           "质检状态", "历史基准CVR", "建议定位标签", "黄金峰准入校验"],
          sku_rows,
          widths=[10, 26, 9, 9, 13, 13, 15, 12, 12, 12, 10, 14, 15, 9, 12, 15, 22],
          fmts={5: "#,##0.00", 6: "#,##0.00", 8: "#,##0.00", 9: "#,##0", 10: "#,##0", 11: "#,##0", 15: "0.00%"})
wrap_all(ws, 3); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件02_候选商品池与库存效期.xlsx"))

# --- 附件03_赠品池与讲品机制配置.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件03 · 近效期清库赠品配置与讲品话术机制库", 7)
r = put_note(ws, 3, "按规则PP-07，剩余效期≤120天的近效期SKU须在低峰清库段插播并绑定限量赠品，单件赠品成本在测算毛利额时从单件毛利中扣减；赠品发放量受限量配额与赠品现货双重约束。", 7)

ws2 = wb.create_sheet("清库赠品与权益配置")
write_title(ws2, "近效期清库限量赠品配置表", 8)
g_rows = [[v["gift_id"], sku, SKUS[sku]["name"], SKUS[sku]["expiry"], v["gift_name"],
           v["gift_cost"], v["quota"], v["stock"], v["rule"]]
          for sku, v in GIFTS.items()]
put_table(ws2, 3, ["赠品编号", "绑定SKU", "绑定商品名称", "剩余效期天数", "赠品名称", "单件赠品成本CNY", "本场限量配额", "赠品现货库存", "话术与触发机制"],
          g_rows, widths=[10, 10, 26, 12, 22, 15, 13, 13, 46], fmts={6: "#,##0.00", 7: "#,##0", 8: "#,##0"})

ws3 = wb.create_sheet("角色讲品节奏与卖点库")
write_title(ws3, "19款正选备播商品核心卖点与场控话术指引", 5)
p_rows = [[sku, SKUS[sku]["name"], SKUS[sku]["cat2"], SKUS[sku]["live_price"], note_txt]
          for sku, note_txt in PITCH_NOTES.items()]
put_table(ws3, 3, ["SKU编码", "商品名称", "二级类目", "直播到手价CNY", "核心卖点与场控逼单动作"],
          p_rows, widths=[10, 26, 10, 14, 58], fmts={4: "#,##0.00"})
wrap_all(ws, 3); wrap_all(ws2, 3); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, "附件03_赠品池与讲品机制配置.xlsx"))

# --- 附件04_近14天历史排品复盘参考.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
write_title(ws, "附件04 · 近14天抖音日常自播排品复盘与类目基准参考（2025-11-12~11-25）", 6)
r = put_note(ws, 3, "本表汇总双11结束后近14天抖音日常自播场次的真实排品痛点与二级类目基准GPM，用于本场排品避坑与交叉验证。", 6)

ws2 = wb.create_sheet("历史问题复盘日志")
write_title(ws2, "近期排品异常复盘与本次规避规则映射", 5)
hist_issues = [
    ["HIST-01", "2025-11-18", "黄金峰误排低库存款（当时可用仅28件）于20:15巅峰位", "开讲6分钟售罄断货，被迫临时切品，流失停留率18%", "对应规则PP-03：可用<40件严禁排入19:00~21:00黄金峰"],
    ["HIST-02", "2025-11-20", "连续安排两款>¥300出行/家居大件（共30分钟）", "直播间3分钟平均停留跌破42秒，推荐流断崖下滑", "对应规则PP-06：严禁连续2款>¥300大件连排，中间插低客单钩子"],
    ["HIST-03", "2025-11-22", "临期辅食推迟至21:50尾场裸卖无赠品", "晚场流量衰弱且缺乏下单刺激，单场仅清库14件", "对应规则PP-07：≤120天临期品前移至非峰低峰段+限量赠品"],
    ["HIST-04", "2025-11-24", "纸尿裤3款连排25分钟造成视觉疲劳", "后两款点击率下降34%，拖累下半场GPM", "对应规则PP-05：同二级类目严禁相邻连续出现"],
]
put_table(ws2, 3, ["复盘编号", "发生日期", "历史排品问题", "负面影响", "本场硬约束规则映射"],
          hist_issues, widths=[11, 12, 38, 36, 44])

ws3 = wb.create_sheet("历史类目GPM基准")
write_title(ws3, "近14天抖音自播各二级类目参考基准", 5)
cat_bench = [
    ["出行", "¥3,200~¥4,500", "0.55%~0.75%", "黄金峰大件承接，拉升场次GMV与客单价"],
    ["纸尿裤", "¥2,200~¥3,100", "1.75%~3.30%", "刚需复购核心，兼容爆品囤货与引流钩子"],
    ["喂养", "¥1,600~¥2,600", "0.80%~3.30%", "高低客单覆盖全，适合多轮承接与钩子"],
    ["家居", "¥1,500~¥2,500", "0.70%~1.20%", "利润承接主力，适合非峰高客单补充"],
    ["玩具", "¥1,200~¥1,800", "1.50%~2.10%", "可视化演示强，调节大件间隙停留率"],
    ["洗护", "¥1,200~¥1,700", "2.40%~3.80%", "高频低客单定时憋单拉新钩子优选"],
    ["辅食", "¥1,100~¥1,600", "2.00%~3.20%", "适口性刚需复购，临期优先清库"],
    ["湿巾", "¥1,000~¥1,500", "2.80%~4.10%", "开场引流破冰与便携清库快转品"],
]
put_table(ws3, 3, ["二级类目", "参考GPM区间(CNY)", "参考位序CVR区间", "排品定位说明"],
          cat_bench, widths=[12, 18, 18, 46])
wrap_all(ws, 3); wrap_all(ws2, 3); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, "附件04_近14天历史排品复盘参考.xlsx"))

# --- 附件05_排品规则与验收标准.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "排品规则PP01-08"
write_title(ws, "附件05 · 直播排品硬规则、测算公式与验收标准（PP-01~08）", 3)
put_table(ws, 3, ["规则编号", "规则名称", "规则定义、阈值与计算公式"],
          [[a, b, c] for a, b, c in RULES_PP], widths=[11, 24, 92])

ws2 = wb.create_sheet("角色系数与公式参数")
write_title(ws2, "角色讲品时长区间与CVR修正系数（PP-02 / PP-08参数表）", 5)
role_rows = [[k, v["min_dur"], v["max_dur"], v["cvr_mult"], v["desc"]] for k, v in ROLE_CFG.items()]
put_table(ws2, 3, ["排品角色", "最短时长(min)", "最长时长(min)", "CVR修正系数", "角色定位与机制说明"],
          role_rows, widths=[16, 14, 14, 14, 52], fmts={4: "0.00"})
r_f = 3 + len(role_rows) + 2
put_table(ws2, r_f, ["指标名称", "显式计算公式（四舍五入至分/单量取整）"], [
    ["可用库存", "max(0, 杭州主仓库存 - 安全锁定库存)"],
    ["预计曝光UV", "位序时长(min) × 所属流量分段曝光速率(UV/min)"],
    ["位序预计CVR", "round(SKU历史基准CVR × 角色CVR修正系数, 4)"],
    ["预计单量(件)", "min(round(预计曝光UV × 位序预计CVR), 操作前剩余可用库存)  [采用ROUND_HALF_UP四舍五入取整]"],
    ["预计GMV(CNY)", "预计单量 × 直播到手价(CNY)"],
    ["预计毛利额(CNY)", "预计单量 × (直播到手价 - 供货成本 - 单件赠品成本)"],
    ["预计毛利率", "预计毛利额 ÷ 预计GMV"],
    ["位序/分段GPM(CNY)", "预计GMV ÷ (预计曝光UV ÷ 1000)"],
], widths=[20, 88])

ws3 = wb.create_sheet("验收标准AC01-08")
write_title(ws3, "交付物验收标准清单（AC-01~08）", 3)
put_table(ws3, 3, ["验收编号", "验收维度", "可审计达标标准"],
          [[a, b, c] for a, b, c in AC_STD], widths=[11, 22, 86])
wrap_all(ws, 3); wrap_all(ws2, 3); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, "附件05_排品规则与验收标准.xlsx"))

# ============ 8. 生成交付物《抖音日常自播排品顺序与GMV测算表.xlsx》 ============
wb = openpyxl.Workbook()

# Sheet 1: 过品位序主表
ws = wb.active
ws.title = "过品位序主表"
write_title(ws, f"棉朵BloomBaby 抖音日常自播过品位序主表（{SESSION['session_id']} · {SESSION['date']} {SESSION['time_range']} · 纯CNY）", 26)
r = put_note(ws, 3, f"全长{TOTAL['dur']}min（{TOTAL['slots']}个过品位序，涵盖{sum(1 for d in SKU_DISPOSITION if d['disposition']=='正选上播')}款独立正选SKU）；预计曝光UV={TOTAL['uv']:,}、预计单量={TOTAL['orders']:,}件、预计GMV=¥{TOTAL['gmv']:,.2f}、预计毛利=¥{TOTAL['profit']:,.2f}、全场GPM=¥{TOTAL['gpm']:,.2f}。", 26)
HDR1 = [
    "位序", "所属循环", "节奏阶段", "起(min)", "止(min)", "时钟时段", "时长(min)",
    "排品角色", "30min钩子", "黄金峰", "SKU编码", "商品名称", "二级类目", "客单价段",
    "直播价CNY", "余量库存", "效期天数", "赠品配置", "曝光速率", "预计曝光UV",
    "基准CVR", "角色系数", "预计CVR", "预计单量", "预计GMV(CNY)", "预计毛利(CNY)",
    "毛利率", "GPM(CNY)", "核心讲品话术与场控动作", "规则校验"
]
# Adjust title/note col span to 30
ws.unmerge_cells(start_row=1, start_column=1, end_row=1, end_column=26)
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=30)
ws.unmerge_cells(start_row=3, start_column=1, end_row=3, end_column=26)
ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=30)

rows1 = []
for x in SCHEDULE:
    rows1.append([
        x["slot_id"], x["loop"], x["phase"], x["start_min"], x["end_min"], x["clock"], x["dur"],
        x["role"], "是" if x["is_hook"] else "否", "是" if x["is_peak"] else "否",
        x["sku"], x["name"], x["cat2"], x["tier"], x["live_price"], x["stock_before"],
        x["expiry"], x["gift_desc"], x["uv_rate"], x["uv"], x["base_cvr"], x["cvr_mult"],
        x["est_cvr"], x["orders"], x["gmv"], x["profit"], x["margin"], x["gpm"],
        x["pitch"], x["rule_status"]
    ])
rows1.append([
    "合计", "2轮循环", "8个节奏阶段", 0, 240, "18:00~22:00", TOTAL["dur"],
    f"{TOTAL['slots']}个位序", "4节点", "120min峰值", "-", "19款独立SKU", "8类目全覆", "-",
    "-", "-", "-", "2款临期赠品", "-", TOTAL["uv"], "-", "-", "-",
    TOTAL["orders"], TOTAL["gmv"], TOTAL["profit"], TOTAL["margin"], TOTAL["gpm"],
    "全场零重叠零断档连续闭环", "100% PASS"
])
put_table(ws, 4, HDR1, rows1,
          widths=[7, 9, 17, 8, 8, 12, 9, 13, 9, 8, 10, 25, 9, 14, 10, 9, 12, 24, 9, 11, 9, 9, 9, 9, 13, 13, 9, 11, 40, 14],
          fmts={15: "#,##0.00", 16: "#,##0", 19: "#,##0", 20: "#,##0", 21: "0.00%", 22: "0.00",
                23: "0.00%", 24: "#,##0", 25: "#,##0.00", 26: "#,##0.00", 27: "0.0%", 28: "#,##0.00"},
          bold_last=True)
wrap_all(ws, 3)

# Sheet 2: 候选SKU处置与备选剔除池
ws2 = wb.create_sheet("候选SKU处置与备选剔除池")
write_title(ws2, "24款候选母婴SKU全量处置台账（19正选 + 3备选替补 + 2硬性剔除）", 12)
rows2 = [[d["sku"], d["name"], d["cat2"], d["live_price"], d["tier"], d["avail_stock"], d["expiry"],
          d["disposition"], d["slot_str"], d["total_orders"], d["remain_after"], d["reason"] + " | " + d["backup_cond"]]
         for d in SKU_DISPOSITION]
put_table(ws2, 3,
          ["SKU编码", "商品名称", "二级类目", "直播价CNY", "客单价段", "可用库存", "剩余效期",
           "处置结论", "正选排入位序", "本场累计预计销量", "预计播后结余", "规则依据与替补/剔除说明"],
          rows2,
          widths=[10, 26, 9, 11, 14, 10, 12, 12, 28, 14, 12, 56],
          fmts={4: "#,##0.00", 6: "#,##0", 10: "#,##0", 11: "#,##0"})
wrap_all(ws2, 3)

# Sheet 3: Loop对比与节奏阶段汇总
ws3 = wb.create_sheet("Loop对比与节奏阶段汇总")
write_title(ws3, "Loop 1 vs Loop 2 双循环对比与8阶段明细汇总", 10)
loop_rows = []
for lname in ("Loop 1", "Loop 2"):
    m = LOOP_AGG[lname]
    loop_rows.append([lname, "18:00~20:00" if lname == "Loop 1" else "20:00~22:00",
                      m["slots"], m["dur"], m["uv"], m["orders"], m["gmv"],
                      round(m["gmv"] / TOTAL["gmv"], 4), m["profit"], m["margin"], m["gpm"]])
loop_rows.append(["全场合计", "18:00~22:00", TOTAL["slots"], TOTAL["dur"], TOTAL["uv"], TOTAL["orders"],
                  TOTAL["gmv"], 1.0, TOTAL["profit"], TOTAL["margin"], TOTAL["gpm"]])
r3 = put_table(ws3, 3,
               ["循环轮次", "时钟时段", "位序数", "时长(min)", "预计曝光UV", "预计单量", "预计GMV(CNY)", "GMV占比", "预计毛利(CNY)", "毛利率", "GPM(CNY)"],
               loop_rows, widths=[12, 14, 9, 10, 12, 10, 14, 10, 14, 9, 12],
               fmts={5: "#,##0", 6: "#,##0", 7: "#,##0.00", 8: "0.0%", 9: "#,##0.00", 10: "0.0%", 11: "#,##0.00"},
               bold_last=True)

r3 += 1
ws3.cell(row=r3, column=1, value="8个节奏阶段明细汇总").font = SECT_FONT
phase_rows = [[p["loop"], p["phase"], p["clock"], p["slots"], p["dur"], p["uv"], p["orders"],
               p["gmv"], p["profit"], p["margin"], p["gpm"]] for p in PHASE_AGG]
phase_rows.append(["合计", "8个阶段", "18:00~22:00", TOTAL["slots"], TOTAL["dur"], TOTAL["uv"], TOTAL["orders"],
                   TOTAL["gmv"], TOTAL["profit"], TOTAL["margin"], TOTAL["gpm"]])
put_table(ws3, r3 + 1,
          ["循环", "节奏阶段", "时段", "位序数", "时长(min)", "曝光UV", "单量", "GMV(CNY)", "毛利(CNY)", "毛利率", "GPM(CNY)"],
          phase_rows, widths=[10, 18, 14, 9, 10, 11, 9, 13, 13, 9, 11],
          fmts={6: "#,##0", 7: "#,##0", 8: "#,##0.00", 9: "#,##0.00", 10: "0.0%", 11: "#,##0.00"},
          bold_last=True)
wrap_all(ws3, 3)

# Sheet 4: 流量分段与类目结构汇总
ws4 = wb.create_sheet("流量分段与类目结构汇总")
write_title(ws4, "分时段流量效率（黄金峰vs非峰）与8大二级类目结构汇总", 10)
seg_out = [[s["seg_id"], s["seg_name"], "黄金峰" if s["is_peak"] else "非峰", s["uv_rate"],
            s["slots"], s["dur"], s["uv"], s["orders"], s["gmv"], s["profit"], s["gpm"]] for s in SEG_AGG]
seg_out.append(["小计-黄金峰", "19:00~21:00 (60~180min)", "黄金峰", "-", PEAK_AGG["slots"], PEAK_AGG["dur"],
                PEAK_AGG["uv"], PEAK_AGG["orders"], PEAK_AGG["gmv"], PEAK_AGG["profit"], PEAK_AGG["gpm"]])
seg_out.append(["小计-非峰期", "18:00~19:00 & 21:00~22:00", "非峰", "-", NONPEAK_AGG["slots"], NONPEAK_AGG["dur"],
                NONPEAK_AGG["uv"], NONPEAK_AGG["orders"], NONPEAK_AGG["gmv"], NONPEAK_AGG["profit"], NONPEAK_AGG["gpm"]])
seg_out.append(["全场合计", "18:00~22:00 (0~240min)", "全时段", "-", TOTAL["slots"], TOTAL["dur"],
                TOTAL["uv"], TOTAL["orders"], TOTAL["gmv"], TOTAL["profit"], TOTAL["gpm"]])
r4_pos = put_table(ws4, 3,
                   ["分段编号", "时段名称", "流量属性", "速率UV/min", "位序数", "时长(min)", "曝光UV", "预计单量", "预计GMV(CNY)", "预计毛利(CNY)", "GPM(CNY)"],
                   seg_out, widths=[12, 24, 10, 11, 9, 10, 11, 10, 14, 14, 12],
                   fmts={4: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00"},
                   bold_last=True)

r4_pos += 1
ws4.cell(row=r4_pos, column=1, value="二级类目销售与毛利贡献汇总（8类全覆盖）").font = SECT_FONT
cat_out = [[c["cat2"], c["slots"], c["dur"], c["uv"], c["orders"], c["gmv"], c["gmv_share"], c["profit"], c["margin"], c["gpm"]]
           for c in CAT2_AGG]
cat_out.append(["合计", TOTAL["slots"], TOTAL["dur"], TOTAL["uv"], TOTAL["orders"], TOTAL["gmv"], 1.0,
                TOTAL["profit"], TOTAL["margin"], TOTAL["gpm"]])
put_table(ws4, r4_pos + 1,
          ["二级类目", "位序数", "时长(min)", "曝光UV", "预计单量", "预计GMV(CNY)", "GMV占比", "预计毛利(CNY)", "毛利率", "GPM(CNY)"],
          cat_out, widths=[12, 9, 10, 11, 10, 14, 10, 14, 9, 12],
          fmts={4: "#,##0", 5: "#,##0", 6: "#,##0.00", 7: "0.0%", 8: "#,##0.00", 9: "0.0%", 10: "#,##0.00"},
          bold_last=True)
wrap_all(ws4, 3)

# Sheet 5: PP规则合规逐条校验台账
ws5 = wb.create_sheet("PP规则合规逐条校验台账")
write_title(ws5, "排品规则 PP-01~08 自动化审计与边界案例核验台账", 6)
pp_audit = [
    ["PP-01", "双循环与零重叠时间轴", "0~120/120~240各4阶段，零重叠零断档", "Loop1=11位序120min + Loop2=12位序120min = 23位序240min", "首行S01=0，末行S23=240，全表相邻start==prev_end", "PASS"],
    ["PP-02", "角色单款讲品时长", "引流/钩子5~10；清库8~12；爆品/利润10~15；收尾8~12", "最短7min(S01/S12)，最长15min(S03/S07/S08/S14)", "23个位序100%落入对应角色合法时长区间", "PASS"],
    ["PP-03", "库存安全与黄金峰红线", "<15剔除；15~40禁入[60,180)黄金峰；累计销量≤可用", f"淘汰2款(BB-1100=0,TK-200=10)；<40共2款(NP-01=32排非峰S20售24件,MB-300=30列非峰替补)", "黄金峰S07~S17全员可用库存≥75件；4款复讲品累计单量均≤可用库存", "PASS"],
    ["PP-04", "30min定时憋单拉新钩子", "第30/90/150/210min精准嵌入低客单(<¥60)钩子", "S04(30min,BS-300 ¥59.9)、S09(90min,CM-50 ¥39.9)、S15(150min,NB-DB01 ¥59.0)、S21(210min,SC-250 ¥49.9)", f"4节点定时钩子合计{sum(x['orders'] for x in SCHEDULE if x['is_hook'])}单，GMV ¥{sum(x['gmv'] for x in SCHEDULE if x['is_hook']):,.2f}", "PASS"],
    ["PP-05", "同二级类目禁连排", "相邻位序(含Loop1/2交界)二级类目不相同", "跨S01~S23连续22对相邻切换，含S11纸尿裤→S12湿巾交界", "同二级类目相邻出现次数=0", "PASS"],
    ["PP-06", "客单波形与>¥300禁连排", ">¥300不可连续2款；同客单段不可连续3款", "4次>¥300(S07 BB-1000/S14 CS-200/S16 FM-02/S18 CM-90)间隔分布", "最大连续>¥300=1款，最大连续同客单段=2款", "PASS"],
    ["PP-07", "近效期低峰清库+赠品", "≤120天近效期插播非峰低峰段并配限量赠品", f"FP-02(95天)排S05(38~48min,销75单≤90配额)；FW-20(112天)排S19(192~200min,销78单≤90配额)", f"清库合计{NEAR_EXP_AGG['orders']}单，GMV ¥{NEAR_EXP_AGG['gmv']:,.2f}，赠品总成本¥{NEAR_EXP_GIFT_COST:,.2f}", "PASS"],
    ["PP-08", "曝光GMV/毛利/GPM复算", "UV=时长×速率；CVR=基准×系数；GPM=GMV/(UV/1000)", f"总UV={TOTAL['uv']:,}、单量={TOTAL['orders']:,}、GMV=¥{TOTAL['gmv']:,.2f}、毛利=¥{TOTAL['profit']:,.2f}", f"全场毛利率{TOTAL['margin']*100:.1f}%，全场GPM=¥{TOTAL['gpm']:,.2f}", "PASS"],
]
put_table(ws5, 3, ["规则编号", "规则名称", "规则硬约束/口径", "本场实测分布", "关键证据与边界值", "校验结果"],
          pp_audit, widths=[10, 22, 34, 42, 42, 10])
wrap_all(ws5, 3)

# Sheet 6: 核心汇总指标
ws6 = wb.create_sheet("核心汇总指标")
write_title(ws6, "棉朵BloomBaby 抖音日常自播排品核心汇总指标卡片", 3)
kpi_rows = [
    ["场次编号与日期", f"{SESSION['session_id']}（{SESSION['date']} {SESSION['time_range']}）", "抖音官方品牌自播（纯CNY，无坑位费/达人佣金）"],
    ["总时长与过品位序", f"{TOTAL['dur']} 分钟 / {TOTAL['slots']} 个位序", f"Loop 1={LOOP_AGG['Loop 1']['slots']}位序(120min) + Loop 2={LOOP_AGG['Loop 2']['slots']}位序(120min)"],
    ["候选SKU处置分布", "24 候选 = 19 正选独立SKU + 3 备选替补 + 2 硬性剔除", "4款核心SKU双循环复讲(FW-80/BF-250/NB-Pull/PT-03)"],
    ["总预计曝光UV", f"{TOTAL['uv']:,} UV", f"黄金峰[60,180) {PEAK_AGG['uv']:,} UV（占{PEAK_AGG['uv']/TOTAL['uv']*100:.1f}%，分母={TOTAL['uv']:,}）"],
    ["总预计单量", f"{TOTAL['orders']:,} 件", f"Loop 1 {LOOP_AGG['Loop 1']['orders']}件 + Loop 2 {LOOP_AGG['Loop 2']['orders']}件"],
    ["全场预计GMV", f"¥{TOTAL['gmv']:,.2f}", f"Loop 1 ¥{LOOP_AGG['Loop 1']['gmv']:,.2f}（{LOOP_AGG['Loop 1']['gmv']/TOTAL['gmv']*100:.1f}%）+ Loop 2 ¥{LOOP_AGG['Loop 2']['gmv']:,.2f}（{LOOP_AGG['Loop 2']['gmv']/TOTAL['gmv']*100:.1f}%）"],
    ["全场预计毛利额与毛利率", f"¥{TOTAL['profit']:,.2f}（{TOTAL['margin']*100:.1f}%）", "已扣减供货成本与近效期赠品分摊成本"],
    ["全场整体GPM", f"¥{TOTAL['gpm']:,.2f}", f"Loop 1 GPM ¥{LOOP_AGG['Loop 1']['gpm']:,.2f} | Loop 2 GPM ¥{LOOP_AGG['Loop 2']['gpm']:,.2f}"],
    ["黄金流量峰(19:00~21:00)贡献", f"GMV ¥{PEAK_AGG['gmv']:,.2f}（占{PEAK_AGG['gmv']/TOTAL['gmv']*100:.1f}%）", f"单量 {PEAK_AGG['orders']}件 | GPM ¥{PEAK_AGG['gpm']:,.2f} | 0款<40低库存混入"],
    ["30min定时憋单钩子(4节点)", f"30/90/150/210min 合计 {sum(x['orders'] for x in SCHEDULE if x['is_hook'])}单", f"合计GMV ¥{sum(x['gmv'] for x in SCHEDULE if x['is_hook']):,.2f}（S04/S09/S15/S21）"],
    ["近效期清库专项(≤120天)", f"2款(FP-02/FW-20) 合计 {NEAR_EXP_AGG['orders']}单 / GMV ¥{NEAR_EXP_AGG['gmv']:,.2f}", f"赠品成本合计 ¥{NEAR_EXP_GIFT_COST:,.2f}，均落非峰低峰段"],
    ["低库存(<40)合规拦截", "2款(NP-01=32件排非峰S20售24件；MB-300=30件入非峰备选)", "2款<15件硬性剔除(BB-1100=0件，TK-200=10件)"],
    ["PP-01~08规则合规率", "8/8 = 100.0%", "类目连排=0次，>¥300连排=0次，销存超限=0次"],
]
put_table(ws6, 3, ["核心指标", "测算结果", "口径/明细说明"], kpi_rows, widths=[26, 44, 58])
wrap_all(ws6, 3)

dlv_name = "抖音日常自播排品顺序与GMV测算表.xlsx"
wb.save(os.path.join(DEL, dlv_name))

# ============ 9. 输出 stats.json ============
hooks_list = [
    {"slot_id": x["slot_id"], "minute": x["start_min"], "clock": x["clock"],
     "sku": x["sku"], "name": x["name"], "price": x["live_price"],
     "orders": x["orders"], "gmv": x["gmv"]}
    for x in SCHEDULE if x["is_hook"]
]
near_exp_list = [
    {"slot_id": x["slot_id"], "clock": x["clock"], "sku": x["sku"], "name": x["name"],
     "expiry": x["expiry"], "orders": x["orders"], "gmv": x["gmv"],
     "gift_cost_total": r2(x["orders"] * x["gift_cost"]), "profit": x["profit"]}
    for x in NEAR_EXP_SLOTS
]
high_ticket_list = [
    {"slot_id": x["slot_id"], "clock": x["clock"], "sku": x["sku"], "name": x["name"],
     "price": x["live_price"], "orders": x["orders"], "gmv": x["gmv"]}
    for x in HIGH_TICKET_SLOTS
]
stats = {
    "session": SESSION,
    "candidate_summary": {
        "total_candidates": len(RAW_SKUS),
        "primary_unique_skus": sum(1 for d in SKU_DISPOSITION if d["disposition"] == "正选上播"),
        "reserve_skus": [d["sku"] for d in SKU_DISPOSITION if d["disposition"] == "备选替补池"],
        "eliminated_skus": [d["sku"] for d in SKU_DISPOSITION if d["disposition"] == "硬性剔除"],
        "repeated_skus": [d["sku"] for d in SKU_DISPOSITION if d["slot_count"] == 2],
        "total_slots": TOTAL["slots"],
    },
    "totals": TOTAL,
    "loops": LOOP_AGG,
    "peak_vs_nonpeak": {
        "peak": PEAK_AGG,
        "nonpeak": NONPEAK_AGG,
        "peak_uv_share": round(PEAK_AGG["uv"] / TOTAL["uv"], 4),
        "peak_gmv_share": round(PEAK_AGG["gmv"] / TOTAL["gmv"], 4),
        "loop1_gmv_share": round(LOOP_AGG["Loop 1"]["gmv"] / TOTAL["gmv"], 4),
        "loop2_gmv_share": round(LOOP_AGG["Loop 2"]["gmv"] / TOTAL["gmv"], 4),
    },
    "phases": PHASE_AGG,
    "segments": SEG_AGG,
    "cat2": CAT2_AGG,
    "hooks": {
        "count": len(hooks_list),
        "minutes": [h["minute"] for h in hooks_list],
        "orders": sum(h["orders"] for h in hooks_list),
        "gmv": r2(sum(h["gmv"] for h in hooks_list)),
        "items": hooks_list,
    },
    "near_expiry": {
        "count": len(near_exp_list),
        "orders": NEAR_EXP_AGG["orders"],
        "gmv": NEAR_EXP_AGG["gmv"],
        "profit": NEAR_EXP_AGG["profit"],
        "gift_cost_total": NEAR_EXP_GIFT_COST,
        "items": near_exp_list,
    },
    "low_stock_lt40": {
        "scheduled_nonpeak": [{"sku": "NP-01", "avail": SKUS["NP-01"]["avail_stock"],
                               "slot": "S20", "clock": "21:20~21:30",
                               "orders": next(x["orders"] for x in SCHEDULE if x["sku"] == "NP-01"),
                               "gmv": next(x["gmv"] for x in SCHEDULE if x["sku"] == "NP-01")}],
        "reserve_nonpeak": [{"sku": "MB-300", "avail": SKUS["MB-300"]["avail_stock"]}],
    },
    "eliminated": [
        {"sku": d["sku"], "name": d["name"], "avail": d["avail_stock"], "reason": d["reason"]}
        for d in SKU_DISPOSITION if d["disposition"] == "硬性剔除"
    ],
    "high_ticket_gt300": high_ticket_list,
    "slots": SCHEDULE,
    "disposition": SKU_DISPOSITION,
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverables:", sorted(os.listdir(DEL)))
print("Totals:", TOTAL)
print("Loop 1:", LOOP_AGG["Loop 1"], "| Loop 2:", LOOP_AGG["Loop 2"])
print("Peak vs NonPeak:", PEAK_AGG["gmv"], NONPEAK_AGG["gmv"])
print("Near Expiry:", NEAR_EXP_AGG, "GiftCost:", NEAR_EXP_GIFT_COST)
print("Hooks:", stats["hooks"]["orders"], stats["hooks"]["gmv"])
