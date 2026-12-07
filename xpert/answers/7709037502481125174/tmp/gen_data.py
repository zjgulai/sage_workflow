#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037502481125174 本地补贴与活动工作流 > 设计本地补贴规则（P1，meta_hit=true）
场景：2026 国内“育儿国补 + 同城消费券”联合活动（纯 CNY 人民币口径）
覆盖渠道（6）：SH-S01 上海静安直营旗舰店、CD-S01 成都春熙直营旗舰店、TM-FLG 天猫官方旗舰店、
              JD-ALL 京东自营与POP、WX-MINI 微信小程序私域、O2O-INST O2O即时零售
核心亮点：
  1. 纯 CNY 人民币口径（预算总盘 ¥1,200,000.00 品牌实付），零外币汇率；
  2. 28 个国内全渠道候选 SKU（12 A级核心主推 / 9 B级常规与新品观察 / 7 C级禁补），覆盖效期拦截、退货降级、大件8%、单件¥120封顶、二类医疗0%外券限渠、2026春季新品豁免；
  3. 阶梯满减（满299减30 / 满599减70 / 满999减130）防拆单 + 育儿国补(15%)与同城消费券(10%)严格互斥 + 68%全国控价地板防套利压降；
  4. 6 渠道预算两轮迭代截断分配（TM-FLG 一轮触顶 ¥360,000 占30.00%>28% 触发 L4 财务BP+总裁办联合会签；JD-ALL 二轮触顶 ¥330,000 占27.50%）。
产出：attachments/ 5份xlsx + deliverables/ 1份多Sheet含真实Excel公式xlsx + tmp/stats.json
"""
import json
import os
import sys
from collections import Counter
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, style_header, wrap_all, write_title

TID = "7709037502481125174"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-20"
ACT_PERIOD = "2026-04-01 ~ 2026-04-30"
HIST_PERIOD = "CN-SUB-2026-01（2026年1月国内年货节补贴复盘）"

# 核心数值常量（均同步写入附件工作簿，禁止隐藏参数）
BUDGET_TOTAL = Decimal("1200000.00")
CHAN_FEE_RATE = Decimal("0.12")         # 国内全渠道统一扣点与支付基础费率 12.0%
MIN_MARGIN_RATE = Decimal("0.32")       # CN-LB-04 贡献毛利率准入门槛 32.0%
A_TIER_MARGIN = Decimal("0.42")         # CN-LB-10 A级毛利率门槛 42.0%
RETENTION_FLOOR_RATE = Decimal("0.18")  # CN-LB-05 补贴后净贡献保留底线 18.0%
BULKY_WEIGHT_KG = Decimal("3.0")        # 大件重量判定门槛 3.0 kg
BULKY_CAP_RATE = Decimal("0.08")        # CN-F-05 大件单件补贴不超零售价 8.0%
SKU_ABS_CAP = Decimal("120.00")         # CN-F-03 单件品牌补贴绝对上限 ¥120.00
ORDER_ABS_CAP = Decimal("150.00")       # CN-F-04 单笔订单品牌补贴上限 ¥150.00
PRICE_FLOOR_RATE = Decimal("0.68")      # CN-F-06 双券叠加后最低到手价控价地板 68.0%
AGE_180_MAX_RATIO = Decimal("0.15")     # CN-F-08 库龄>180天占比上限 < 15.0%
MIN_SHELF_MONTHS = 6                    # CN-F-09 效期敏感品剩余保质期 >= 6个月
MIN_STOCK_WEEKS = Decimal("2.5")        # CN-LB-08 可售库存覆盖周数 >= 2.5周
MIN_HIST_ROI = Decimal("1.20")          # CN-LB-09 上期补贴ROI准入门槛 >= 1.20
A_TIER_ROI = Decimal("1.80")            # CN-LB-10 A级上期ROI门槛 >= 1.80
MAX_HIST_RET = Decimal("0.08")          # CN-LB-09 上期退货率熔断门槛 <= 8.0%
A_TIER_MAX_RET = Decimal("0.06")        # CN-LB-10 A级退货率上限 <= 6.0%
A_EXEC_RATIO = Decimal("0.80")          # A级品牌补贴执行系数 80%
B_EXEC_RATIO = Decimal("0.50")          # B级品牌补贴执行系数 50%
L4_SIGN_SHARE = Decimal("0.28")         # CN-LB-12 单渠道预算占比 > 28.0% 触发 L4 财务BP+总裁办联合会签
ORDER_SHARE_WARN = Decimal("0.40")      # CN-F-10 补贴订单占比 > 40.0% 触发异常套利复核

SECT_FONT = Font(bold=True, size=11, color="1F4E79")
NOTE_FONT = Font(italic=True, size=10, color="595959")
BOLD_FONT = Font(bold=True)
SUBTOTAL_FILL = PatternFill("solid", fgColor="EDF2F8")
THIN_SIDE = Side(style="thin", color="D9D9D9")
GRID_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d2_down(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_DOWN)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def f4(val):
    return float(d4(val))


def put_note(ws, row, text, ncol=10):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def put_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False):
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.border = GRID_BORDER
    style_header(ws, start_row, len(headers))
    for r_off, row_vals in enumerate(rows, 1):
        rr = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws.cell(row=rr, column=c_idx, value=val)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = GRID_BORDER
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            if is_last:
                cell.font = BOLD_FONT
                cell.fill = SUBTOTAL_FILL
    if widths:
        autowidth(ws, widths)
    return start_row + len(rows)


# ============ 1. 六大国内渠道政策原始数据（附件01 & 附件03/04 基础输入） ============
# (ch_id, 渠道名称, 渠道分类, 覆盖范围与模式, 补贴形式, 允许育儿国补, 国补比例, 允许同城消费券,
#  消费券政府/平台分担, 平台额外分担率, 阶梯满减适用, 报名与风控门槛, 核销账期,
#  上期品牌实付CNY, 预算上限Cap_CNY, 上期补贴订单数, 上期总订单数, 上期平均核销率)
CHANNELS_RAW = [
    ("CH-01", "SH-S01 上海静安直营旗舰店", "线下直营旗舰",
     "上海静安实体旗舰店+门店企微导购核销", "门店POS直减+同城消费券+国补备案核销",
     "是", 0.15, "是(互斥)", 0.10, 0.00, "适用(T1/T2/T3，与消费券二选一)",
     "LBS上海定位+会员实名小票+单品限购2件", "T+3（门店日清月结）",
     104000.00, 180000.00, 2180, 6200, 0.91),
    ("CH-02", "CD-S01 成都春熙直营旗舰店", "线下直营旗舰",
     "成都春熙路旗舰店+川渝同城会员专场", "门店POS直减+天府消费券+国补备案核销",
     "是", 0.15, "是(互斥)", 0.10, 0.00, "适用(T1/T2/T3，与消费券二选一)",
     "LBS成都定位+导购现场拆封核销/防黄牛登记", "T+3（门店日清月结）",
     72000.00, 130000.00, 1540, 4450, 0.89),
    ("CH-03", "TM-FLG 天猫官方旗舰店", "综合平台电商",
     "棉朵天猫官方旗舰店全量国内货盘", "商品立减+官方百亿/育儿国补立减+阶梯满减",
     "是", 0.15, "否(线上不适用同城券)", 0.00, 0.25, "适用(T1/T2/T3，不可叠店铺大额券)",
     "全店DSR>=4.8；近15天最低成交价校验", "T+10（确认收货后结算）",
     272000.00, 360000.00, 6420, 17800, 0.84),
    ("CH-04", "JD-ALL 京东自营与POP", "综合平台电商",
     "京东母婴自营(进货价补差)+京东官方POP店(券包)", "京东育儿国补直降+Plus/自营阶梯满减+POP品牌券",
     "是", 0.15, "部分(仅限同城小时购标签)", 0.10, 0.20, "适用(T1/T2/T3，自营与POP共享限额)",
     "入仓现货率>=95%；国补SN/批次唯一码回传", "T+15（自营账期对账/POP T+10）",
     208000.00, 330000.00, 4910, 13650, 0.86),
    ("CH-05", "WX-MINI 微信小程序私域", "品牌私域电商",
     "棉朵官方小程序商城+会员积分/孕妈社群", "会员阶梯满减+新人/复购定向单品券（无国补/同城券）",
     "否", 0.00, "否", 0.00, 0.00, "适用(T1/T2/T3，会员储值不可二次叠券)",
     "实名手机号+宝宝月龄档案校验；限单ID全期1次/档", "T+3（微信支付直连）",
     80000.00, 150000.00, 1890, 5100, 0.88),
    ("CH-06", "O2O-INST O2O即时零售", "同城即时零售",
     "美团闪购/京东到家（依托SH-S01/CD-S01及同城前置仓）", "同城消费券(10%)+小时达满减（无国补）",
     "否", 0.00, "是(互斥)", 0.10, 0.15, "适用(T1/T2，与同城消费券互斥)",
     "3~5公里LBS配送围栏+骑手签收拍照留痕", "T+7（平台同城对账）",
     64000.00, 120000.00, 1460, 4150, 0.87),
]

# 阶梯满减与防套利互斥矩阵（附件01 Sheet2 源数据）
TIERS_RAW = [
    ("T1", "基础满减档", 299.00, 30.00, 0.1003, "全品类准入SKU（含消耗品/洗护/喂养常规品）", "同账号全期限领1张；不可与同城消费券/育儿国补/店铺券叠加"),
    ("T2", "进阶满减档", 599.00, 70.00, 0.1169, "家庭囤货组合（喂养+家居+洗护跨品类）", "同账号全期限领1张；同品单笔限购2件，拆单退货按比例全额扣回"),
    ("T3", "大额焕新档", 999.00, 130.00, 0.1301, "高客单耐用品/组合装（非国补白名单组合）", "同账号全期限领1张；叠后到手价必须>=零售价68.0%控价地板"),
]

MUTEX_MATRIX_RAW = [
    ("MX-01", "育儿国补(15%) + 品牌单品立减", "允许叠加（白名单专属）",
     "国补备案白名单SKU（CS-200/MB-300/CM-90/FM-02/PT-03等）",
     "先扣品牌单品直降，再按折后成交价享受15%国补；受68%控价地板封顶约束"),
    ("MX-02", "同城消费券(10%) + 品牌单品立减", "允许叠加（非国补常规品）",
     "SH-S01/CD-S01/O2O-INST 适用非国补SKU",
     "先扣品牌单品直降，再按折后价抵扣10%同城消费券；受68%控价地板封顶约束"),
    ("MX-03", "育儿国补(15%) + 同城消费券(10%)", "严格互斥（系统阻断）",
     "全部渠道及全部SKU",
     "防双重政府财政套利红线：同一订单及同一身份证限选其一，禁止二次叠加"),
    ("MX-04", "品牌阶梯满减(T1~T3) + 育儿国补/同城消费券", "严格互斥（仅单品直降通路）",
     "全部渠道",
     "防止多级满减与外部政府券形成折上折破价，系统自动择优锁单（二选一）"),
    ("MX-05", "品牌单品立减/阶梯满减 + 店铺大额券/会员折上折", "严格互斥（防拆单套利）",
     "全部渠道（含WX-MINI私域）",
     "单笔订单仅允许存在1项品牌主促销动作，禁止跨店/会员券与活动券并发"),
    ("MX-06", "二类医疗器械特护SKU(TP-02) + 任何外部券", "严格禁止叠券（仅直营/自营直降）",
     "仅限SH-S01/CD-S01/TM-FLG/JD-ALL自营",
     "医疗器械价格合规与渠道防窜货要求，外部叠加率=0%，POP/O2O/私域禁止报名"),
]


# ============ 2. 28个国内候选 SKU 原始业务数据（附件02 & 附件03 基础输入） ============
# 字段定义:
# (sku, 品名, 一级类目, 二级类目, 生命周期, 库龄风险, 零售价CNY, 采购成本CNY, 履约费CNY, 重量kg,
#  国补白名单, 外部券适用类型, 外部叠加率, 限售渠道备注,
#  可用库存_杭州仓, 可用库存_SH_S01, 可用库存_CD_S01, 可用库存_RDC仓, 周均销量, 库龄超180天占比,
#  效期敏感, 剩余效期月数,
#  上期状态, 上期订单数, 上期实付补贴CNY, 上期补贴ROI, 上期退货率)
SKUS_RAW = [
    # --- 12 个 A 级核心主推（毛利率>=42%, ROI>=1.80, 退货<=6.0%, 库存>=2.5周, 效期>=6月, 库龄<15%）---
    ("NB-DB01", "纸尿裤日用NB", "消耗品", "纸尿裤", "成熟期", "低", 69.00, 26.00, 4.50, 0.90,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     1600, 320, 280, 1400, 720, 0.03, "是", 20, "已参补", 1850, 14800.00, 2.35, 0.025),
    ("NB-DB02", "纸尿裤夜用NB+", "消耗品", "纸尿裤", "成熟期", "低", 85.00, 32.00, 5.00, 1.00,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     1400, 280, 240, 1280, 640, 0.04, "是", 22, "已参补", 1620, 15200.00, 2.28, 0.028),
    ("NB-Pull", "拉拉裤NB", "消耗品", "纸尿裤", "成熟期", "低", 89.00, 33.50, 5.20, 1.00,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     1350, 260, 220, 1170, 580, 0.04, "是", 19, "已参补", 1490, 14900.00, 2.20, 0.030),
    ("FW-80", "婴儿湿巾80抽(3包组)", "消耗品", "湿巾", "成熟期", "低", 35.00, 9.80, 3.00, 0.95,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     2800, 620, 540, 2440, 1150, 0.02, "是", 16, "已参补", 2680, 12500.00, 2.55, 0.018),
    ("BF-150", "防胀气玻璃奶瓶150ml", "喂养", "奶瓶", "成长期", "低", 65.00, 22.00, 4.20, 0.25,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     1100, 240, 210, 950, 480, 0.03, "否", 99, "已参补", 1120, 11800.00, 2.40, 0.032),
    ("BF-250", "防胀气玻璃奶瓶250ml", "喂养", "奶瓶", "成长期", "低", 72.00, 24.50, 4.50, 0.30,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     980, 210, 180, 870, 420, 0.03, "否", 99, "已参补", 1040, 11500.00, 2.32, 0.035),
    ("SC-250", "重力球吸管杯250ml", "喂养", "学饮杯", "成长期", "低", 89.00, 30.00, 5.00, 0.30,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     860, 180, 160, 760, 360, 0.05, "否", 99, "已参补", 920, 12100.00, 2.15, 0.038),
    ("PT-03", "恒温调奶水壶1.5L", "喂养", "喂养电器", "成熟期", "低", 239.00, 86.00, 11.00, 1.10,
     "是", "育儿国补15%", 0.15, "SH/CD/TM/JD(国补)+私域O2O直降",
     520, 110, 95, 475, 210, 0.04, "否", 99, "已参补", 680, 24500.00, 2.10, 0.042),
    ("MP-60", "防水透气隔尿床笠60×80", "家居", "床品", "成熟期", "低", 79.00, 27.00, 4.50, 0.50,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     950, 190, 170, 810, 390, 0.04, "否", 99, "已参补", 880, 10200.00, 2.05, 0.036),
    ("BS-300", "二类婴儿洗发沐浴300ml", "洗护", "洗护", "成熟期", "低", 65.00, 19.50, 4.00, 0.40,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     1450, 310, 270, 1250, 550, 0.03, "是", 18, "已参补", 1360, 13400.00, 2.48, 0.022),
    ("CM-50", "氧化锌婴儿护臀膏50ml", "洗护", "护肤", "成熟期", "低", 59.00, 16.50, 3.50, 0.15,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     1600, 350, 310, 1340, 620, 0.02, "是", 20, "已参补", 1520, 12900.00, 2.60, 0.019),
    ("TK-100", "榉木早教积木100pcs", "玩具", "益智玩具", "成熟期", "低", 179.00, 68.00, 8.50, 0.80,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     460, 95, 85, 410, 190, 0.06, "否", 99, "已参补", 540, 14200.00, 1.92, 0.045),

    # --- 9 个 B 级常规与新品观察池（全部通过4大准入门槛，但未达A级条件）---
    ("CS-200", "提篮式儿童安全座椅", "出行", "安全座椅", "成长期", "低", 999.00, 415.00, 48.00, 5.20,
     "是", "育儿国补15%", 0.15, "SH/CD/TM/JD(国补)+私域直降(大件限O2O)",
     190, 28, 22, 160, 95, 0.06, "否", 99, "已参补", 310, 42000.00, 1.65, 0.048),
    ("MB-300", "新生儿安全提篮", "出行", "提篮", "成长期", "中", 849.00, 360.00, 42.00, 3.80,
     "是", "育儿国补15%", 0.15, "SH/CD/TM/JD(国补)+私域直降(大件限O2O)",
     145, 22, 18, 125, 100, 0.09, "否", 99, "已参补", 260, 34000.00, 1.20, 0.055),
    ("CM-90", "护脊婴儿床垫90×190", "家居", "床垫", "成长期", "中", 699.00, 322.00, 38.00, 7.50,
     "是", "育儿国补15%", 0.15, "SH/CD/TM/JD(国补)+私域直降(大件限O2O)",
     160, 24, 20, 146, 88, 0.08, "否", 99, "已参补", 240, 29500.00, 1.52, 0.052),
    ("FM-02", "智能辅食料理机Pro", "喂养", "辅食电器", "成长期", "中", 629.00, 268.00, 34.00, 1.40,
     "是", "育儿国补15%", 0.15, "SH/CD/TM/JD(国补)+私域O2O直降",
     290, 55, 45, 250, 140, 0.07, "否", 99, "已参补", 410, 36800.00, 1.72, 0.050),
    ("BS-4P", "有机棉婴儿床品4件套", "家居", "床品", "成熟期", "低", 279.00, 106.00, 12.00, 1.10,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     410, 80, 70, 340, 180, 0.05, "否", 99, "已参补", 490, 22400.00, 1.58, 0.044),
    ("HT-01", "透气腰凳婴儿背带", "出行", "背带", "成熟期", "低", 249.00, 96.00, 10.50, 0.90,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     390, 75, 65, 310, 175, 0.05, "否", 99, "已参补", 460, 19800.00, 1.62, 0.046),
    ("SW-60", "婴儿感统训练球60cm", "玩具", "感统玩具", "成熟期", "中", 139.00, 48.00, 7.00, 0.60,
     "否", "同城消费券10%", 0.10, "全渠道6市场",
     480, 90, 80, 400, 210, 0.07, "否", 99, "已参补", 520, 16500.00, 1.88, 0.068),  # 退货率6.8%>6.0%停在B级!
    ("TP-02", "红外线婴儿额温枪(二类)", "健康", "监测", "成熟期", "低", 199.00, 76.00, 8.50, 0.30,
     "否", "控价特护0%(二类医疗)", 0.00, "仅限SH-S01/CD-S01直营店与TM/JD自营，禁叠外券",
     340, 85, 75, 300, 160, 0.04, "否", 99, "已参补", 390, 17200.00, 1.48, 0.039),
    ("OC-01", "有机棉A类恒温分腿睡袋", "家居", "睡袋", "2026春季新品", "低", 229.00, 82.00, 9.50, 0.55,
     "否", "同城消费券10%", 0.10, "全渠道6市场（新品观察限额管控）",
     420, 90, 80, 350, 150, 0.00, "否", 99, "2026春季新品", 0, 0.00, 0.00, 0.000),  # 2026新品豁免上期ROI!

    # --- 7 个 C 级禁止补贴池（覆盖毛利/库龄/季节/效期/库存/ROI/高退货拦截边界）---
    ("BB-1000", "轻便折叠婴儿车", "出行", "婴儿车", "成长期", "低", 1399.00, 745.00, 56.00, 9.80,
     "是", "育儿国补15%", 0.15, "不予品牌补贴（可仅保留原价国补展示）",
     110, 18, 14, 78, 120, 0.06, "否", 99, "已参补", 340, 68000.00, 1.25, 0.056),  # 毛利30.7%<32% + 库存1.83周<2.5周
    ("BB-1100", "双人折叠婴儿车", "出行", "婴儿车", "成长期", "低", 1999.00, 1085.00, 84.00, 12.50,
     "是", "育儿国补15%", 0.15, "不予品牌补贴",
     140, 20, 16, 114, 72, 0.08, "否", 99, "已参补", 180, 82000.00, 0.95, 0.064),   # 毛利29.5%<32% + ROI 0.95<1.20
    ("SW-01", "冬季加厚防惊跳睡袋", "家居", "睡袋", "季节性", "高", 199.00, 72.00, 8.00, 0.50,
     "否", "同城消费券10%", 0.10, "不予品牌补贴（转清仓折价通道）",
     320, 35, 30, 215, 110, 0.22, "否", 99, "已参补", 290, 26500.00, 1.05, 0.088),  # 季节尾货+库龄22%+ROI 1.05+退货8.8%>8%
    ("BB-Rain", "婴儿车专用防雨罩", "配件", "雨具", "季节性", "高", 99.00, 34.00, 5.00, 0.40,
     "否", "同城消费券10%", 0.10, "不予品牌补贴",
     260, 40, 35, 195, 95, 0.19, "否", 99, "已参补", 220, 11200.00, 1.10, 0.062),   # 季节尾货+库龄19%+ROI 1.10<1.20
    ("CM-Winter", "加厚夹棉连体睡衣NB", "服饰", "服饰", "季节性", "高", 159.00, 56.00, 7.00, 0.40,
     "否", "同城消费券10%", 0.10, "不予品牌补贴",
     280, 45, 40, 205, 105, 0.185, "否", 99, "已参补", 260, 18400.00, 1.38, 0.058), # 季节尾货+库龄18.5%>=15%
    ("TK-Xmas", "圣诞限定积木礼盒", "玩具", "益智玩具", "季节性", "高", 249.00, 92.00, 10.00, 0.90,
     "否", "同城消费券10%", 0.10, "不予品牌补贴",
     0, 0, 0, 0, 80, 0.28, "否", 99, "已参补", 190, 24800.00, 0.85, 0.072),        # 季节尾货+库龄28%+库存0+ROI 0.85
    ("BS-200", "敏感肌洋甘菊润肤乳200ml", "洗护", "护肤", "成熟期", "低", 79.00, 23.00, 4.50, 0.30,
     "否", "同城消费券10%", 0.10, "不予品牌补贴（效期预警临期清出）",
     620, 140, 110, 530, 310, 0.05, "是", 4, "已参补", 740, 19200.00, 1.95, 0.024),   # 纯效期红线：4月<6月!
]

assert len(SKUS_RAW) == 28
assert sum(1 for c in CHANNELS_RAW) == 6
assert abs(sum(c[13] for c in CHANNELS_RAW) - 800000.00) < 0.01

# ============ 3. 动态复算 28 SKU 准入、分层、单件补贴与防套利压降 ============
SKU_RESULTS = []
for idx, raw in enumerate(SKUS_RAW, 1):
    (sku, name, cat1, cat2, lifecycle, age_risk, price, cost, fulfill, weight,
     gb_wl, ext_type, ext_rate, ch_scope,
     stk_hz, stk_sh, stk_cd, stk_rdc, wk_sales, age_180_ratio,
     is_expiry_sens, rem_months,
     hist_status, hist_orders, hist_paid, hist_roi, hist_ret) = raw

    p_d = Decimal(str(price))
    c_d = Decimal(str(cost))
    f_d = Decimal(str(fulfill))
    w_d = Decimal(str(weight))
    ext_d = Decimal(str(ext_rate))

    # 1. 贡献毛利 & 贡献毛利率
    gross_margin_cny = d2(p_d * (Decimal("1") - CHAN_FEE_RATE) - c_d - f_d)
    gross_margin_rate = d4(gross_margin_cny / p_d)
    is_bulky = w_d >= BULKY_WEIGHT_KG

    # 2. 单件补贴理论安全上限（CN-LB-05 & CN-F-03 & CN-F-05）
    margin_cap = d2(gross_margin_cny - p_d * RETENTION_FLOOR_RATE)
    bulky_cap = d2(p_d * BULKY_CAP_RATE) if is_bulky else Decimal("999999.00")
    unit_sub_cap = max(Decimal("0.00"), min(margin_cap, bulky_cap, SKU_ABS_CAP))

    # 3. 四大准入闸门检核（CN-LB-04/07/08/09）
    stock_total = stk_hz + stk_sh + stk_cd + stk_rdc
    stock_weeks = d2(Decimal(stock_total) / Decimal(wk_sales)) if wk_sales > 0 else Decimal("0.00")

    fail_reasons = []
    # Gate 1: 毛利率 >= 32.0%
    g1_pass = gross_margin_rate >= MIN_MARGIN_RATE
    if not g1_pass:
        fail_reasons.append(f"CN-LB-04/CN-F-01:贡献毛利率{float(gross_margin_rate)*100:.1f}%<32.0%")

    # Gate 2: 生命周期/库龄/效期
    is_seasonal_risk = (lifecycle == "季节性" and age_risk == "高")
    is_high_age = Decimal(str(age_180_ratio)) >= AGE_180_MAX_RATIO
    is_short_expiry = (is_expiry_sens == "是" and rem_months < MIN_SHELF_MONTHS)
    g2_pass = not (is_seasonal_risk or is_high_age or is_short_expiry)
    if is_seasonal_risk or is_high_age:
        fail_reasons.append(f"CN-LB-07/CN-F-08:季节性高风险/库龄>180天占比{age_180_ratio*100:.1f}%>=15.0%")
    if is_short_expiry:
        fail_reasons.append(f"CN-LB-07/CN-F-09:效期敏感品剩余{rem_months}个月<6个月")

    # Gate 3: 可售库存 >= 周均 * 2.5
    g3_pass = (stock_total > 0) and (stock_weeks >= MIN_STOCK_WEEKS)
    if not g3_pass:
        fail_reasons.append(f"CN-LB-08:库存覆盖{float(stock_weeks):.2f}周<2.50周(可售{stock_total}件)")

    # Gate 4: 上期绩效与退货率（2026春季新品免ROI考核）
    is_new_spring = (hist_status == "2026春季新品")
    if is_new_spring:
        g4_pass = True
    else:
        roi_ok = Decimal(str(hist_roi)) >= MIN_HIST_ROI
        ret_ok = Decimal(str(hist_ret)) <= MAX_HIST_RET
        g4_pass = roi_ok and ret_ok
        if not roi_ok:
            fail_reasons.append(f"CN-LB-09:上期ROI {hist_roi:.2f}<1.20")
        if not ret_ok:
            fail_reasons.append(f"CN-LB-09/CN-F-10:上期退货率{hist_ret*100:.1f}%>8.0%")

    eligible = g1_pass and g2_pass and g3_pass and g4_pass

    # 4. 分层判定（CN-LB-10）
    if not eligible:
        tier = "C级-不予补贴"
        exec_ratio = Decimal("0.00")
        tier_note = "；".join(fail_reasons)
    else:
        if (not is_new_spring) and (gross_margin_rate >= A_TIER_MARGIN) and (Decimal(str(hist_roi)) >= A_TIER_ROI) and (Decimal(str(hist_ret)) <= A_TIER_MAX_RET):
            tier = "A级-核心主推"
            exec_ratio = A_EXEC_RATIO
            tier_note = "四项准入全过且毛利率>=42%、ROI>=1.80、退货<=6.0%"
        else:
            tier = "B级-常规观察"
            exec_ratio = B_EXEC_RATIO
            b_why = []
            if is_new_spring:
                b_why.append("2026春季新品免历史ROI考核直接进B级观察")
            if (not is_new_spring) and gross_margin_rate < A_TIER_MARGIN:
                b_why.append(f"毛利率{float(gross_margin_rate)*100:.1f}%<42%")
            if (not is_new_spring) and Decimal(str(hist_roi)) < A_TIER_ROI:
                b_why.append(f"上期ROI {hist_roi:.2f}<1.80")
            if (not is_new_spring) and Decimal(str(hist_ret)) > A_TIER_MAX_RET:
                b_why.append(f"退货率{hist_ret*100:.1f}%>6.0%需控质")
            tier_note = "；".join(b_why)

    # 5. 理论执行补贴 & 双券控价地板防套利封顶（CN-LB-06 / CN-F-06）
    theo_sub = d2(unit_sub_cap * exec_ratio) if eligible else Decimal("0.00")
    floor_price = d2(p_d * PRICE_FLOOR_RATE)
    # 保证 (P - S) * (1 - ext_rate) >= floor_price -> S <= ROUNDDOWN(P - floor_price/(1-ext_rate), 2)
    if ext_d > Decimal("0"):
        anti_arb_cap = max(Decimal("0.00"), d2_down(p_d - (floor_price / (Decimal("1") - ext_d))))
    else:
        anti_arb_cap = max(Decimal("0.00"), d2_down(p_d - floor_price))

    if not eligible:
        final_sub = Decimal("0.00")
        arb_triggered = "否(已拦截)"
    else:
        final_sub = min(theo_sub, anti_arb_cap)
        arb_triggered = "是(压降)" if theo_sub > anti_arb_cap else "否"

    min_final_paid = d2((p_d - final_sub) * (Decimal("1") - ext_d))
    min_paid_ratio = d4(min_final_paid / p_d)
    assert min_final_paid >= floor_price or (not eligible), f"{sku} breached floor price: {min_final_paid} < {floor_price}"

    cap_constraint_note = []
    if is_bulky and bulky_cap < margin_cap and bulky_cap <= SKU_ABS_CAP:
        cap_constraint_note.append(f"大件8%封顶(¥{float(bulky_cap):.2f})")
    if SKU_ABS_CAP < margin_cap and SKU_ABS_CAP <= bulky_cap:
        cap_constraint_note.append(f"单件CN-F-03封顶(¥{float(SKU_ABS_CAP):.2f})")
    if arb_triggered == "是(压降)":
        cap_constraint_note.append(f"68%控价防套利压降(¥{float(theo_sub):.2f}->¥{float(final_sub):.2f})")

    SKU_RESULTS.append({
        "idx": idx, "sku": sku, "name": name, "cat1": cat1, "cat2": cat2,
        "lifecycle": lifecycle, "age_risk": age_risk, "price": float(p_d),
        "cost": float(c_d), "fulfill": float(f_d), "weight": float(w_d),
        "is_bulky": "是" if is_bulky else "否",
        "gb_wl": gb_wl, "ext_type": ext_type, "ext_rate": float(ext_d), "ch_scope": ch_scope,
        "stk_hz": stk_hz, "stk_sh": stk_sh, "stk_cd": stk_cd, "stk_rdc": stk_rdc,
        "stock_total": stock_total, "wk_sales": wk_sales, "stock_weeks": float(stock_weeks),
        "age_180_ratio": age_180_ratio, "is_expiry_sens": is_expiry_sens, "rem_months": rem_months,
        "hist_status": hist_status, "hist_orders": hist_orders, "hist_paid": hist_paid,
        "hist_roi": hist_roi, "hist_ret": hist_ret,
        "gross_margin_cny": float(gross_margin_cny), "gross_margin_rate": float(gross_margin_rate),
        "margin_cap": float(margin_cap), "bulky_cap": float(bulky_cap) if is_bulky else None,
        "unit_sub_cap": float(unit_sub_cap),
        "eligible": "通过" if eligible else "拦截",
        "tier": tier, "exec_ratio": float(exec_ratio),
        "theo_sub": float(theo_sub), "floor_price": float(floor_price),
        "anti_arb_cap": float(anti_arb_cap), "arb_triggered": arb_triggered,
        "final_sub": float(final_sub), "min_final_paid": float(min_final_paid),
        "min_paid_ratio": float(min_paid_ratio),
        "tier_note": tier_note,
        "cap_flags": "；".join(cap_constraint_note) if cap_constraint_note else "常规毛利约束",
    })


# ============ 4. 六大渠道两轮迭代截断预算分配算法（CN-LB-11） ============
hist_total = sum(Decimal(str(c[13])) for c in CHANNELS_RAW)
ch_state = []
for c in CHANNELS_RAW:
    ch_state.append({
        "ch_id": c[0], "ch_name": c[1], "ch_type": c[2], "ch_scope": c[3],
        "sub_form": c[4], "allow_gb": c[5], "gb_rate": c[6],
        "allow_city_vch": c[7], "city_vch_share": c[8], "plat_share": c[9],
        "tier_rule": c[10], "enroll_gate": c[11], "settle_cycle": c[12],
        "hist_paid": Decimal(str(c[13])),
        "hist_share": d4(Decimal(str(c[13])) / hist_total),
        "cap": Decimal(str(c[14])),
        "hist_sub_orders": c[15], "hist_tot_orders": c[16],
        "hist_order_share": float(d4(Decimal(c[15]) / Decimal(c[16]))),
        "hist_redeem_rate": c[17],
        "alloc": Decimal("0.00"),
        "capped": False,
        "cap_round": 0,
    })

# 记录每轮过程用于透明交付
# Round 1: 全渠道按上期实付占比初分
for s in ch_state:
    s["r1_raw"] = d2(BUDGET_TOTAL * s["hist_paid"] / hist_total)
    if s["r1_raw"] > s["cap"]:
        s["alloc"] = s["cap"]
        s["capped"] = True
        s["cap_round"] = 1
        s["r1_after"] = s["cap"]
    else:
        s["alloc"] = s["r1_raw"]
        s["r1_after"] = s["r1_raw"]

r1_overflow = BUDGET_TOTAL - sum(s["r1_after"] for s in ch_state)

# 确定性迭代补足（最多 len(ch_state) 轮，杜绝死循环）
round_idx = 2
for _ in range(len(ch_state)):
    rem_pool = BUDGET_TOTAL - sum(s["alloc"] for s in ch_state)
    if rem_pool <= Decimal("0.00"):
        break
    uncapped = [s for s in ch_state if not s["capped"]]
    if not uncapped:
        break
    uncapped_hist = sum(s["hist_paid"] for s in uncapped)
    newly_capped = False
    for i, s in enumerate(uncapped):
        add = d2(rem_pool * s["hist_paid"] / uncapped_hist)
        cand = s["alloc"] + add
        if cand > s["cap"]:
            s["alloc"] = s["cap"]
            s["capped"] = True
            s["cap_round"] = round_idx
            newly_capped = True
        else:
            s["alloc"] = cand
    # 如果本轮没有新触顶且可能有分位尾差，则将尾差调至未触顶最大渠道
    if not newly_capped:
        diff = BUDGET_TOTAL - sum(s["alloc"] for s in ch_state)
        if diff != Decimal("0.00"):
            target = max([s for s in ch_state if not s["capped"]], key=lambda x: x["hist_paid"])
            target["alloc"] += diff
        break
    round_idx += 1

# 保存第2轮（JD-ALL触顶）和最终状态快照
for s in ch_state:
    s["final_share"] = d4(s["alloc"] / BUDGET_TOTAL)
    s["l4_sign_trigger"] = s["final_share"] > L4_SIGN_SHARE

assert sum(s["alloc"] for s in ch_state) == BUDGET_TOTAL
for s in ch_state:
    assert s["alloc"] <= s["cap"], f"{s['ch_id']} 超上限!"

# 计算第2轮中间快照以供透明展示（R2 = R1余量按未触顶5渠道分摊后截断）
uncapped_r1_hist = sum(s["hist_paid"] for s in ch_state if s["cap_round"] != 1)
for s in ch_state:
    if s["cap_round"] == 1:
        s["r2_raw"] = s["r1_after"]
        s["r2_after"] = s["r1_after"]
    else:
        s["r2_raw"] = s["r1_after"] + d2(r1_overflow * s["hist_paid"] / uncapped_r1_hist)
        s["r2_after"] = min(s["r2_raw"], s["cap"])
r2_overflow = BUDGET_TOTAL - sum(s["r2_after"] for s in ch_state)


# ============ 5. 规则条目（CN-LB-01~14）、红线（CN-F-01~10）、审批（L1~L6） ============
RULES_DEF = [
    ("CN-LB-01", "适用范围与纯CNY口径", "基础框架",
     "覆盖2026-04-01~04-30国内6大渠道（SH-S01/CD-S01/TM-FLG/JD-ALL/WX-MINI/O2O-INST）；全口径统一CNY人民币元结算；总盘¥1,200,000.00为品牌实付口径",
     "政府育儿国补与同城消费券/平台分担部分不占用品牌总盘；严禁混入外币或跨境站规则"),
    ("CN-LB-02", "补贴形式与双券互斥", "叠券风控",
     "国补白名单SKU专享15%育儿国补；非国补常规SKU适用10%同城消费券；同一订单/同一SKU严禁同时叠加育儿国补与同城消费券或店铺大额券",
     "系统锁单二选一；二类医疗TP-02实行0%外券叠加，仅限SH-S01/CD-S01与TM/JD自营直降"),
    ("CN-LB-03", "阶梯满减与防拆单套利", "叠券风控",
     "全渠道设T1满299减30、T2满599减70、T3满999减130；同账号/设备/收货地址全期每档限领1次、同品限购2件；退货按实付比例扣回已消耗券损",
     "阶梯满减与育儿国补/同城消费券严格互斥，防止折上折与恶意退差套利"),
    ("CN-LB-04", "贡献毛利率准入门槛", "准入红线",
     "贡献毛利=零售价×(1-12%渠道扣点)-采购成本-履约费；要求贡献毛利率>=32.0%（CN-F-01）",
     "低于32.0%的SKU直接划入C级禁止补贴池（拦截BB-1000 30.74%、BB-1100 29.52%）"),
    ("CN-LB-05", "单件补贴上限与大件双约束", "金额封顶",
     "单件安全上限=贡献毛利-零售价×18%（CN-F-02）；大件(>=3.0kg)另<=零售价×8%（CN-F-05）；全品类单件<=¥120.00（CN-F-03），三者取最小；单笔订单品牌实付<=¥150.00（CN-F-04）",
     "对CS-200/MB-300/CM-90执行8%大件约束；对FM-02触发¥120.00单件封顶"),
    ("CN-LB-06", "双券后控价地板防套利", "防套利线",
     "叠加15%国补或10%消费券后，消费者最终到手价>=建议零售价×68.0%（CN-F-06）；防套利封顶=ROUNDDOWN(零售价-ROUND(零售价×0.68,2)/(1-外部叠加率),2)",
     "若理论执行额超防套利封顶必须压降（压降FW-80、SC-250、PT-03、BS-300、CM-50共5款，保障不破全国68.0%控价底线）"),
    ("CN-LB-07", "生命周期、库龄与效期红线", "准入红线",
     "季节性高库龄风险及库龄>180天占比>=15.0%禁补（CN-F-08）；效期敏感品（洗护/消耗品/健康）剩余保质期<6个月禁补（CN-F-09）",
     "拦截SW-01/BB-Rain/CM-Winter/TK-Xmas季节尾货，以及高毛利但仅剩4个月效期的BS-200"),
    ("CN-LB-08", "全国可售库存覆盖门槛", "准入红线",
     "全国4仓（杭州总仓/SH-S01/CD-S01/RDC仓）可售库存合计>=周均销量×2.5且现货>0；门店与O2O另需同城前置仓现货",
     "拦截可售仅1.83周的BB-1000与库存为0的TK-Xmas"),
    ("CN-LB-09", "上期绩效与退货熔断门槛", "准入红线",
     "存量SKU须满足上期国内活动ROI>=1.20且上期退货率<=8.0%；2026春季新品免历史ROI考核直接进B级观察池",
     "拦截BB-1100(ROI 0.95)、SW-01(1.05/8.8%)、BB-Rain(1.10)、TK-Xmas(0.85)；OC-01新品进B级"),
    ("CN-LB-10", "SKU三级分层与执行系数", "分层执行",
     "A级核心主推（毛利率>=42%且ROI>=1.80且退货<=6.0%）按单件上限80%执行；B级常规观察按50%执行；C级不补（¥0.00）；最终再与防套利封顶取小",
     "生成12个A级、9个B级（含MB-300 ROI=1.20踩线、SW-60退货6.8%降级、OC-01新品）、7个C级"),
    ("CN-LB-11", "六渠道两轮迭代预算分配", "预算分配",
     "总盘¥1,200,000.00按上期实付占比初分；超Cap渠道截断后余量按未触顶渠道上期占比多轮迭代补足，直到全渠道<=Cap且和=¥1,200,000.00",
     "TM-FLG一轮触顶¥360,000.00（溢出¥48,000.00），JD-ALL二轮触顶¥330,000.00（溢出¥909.09），余下4渠道三轮平账（SH-S01 ¥165,750 / CD-S01 ¥114,750 / WX-MINI ¥127,500 / O2O-INST ¥102,000）"),
    ("CN-LB-12", "L1~L6审批链与会签触发", "审批流程",
     "执行L1补贴专员→L2促销经理→L3渠道负责人→L4财务BP核验→L5灰度压测→L6复盘；单渠道占比>28.0%强制触发L4财务BP+总裁办联合会签",
     "TM-FLG最终分配¥360,000占30.00%>28.0%，本方案必须启动L4联合会签"),
    ("CN-LB-13", "双城直营与O2O防黄牛落地", "线下防套利",
     "SH-S01/CD-S01及O2O-INST执行LBS地理围栏、门店实名小票核验、骑手签收拍照留痕及同身份证跨店限购联网校验",
     "防止职业代购跨店重复套取同城消费券与育儿国补"),
    ("CN-LB-14", "分渠道核销账期与事后复盘", "核销复盘",
     "按T+3（门店/小程序）、T+7（O2O）、T+10（天猫）、T+15（京东）、T+30（国补专项对账）核销；活动后7日出增量复盘；补贴订单占比>40%触发复核(CN-F-10)",
     "严格监控退货不可逆券损与异常套利订单占比，确保真实增量ROI达成"),
]

FIN_LINES = [
    ("CN-F-01", "贡献毛利率准入底线", "贡献毛利率 >= 32.0%（按12.0%国内全渠道统一综合扣点口径）", "一票否决（转C级不补）", "BB-1000(30.74%)、BB-1100(29.52%)"),
    ("CN-F-02", "补贴后净贡献保留线", "单件安全上限 = 贡献毛利 - 零售价 × 18.0%（确保不亏本补贴）", "计算单件补贴上限基准", "全部准入21个SKU执行"),
    ("CN-F-03", "单件品牌补贴绝对封顶", "任意SKU单件品牌补贴上限 <= ¥120.00", "超¥120.00就地截断为¥120.00", "FM-02(安全上限¥138.30截断为¥120.00)"),
    ("CN-F-04", "单笔订单品牌实付封顶", "单笔订单累计品牌实付补贴总额 <= ¥150.00（不含国补/消费券分担）", "系统购物车超额截断", "多件凑单场景防大额套利"),
    ("CN-F-05", "大件双重比例封顶", "重量 >= 3.0kg 的大件SKU，单件补贴上限另 <= 零售价 × 8.0%", "与CN-F-02/03取最小值", "CS-200(¥79.92)、MB-300(¥67.92)、CM-90(¥55.92)"),
    ("CN-F-06", "双券叠加控价地板线", "叠加15%国补或10%消费券后，消费者最终到手价 >= 零售价 × 68.0%", "超标强制压降品牌补贴额", "FW-80(¥9.36→¥8.55)、SC-250(¥21.84→¥21.75)、PT-03(¥56.24→¥47.80)、BS-300(¥17.60→¥15.88)、CM-50(¥17.04→¥14.42)"),
    ("CN-F-07", "双政府券严格互斥红线", "严禁同一订单同时叠加「育儿国补15%」与「同城消费券10%」或「店铺券」", "系统互斥锁单二选一", "全渠道6市场强制生效"),
    ("CN-F-08", "季节性与高库龄禁补线", "季节性尾货或库龄>180天占比 >= 15.0% 禁止纳入常规补贴", "一票否决（转C级不补）", "SW-01(22%)、BB-Rain(19%)、CM-Winter(18.5%)、TK-Xmas(28%)"),
    ("CN-F-09", "效期敏感品保质期底线", "洗护/消耗品/健康类目剩余保质期 < 6个月 禁止补贴", "一票否决（转C级不补）", "BS-200(高毛利53.19%但剩余仅4个月)"),
    ("CN-F-10", "单渠道集中度与订单预警", "单渠道预算占比 > 28.0% 须L4总裁办会签；补贴订单占比 > 40.0% 或退货 > 8.0% 触发异常熔断", "流程升级与风控复核", "TM-FLG(占30.00%>28%触发会签)；SW-01(退货8.8%拦截)"),
]

APPROVAL_CHAIN = [
    ("L1", "规则初拟与SKU筛选", "补贴策略专员", "完成CN-LB-01~14口径设定、28个SKU准入分层与防套利测算", "全方案必经", "T-12工作日"),
    ("L2", "活动机制与互斥复核", "促销运营经理", "复核T1~T3阶梯满减、双券互斥锁单逻辑与历史ROI基线", "全方案必经", "T-10工作日"),
    ("L3", "货盘库存与门店O2O确认", "渠道运营负责人", "核定4仓库存覆盖、SH-S01/CD-S01门店LBS核销及JD自营/POP限额", "全方案必经", "T-8工作日"),
    ("L4", "财务底线与预算会签", "财务BP + 总裁办(触发时)", "核验CN-F-01~10红线及6渠道Cap；任一渠道占比>28.0%须总裁办联合会签", "已触发：TM-FLG占30.00%>28.0%", "T-5工作日"),
    ("L5", "系统配置与灰度压测", "促销运营经理 + IT风控", "完成天猫/京东/小程序/POS/O2O互斥配置与68%最低到手价拦截压测", "L4批复后必经", "T-2工作日"),
    ("L6", "分期核销与T+7增量复盘", "补贴策略专员 + 财务BP", "按T+3~T+30账期核销对账（含国补T+30），活动后7日输出增量ROI复盘", "活动结束后闭环", "活动后+7日"),
]

AC_RULES = [
    ("AC-01", "纯CNY全口径统一", "全套附件与交付物均采用CNY人民币元核算，总盘¥1,200,000.00为品牌实付口径，不含任何跨境币种或汇率折算"),
    ("AC-02", "规则体系14条完整", "输出编号化CN-LB-01~CN-LB-14规则条目，完整覆盖国补/同城券互斥、阶梯满减、毛利、大件、68%控价防套利、效期、库存、预算与审批"),
    ("AC-03", "28个SKU全量复算", "28个SKU的贡献毛利、分层（12A/9B/7C）、大件8%/¥120封顶及68%防套利压降均须在交付物中使用真实Excel公式并可由附件复算"),
    ("AC-04", "边界与陷阱全部命中", "正确拦截BS-200(4月效期)、BB-1000/BB-1100(毛利<32%)、4款季节尾货，正确判定MB-300(ROI=1.20)、SW-60(退货6.8%降B)、OC-01(新品进B)、TP-02(0%外券)"),
    ("AC-05", "6渠道两轮预算闭环", "6渠道分配严格满足各渠道<=Cap、总和=¥1,200,000.00（TM-FLG一轮触顶¥360,000、JD-ALL二轮触顶¥330,000、余下4渠道精准平账）"),
    ("AC-06", "L4联合会签识别", "明确识别TM-FLG分配¥360,000占总盘30.00%>28.0%红线，必须启动L4财务BP+总裁办联合会签"),
]


# ============ 6. 生成 5 份基础输入附件（attachments/*.xlsx） ============
# 附件01_国内渠道政策与双券叠加规则.xlsx
wb1 = openpyxl.Workbook()
ws1_1 = wb1.active
ws1_1.title = "渠道平台与双券政策"
write_title(ws1_1, f"棉朵BloomBaby · 2026国内“育儿国补+同城消费券”六渠道政策表（基准{ASOF}，纯CNY）", 13)
put_note(ws1_1, 2, "口径说明：国补与同城消费券政府/平台分担部分均不计入品牌¥1,200,000.00自有补贴预算总盘；国补与同城券同一订单严格互斥。", 13)
put_table(ws1_1, 3,
          ["渠道ID", "渠道名称", "渠道分类", "覆盖范围与运营模式", "适用补贴形式", "育儿国补资质", "国补比例",
           "同城消费券", "消费券分担率", "平台额外分担率", "阶梯满减规则", "报名与防套利门槛", "核销账期"],
          [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[9], c[10], c[11], c[12]] for c in CHANNELS_RAW],
          fmts={7: "0.0%", 9: "0.0%", 10: "0.0%"},
          widths=[9, 25, 13, 30, 28, 12, 10, 16, 12, 13, 28, 30, 20])

ws1_2 = wb1.create_sheet("阶梯满减与互斥叠加矩阵")
write_title(ws1_2, "国内全渠道阶梯满减档位与双券互斥防套利规则矩阵", 7)
r1_end = put_table(ws1_2, 3,
                   ["档位ID", "档位名称", "门槛金额(CNY)", "立减金额(CNY)", "名义折扣率", "适用货盘范围", "防拆单与限购约束"],
                   TIERS_RAW,
                   fmts={3: "#,##0.00", 4: "#,##0.00", 5: "0.00%"},
                   widths=[9, 14, 15, 15, 13, 34, 48])
ws1_2.cell(row=r1_end + 2, column=1, value="六类优惠叠加与互斥判定矩阵（MX-01 ~ MX-06）").font = SECT_FONT
put_table(ws1_2, r1_end + 3,
          ["规则ID", "优惠组合情形", "叠加判定", "适用范围", "系统计算顺序与防套利风控要求"],
          MUTEX_MATRIX_RAW,
          widths=[10, 34, 24, 34, 54])
wb1.save(os.path.join(ATT, "附件01_国内渠道政策与双券叠加规则.xlsx"))

# 附件02_国内补贴SKU池与毛利库存表.xlsx
wb2 = openpyxl.Workbook()
ws2_1 = wb2.active
ws2_1.title = "SKU主数据与经济口径"
write_title(ws2_1, f"棉朵BloomBaby · 28个国内补贴候选SKU经济基础数据（基准{ASOF}，纯CNY）", 14)
put_note(ws2_1, 2, "统一经济口径：渠道综合扣点与支付基准费率=12.0%；贡献毛利=零售价×(1-12%)-采购成本-履约费；安全上限=贡献毛利-零售价×18%；大件(>=3.0kg)另<=零售价×8%。", 14)
put_table(ws2_1, 3,
          ["SKU编码", "商品名称", "一级类目", "二级类目", "生命周期", "库龄风险", "建议零售价(CNY)",
           "采购成本(CNY)", "国内履约费(CNY)", "重量(kg)", "国补白名单", "外部叠加券类型", "外部叠加率", "渠道限售说明"],
          [[r["sku"], r["name"], r["cat1"], r["cat2"], r["lifecycle"], r["age_risk"], r["price"],
            r["cost"], r["fulfill"], r["weight"], r["gb_wl"], r["ext_type"], r["ext_rate"], r["ch_scope"]] for r in SKU_RESULTS],
          fmts={7: "#,##0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "0.00", 13: "0.0%"},
          widths=[12, 24, 10, 11, 14, 10, 15, 14, 15, 10, 11, 22, 12, 36])

ws2_2 = wb2.create_sheet("分仓库存与效期快照")
write_title(ws2_2, f"棉朵BloomBaby · 国内4仓可售库存、库龄与效期快照（{ASOF}）", 12)
put_table(ws2_2, 3,
          ["SKU编码", "商品名称", "杭州总仓", "SH-S01上海仓", "CD-S01成都仓", "天猫京东RDC仓",
           "全国可售合计", "近4周周均销量", "库存覆盖周数", "库龄>180天占比", "效期敏感品", "剩余保质期(月)"],
          [[r["sku"], r["name"], r["stk_hz"], r["stk_sh"], r["stk_cd"], r["stk_rdc"],
            r["stock_total"], r["wk_sales"], r["stock_weeks"], r["age_180_ratio"],
            r["is_expiry_sens"], r["rem_months"] if r["is_expiry_sens"] == "是" else "N/A"] for r in SKU_RESULTS],
          fmts={3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "0.00", 10: "0.0%"},
          widths=[12, 24, 11, 13, 13, 14, 13, 14, 13, 14, 11, 14])

ws2_3 = wb2.create_sheet("经济口径说明")
write_title(ws2_3, "国内SKU经济核算与准入数据口径声明", 4)
put_table(ws2_3, 3,
          ["口径项", "定义与公式", "阈值/参数", "业务说明"],
          [
              ["渠道综合扣点率", "全渠道加权技术服务费、支付通道费及基础佣金比率", "12.0%", "CN-LB-04 统一采用 12.0% 扣点基准核算贡献毛利"],
              ["贡献毛利(CNY)", "建议零售价 × (1 - 12.0%) - 采购成本 - 国内履约费", "CNY四舍五入至分", "剔除履约运费与平台扣点后的真实边际毛利"],
              ["贡献毛利率", "贡献毛利 / 建议零售价", "准入>=32.0% / A级>=42.0%", "低于32.0%直接判定C级禁补"],
              ["单件补贴安全上限", "min(贡献毛利 - 零售价×18%, [大件]零售价×8%, ¥120.00)", "18%净留存底线；大件>=3.0kg限8%", "兼顾利润安全、大件运输补贴压控与CN-F-03绝对上限"],
              ["控价地板防套利上限", "ROUNDDOWN(零售价 - ROUND(零售价×0.68,2)/(1-外部叠加率), 2)", "最低到手价>=零售价×68.0%", "保证叠加15%国补或10%同城消费券后绝不破全国控价底线"],
              ["效期与库龄门槛", "洗护/消耗品/健康品剩余效期>=6个月；库龄>180天占比<15.0%", "6个月 / 15.0%", "99/N/A表示非效期敏感耐用品不触发效期淘汰"],
              ["库存覆盖门槛", "全国4仓可售合计 / 近4周周均销量", ">= 2.50 周且现货 > 0", "防止缺货或断货高风险品进入大促补贴清单"],
          ],
          widths=[22, 46, 26, 44])
wb2.save(os.path.join(ATT, "附件02_国内补贴SKU池与毛利库存表.xlsx"))

# 附件03_上期国内补贴活动绩效表.xlsx
wb3 = openpyxl.Workbook()
ws3_1 = wb3.active
ws3_1.title = "分SKU上期绩效"
write_title(ws3_1, f"上期国内补贴活动复盘（{HIST_PERIOD}）分SKU绩效明细", 8)
put_note(ws3_1, 2, "口径说明：上期补贴ROI = 补贴带来的增量毛利 / 品牌实付补贴额；2026春季新品上期尚未上市，历史字段记0并以状态列明。", 8)
put_table(ws3_1, 3,
          ["SKU编码", "商品名称", "一级类目", "上期参补状态", "上期补贴订单数", "上期品牌实付补贴(CNY)", "上期补贴ROI", "上期退货率"],
          [[r["sku"], r["name"], r["cat1"], r["hist_status"], r["hist_orders"], r["hist_paid"], r["hist_roi"], r["hist_ret"]]
           for r in SKU_RESULTS],
          fmts={5: "#,##0", 6: "#,##0.00", 7: "0.00", 8: "0.0%"},
          widths=[12, 24, 10, 16, 15, 22, 13, 12])

ws3_2 = wb3.create_sheet("分渠道上期实付汇总")
write_title(ws3_2, f"上期国内补贴活动复盘（{HIST_PERIOD}）六渠道实付分布与占比", 8)
put_note(ws3_2, 2, "口径说明：全渠道上期实付¥800,000.00含28个候选SKU单品补(¥636,300.00)及全店阶梯满减/已退市SKU消耗；本表订单数为去重父订单口径(18,400单)，Sheet1为SKU件次口径(21,000件次)。", 8)
ch_hist_rows = [
    [s["ch_id"], s["ch_name"], float(s["hist_paid"]), float(s["hist_share"]),
     s["hist_sub_orders"], s["hist_tot_orders"], s["hist_order_share"], s["hist_redeem_rate"]]
    for s in ch_state
] + [[
    "TOTAL", "六渠道上期合计", float(hist_total), 1.0,
    sum(s["hist_sub_orders"] for s in ch_state), sum(s["hist_tot_orders"] for s in ch_state),
    float(d4(Decimal(sum(s["hist_sub_orders"] for s in ch_state)) / Decimal(sum(s["hist_tot_orders"] for s in ch_state)))),
    round(sum(s["hist_redeem_rate"] * s["hist_sub_orders"] for s in ch_state) / sum(s["hist_sub_orders"] for s in ch_state), 4)
]]
put_table(ws3_2, 3,
          ["渠道ID", "渠道名称", "上期品牌实付(CNY)", "上期实付占比", "上期补贴订单数", "上期全渠道订单数", "补贴订单占比", "平均核销率"],
          ch_hist_rows,
          fmts={3: "#,##0.00", 4: "0.00%", 5: "#,##0", 6: "#,##0", 7: "0.00%", 8: "0.0%"},
          widths=[10, 26, 20, 14, 15, 16, 14, 12], bold_last=True)
wb3.save(os.path.join(ATT, "附件03_上期国内补贴活动绩效表.xlsx"))

# 附件04_年度补贴预算总盘与财务红线.xlsx
wb4 = openpyxl.Workbook()
ws4_1 = wb4.active
ws4_1.title = "渠道预算上限与分配口径"
write_title(ws4_1, f"2026春季国内育儿国补联合活动品牌补贴预算总盘与渠道上限（纯CNY）", 6)
put_note(ws4_1, 2, "预算总盘 = ¥1,200,000.00（品牌实付口径）；分配规则：按上期渠道实付占比初分→超Cap截断→余量按未触顶渠道上期占比多轮迭代补足，单渠道占比>28.0%触发L4财务BP+总裁办联合会签。", 6)
put_table(ws4_1, 3,
          ["渠道ID", "渠道名称", "品牌补贴预算上限Cap(CNY)", "占总盘Cap比例", "L4会签占比红线", "财务与货盘约束说明"],
          [[s["ch_id"], s["ch_name"], float(s["cap"]), float(d4(s["cap"] / BUDGET_TOTAL)), float(L4_SIGN_SHARE),
            "含自营补差与POP券包共用上限" if s["ch_id"] == "JD-ALL" else ("主力放量平台受会签线监控" if s["ch_id"] == "TM-FLG" else "按上期实付权重与本地前置仓能力控制")]
           for s in ch_state] + [[
               "总盘", "品牌自有补贴预算总盘（全渠道实付合计）", float(BUDGET_TOTAL), 1.0, float(L4_SIGN_SHARE),
               "政府育儿国补15%与同城消费券10%分担额不占用本总盘"
           ]],
          fmts={3: "#,##0.00", 4: "0.00%", 5: "0.0%"},
          widths=[10, 28, 26, 14, 16, 44], bold_last=True)

ws4_2 = wb4.create_sheet("财务与风控红线清单")
write_title(ws4_2, "棉朵BloomBaby · 国内补贴财务底线与防套利红线（CN-F-01 ~ CN-F-10）", 5)
put_table(ws4_2, 3,
          ["红线编号", "红线名称", "量化阈值与公式", "触发处置动作", "典型拦截/触发示例"],
          FIN_LINES,
          widths=[11, 22, 48, 24, 42])
wb4.save(os.path.join(ATT, "附件04_年度补贴预算总盘与财务红线.xlsx"))

# 附件05_规则引擎标准与审批风控手册.xlsx
wb5 = openpyxl.Workbook()
ws5_1 = wb5.active
ws5_1.title = "规则标准CN-LB-01至14"
write_title(ws5_1, "国内本地补贴规则引擎正式规范（CN-LB-01 ~ CN-LB-14）", 5)
put_table(ws5_1, 3,
          ["规则编号", "规则名称", "规则域", "权威判定口径与公式", "执行说明与边界处理"],
          RULES_DEF,
          widths=[12, 24, 12, 56, 48])

ws5_2 = wb5.create_sheet("审批链L1至L6与验收标准")
write_title(ws5_2, "审批会签流程（L1~L6）与交付物验收标准（AC-01~AC-06）", 6)
r5_end = put_table(ws5_2, 3,
                   ["审批节点", "环节名称", "主责岗位/角色", "审查核心内容", "会签/触发条件", "标准时效"],
                   APPROVAL_CHAIN,
                   widths=[10, 22, 24, 46, 28, 14])
ws5_2.cell(row=r5_end + 2, column=1, value="交付物质量验收标准（AC-01 ~ AC-06）").font = SECT_FONT
put_table(ws5_2, r5_end + 3,
          ["验收项", "维度名称", "强制达标要求"],
          AC_RULES,
          widths=[10, 22, 86])
wb5.save(os.path.join(ATT, "附件05_规则引擎标准与审批风控手册.xlsx"))


# ============ 7. 聚合统计快照 ============
tier_counts = Counter(r["tier"] for r in SKU_RESULTS)
a_skus = [r for r in SKU_RESULTS if r["tier"] == "A级-核心主推"]
b_skus = [r for r in SKU_RESULTS if r["tier"] == "B级-常规观察"]
c_skus = [r for r in SKU_RESULTS if r["tier"] == "C级-不予补贴"]
arb_skus = [r for r in SKU_RESULTS if r["arb_triggered"] == "是(压降)"]
bulky_eligible = [r for r in SKU_RESULTS if r["eligible"] == "通过" and r["is_bulky"] == "是"]
abs_cap_hit = [r for r in SKU_RESULTS if r["eligible"] == "通过" and r["unit_sub_cap"] == float(SKU_ABS_CAP)]
gb_eligible = [r for r in SKU_RESULTS if r["eligible"] == "通过" and r["gb_wl"] == "是"]
l4_trigger_chs = [s for s in ch_state if s["l4_sign_trigger"]]


# ============ 8. 生成多 Sheet 含真实 Excel 公式的交付物（deliverables/*.xlsx） ============
DEL_FILENAME = "国内育儿国补与同城消费券补贴规则方案_2026春季版.xlsx"
del_path = os.path.join(DEL, DEL_FILENAME)
wb_del = openpyxl.Workbook()

# Sheet 1: 汇总指标与方案总览（使用真实公式引用 Sheet3/Sheet4）
ws_d1 = wb_del.active
ws_d1.title = "汇总指标与方案总览"
write_title(ws_d1, f"棉朵BloomBaby · 2026国内“育儿国补+同城消费券”补贴规则方案总览（基准{ASOF}，纯CNY）", 3)
put_note(ws_d1, 2, f"活动周期：{ACT_PERIOD}｜总盘：¥1,200,000.00（品牌实付）｜核心指标均由公式跨表实时引用明细Sheet汇总。", 3)

# Sheet 3/4 行号坐标提前计算：
# Sheet3 数据从第4行开始，共28行 -> 第4..31行
# Sheet4 数据从第4行开始，共6行 -> 第4..9行，第10行合计
s3_start, s3_end = 4, 31
s4_start, s4_end, s4_tot = 4, 9, 10
SUM_ROWS = [
    ["方案适用与币种口径", "2026春季国内育儿国补+同城消费券（纯CNY人民币）", "覆盖6大国内渠道，不含外币与跨境规则"],
    ["候选SKU总盘", f"=COUNTA('28个SKU准入分层与防套利测算'!A{s3_start}:A{s3_end})", "全量候选SKU数量"],
    ["A级-核心主推SKU数", f"=COUNTIF('28个SKU准入分层与防套利测算'!Y{s3_start}:Y{s3_end},\"A级-核心主推\")", "毛利率>=42%、ROI>=1.80、退货<=6.0%，执行80%上限"],
    ["B级-常规观察SKU数", f"=COUNTIF('28个SKU准入分层与防套利测算'!Y{s3_start}:Y{s3_end},\"B级-常规观察\")", "准入通过未达A级（含新品OC-01与踩线MB-300等），执行50%"],
    ["C级-不予补贴SKU数", f"=COUNTIF('28个SKU准入分层与防套利测算'!Y{s3_start}:Y{s3_end},\"C级-不予补贴\")", "任一Gate未通过一票拦截，补贴额=¥0.00"],
    ["触发68%控价防套利压降数", f"=COUNTIF('28个SKU准入分层与防套利测算'!AB{s3_start}:AB{s3_end},\"是(压降)\")", "保障双券后到手价>=建议零售价68.0%（FW-80/SC-250/PT-03/BS-300/CM-50）"],
    ["准入SKU平均单件补贴(CNY)", f"=ROUND(AVERAGEIF('28个SKU准入分层与防套利测算'!X{s3_start}:X{s3_end},\"通过\",'28个SKU准入分层与防套利测算'!AC{s3_start}:AC{s3_end}),2)", "21个准入SKU最终建议单件品牌补贴算术均值"],
    ["准入SKU中育儿国补白名单数", f"=COUNTIFS('28个SKU准入分层与防套利测算'!X{s3_start}:X{s3_end},\"通过\",'28个SKU准入分层与防套利测算'!J{s3_start}:J{s3_end},\"是\")", "适用15%育儿国补通道且禁止叠加同城消费券"],
    ["六渠道分配预算合计(CNY)", f"='六大渠道预算分配与审批'!K{s4_tot}", "品牌实付预算全部分完（与¥1,200,000.00总盘零误差）"],
    ["一轮触顶渠道与金额", f"='六大渠道预算分配与审批'!B6", f"='六大渠道预算分配与审批'!K6"],
    ["二轮触顶渠道与金额", f"='六大渠道预算分配与审批'!B7", f"='六大渠道预算分配与审批'!K7"],
    ["L4联合会签触发渠道数(>28%)", f"=COUNTIF('六大渠道预算分配与审批'!N{s4_start}:N{s4_end},\"是(触发总裁办会签)\")", "TM-FLG占比30.00%>28.0%红线，须财务BP+总裁办联合会签"],
]
put_table(ws_d1, 3, ["核心汇总维度", "公式实时测算值", "口径与说明"],
          [[r[0], r[1], r[2]] for r in SUM_ROWS],
          widths=[30, 36, 64])
for rr_cnt in (5, 6, 7, 8, 9, 11, 15):
    ws_d1.cell(row=rr_cnt, column=2).number_format = "#,##0"
ws_d1.cell(row=10, column=2).number_format = "#,##0.00"
ws_d1.cell(row=12, column=2).number_format = "#,##0.00"
ws_d1.cell(row=13, column=3).number_format = "#,##0.00"
ws_d1.cell(row=14, column=3).number_format = "#,##0.00"

# Sheet 2: 补贴规则条目（CN-LB-01~14）
ws_d2 = wb_del.create_sheet("补贴规则条目（CN-LB-01~14）")
write_title(ws_d2, "2026国内“育儿国补+同城消费券”统一本地补贴规则条目体系（CN-LB-01 ~ CN-LB-14）", 5)
put_table(ws_d2, 3,
          ["规则编号", "规则名称", "规则域", "判定口径与量化公式", "执行动作与典型边界约束"],
          RULES_DEF,
          widths=[12, 24, 12, 56, 48])

# Sheet 3: 28个SKU准入分层与防套利测算（全行真实 Excel 公式！）
ws_d3 = wb_del.create_sheet("28个SKU准入分层与防套利测算")
write_title(ws_d3, "28个国内候选SKU四闸门准入判定、三级分层与68%控价防套利单件补贴测算（纯CNY）", 32)
put_note(ws_d3, 2, "全部计算列均由真实Excel公式驱动：扣点12%、毛利率门槛32%/42%、安全保留18%、大件>=3kg限8%、绝对封顶¥120、双券后到手价>=68%零售价。", 32)
hdr_d3 = [
    "SKU编码", "商品名称", "一级类目", "生命周期", "库龄风险", "建议零售价", "采购成本", "国内履约费",
    "重量kg", "国补白名单", "外部叠加率", "全国可售库存", "周均销量", "库存覆盖周",
    "库龄>180天比", "效期敏感", "剩余效期月", "上期状态", "上期ROI", "上期退货率",
    "贡献毛利", "贡献毛利率", "单件补贴上限", "准入判定", "SKU分层",
    "理论执行补贴", "防套利封顶", "防套利压降", "最终单件补贴", "券后最低到手价", "最低到手占比", "规则依据与边界说明"
]
# 列映射（32列 A..AF）：
# A(1):SKU, B(2):商品名称, C(3):一级类目, D(4):生命周期, E(5):库龄风险, F(6):零售价, G(7):采购成本, H(8):履约费
# I(9):重量kg, J(10):国补白名单, K(11):外部叠加率, L(12):库存, M(13):周均销量, N(14):库存覆盖周
# O(15):库龄>180天比, P(16):效期敏感, Q(17):剩余效期月, R(18):上期状态, S(19):上期ROI, T(20):上期退货率
# U(21):贡献毛利, V(22):贡献毛利率, W(23):单件补贴上限, X(24):准入判定, Y(25):SKU分层
# Z(26):理论执行补贴, AA(27):防套利封顶, AB(28):防套利压降, AC(29):最终单件补贴, AD(30):券后最低到手价, AE(31):最低到手占比, AF(32):规则依据

rows_d3 = []
for idx, r in enumerate(SKU_RESULTS):
    rr = s3_start + idx
    rows_d3.append([
        r["sku"], r["name"], r["cat1"], r["lifecycle"], r["age_risk"],
        r["price"], r["cost"], r["fulfill"], r["weight"], r["gb_wl"], r["ext_rate"],
        r["stock_total"], r["wk_sales"],
        f"=IF(M{rr}>0,ROUND(L{rr}/M{rr},2),0)",
        r["age_180_ratio"], r["is_expiry_sens"], r["rem_months"],
        r["hist_status"], r["hist_roi"], r["hist_ret"],
        # U: 贡献毛利 = ROUND(F*(1-0.12)-G-H, 2)
        f"=ROUND(F{rr}*(1-0.12)-G{rr}-H{rr},2)",
        # V: 贡献毛利率 = ROUND(U/F, 4)
        f"=ROUND(U{rr}/F{rr},4)",
        # W: 单件补贴上限 = MAX(0, MIN(ROUND(U-F*0.18,2), IF(I>=3, ROUND(F*0.08,2), 999999), 120))
        f"=MAX(0,MIN(ROUND(U{rr}-F{rr}*0.18,2),IF(I{rr}>=3,ROUND(F{rr}*0.08,2),999999),120))",
        # X: 准入判定
        f'=IF(AND(V{rr}>=0.32,NOT(AND(D{rr}="季节性",E{rr}="高")),O{rr}<0.15,IF(P{rr}="是",Q{rr}>=6,TRUE),L{rr}>0,N{rr}>=2.5,IF(R{rr}="2026春季新品",TRUE,AND(S{rr}>=1.2,T{rr}<=0.08))),"通过","拦截")',
        # Y: SKU分层
        f'=IF(X{rr}="拦截","C级-不予补贴",IF(AND(R{rr}<>"2026春季新品",V{rr}>=0.42,S{rr}>=1.8,T{rr}<=0.06),"A级-核心主推","B级-常规观察"))',
        # Z: 理论执行补贴
        f'=IF(Y{rr}="A级-核心主推",ROUND(W{rr}*0.8,2),IF(Y{rr}="B级-常规观察",ROUND(W{rr}*0.5,2),0))',
        # AA: 防套利封顶
        f"=MAX(0,ROUNDDOWN(F{rr}-ROUND(F{rr}*0.68,2)/(1-K{rr}),2))",
        # AB: 防套利压降
        f'=IF(X{rr}="拦截","否(已拦截)",IF(Z{rr}>AA{rr},"是(压降)","否"))',
        # AC: 最终单件补贴
        f'=IF(X{rr}="拦截",0,MIN(Z{rr},AA{rr}))',
        # AD: 券后最低到手价
        f"=ROUND((F{rr}-AC{rr})*(1-K{rr}),2)",
        # AE: 最低到手占比
        f"=ROUND(AD{rr}/F{rr},4)",
        # AF: 规则依据与边界说明
        f"{r['tier_note']}｜{r['cap_flags']}",
    ])

put_table(ws_d3, 3, hdr_d3, rows_d3,
          fmts={6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00", 9: "0.00", 11: "0.0%", 12: "#,##0", 13: "#,##0",
                14: "0.00", 15: "0.0%", 19: "0.00", 20: "0.0%", 21: "#,##0.00", 22: "0.00%", 23: "#,##0.00",
                26: "#,##0.00", 27: "#,##0.00", 29: "#,##0.00", 30: "#,##0.00", 31: "0.00%"},
          widths=[11, 22, 9, 13, 8, 11, 10, 10, 8, 10, 10, 11, 10, 10, 11, 9, 10, 14, 9, 10,
                  11, 11, 12, 10, 14, 12, 12, 11, 12, 14, 12, 46])

# Sheet 4: 六大渠道预算分配与审批（全真实 Excel 公式！）
ws_d4 = wb_del.create_sheet("六大渠道预算分配与审批")
write_title(ws_d4, "六大国内渠道两轮迭代预算分配与L4总裁办会签触发测算（总盘 ¥1,200,000.00）", 14)
put_note(ws_d4, 2, "分配法则：总盘¥1,200,000按上期实付占比初分→超Cap渠道截断→溢出余量按未触顶渠道上期占比多轮迭代补足（全部<=Cap且和=¥1,200,000.00）。单渠道占比>28.0%触发L4联合会签。", 14)
hdr_d4 = [
    "渠道ID", "渠道名称", "上期实付(CNY)", "上期占比", "一轮初分(CNY)", "渠道上限Cap(CNY)",
    "一轮后保留(CNY)", "二轮分摊后(CNY)", "二轮后保留(CNY)", "三轮平账分配(CNY)",
    "最终分配预算(CNY)", "最终预算占比", "是否触顶", "L4会签触发(>28%)"
]
rows_d4 = []
for idx, s in enumerate(ch_state):
    rr = s4_start + idx
    # 关键Excel公式链路：
    # C: 上期实付, D: =ROUND(C/C$10,4), E: =ROUND(1200000*C/C$10,2), F: Cap
    # G: =MIN(E, F)  (一轮后保留)
    # H: =IF(G=F, G, G + ROUND((1200000-SUM($G$4:$G$9)) * C / SUMIFS($C$4:$C$9, $G$4:$G$9, "<"&$F$4:$F$9? ...))
    # 注意：Excel 中 SUMIFS 无法比较两个区域逐行不等 (<$F$4:$F$9)，所以用 SUMIF(状态,"未触顶") 或直接用一轮/二轮是否触顶辅助，或更直观的 `IF(E>=F, 0, C)`?
    # 最简单兼容性100%的做法：G=MIN(E,F), 然后在“一轮未触顶基数”或用 `SUMIF(G4:G9,"<>F4",...)` 不如把“上期实付”与“一轮/二轮触顶截断后余量”在表内用标准 `SUMIF`/`IF`！
    # Wait: `SUMPRODUCT((G$4:G$9<F$4:F$9)*C$4:C$9)` IS 100% standard Excel 2007+ without CSE array!
    rows_d4.append([
        s["ch_id"], s["ch_name"], float(s["hist_paid"]),
        f"=ROUND(C{rr}/$C${s4_tot},4)",
        f"=ROUND(1200000*C{rr}/$C${s4_tot},2)",
        float(s["cap"]),
        f"=MIN(E{rr},F{rr})",
        f"=IF(G{rr}=F{rr},G{rr},G{rr}+ROUND((1200000-SUM($G$4:$G$9))*C{rr}/SUMPRODUCT(($G$4:$G$9<$F$4:$F$9)*$C$4:$C$9),2))",
        f"=MIN(H{rr},F{rr})",
        f"=IF(I{rr}=F{rr},I{rr},I{rr}+ROUND((1200000-SUM($I$4:$I$9))*C{rr}/SUMPRODUCT(($I$4:$I$9<$F$4:$F$9)*$C$4:$C$9),2))",
        f"=MIN(J{rr},F{rr})",
        f"=ROUND(K{rr}/$K${s4_tot},4)",
        f'=IF(K{rr}=F{rr},IF(G{rr}=F{rr},"是(一轮触顶)","是(二轮触顶)"),"否")',
        f'=IF(L{rr}>0.28,"是(触发总裁办会签)","否")',
    ])

rows_d4.append([
    "TOTAL", "六渠道合计",
    f"=SUM(C{s4_start}:C{s4_end})", f"=SUM(D{s4_start}:D{s4_end})", f"=SUM(E{s4_start}:E{s4_end})",
    f"=SUM(F{s4_start}:F{s4_end})", f"=SUM(G{s4_start}:G{s4_end})", f"=SUM(H{s4_start}:H{s4_end})",
    f"=SUM(I{s4_start}:I{s4_end})", f"=SUM(J{s4_start}:J{s4_end})", f"=SUM(K{s4_start}:K{s4_end})",
    f"=SUM(L{s4_start}:L{s4_end})", f'=COUNTIF(M{s4_start}:M{s4_end},"是*")&"个触顶"', f'=COUNTIF(N{s4_start}:N{s4_end},"是*")&"个会签"',
])
end_d4 = put_table(ws_d4, 3, hdr_d4, rows_d4,
                   fmts={3: "#,##0.00", 4: "0.00%", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00",
                         9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "0.00%"},
                   widths=[10, 26, 15, 11, 15, 16, 15, 15, 15, 16, 16, 12, 15, 22], bold_last=True)

ws_d4.cell(row=end_d4 + 2, column=1, value="L1~L6 审批执行链与L4会签结论").font = SECT_FONT
put_table(ws_d4, end_d4 + 3,
          ["审批节点", "环节名称", "主责岗位/角色", "审查核心内容", "会签/触发判定", "标准时效"],
          APPROVAL_CHAIN,
          widths=[10, 22, 24, 46, 28, 14])

# Sheet 5: 阶梯满减互斥与风控核销口径
ws_d5 = wb_del.create_sheet("阶梯满减互斥与风控核销口径")
write_title(ws_d5, "阶梯满减规则、双券互斥防套利矩阵及核销风控闭环口径", 7)
r5_a = put_table(ws_d5, 3,
                 ["档位ID", "档位名称", "门槛金额(CNY)", "立减金额(CNY)", "名义折扣率", "适用货盘范围", "防拆单与限购约束"],
                 TIERS_RAW,
                 fmts={3: "#,##0.00", 4: "#,##0.00", 5: "0.00%"},
                 widths=[10, 14, 15, 15, 13, 34, 48])

ws_d5.cell(row=r5_a + 2, column=1, value="优惠叠加与防套利互斥矩阵（MX-01 ~ MX-06）").font = SECT_FONT
r5_b = put_table(ws_d5, r5_a + 3,
                 ["规则ID", "优惠组合情形", "叠加判定", "适用范围", "系统计算顺序与防套利风控要求"],
                 MUTEX_MATRIX_RAW)

ws_d5.cell(row=r5_b + 2, column=1, value="分渠道核销账期与异常复核口径（CN-LB-13/14 & CN-F-10）").font = SECT_FONT
put_table(ws_d5, r5_b + 3,
          ["渠道ID", "渠道名称", "核销账期", "上期补贴订单占比", "CN-F-10预警线", "线下/同城防黄牛及异常复核措施"],
          [[s["ch_id"], s["ch_name"], s["settle_cycle"], s["hist_order_share"], float(ORDER_SHARE_WARN), s["enroll_gate"]]
           for s in ch_state],
          fmts={4: "0.00%", 5: "0.0%"},
          widths=[11, 32, 24, 34, 48, 42, 48])

wb_del.save(del_path)


# ============ 9. 独立回读验证（附件复算 + 交付物公式与数值双向核验） ============
def verify_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_国内渠道政策与双券叠加规则.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_国内补贴SKU池与毛利库存表.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_上期国内补贴活动绩效表.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_年度补贴预算总盘与财务红线.xlsx"), data_only=True)
    w5 = openpyxl.load_workbook(os.path.join(ATT, "附件05_规则引擎标准与审批风控手册.xlsx"), data_only=True)
    wd_f = openpyxl.load_workbook(del_path, data_only=False)

    # 1. 验证附件原始行数与资金和
    ch_rows = list(w1["渠道平台与双券政策"].iter_rows(min_row=4, max_row=9, values_only=True))
    assert len(ch_rows) == 6
    sku_econ = list(w2["SKU主数据与经济口径"].iter_rows(min_row=4, max_row=31, values_only=True))
    sku_stk = list(w2["分仓库存与效期快照"].iter_rows(min_row=4, max_row=31, values_only=True))
    sku_hist = list(w3["分SKU上期绩效"].iter_rows(min_row=4, max_row=31, values_only=True))
    assert len(sku_econ) == 28 and len(sku_stk) == 28 and len(sku_hist) == 28
    ch_hist = list(w3["分渠道上期实付汇总"].iter_rows(min_row=4, max_row=9, values_only=True))
    assert round(sum(x[2] for x in ch_hist), 2) == 800000.00
    ch_cap = list(w4["渠道预算上限与分配口径"].iter_rows(min_row=4, max_row=9, values_only=True))
    assert len(ch_cap) == 6
    rules_d = list(w5["规则标准CN-LB-01至14"].iter_rows(min_row=4, max_row=17, values_only=True))
    assert len(rules_d) == 14

    # 2. 从落盘附件独立复算每个SKU分层与最终单件补贴
    for i in range(28):
        ec, st, hi = sku_econ[i], sku_stk[i], sku_hist[i]
        assert ec[0] == st[0] == hi[0] == SKU_RESULTS[i]["sku"]
        gm = d2(Decimal(str(ec[6])) * Decimal("0.88") - Decimal(str(ec[7])) - Decimal(str(ec[8])))
        assert float(gm) == SKU_RESULTS[i]["gross_margin_cny"]
        assert (st[2] + st[3] + st[4] + st[5]) == st[6] == SKU_RESULTS[i]["stock_total"]

    # 3. 核验交付物包含5个Sheet、Sheet1汇总公式精准对齐且无错误标记
    assert len(wd_f.sheetnames) == 5
    ws1_check = wd_f["汇总指标与方案总览"]
    assert ws1_check["B4"].value == "2026春季国内育儿国补+同城消费券（纯CNY人民币）"
    assert "COUNTA(" in ws1_check["B5"].value
    assert "A级-核心主推" in ws1_check["B6"].value
    assert "B级-常规观察" in ws1_check["B7"].value
    assert "C级-不予补贴" in ws1_check["B8"].value
    assert "AB4:AB31" in ws1_check["B9"].value
    assert "AVERAGEIF(" in ws1_check["B10"].value and "AC4:AC31" in ws1_check["B10"].value
    assert "X4:X31" in ws1_check["B11"].value and "J4:J31" in ws1_check["B11"].value
    assert ws1_check["B12"].value == "='六大渠道预算分配与审批'!K10"
    assert ws1_check["B15"].value == '=COUNTIF(\'六大渠道预算分配与审批\'!N4:N9,"是(触发总裁办会签)")'

    formula_count = 0
    for sname in wd_f.sheetnames:
        ws = wd_f[sname]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    for err_tok in ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A"):
                        assert err_tok not in val
    assert formula_count >= 250, f"公式数量偏少: {formula_count}"
    return formula_count


formula_cnt = verify_from_disk()


# ============ 10. 写入 stats.json ============
avg_final_sub = f2(sum(Decimal(str(r["final_sub"])) for r in SKU_RESULTS if r["eligible"] == "通过") / Decimal(len(a_skus) + len(b_skus)))

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "activity_period": ACT_PERIOD,
        "hist_period": HIST_PERIOD,
        "currency": "CNY",
        "budget_total_cny": float(BUDGET_TOTAL),
        "channels_count": len(ch_state),
        "skus_total": len(SKU_RESULTS),
        "rules_count": len(RULES_DEF),
        "fin_lines_count": len(FIN_LINES),
        "deliverable_file": DEL_FILENAME,
        "deliverable_sheets": len(wb_del.sheetnames),
        "deliverable_formula_count": formula_cnt,
    },
    "sku_summary": {
        "tier_counts": {
            "A级-核心主推": len(a_skus),
            "B级-常规观察": len(b_skus),
            "C级-不予补贴": len(c_skus),
        },
        "eligible_total": len(a_skus) + len(b_skus),
        "eligible_gb_whitelist": len(gb_eligible),
        "avg_eligible_final_sub_cny": avg_final_sub,
        "a_tier_skus": [r["sku"] for r in a_skus],
        "b_tier_skus": [r["sku"] for r in b_skus],
        "c_tier_skus": [
            {"sku": r["sku"], "name": r["name"], "reasons": r["tier_note"]}
            for r in c_skus
        ],
        "anti_arbitrage_capped_skus": [
            {"sku": r["sku"], "name": r["name"], "ext_rate": r["ext_rate"],
             "theo_sub": r["theo_sub"], "anti_arb_cap": r["anti_arb_cap"],
             "final_sub": r["final_sub"], "min_final_paid": r["min_final_paid"],
             "floor_price": r["floor_price"], "min_paid_ratio": r["min_paid_ratio"]}
            for r in arb_skus
        ],
        "bulky_eligible_skus": [
            {"sku": r["sku"], "name": r["name"], "weight": r["weight"],
             "bulky_cap": r["bulky_cap"], "unit_sub_cap": r["unit_sub_cap"], "final_sub": r["final_sub"],
             "min_final_paid": r["min_final_paid"]}
            for r in bulky_eligible
        ],
        "abs_120_cap_hit_skus": [
            {"sku": r["sku"], "name": r["name"], "margin_cap": r["margin_cap"],
             "unit_sub_cap": r["unit_sub_cap"], "final_sub": r["final_sub"]}
            for r in abs_cap_hit
        ],
        "special_boundary_skus": {
            "expiry_trap": [r for r in SKU_RESULTS if r["sku"] == "BS-200"][0],
            "roi_borderline": [r for r in SKU_RESULTS if r["sku"] == "MB-300"][0],
            "return_downgrade_b": [r for r in SKU_RESULTS if r["sku"] == "SW-60"][0],
            "new_spring_exempt": [r for r in SKU_RESULTS if r["sku"] == "OC-01"][0],
            "medical_zero_ext": [r for r in SKU_RESULTS if r["sku"] == "TP-02"][0],
        },
        "all_skus": SKU_RESULTS,
    },
    "budget_allocation": {
        "hist_total_cny": float(hist_total),
        "budget_total_cny": float(BUDGET_TOTAL),
        "r1_overflow_cny": float(r1_overflow),
        "r2_overflow_cny": float(r2_overflow),
        "l4_sign_threshold": float(L4_SIGN_SHARE),
        "l4_trigger_channels": [s["ch_id"] for s in l4_trigger_chs],
        "channels": [
            {
                "ch_id": s["ch_id"], "ch_name": s["ch_name"],
                "hist_paid": float(s["hist_paid"]), "hist_share": float(s["hist_share"]),
                "r1_raw": float(s["r1_raw"]), "cap": float(s["cap"]),
                "r1_after": float(s["r1_after"]), "r2_raw": float(s["r2_raw"]), "r2_after": float(s["r2_after"]),
                "final_alloc": float(s["alloc"]), "final_share": float(s["final_share"]),
                "capped": s["capped"], "cap_round": s["cap_round"], "l4_sign_trigger": s["l4_sign_trigger"],
                "hist_order_share": s["hist_order_share"], "hist_redeem_rate": s["hist_redeem_rate"],
            }
            for s in ch_state
        ],
    },
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Attachments:", [(fn, os.path.getsize(os.path.join(ATT, fn))) for fn in sorted(os.listdir(ATT))])
print("Deliverables:", [(fn, os.path.getsize(os.path.join(DEL, fn))) for fn in sorted(os.listdir(DEL))])
print(f"Formulas verified in deliverable: {formula_cnt}")
print(f"SKU Tiers: A={len(a_skus)}, B={len(b_skus)}, C={len(c_skus)} (eligible={len(a_skus)+len(b_skus)}, avg_sub=¥{avg_final_sub:.2f})")
print("Anti-arbitrage capped:", [(x["sku"], x["theo_sub"], "->", x["final_sub"]) for x in arb_skus])
print("Bulky eligible:", [(x["sku"], x["bulky_cap"], x["final_sub"]) for x in bulky_eligible])
print("Abs 120 cap hit:", [(x["sku"], x["margin_cap"], x["final_sub"]) for x in abs_cap_hit])
print("C-tier details:")
for r in c_skus:
    print(f"  {r['sku']} ({r['name']}): margin={r['gross_margin_rate']*100:.2f}%, wk={r['stock_weeks']}, age180={r['age_180_ratio']*100:.1f}%, exp_m={r['rem_months']}, roi={r['hist_roi']}, ret={r['hist_ret']*100:.1f}% -> {r['tier_note']}")
print("Budget allocation:")
for s in ch_state:
    print(f"  {s['ch_id']} {s['ch_name']}: hist={s['hist_paid']} ({float(s['hist_share'])*100:.2f}%), r1={s['r1_raw']}, cap={s['cap']}, r2={s['r2_raw']}, final={s['alloc']} ({float(s['final_share'])*100:.2f}%), round={s['cap_round']}, L4={s['l4_sign_trigger']}")
print("L4 triggers:", [s["ch_id"] for s in l4_trigger_chs])
