#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037405202779945 销售订单与回款工作流 > 检查客户信用额度（P1，meta_hit=true）
场景：棉朵BloomBaby 2026年Q1 B2B新客授信准入。13家候选客户
（门店6/经销商3/电商企业采购4，全部人民币元），资质外部查验 +
授信额度上限测算（注册资本/采购规模/同类客户参照三维封顶）+
账期与预付条款核定 + 准入审批建议输出。
与同 s3 姊妹题差异：T4 做 KA 经销商存量额度复核（历史回款修正），
T6 做跨境分销多币种授信；本题为国内新客准入首审，无历史回款数据、无外币。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成明细重算写入 stats.json，不硬编码。
"""
import json
import os
import sys
from datetime import datetime

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402
from openpyxl import Workbook  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title, WRAP  # noqa: E402

TID = "7709037405202779945"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = "2026-03-31"          # 核查基准日
ACCEPT_DEADLINE = "2026-03-25"    # 受理截止

# ============================================================
# 规则参数（附件03 NR-01~08）
# ============================================================
TYPE_YEAR_MIN = {"门店": 2, "经销商": 3, "电商企业": 2}     # NR-01③成立年限门槛
TYPE_PERIOD_CAP = {"门店": 30, "经销商": 45, "电商企业": 30}  # NR-03账期上限（月结天数）
PREMIUM_PERIOD_BONUS = 15          # NR-06优质条款账期上限放宽天数
REG_CAP_RATIO = 0.25               # NR-02 注册资本系数（注册资本×25%）
PROC_CAP_RATIO = 0.50              # NR-02 预计年采购额系数（×50%）
PEER_CAP_RATIO = 1.20              # NR-02 同类客户授信额度中位数放大系数（×120%）
PREPAY_STD, PREPAY_WATCH, PREPAY_PREMIUM = 0.30, 0.40, 0.20  # NR-04/05/06
TIER_SALES, TIER_FIN = 300_000, 1_000_000  # NR-07 审批分档（元）

# 同类客户授信参照（附件03，历史在册客户统计）
PEER = {
    "门店":     {"count": 42, "median": 450_000, "mean": 520_000, "period_med": 30, "prepay_med": 0.30},
    "经销商":   {"count": 26, "median": 1_200_000, "mean": 1_380_000, "period_med": 45, "prepay_med": 0.30},
    "电商企业": {"count": 18, "median": 600_000, "mean": 710_000, "period_med": 30, "prepay_med": 0.30},
}

TYPES = ["门店", "经销商", "电商企业"]

# ============================================================
# 候选客户主数据（附件01/02/04 的输入事实）
# 字段：编号/名称/类型/联系人/申请额度/申请账期/首批意向/年采购/成立年限/
#       注册资本(万元)/企业性质/申请日期/来源渠道/
#       查验：执照/经营范围/食许/失信/涉诉/经营异常/处罚/评级/机构/日期/备注
# ============================================================
CUST = [
    # ---- 门店 ----
    dict(id="C01", name="绿叶母婴连锁（华东）", ctype="门店", contact="王丽华",
         apply=800_000, period_apply=45, first_order=200_000, annual=1_200_000,
         years=5.0, reg_cap_wan=300, nature="民营连锁",
         apply_date="2026-01-08", source="华东线下门店招商",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="B", agency="企查查+天眼查", check_date="2026-01-13",
                    note="华东12家门店连锁，母婴品类占比约七成")),
    dict(id="C02", name="星辰玩具母婴集合店", ctype="门店", contact="陈志强",
         apply=500_000, period_apply=60, first_order=120_000, annual=600_000,
         years=6.0, reg_cap_wan=150, nature="民营门店",
         apply_date="2026-01-15", source="华东线下门店招商",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="1条失信被执行(2023,已执行完毕)", lawsuit="无",
                    abnorm="无", penalty="无", rating="B",
                    agency="企查查+天眼查", check_date="2026-01-21",
                    note="单店转型集合店，失信记录已执行完毕")),
    dict(id="C03", name="安宝贝婴童用品店", ctype="门店", contact="刘芳",
         apply=300_000, period_apply=30, first_order=80_000, annual=250_000,
         years=1.5, reg_cap_wan=50, nature="个体工商户",
         apply_date="2026-01-20", source="华南加盟门店推荐",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="B", agency="企查查", check_date="2026-01-26",
                    note="2024年9月新设门店，处于爬坡期")),
    dict(id="C09", name="国药一致大药房母婴专区", ctype="门店", contact="赵明",
         apply=600_000, period_apply=60, first_order=150_000, annual=900_000,
         years=10.0, reg_cap_wan=2000, nature="国资控股",
         apply_date="2026-03-06", source="KA药房渠道合作",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="A", agency="企查查+天眼查", check_date="2026-03-12",
                    note="国资控股连锁药房，拟设母婴专区")),
    dict(id="C11", name="华东玩具百货有限公司", ctype="门店", contact="孙立群",
         apply=900_000, period_apply=60, first_order=250_000, annual=1_000_000,
         years=9.0, reg_cap_wan=600, nature="民营企业",
         apply_date="2026-03-16", source="玩具百货渠道拓展",
         check=dict(license="有效", scope="不覆盖(玩具/文具/百货/工艺品)", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="B", agency="企查查+启信宝", check_date="2026-03-20",
                    note="主营玩具百货，拟新增母婴品类，经营范围尚未变更")),
    dict(id="C12", name="乐芽母婴生活馆", ctype="门店", contact="周婷",
         apply=180_000, period_apply=45, first_order=45_000, annual=400_000,
         years=4.0, reg_cap_wan=80, nature="民营门店",
         apply_date="2026-03-20", source="社区门店转介绍",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="B", agency="企查查", check_date="2026-03-24",
                    note="社区精品母婴馆，申请额度与采购规模匹配")),
    # ---- 经销商 ----
    dict(id="C04", name="华南母婴批发经销中心", ctype="经销商", contact="黄国栋",
         apply=2_000_000, period_apply=60, first_order=500_000, annual=2_600_000,
         years=8.0, reg_cap_wan=800, nature="民营企业",
         apply_date="2026-02-02", source="区域经销招商",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="A", agency="企查查+天眼查", check_date="2026-02-06",
                    note="华南三省批发分销商，下游门店120家")),
    dict(id="C05", name="西部母婴分销中心", ctype="经销商", contact="马晓峰",
         apply=1_500_000, period_apply=45, first_order=400_000, annual=1_800_000,
         years=3.0, reg_cap_wan=300, nature="民营企业",
         apply_date="2026-02-10", source="西南区域经销招商",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="1条合同纠纷(2024,已了结)",
                    abnorm="无", penalty="无", rating="B",
                    agency="企查查+天眼查", check_date="2026-02-16",
                    note="西南区域新设分销商，成立恰满3年门槛")),
    dict(id="C13", name="金桥母婴连锁", ctype="经销商", contact="吴建军",
         apply=1_600_000, period_apply=60, first_order=450_000, annual=2_000_000,
         years=6.0, reg_cap_wan=500, nature="民营连锁",
         apply_date="2026-03-24", source="华东区域经销推荐",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="1条失信被执行(2025-11立案,未了结)", lawsuit="无",
                    abnorm="无", penalty="无", rating="B",
                    agency="企查查+天眼查", check_date="2026-03-27",
                    note="旗下8家加盟店，失信案件尚在执行期")),
    # ---- 电商企业采购 ----
    dict(id="C06", name="京东棉朵POP店代运营", ctype="电商企业", contact="郑凯文",
         apply=1_000_000, period_apply=30, first_order=300_000, annual=1_400_000,
         years=3.0, reg_cap_wan=100, nature="民营企业",
         apply_date="2026-02-18", source="电商平台企业采购",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无",
                    abnorm="1条(2025-08列入,2025-11已移出)", penalty="无",
                    rating="C", agency="企查查+启信宝", check_date="2026-02-24",
                    note="京东POP店代运营商，经营异常已移出但评级C")),
    dict(id="C07", name="抖音母婴直播机构采购部", ctype="电商企业", contact="冯雪",
         apply=1_200_000, period_apply=60, first_order=350_000, annual=1_600_000,
         years=5.0, reg_cap_wan=200, nature="民营企业",
         apply_date="2026-02-25", source="直播电商企业采购",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无",
                    penalty="1条广告违规处罚(2025-06,已缴清)", rating="B",
                    agency="企查查+天眼查", check_date="2026-03-03",
                    note="头部母婴直播机构，处罚已缴清")),
    dict(id="C08", name="天猫国际母婴店铺运营", ctype="电商企业", contact="何俊杰",
         apply=1_800_000, period_apply=45, first_order=500_000, annual=2_200_000,
         years=7.0, reg_cap_wan=500, nature="民营企业",
         apply_date="2026-03-03", source="跨境电商企业采购",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="A", agency="企查查+天眼查", check_date="2026-03-09",
                    note="天猫国际母婴店运营方，年销额头部")),
    dict(id="C10", name="宝宝树母婴折扣店", ctype="电商企业", contact="罗敏",
         apply=400_000, period_apply=45, first_order=100_000, annual=350_000,
         years=2.0, reg_cap_wan=60, nature="民营企业",
         apply_date="2026-03-11", source="社交电商企业采购",
         check=dict(license="有效", scope="覆盖", food_cert="有效",
                    dishonest="无", lawsuit="无", abnorm="无", penalty="无",
                    rating="C", agency="企查查", check_date="2026-03-17",
                    note="社交电商折扣店，成立恰满2年门槛，评级C")),
]
# 按申请编号排序（门店/经销商/电商混合编号保持 C01..C13 语义序）
CUST.sort(key=lambda c: c["id"])

# 首批意向品类组合与首单日期（附件04）
FIRST_PICKS = {
    "C01": ("纸尿裤NB+奶粉+洗护（引流款+利润款）", "2026-04-20"),
    "C02": ("纸尿裤+洗护+玩具（集合店引流）", "2026-04-25"),
    "C03": ("纸尿裤+辅食（待核查后确定）", "2026-05-10"),
    "C04": ("奶粉+纸尿裤+辅食+出行装备（全品类分销）", "2026-04-15"),
    "C05": ("纸尿裤+奶粉+辅食（西南区域铺货）", "2026-04-28"),
    "C06": ("洗护+玩具+辅食（POP店引流款）", "2026-05-08"),
    "C07": ("洗护+辅食+玩具（直播间引流款）", "2026-05-12"),
    "C08": ("奶粉+纸尿裤+出行装备（跨境店备货）", "2026-04-22"),
    "C09": ("纸尿裤+洗护+辅食（药房渠道适配）", "2026-05-06"),
    "C10": ("纸尿裤+洗护（折扣引流）", "2026-05-18"),
    "C11": ("玩具+母婴用品（品类适配待确认）", "2026-05-25"),
    "C12": ("纸尿裤+辅食+玩具（社区馆引流）", "2026-05-15"),
    "C13": ("奶粉+纸尿裤（区域铺货）", "2026-05-30"),
}

# ============================================================
# 规则求解（NR-01~08）
# ============================================================
def solve_customer(c):
    """返回逐户判定结果 dict。所有金额单位：元。"""
    ch = c["check"]
    t = c["ctype"]
    # ---- NR-01 资质否决四项底线 ----
    ok_license = ch["license"] == "有效"
    ok_scope = ch["scope"] == "覆盖" and ch["food_cert"] == "有效"
    ok_years = c["years"] >= TYPE_YEAR_MIN[t]
    # 未了结风险：失信未了结 / 涉诉未了结 / 经营异常未了结 / 处罚未了结
    unresolved = (
        "未了结" in ch["dishonest"] or "未了结" in ch["lawsuit"]
        or ("已移出" not in ch["abnorm"] and ch["abnorm"] != "无")
        or ("已缴清" not in ch["penalty"] and ch["penalty"] != "无")
    )
    ok_clean = not unresolved
    nr01_pass = ok_license and ok_scope and ok_years and ok_clean
    reject_reasons = []
    if not ok_license:
        reject_reasons.append("营业执照无效")
    if not ok_scope:
        reject_reasons.append("经营范围不覆盖母婴用品/食品经营")
    if not ok_years:
        reject_reasons.append(f"成立年限{c['years']}年<{TYPE_YEAR_MIN[t]}年门槛")
    if not ok_clean:
        reject_reasons.append("存在未了结失信/涉诉/经营异常/行政处罚")

    # ---- NR-06 优质条款（国资/央企控股或上市公司）----
    premium = c["nature"] in ("国资控股", "央企控股", "上市公司控股")

    # ---- NR-05 观察名单：已了结不良记录 或 行业评级C/D ----
    resolved_bad = (
        ch["dishonest"] != "无" or ch["lawsuit"] != "无"
        or ch["abnorm"] != "无" or ch["penalty"] != "无"
    )
    watchlist = resolved_bad or ch["rating"] in ("C", "D")

    # ---- NR-02 授信额度上限：四项取最小 ----
    cap_reg = c["reg_cap_wan"] * 10_000 * REG_CAP_RATIO      # 注册资本(万元)→元×25%
    cap_proc = c["annual"] * PROC_CAP_RATIO                  # 预计年采购额×50%
    cap_peer = PEER[t]["median"] * PEER_CAP_RATIO            # 同类中位×120%
    caps = {"申请额度": c["apply"], "注册资本系数": cap_reg,
            "采购规模系数": cap_proc, "同类客户参照": cap_peer}
    binding = min(caps, key=lambda k: caps[k])
    approved = int(round(caps[binding]))
    full_approval = approved == c["apply"]

    # ---- NR-03 账期核定 ----
    period_cap = TYPE_PERIOD_CAP[t] + (PREMIUM_PERIOD_BONUS if premium else 0)
    period_exec = min(c["period_apply"], period_cap)

    # ---- NR-04/05/06 预付比例与金额（基数=首批意向订单额）----
    if watchlist:
        prepay_ratio, prepay_rule = PREPAY_WATCH, "NR-05观察名单40%"
    elif premium:
        prepay_ratio, prepay_rule = PREPAY_PREMIUM, "NR-06优质条款20%"
    else:
        prepay_ratio, prepay_rule = PREPAY_STD, "NR-04常规30%"
    prepay_amt = round(c["first_order"] * prepay_ratio)

    # ---- NR-07 审批权限 ----
    if not nr01_pass:
        approver = "风控委员会备案"
    elif premium:
        approver = "总经理审批"
    elif approved <= TIER_SALES:
        approver = "销售总监审批"
    elif approved <= TIER_FIN:
        approver = "财务总监审批"
    else:
        approver = "总经理审批"

    # ---- 结论分类 ----
    if not nr01_pass:
        conclusion = "拒绝"
        reason = "；".join(reject_reasons) + "（NR-01）"
    elif premium:
        conclusion = "批准(优质条款)"
        reason = (f"国资控股适用NR-06：账期上限放宽至月结{period_cap}天、"
                  f"预付{int(prepay_ratio*100)}%、总经理审批；"
                  f"额度=min四项={approved:,.0f}元（{binding}封顶）")
    elif full_approval:
        conclusion = "批准(全额)"
        reason = (f"申请额度{c['apply']:,.0f}元≤四项上限，按申请额批准；"
                  f"NR-02测算上限={min(cap_reg, cap_proc, cap_peer):,.0f}元")
    else:
        conclusion = "批准(限额)"
        reason = (f"申请{c['apply']:,.0f}元→批准{approved:,.0f}元，"
                  f"{binding}封顶（NR-02）")
        if watchlist:
            reason += "；观察名单(NR-05)：预付上浮40%、季度复评"

    return dict(
        nr01_pass=nr01_pass, reject_reasons=reject_reasons,
        checks=dict(license=ok_license, scope=ok_scope, years=ok_years, clean=ok_clean),
        premium=premium, watchlist=watchlist,
        caps=caps, binding=binding, approved=approved, full_approval=full_approval,
        period_cap=period_cap, period_exec=period_exec,
        prepay_ratio=prepay_ratio, prepay_rule=prepay_rule, prepay_amt=prepay_amt,
        approver=approver, conclusion=conclusion, reason=reason,
    )


for c in CUST:
    c["r"] = solve_customer(c)

APPROVED = [c for c in CUST if c["r"]["nr01_pass"]]
REJECTED = [c for c in CUST if not c["r"]["nr01_pass"]]
WATCHLIST = [c for c in CUST if c["r"]["watchlist"] and c["r"]["nr01_pass"]]
PREMIUMS = [c for c in CUST if c["r"]["premium"] and c["r"]["nr01_pass"]]
FULL = [c for c in CUST if c["r"]["full_approval"]]
LIMITED = [c for c in CUST if c["r"]["nr01_pass"] and not c["r"]["full_approval"]
           and not c["r"]["premium"]]

TOTAL_APPROVED = sum(c["r"]["approved"] for c in APPROVED)
TOTAL_PREPAY = sum(c["r"]["prepay_amt"] for c in APPROVED)
TOTAL_FIRST = sum(c["first_order"] for c in APPROVED)

# ============================================================
# xlsx 写表助手
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths, notes=None, freeze=4):
    if len(wb.worksheets) == 1 and wb.active.title == "Sheet" and wb.active.max_row == 1:
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    for r, row in enumerate(rows, 4):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, 3)
    ws.freeze_panes = f"A{freeze}"
    return ws


def new_wb():
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def fmt_pct(x):
    return f"{x*100:.0f}%"


# ============================================================
# 附件01 授信申请清单
# ============================================================
wb = new_wb()
rows1 = []
for c in CUST:
    rows1.append([c["id"], c["name"], c["ctype"], c["contact"], c["apply"],
                  c["period_apply"], c["first_order"], c["annual"],
                  c["years"], c["reg_cap_wan"], c["nature"],
                  c["apply_date"], c["source"]])
write_table(wb, "授信申请清单",
            f"{BRAND} · 财务法务部 · 附件01 新客户授信申请清单（受理截止{ACCEPT_DEADLINE}）",
            ["申请编号", "客户名称", "客户类型", "联系人", "申请授信额度(元)",
             "申请账期(月结天数)", "首批意向订单额(元)", "预计年采购额(元)",
             "成立年限(年)", "注册资本(万元)", "企业性质", "申请日期", "来源渠道"],
            rows1,
            [10, 26, 10, 9, 14, 15, 16, 15, 12, 13, 11, 12, 18],
            notes=["口径说明：①申请授信额度为客户申请的首年授信额度上限（人民币元）；"
                   "②预计年采购额为客户承诺的首年采购计划额（税前批发口径），用于NR-02额度测算；"
                   "③申请账期为客户希望的结算账期（月结天数）；④成立年限与企业性质以营业执照为准；"
                   "⑤注册资本单位为万元；⑥客户类型分门店/经销商/电商企业采购三类；"
                   "⑦本表为申请人自述口径，资质以附件02外部查验为准。"])
wb.save(os.path.join(ATT, "附件01_授信申请清单.xlsx"))

# ============================================================
# 附件02 外部资质查验结果
# ============================================================
wb = new_wb()
rows2 = []
for c in CUST:
    ch = c["check"]
    rows2.append([c["id"], c["name"], ch["license"], ch["scope"], ch["food_cert"],
                  ch["dishonest"], ch["lawsuit"], ch["abnorm"], ch["penalty"],
                  ch["rating"], ch["agency"], ch["check_date"], ch["note"]])
write_table(wb, "资质查验",
            f"{BRAND} · 附件02 外部资质查验结果（信用专员委托第三方查验，2026-01~03月）",
            ["申请编号", "客户名称", "营业执照状态", "经营范围覆盖母婴", "食品经营许可证",
             "失信被执行记录", "涉诉记录", "经营异常记录", "行政处罚记录",
             "行业评级", "查验机构", "查验日期", "查验备注"],
            rows2,
            [10, 26, 11, 22, 12, 26, 24, 24, 24, 9, 15, 12, 46],
            notes=["口径说明：①查验范围：营业执照、经营范围、食品经营许可证、失信被执行人、"
                   "涉诉、经营异常、行政处罚、行业评级；②“已了结/已执行完毕/已移出/已缴清”"
                   "不视为未了结风险，但触发NR-05观察名单；③行业评级为第三方机构综合评级"
                   "（A优/B良/C中/D差）；④查验结果为准入核查唯一外部证据来源，"
                   "申请人自述不作为依据；⑤查验快照截至各客户查验日期。"])
wb.save(os.path.join(ATT, "附件02_外部资质查验结果.xlsx"))

# ============================================================
# 附件03 授信政策与准入规则 + 同类客户参照 + 判定矩阵
# ============================================================
wb = new_wb()
write_table(wb, "准入规则",
            f"{BRAND} · 财务法务部 · 附件03 新客户授信准入规则（NR-01~08，2026版）",
            ["规则编号", "规则名称", "规则内容"],
            [
                ["NR-01", "资质否决底线",
                 "同时满足以下全部条件方可进入授信评审：①营业执照有效（未吊销/注销/失效）；"
                 "②经营范围覆盖母婴用品/婴童用品/食品经营，经营奶粉/辅食类目须持有效食品经营许可证；"
                 "③成立年限≥类型门槛（门店≥2年、经销商≥3年、电商企业采购≥2年）；"
                 "④无法人失信被执行人未了结记录、无未了结重大涉诉、无未了结经营异常、无未了结行政处罚"
                 "（已了结/已执行完毕/已移出/已缴清不视为未了结）。任一不满足→直接拒绝，不进入额度测算。"],
                ["NR-02", "首年授信额度上限",
                 "批准授信额度=min(申请授信额度, 注册资本×25%, 预计年采购额×50%, "
                 "同类客户授信额度中位数×120%)，四项取最小。批准额度可低于申请额度（限额批准）；"
                 "同类客户参照取附件03“同类客户参照”表按客户类型对应中位数。"],
                ["NR-03", "账期上限",
                 "执行账期=min(申请账期, 类型账期上限)；类型账期上限：门店月结30天、"
                 "经销商月结45天、电商企业采购月结30天；申请账期更短按申请执行。"],
                ["NR-04", "预付条款",
                 "首批意向订单预付比例：常规客户30%（基数=首批意向订单额，附件04）；"
                 "预付金额=首批意向订单额×预付比例，预付到账后方可放行首批订单。"],
                ["NR-05", "观察名单",
                 "外部查验存在已了结不良记录（失信已执行完毕/涉诉已了结/经营异常已移出/"
                 "行政处罚已缴清）或行业评级C/D的客户，列入首年观察名单：首批预付比例上浮至40%，"
                 "授信首年有效期内按季度复评。"],
                ["NR-06", "优质条款",
                 "国资/央企控股或上市公司控股客户适用优质条款：账期上限在NR-03基础上放宽15天、"
                 "首批预付比例降至20%、审批层级总经理。客户同时触发NR-05观察名单时，"
                 "预付比例从严按40%执行。"],
                ["NR-07", "审批权限",
                 "批准授信额度≤30万元→销售总监审批；>30万元且≤100万元→财务总监审批；"
                 ">100万元→总经理审批；适用NR-06优质条款→总经理审批（不受金额分档限制）；"
                 "NR-01拒绝→风控委员会备案。"],
                ["NR-08", "有效期与复议",
                 "批准授信自授信协议生效日起首年有效期12个月，期满按回款表现复评；"
                 "观察名单客户按季度复评；NR-01拒绝客户在满足全部底线条件后可重新申请，"
                 "建议在条件满足后6个月内提出。"],
            ],
            [12, 18, 100],
            notes=["口径说明：①NR-01为否决项，先于额度测算执行；②NR-02~04为批准参数，"
                   "NR-05~07为附加条件与审批；③规则冲突时按编号顺序从严执行"
                   "（先否决→再限额→再附加条件→再审批）；④全部金额单位为人民币元，"
                   "注册资本原始单位为万元，测算时换算为元。"])
# 同类客户参照
write_table(wb, "同类客户参照",
            f"{BRAND} · 附件03 同类客户授信参照（2025年度在册客户统计，财务部确认）",
            ["客户类型", "在册授信客户数", "授信额度中位数(元)", "授信额度均值(元)",
             "账期中位(月结天数)", "预付比例中位", "参照说明"],
            [[t, PEER[t]["count"], PEER[t]["median"], PEER[t]["mean"],
              PEER[t]["period_med"], fmt_pct(PEER[t]["prepay_med"]),
              "仅授信额度中位数参与NR-02测算，其余列作参照背景"]
             for t in TYPES],
            [12, 16, 18, 16, 18, 14, 40],
            notes=["同类客户参照=2025年度已授信在册客户按客户类型统计；"
                   "NR-02测算取中位数×120%作为第四项上限；"
                   "账期中位/预付比例中位仅作市场参照，不参与本次规则测算。"],
            freeze=3)
# 判定矩阵速查
write_table(wb, "判定矩阵速查",
            f"{BRAND} · 附件03 准入判定矩阵速查（NR-01~08汇总）",
            ["步骤", "判定内容", "规则", "输出"],
            [
                [1, "资质否决", "NR-01：执照有效+经营范围覆盖+成立年限达标+无未了结风险",
                 "通过→进入额度测算；任一不满足→拒绝"],
                [2, "授信额度", "NR-02：min(申请额度,注册资本×25%,年采购额×50%,同类中位×120%)",
                 "批准授信额度（可低于申请额）"],
                [3, "账期核定", "NR-03：min(申请账期,类型上限30/45/30)；NR-06优质+15天",
                 "执行账期（月结天数）"],
                [4, "预付条款", "NR-04：首批意向×30%；NR-05观察名单40%；NR-06优质20%",
                 "首批预付比例与金额"],
                [5, "观察名单", "NR-05：已了结不良记录或评级C/D",
                 "观察名单标记+季度复评"],
                [6, "审批权限", "NR-07：≤30万销售总监/>30万≤100万财务总监/>100万总经理/优质总经理/拒绝风控委员会",
                 "审批层级"],
                [7, "有效期与复议", "NR-08：首年12个月；观察名单季度复评；拒绝可复议",
                 "授信有效期与复议路径"],
            ],
            [8, 14, 70, 40],
            notes=["本表为规则速查，与规则正文冲突时以规则正文为准。"],
            freeze=3)
wb.save(os.path.join(ATT, "附件03_授信政策与准入规则.xlsx"))

# ============================================================
# 附件04 推荐与首批意向
# ============================================================
wb = new_wb()
rows4 = []
for c in CUST:
    pick, first_date = FIRST_PICKS[c["id"]]
    note = ""
    if not c["r"]["nr01_pass"]:
        note = "资质存疑，建议暂缓首批订单直至核查结论"
    elif c["r"]["watchlist"]:
        note = "观察名单客户，首批订单须预付40%后放行"
    elif c["r"]["premium"]:
        note = "优质条款客户，预付20%，须总经理审批"
    rows4.append([c["id"], c["name"], c["ctype"], pick, c["first_order"],
                  first_date, c["source"], note])
write_table(wb, "推荐与意向",
            f"{BRAND} · 附件04 新客户推荐与首批意向订单（销售运营中心{ACCEPT_DEADLINE}版）",
            ["申请编号", "客户名称", "客户类型", "意向品类组合", "首批意向订单额(元)",
             "预计首单日期", "来源渠道", "备注"],
            rows4,
            [10, 26, 10, 40, 16, 12, 18, 40],
            notes=["口径说明：①首批意向订单额为客户计划首笔订单金额（人民币元），"
                   "不计入授信额度测算，仅作商务参考与预付基数（NR-04）；"
                   "②意向品类为客户计划主推品类组合；③备注列为销售运营中心提示，"
                   "不构成准入结论，准入判定以NR-01~08为准。"])
wb.save(os.path.join(ATT, "附件04_推荐与首批意向.xlsx"))

# ============================================================
# 附件05 审批流程与材料清单
# ============================================================
wb = new_wb()
write_table(wb, "审批流程",
            f"{BRAND} · 附件05 新客户授信审批流程（SOP-CREDIT-NEW-2026）",
            ["步骤", "工作内容", "责任人", "时限", "输出物"],
            [
                [1, "接收授信申请并初审材料完整性", "销售运营中心", "申请后2个工作日", "《授信申请受理单》"],
                [2, "委托第三方外部资质查验（执照/经营范围/失信/涉诉/经营异常/处罚/评级）", "信用专员", "受理后3个工作日", "《外部资质查验报告》（附件02）"],
                [3, "NR-01资质否决前置判定（四项底线）", "信用专员", "查验后1个工作日", "《资质否决判定单》"],
                [4, "NR-02~06额度/账期/预付/观察名单/优质条款测算", "信用专员+财务分析师", "判定后2个工作日", "《授信测算底稿》"],
                [5, "NR-07分级审批（销售总监/财务总监/总经理/风控委员会）", "按权限逐级", "测算后3个工作日", "《授信审批单》"],
                [6, "授信协议签订与额度生效", "法务+财务", "审批后5个工作日", "《授信协议》"],
                [7, "首批订单预付收款核验后放行", "信贷运营", "订单到账后", "《首批订单放行单》"],
            ],
            [8, 55, 22, 14, 26],
            notes=["口径说明：①全流程目标15个工作日内完成；②NR-01否决项在第3步前置执行，"
                   "拒绝客户直接进入风控委员会备案，不进入额度测算；③授信额度自授信协议生效日起算，"
                   "首年有效期12个月（NR-08）；④首批订单须按NR-04/05/06预付比例收款后放行。"])
write_table(wb, "申报材料清单",
            f"{BRAND} · 新客户授信申报材料清单（D1~D8）",
            ["编号", "材料名称", "对应规则", "提交形式"],
            [
                ["D1", "营业执照副本（加盖公章）", "NR-01", "纸质+扫描件"],
                ["D2", "法人身份证明及授权委托书", "NR-01", "扫描件"],
                ["D3", "食品经营许可证（经营奶粉/辅食类目所需）", "NR-01", "扫描件"],
                ["D4", "近6个月银行流水或纳税证明", "NR-02", "扫描件"],
                ["D5", "预计年采购计划及首批意向订单说明", "NR-02/NR-04", "扫描件"],
                ["D6", "失信/涉诉/经营异常/行政处罚自查声明", "NR-01/NR-05", "签字盖章扫描件"],
                ["D7", "行业资质证书（母婴店备案/3C等，适用时提供）", "NR-01", "扫描件"],
                ["D8", "授信申请表（签字盖章）", "全部", "纸质+扫描件"],
            ],
            [8, 48, 14, 20],
            notes=["材料缺项视为申请不完整，补正期限5个工作日；D3为经营食品类目客户必备；"
                   "D6自查声明须与附件02外部查验结果核对，不一致以外部查验为准。"],
            freeze=3)
wb.save(os.path.join(ATT, "附件05_审批流程与材料清单.xlsx"))

# ============================================================
# 交付物：新客户授信准入审批建议表.xlsx
# ============================================================
wb = new_wb()

# Sheet1 审批结论汇总
write_table(wb, "审批结论汇总",
            f"{BRAND} · 新客户授信准入审批建议表（核查基准日{BASE_DATE}）",
            ["审批结论", "客户数", "判定口径", "授信额度规则", "账期规则", "预付比例", "审批层级"],
            [
                ["批准（全额）", len(FULL), "NR-01资质核验通过+申请额度≤四项上限",
                 "min(申请额度,注册资本×25%,年采购额×50%,同类中位×120%)",
                 "min(申请账期,类型上限)", "首批意向×30%", "按NR-07权限"],
                ["批准（限额）", len(LIMITED), "NR-01通过+NR-02四项封顶取最小",
                 "同上，批准额度<申请额度", "同上", "首批意向×30%（观察名单40%）", "按NR-07权限"],
                ["批准（优质条款）", len(PREMIUMS), "国资/央企控股+NR-06优质条款",
                 "同上", "类型上限+15天", "首批意向×20%", "总经理审批"],
                ["拒绝", len(REJECTED), "NR-01四项底线任一不满足",
                 "—", "—", "—", "风控委员会备案"],
            ],
            [16, 9, 34, 52, 22, 26, 16],
            notes=[f"核查口径：NR-01~08（附件03）；受理{len(CUST)}家；"
                   f"批准{len(APPROVED)}家（全额{len(FULL)}+限额{len(LIMITED)}+优质{len(PREMIUMS)}）、"
                   f"拒绝{len(REJECTED)}家；观察名单{len(WATCHLIST)}家；"
                   f"批准授信额度合计{TOTAL_APPROVED:,.0f}元，"
                   f"首批预付合计{TOTAL_PREPAY:,.0f}元。"],
            freeze=4)

# Sheet2 逐户审批明细
rows_d = []
for c in CUST:
    r = c["r"]
    if r["nr01_pass"]:
        rows_d.append([c["id"], c["name"], c["ctype"], c["apply"], r["approved"],
                       c["period_apply"], r["period_exec"], fmt_pct(r["prepay_ratio"]),
                       r["prepay_amt"], "是" if r["watchlist"] else "否",
                       "是" if r["premium"] else "否", r["approver"],
                       r["conclusion"], r["reason"]])
    else:
        rows_d.append([c["id"], c["name"], c["ctype"], c["apply"], "—",
                       c["period_apply"], "—", "—", "—", "—", "—",
                       "风控委员会备案", "拒绝", r["reason"]])
write_table(wb, "逐户审批明细",
            f"{BRAND} · 逐户审批明细（金额单位：元；预付金额=首批意向订单额×预付比例）",
            ["申请编号", "客户名称", "客户类型", "申请授信额度", "批准授信额度",
             "申请账期", "执行账期", "首批预付比例", "首批预付金额",
             "观察名单", "优质条款", "审批层级", "审批结论", "判定理由"],
            rows_d,
            [10, 26, 10, 13, 13, 10, 10, 12, 13, 9, 9, 14, 14, 60],
            notes=["口径说明：①批准授信额度=min(申请额度,注册资本×25%,预计年采购额×50%,"
                   "同类客户授信额度中位数×120%)（NR-02）；②执行账期=min(申请账期,"
                   "类型上限30/45/30天)，优质条款上限+15天（NR-03/NR-06）；"
                   "③首批预付比例：常规30%、观察名单40%、优质条款20%（NR-04/05/06），"
                   "预付金额=首批意向订单额（附件04）×比例；④观察名单=NR-05；"
                   "⑤优质条款=NR-06国资/央企/上市公司控股；⑥审批层级=NR-07。"],
            freeze=4)

# Sheet3 资质核验明细（NR-01）
rows_q = []
for c in CUST:
    ch = c["check"]
    ck = c["r"]["checks"]
    rows_q.append([c["id"], c["name"], c["ctype"],
                   "通过" if ck["license"] else "不通过",
                   "通过" if ck["scope"] else "不通过",
                   "通过" if ck["years"] else "不通过",
                   "通过" if ck["clean"] else "不通过",
                   "通过" if c["r"]["nr01_pass"] else "拒绝",
                   c["r"]["reason"] if not c["r"]["nr01_pass"] else "—"])
write_table(wb, "资质核验明细",
            f"{BRAND} · NR-01资质否决核验明细（四项底线）",
            ["申请编号", "客户名称", "客户类型", "①营业执照有效", "②经营范围覆盖+食许有效",
             "③成立年限达标", "④无未了结风险", "NR-01结论", "备注"],
            rows_q,
            [10, 26, 10, 14, 20, 13, 14, 10, 50],
            notes=["口径说明：①营业执照有效=未吊销/注销/失效；②经营范围覆盖母婴用品/"
                   "食品经营且食品经营许可证有效；③成立年限≥类型门槛（门店2年/经销商3年/"
                   "电商企业2年）；④无法人失信被执行未了结、无未了结涉诉/经营异常/行政处罚"
                   "（已了结/已执行完毕/已移出/已缴清不视为未了结）；"
                   "任一不通过→NR-01拒绝，不进入额度测算。查验依据=附件02。"],
            freeze=4)

# Sheet4 额度与条款测算
rows_m = []
for c in CUST:
    r = c["r"]
    if r["nr01_pass"]:
        rows_m.append([c["id"], c["name"], c["ctype"], c["apply"],
                       round(c["reg_cap_wan"] * 10_000 * REG_CAP_RATIO),
                       round(c["annual"] * PROC_CAP_RATIO),
                       round(PEER[c["ctype"]]["median"] * PEER_CAP_RATIO),
                       r["approved"], r["binding"],
                       c["period_apply"], r["period_cap"], r["period_exec"],
                       fmt_pct(r["prepay_ratio"]), r["prepay_amt"],
                       c["first_order"]])
    else:
        rows_m.append([c["id"], c["name"], c["ctype"], c["apply"], "—", "—", "—",
                       "—", "NR-01拒绝未测算", "—", "—", "—", "—", "—", "—"])
write_table(wb, "额度与条款测算",
            f"{BRAND} · NR-02~06额度/账期/预付测算明细",
            ["申请编号", "客户名称", "客户类型", "申请额度", "上限①注册资本×25%",
             "上限②年采购额×50%", "上限③同类中位×120%", "批准额度", "封顶项",
             "申请账期", "账期上限", "执行账期", "预付比例", "预付金额",
             "首批意向订单额"],
            rows_m,
            [10, 26, 10, 13, 16, 15, 16, 13, 14, 10, 10, 10, 10, 11, 15],
            notes=["口径说明：①批准额度=min(申请额度,注册资本×25%,预计年采购额×50%,"
                   "同类客户授信额度中位数×120%)，封顶项=取最小值的那一项（NR-02）；"
                   "②注册资本单位万元，测算换算为元；③账期上限=类型上限(门店30/经销商45/"
                   "电商30)+优质条款15天（NR-03/NR-06）；④预付比例：常规30%/观察名单40%/"
                   "优质20%，预付金额=首批意向订单额×比例（NR-04/05/06）；"
                   "⑤NR-01拒绝客户不进入测算。"],
            freeze=4)

# Sheet5 分客户类型汇总
rows_t = []
for t in TYPES:
    sub = [c for c in CUST if c["ctype"] == t]
    ap = [c for c in sub if c["r"]["nr01_pass"]]
    rj = [c for c in sub if not c["r"]["nr01_pass"]]
    rows_t.append([t, len(sub), len(ap), len(rj),
                   sum(c["r"]["approved"] for c in ap),
                   sum(c["r"]["prepay_amt"] for c in ap),
                   sum(1 for c in ap if c["r"]["watchlist"]),
                   sum(1 for c in ap if c["r"]["premium"])])
rows_t.append(["合计", len(CUST), len(APPROVED), len(REJECTED),
               TOTAL_APPROVED, TOTAL_PREPAY, len(WATCHLIST), len(PREMIUMS)])
write_table(wb, "分客户类型汇总",
            f"{BRAND} · 分客户类型汇总（金额单位：元）",
            ["客户类型", "受理数", "批准数", "拒绝数", "批准授信额度合计",
             "首批预付合计", "观察名单数", "优质条款数"],
            rows_t,
            [12, 9, 9, 9, 18, 15, 12, 12],
            notes=["客户类型=门店/经销商/电商企业采购；批准授信额度合计为批准口径"
                   "（含全额/限额/优质条款），拒绝客户不计入；"
                   "首批预付合计=各批准客户首批意向订单额×适用预付比例之和。"],
            freeze=4)

# Sheet6 规则与口径说明
rows_n = [
    ["核查基准日", f"{BASE_DATE}；受理截止{ACCEPT_DEADLINE}；外部查验快照截至2026-03-27"],
    ["核查范围", f"{len(CUST)}家新客户授信申请（附件01），覆盖门店/经销商/电商企业采购三类"],
    ["判定规则", "NR-01~08（附件03）；先否决→再限额→再附加条件→再审批，冲突从严"],
    ["NR-01资质否决", "执照有效+经营范围覆盖母婴/食品经营+成立年限≥类型门槛(2/3/2年)+无未了结风险"],
    ["NR-02额度上限", "min(申请额度,注册资本×25%,预计年采购额×50%,同类中位×120%)"],
    ["NR-03账期上限", "门店30天/经销商45天/电商企业30天；申请更短按申请"],
    ["NR-04预付条款", "首批意向订单额×30%（常规）；预付到账后放行首批订单"],
    ["NR-05观察名单", "已了结不良记录或评级C/D→观察名单，预付上浮40%，季度复评"],
    ["NR-06优质条款", "国资/央企/上市公司控股→账期上限+15天、预付20%、总经理审批"],
    ["NR-07审批权限", "≤30万销售总监/>30万≤100万财务总监/>100万总经理/优质总经理/拒绝风控委员会"],
    ["NR-08有效期与复议", "授信首年有效期12个月；观察名单季度复评；拒绝客户满足底线后可重新申请"],
    ["数据口径", "全部金额为人民币元；注册资本单位万元已换算为元；预计年采购额为客户承诺口径；"
     "外部查验为快照口径；首批意向订单额不计入授信额度测算，仅作预付基数"],
    ["复算声明", "本表全部数字可由附件01~05按NR-01~08独立复算"],
]
write_table(wb, "规则与口径说明",
            f"{BRAND} · 准入核查规则执行口径与数据声明",
            ["项目", "说明"],
            rows_n,
            [18, 120],
            notes=["本页为报告口径声明，供审计与复核引用。"],
            freeze=3)

wb.save(os.path.join(DEL, "新客户授信准入审批建议表.xlsx"))

# ============================================================
# stats.json（数字自洽证据）
# ============================================================
def cust_stats(c):
    r = c["r"]
    return {
        "id": c["id"], "name": c["name"], "ctype": c["ctype"],
        "apply": c["apply"], "period_apply": c["period_apply"],
        "first_order": c["first_order"], "annual": c["annual"],
        "years": c["years"], "reg_cap_wan": c["reg_cap_wan"], "nature": c["nature"],
        "nr01_pass": r["nr01_pass"], "reject_reasons": r["reject_reasons"],
        "checks": r["checks"],
        "caps": {k: round(v) for k, v in r["caps"].items()},
        "binding": r["binding"], "approved": r["approved"] if r["nr01_pass"] else None,
        "full_approval": r["full_approval"],
        "period_cap": r["period_cap"], "period_exec": r["period_exec"] if r["nr01_pass"] else None,
        "watchlist": r["watchlist"] if r["nr01_pass"] else False,
        "premium": r["premium"],
        "prepay_ratio": r["prepay_ratio"] if r["nr01_pass"] else None,
        "prepay_amt": r["prepay_amt"] if r["nr01_pass"] else None,
        "approver": r["approver"], "conclusion": r["conclusion"], "reason": r["reason"],
    }


def type_agg(t):
    sub = [c for c in CUST if c["ctype"] == t]
    ap = [c for c in sub if c["r"]["nr01_pass"]]
    return {
        "total": len(sub), "approved": len(ap), "rejected": len(sub) - len(ap),
        "approved_amount": sum(c["r"]["approved"] for c in ap),
        "prepay_total": sum(c["r"]["prepay_amt"] for c in ap),
        "watchlist": sum(1 for c in ap if c["r"]["watchlist"]),
        "premium": sum(1 for c in ap if c["r"]["premium"]),
        "full": sum(1 for c in ap if c["r"]["full_approval"]),
    }


stats = {
    "tid": TID, "brand": BRAND, "base_date": BASE_DATE, "accept_deadline": ACCEPT_DEADLINE,
    "rule_params": {
        "type_year_min": TYPE_YEAR_MIN, "type_period_cap": TYPE_PERIOD_CAP,
        "premium_period_bonus": PREMIUM_PERIOD_BONUS,
        "reg_cap_ratio": REG_CAP_RATIO, "proc_cap_ratio": PROC_CAP_RATIO,
        "peer_cap_ratio": PEER_CAP_RATIO,
        "prepay_std": PREPAY_STD, "prepay_watch": PREPAY_WATCH, "prepay_premium": PREPAY_PREMIUM,
        "tier_sales": TIER_SALES, "tier_fin": TIER_FIN,
    },
    "peer_reference": PEER,
    "summary": {
        "received": len(CUST), "approved": len(APPROVED), "rejected": len(REJECTED),
        "full": len(FULL), "limited": len(LIMITED), "premium": len(PREMIUMS),
        "watchlist": len(WATCHLIST),
        "approved_amount_total": TOTAL_APPROVED,
        "first_order_total": TOTAL_FIRST,
        "prepay_total": TOTAL_PREPAY,
        "by_type": {t: type_agg(t) for t in TYPES},
        "approver_counts": {},
        "binding_counts": {},
        "period_exec_counts": {},
    },
    "customers": [cust_stats(c) for c in CUST],
}
for c in CUST:
    a = c["r"]["approver"]
    stats["summary"]["approver_counts"][a] = stats["summary"]["approver_counts"].get(a, 0) + 1
    if c["r"]["nr01_pass"]:
        b = c["r"]["binding"]
        stats["summary"]["binding_counts"][b] = stats["summary"]["binding_counts"].get(b, 0) + 1
        p = f"月结{c['r']['period_exec']}天"
        stats["summary"]["period_exec_counts"][p] = stats["summary"]["period_exec_counts"].get(p, 0) + 1

with open(os.path.join(TMP, "stats.json"), "w") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"received={len(CUST)} approved={len(APPROVED)} rejected={len(REJECTED)} "
      f"full={len(FULL)} limited={len(LIMITED)} premium={len(PREMIUMS)} watch={len(WATCHLIST)}")
print(f"approved_total={TOTAL_APPROVED:,.0f} prepay_total={TOTAL_PREPAY:,.0f} first_total={TOTAL_FIRST:,.0f}")
print("by_type:", {t: type_agg(t) for t in TYPES})
print("approvers:", stats["summary"]["approver_counts"])
print("bindings:", stats["summary"]["binding_counts"])
print("periods:", stats["summary"]["period_exec_counts"])
for c in CUST:
    r = c["r"]
    print(c["id"], c["ctype"], "apply=", c["apply"], "-> approved=",
          r["approved"] if r["nr01_pass"] else "REJECT",
          "| binding=", r["binding"] if r["nr01_pass"] else "-",
          "| period=", r["period_exec"] if r["nr01_pass"] else "-",
          "| prepay=", r["prepay_amt"] if r["nr01_pass"] else "-",
          "|", r["conclusion"])
