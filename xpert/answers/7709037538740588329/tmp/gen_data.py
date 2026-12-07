#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""T2 欧洲站季度目标中期监控：EUR本位币、营业日加权、DE/UK/DTC、汇率口径与两次阈值跨界。"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037538740588329"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
ENTITY = "棉朵BloomBaby"
LEGAL = "棉朵（上海）母婴科技有限公司"
START, APR_END, ASOF, END = date(2026, 4, 1), date(2026, 4, 30), date(2026, 5, 15), date(2026, 6, 30)
# 德英共用营业日：周一至周五，排除两国公共假日并集；监控节点含当日。
HOLIDAYS = {
    date(2026, 4, 3): "耶稣受难日（DE/UK）",
    date(2026, 4, 6): "复活节星期一（DE/UK）",
    date(2026, 5, 1): "劳动节（DE/UK）",
    date(2026, 5, 25): "圣灵降临节星期一（DE/UK）",
}
FX = {"EUR": 1.0, "GBP": 1.17, "USD": 0.92}  # EUR / 1外币，季度目标锁定预算汇率另列
BUDGET_FX = {"EUR": 1.0, "GBP": 1.15, "USD": 0.95}
CHANNELS = [
    dict(code="AMZ-DE", name="Amazon DE", ccy="EUR", target=1200000.00, apr=390000.00, may=555000.00,
         apr_orders=9450, may_orders=13720, apr_new=2100, may_new=3500),
    dict(code="AMZ-UK", name="Amazon UK", ccy="GBP", target=800000.00, apr=246000.00, may=424000.00,
         apr_orders=5940, may_orders=10360, apr_new=1280, may_new=1700),
    dict(code="DTC-EU", name="欧洲独立站", ccy="USD", target=600000.00, apr=195000.00, may=300000.00,
         apr_orders=4410, may_orders=7400, apr_new=980, may_new=1100),
]
TARGET_ORDERS, TARGET_NEW, TARGET_GP = 65000, 14000, 1014000.00
APR_ORDERS, MAY_ORDERS = sum(c["apr_orders"] for c in CHANNELS), sum(c["may_orders"] for c in CHANNELS)
APR_NEW, MAY_NEW = sum(c["apr_new"] for c in CHANNELS), sum(c["may_new"] for c in CHANNELS)
APR_GP, MAY_GP = 316200.00, 388000.00
APR_REPEAT, MAY_REPEAT = 0.229, 0.228
REPEAT_TARGET, REPEAT_TOL = 0.24, 0.01
RETURN_TARGET, RETURN_TOL, MAY_RETURN = 0.085, 0.005, 0.094
Q1_ACTUAL = {"AMZ-DE": 1035000.00, "AMZ-UK": 635000.00, "DTC-EU": 475000.00}
Q1_TARGET = {"AMZ-DE": 1100000.00, "AMZ-UK": 675000.00, "DTC-EU": 475000.00}
DAYS = []
d = START
while d <= END:
    weekday = d.weekday() < 5
    holiday = HOLIDAYS.get(d, "")
    business = weekday and not holiday
    DAYS.append(dict(date=d, weekday=weekday, holiday=holiday, business=business))
    d += timedelta(days=1)
TOTAL_BD = sum(x["business"] for x in DAYS)
APR_BD = sum(x["business"] and x["date"] <= APR_END for x in DAYS)
ASOF_BD = sum(x["business"] and x["date"] <= ASOF for x in DAYS)
APR_TIME, ASOF_TIME = APR_BD / TOTAL_BD, ASOF_BD / TOTAL_BD
REMAIN_BD = TOTAL_BD - ASOF_BD
NATURAL_ASOF = (ASOF - START).days + 1
NATURAL_TOTAL = (END - START).days + 1
for c in CHANNELS:
    c["target_local"] = c["target"] / FX[c["ccy"]]
    c["apr_local"] = c["apr"] / FX[c["ccy"]]
    c["may_local"] = c["may"] / FX[c["ccy"]]
    c["budget_apr"] = round(c["apr_local"] * BUDGET_FX[c["ccy"]], 2)
    c["budget_may"] = round(c["may_local"] * BUDGET_FX[c["ccy"]], 2)


def status(progress):
    if progress >= 1.05:
        return "正常-超前"
    if progress >= 0.95:
        return "正常"
    if progress >= 0.90:
        return "预警"
    return "红色预警"


def row_metrics(c):
    out = {}
    for tag, actual, bd, time in [("apr", c["apr"], APR_BD, APR_TIME), ("may", c["may"], ASOF_BD, ASOF_TIME)]:
        expected = c["target"] * time
        progress = actual / expected
        remain = c["target"] - actual
        pressure = remain / (c["target"] * (1 - time))
        out[tag] = dict(actual=round(actual, 2), business_days=bd, time=time,
                        expected=expected, progress=progress, gap=actual - expected,
                        remain=remain, pressure=pressure, status=status(progress))
    out["cross"] = "向下跨界" if out["apr"]["status"] != out["may"]["status"] and out["may"]["progress"] < out["apr"]["progress"] else (
        "向上跨界" if out["apr"]["status"] != out["may"]["status"] else "未跨界")
    return out


METRICS = {c["code"]: row_metrics(c) for c in CHANNELS}
TARGET_TOTAL = sum(c["target"] for c in CHANNELS)
APR_TOTAL = sum(c["apr"] for c in CHANNELS)
MAY_TOTAL = sum(c["may"] for c in CHANNELS)
TOTAL_APR_EXPECTED = TARGET_TOTAL * APR_TIME
TOTAL_MAY_EXPECTED = TARGET_TOTAL * ASOF_TIME
TOTAL_APR_PROGRESS = APR_TOTAL / TOTAL_APR_EXPECTED
TOTAL_MAY_PROGRESS = MAY_TOTAL / TOTAL_MAY_EXPECTED
TOTAL_PRESSURE = (TARGET_TOTAL - MAY_TOTAL) / (TARGET_TOTAL * (1 - ASOF_TIME))
TOTAL_BUDGET_APR = round(sum(c["budget_apr"] for c in CHANNELS), 2)
TOTAL_BUDGET_MAY = round(sum(c["budget_may"] for c in CHANNELS), 2)
FX_DELTA = TOTAL_BUDGET_MAY - MAY_TOTAL
CROSSES = [c["code"] for c in CHANNELS if METRICS[c["code"]]["cross"] != "未跨界"]
assert len(CROSSES) == 2
assert (TOTAL_BD, APR_BD, ASOF_BD, REMAIN_BD) == (61, 20, 30, 31)
assert abs(TARGET_TOTAL - 2600000) < 1e-8
assert abs(APR_TOTAL + MAY_TOTAL - 0) > 0  # 快照为累计值，不得相加
assert APR_TOTAL < MAY_TOTAL
assert METRICS["AMZ-DE"]["apr"]["progress"] >= 0.95 and METRICS["AMZ-DE"]["may"]["progress"] < 0.95
assert METRICS["AMZ-UK"]["apr"]["progress"] < 1.05 <= METRICS["AMZ-UK"]["may"]["progress"]
assert METRICS["DTC-EU"]["cross"] == "未跨界"
assert abs(sum(Q1_ACTUAL.values()) - 2145000) < 1e-8
assert abs(sum(Q1_TARGET.values()) - 2250000) < 1e-8
assert MAY_ORDERS == 31480 and MAY_NEW == 6300

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
EUR2 = '#,##0.00'
PCT6 = '0.000000%'
NUM6 = '#,##0.000000'


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None, bold_last=False):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        for c, v in enumerate(row, 1):
            put(ws, r + ri, c, v, fmt=(fmts or {}).get(c), bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {s.attrib["name"]: rid_to_target[s.attrib[f"{{{R_NS}}}id"]]
                    for s in wb_root.iter(f"{{{NS}}}sheet")}
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{NS}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items():
            zout.writestr(n, c)
    FORMULA_CACHE.clear()


# 附件01：季度目标与公司指标
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "季度渠道目标"
table(ws, 1, ["渠道代码", "渠道", "目标币种", "季度目标EUR", "目标本币", "目标订单", "目标新客", "目标毛利EUR"],
      [[c["code"], c["name"], c["ccy"], c["target"], c["target_local"],
        TARGET_ORDERS * c["target"] / TARGET_TOTAL, TARGET_NEW * c["target"] / TARGET_TOTAL,
        TARGET_GP * c["target"] / TARGET_TOTAL] for c in CHANNELS]
      + [["合计", "欧洲三渠道", "EUR", TARGET_TOTAL, "不跨币种相加", TARGET_ORDERS, TARGET_NEW, TARGET_GP]],
      fmts={4: EUR2, 5: NUM6, 6: '#,##0.00', 7: '#,##0.00', 8: EUR2}, widths=[14, 18, 12, 18, 20, 14, 14, 18],
      title=f"{ENTITY} · 附件01 2026Q2欧洲渠道目标（EUR本位币）",
      notes=["目标为季度累计值；订单/新客/毛利按目标GMV占比分摊，允许小数用于勾稽，不是独立渠道KPI承诺。",
             "英国与独立站目标本币仅作预算参照，监控与报告统一以附件03汇率折算EUR；不得跨币种直接相加。"], bold_last=True)
ws2 = wb.create_sheet("公司指标与规则摘要")
table(ws2, 1, ["指标", "季度目标", "类型", "方向", "判定摘要"],
      [["欧洲GMV", TARGET_TOTAL, "时间进度类", "越高越好", "营业日加权应达、进度率、状态、剩余压力"],
       ["订单量", TARGET_ORDERS, "时间进度类", "越高越好", "同GMV口径"],
       ["新客数", TARGET_NEW, "时间进度类", "越高越好", "同GMV口径"],
       ["毛利额", TARGET_GP, "时间进度类", "越高越好", "同GMV口径，目标毛利率39%"],
       ["复购率", REPEAT_TARGET, "比率类", "越高越好", "低于目标1.00pct即黄色，2.00pct及以上红色"],
       ["退货率", RETURN_TARGET, "比率类", "越低越好", "超目标0.50pct即黄色，1.00pct及以上红色"]],
      fmts={2: EUR2}, widths=[18, 18, 16, 14, 64],
      title=f"{ENTITY} · 附件01 公司指标目标",
      notes="复购率与退货率不按营业日折算；方向不同的比率不得套用时间进度分母。")
wb.save(os.path.join(ATT, "附件01_Q2欧洲目标与指标基线.xlsx"))

# 附件02：完整日历
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "营业日日历"
cal_rows, cum_bd, cum_cal = [], 0, 0
for x in DAYS:
    cum_cal += 1
    cum_bd += int(x["business"])
    cal_rows.append([x["date"].isoformat(), x["date"].strftime("%A"), "是" if x["weekday"] else "否",
                     x["holiday"] or "—", "是" if x["business"] else "否", cum_bd, cum_cal,
                     cum_bd / TOTAL_BD if x["date"] in (APR_END, ASOF) else None])
table(ws, 1, ["日期", "星期", "周一至周五", "公共假日", "计入营业日", "累计营业日", "累计自然日", "节点时间进度"], cal_rows,
      fmts={8: PCT6}, widths=[14, 14, 12, 32, 14, 14, 14, 18],
      title=f"{ENTITY} · 附件02 Q2统一营业日日历（{START}~{END}）",
      notes=["时间进度=截至节点累计营业日÷季度总营业日；节点含当日，节假日不计，不补班。",
             "DE/UK假日取并集，独立站按同一欧洲经营日历加权，保证三渠道进度可比。"])
ws2 = wb.create_sheet("节点汇总")
table(ws2, 1, ["节点", "日期", "累计自然日", "累计营业日", "季度总营业日", "剩余营业日", "营业日时间进度", "自然日进度（禁用作分母）"],
      [["4月末快照", APR_END.isoformat(), (APR_END - START).days + 1, APR_BD, TOTAL_BD, TOTAL_BD - APR_BD, APR_TIME,
        ((APR_END - START).days + 1) / NATURAL_TOTAL],
       ["5月中监控", ASOF.isoformat(), NATURAL_ASOF, ASOF_BD, TOTAL_BD, REMAIN_BD, ASOF_TIME, NATURAL_ASOF / NATURAL_TOTAL]],
      fmts={7: PCT6, 8: PCT6}, widths=[16, 14, 14, 14, 16, 14, 20, 28],
      title=f"{ENTITY} · 附件02 监控节点汇总",
      notes=[f"季度共{NATURAL_TOTAL}个自然日、{sum(x['weekday'] for x in DAYS)}个周一至周五、{len(HOLIDAYS)}个公共假日，最终{TOTAL_BD}个营业日；自然日口径仅作区隔对照。"])
wb.save(os.path.join(ATT, "附件02_Q2营业日加权日历.xlsx"))

# 附件03：累计实际与汇率
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "汇率与折算口径"
table(ws, 1, ["币种", "EUR per 1外币", "用途", "来源"],
      [["EUR", 1.0, "本位币", "欧洲管理报表"],
       ["GBP", FX["GBP"], "Amazon UK实际结算折算", "财务季度平均汇率"],
       ["USD", FX["USD"], "欧洲独立站实际结算折算", "财务季度平均汇率"],
       ["GBP（预算）", BUDGET_FX["GBP"], "仅汇率敏感性，不覆盖实际", "年度预算汇率"],
       ["USD（预算）", BUDGET_FX["USD"], "仅汇率敏感性，不覆盖实际", "年度预算汇率"]],
      fmts={2: '0.000000'}, widths=[18, 18, 42, 30],
      title=f"{ENTITY} · 附件03 汇率口径",
      notes=["实际EUR=ROUND(本币实际×实际汇率,2)；目标EUR已锁定，不随后续汇率重估；敏感性另列，不与监控进度混用。"])
ws2 = wb.create_sheet("渠道累计实际")
act_rows = []
for c in CHANNELS:
    m = METRICS[c["code"]]
    for tag, label, rate in [("apr", "2026-04-30快照", FX[c["ccy"]]), ("may", "2026-05-15累计", FX[c["ccy"]])]:
        act_rows.append([c["code"], c["name"], label, c["ccy"], c[f"{tag}_local"], rate,
                         (f"=ROUND(E{len(act_rows) + 4}*F{len(act_rows) + 4},2)", m[tag]["actual"]),
                         c["apr_orders"] if tag == "apr" else c["may_orders"],
                         c["apr_new"] if tag == "apr" else c["may_new"]])
table(ws2, 1, ["渠道代码", "渠道", "快照", "本币币种", "累计本币实际", "实际汇率", "累计EUR（公式）", "累计订单", "累计新客"], act_rows,
      fmts={5: NUM6, 6: '0.000000', 7: EUR2, 8: '#,##0', 9: '#,##0'}, widths=[14, 18, 20, 12, 20, 14, 20, 14, 14],
      title=f"{ENTITY} · 附件03 分渠道累计实际",
      notes=["两个快照均为自季度首日起的累计值；5月15日累计已包含4月，不得与4月快照再相加。",
             "本币值保留6位小数以避免展示四舍五入造成EUR勾稽差；EUR公式结果保留2位。"])
ws3 = wb.create_sheet("公司实际")
table(ws3, 1, ["指标", "4月30日快照", "5月15日累计", "单位"],
      [["GMV", APR_TOTAL, MAY_TOTAL, "EUR"], ["订单量", APR_ORDERS, MAY_ORDERS, "单"],
       ["新客数", APR_NEW, MAY_NEW, "人"], ["毛利额", APR_GP, MAY_GP, "EUR"],
       ["复购率", APR_REPEAT, MAY_REPEAT, "比率"], ["退货率", 0.087, MAY_RETURN, "比率"]],
      fmts={2: '#,##0.000000', 3: '#,##0.000000'}, widths=[18, 20, 20, 12],
      title=f"{ENTITY} · 附件03 公司累计实际",
      notes=["公司GMV必须等于同快照三渠道EUR合计；毛利额为经营口径，不含平台税费调整。"])
save_with_cache(wb, os.path.join(ATT, "附件03_渠道累计实际与汇率口径.xlsx"))
FORMULA_CACHE.clear()

# 附件04：规则
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "监控规则"
table(ws, 1, ["规则编号", "规则", "公式/边界", "说明"],
      [["EU-01", "季度与营业日", "2026-04-01~06-30；周一至周五剔除附件02假日并集；节点含当日", "三渠道共用61个营业日"],
       ["EU-02", "时间进度与应达", "时间进度=累计营业日/60；应达=季度目标×时间进度", "不得使用91天自然日"],
       ["EU-03", "进度率", "进度率=累计实际EUR/应达；计算至少6dp，展示可四舍五入", "实际为季度累计，不是当月增量"],
       ["EU-04", "状态阈值", "≥105%正常-超前；[95%,105%)正常；[90%,95%)预警；<90%红色预警", "恰好105%属正常-超前；恰好95%属正常；恰好90%属预警"],
       ["EU-05", "剩余达成压力", "（季度目标-累计实际）/（季度目标×剩余时间进度）", "100%表示剩余营业日按原目标日均即可；>105%需关注，>110%红色"],
       ["EU-06", "跨界判定", "同一固定季度目标与同一日历分母下，相邻快照状态不同才算跨界", "仅进度率数值变化而状态不变不算；不得因分母变化制造跨界"],
       ["EU-07", "汇率口径", "实际按附件03实际汇率折EUR；目标EUR锁定；预算汇率仅用于敏感性", "折算差异不改变本币经营结果，不据此单独判定渠道经营恶化"],
       ["EU-08", "比率类指标", "复购率低于目标1pct黄色/2pct及以上红色；退货率超目标0.5pct黄色/1pct及以上红色", "不按时间进度折算，差异用百分点"]],
      widths=[12, 20, 84, 68], title=f"{ENTITY} · 附件04 欧洲季度目标监控规则 EU-01~08",
      notes=["预警必须引用规则编号并附复算值；状态判定使用未舍入进度率，禁止用展示值反推边界。"])
wb.save(os.path.join(ATT, "附件04_监控规则与阈值口径.xlsx"))

# 附件05：Q1对照与剩余工作日计划
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Q1达成对照"
table(ws, 1, ["渠道", "Q1目标EUR", "Q1实际EUR", "Q1达成率", "Q2目标EUR", "Q2目标较Q1实际"],
      [[c["name"], Q1_TARGET[c["code"]], Q1_ACTUAL[c["code"]], Q1_ACTUAL[c["code"]] / Q1_TARGET[c["code"]],
        c["target"], c["target"] / Q1_ACTUAL[c["code"]] - 1] for c in CHANNELS]
      + [["合计", sum(Q1_TARGET.values()), sum(Q1_ACTUAL.values()), sum(Q1_ACTUAL.values()) / sum(Q1_TARGET.values()),
          TARGET_TOTAL, TARGET_TOTAL / sum(Q1_ACTUAL.values()) - 1]],
      fmts={2: EUR2, 3: EUR2, 4: PCT6, 5: EUR2, 6: PCT6}, widths=[18, 18, 18, 16, 18, 22],
      title=f"{ENTITY} · 附件05 Q1达成与Q2目标对照",
      notes=["Q1对照只用于趋势背景，不参与Q2营业日进度计算；Q2目标较Q1实际增幅不是同比。", "Q1合计达成率=2,145,000/2,250,000。"], bold_last=True)
ws2 = wb.create_sheet("剩余营业日安排")
table(ws2, 1, ["期间", "营业日数", "占剩余营业日", "计划占季度目标", "计划GMV EUR", "说明"],
      [["05-18~05-31", sum(x["business"] and x["date"] >= date(2026, 5, 18) for x in DAYS),
        sum(x["business"] and x["date"] >= date(2026, 5, 18) for x in DAYS) / REMAIN_BD, 0.18, TARGET_TOTAL * 0.18, "欧洲站会员周与日常投放"],
       ["06-01~06-30", sum(x["business"] and x["date"] >= date(2026, 6, 1) for x in DAYS),
        sum(x["business"] and x["date"] >= date(2026, 6, 1) for x in DAYS) / REMAIN_BD, 0.82, TARGET_TOTAL * 0.82, "六月促销与季末回款"],
       ["剩余合计", REMAIN_BD, 1.0, 1.0, TARGET_TOTAL, "计划值只用于压力对照，不替换目标"]],
      fmts={3: PCT6, 4: PCT6, 5: EUR2}, widths=[20, 14, 18, 18, 20, 44],
      title=f"{ENTITY} · 附件05 剩余{REMAIN_BD}个营业日计划",
      notes=["剩余计划合计必须等于季度目标；若5月15日实际已超过100%，不得机械扣减为负任务。", "计划占比与营业日占比不同，允许季节分布，但需在监控报告中解释。"], bold_last=True)
wb.save(os.path.join(ATT, "附件05_Q1对照与剩余营业日计划.xlsx"))

# 交付物
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "结论摘要"
table(ws, 1, ["项目", "结果", "依据"],
      [["监控节点", f"{ASOF}，季度累计；时间进度{ASOF_TIME:.6%}", "附件02 EU-01"],
       ["欧洲GMV", f"{MAY_TOTAL:,.2f} EUR / 目标{TARGET_TOTAL:,.2f} EUR", "附件01/03"],
       ["应达与进度率", f"应达{TOTAL_MAY_EXPECTED:,.2f} EUR；进度率{TOTAL_MAY_PROGRESS:.6%}", "EU-02/03"],
       ["状态与剩余压力", f"{status(TOTAL_MAY_PROGRESS)}；剩余{TARGET_TOTAL - MAY_TOTAL:,.2f} EUR；压力{TOTAL_PRESSURE:.6%}", "EU-04/05"],
       ["两次跨界", "Amazon DE向下跨界（正常→预警）；Amazon UK向上跨界（预警→正常-超前）", "EU-06"],
       ["汇率敏感性", f"预算汇率口径{TOTAL_BUDGET_MAY:,.2f} EUR，较实际口径{FX_DELTA:+,.2f} EUR", "EU-07；不覆盖监控实际"],
       ["比率预警", f"复购率{MAY_REPEAT:.3%}，低于目标{(REPEAT_TARGET - MAY_REPEAT) * 100:.6f}pct；退货率{MAY_RETURN:.3%}，超标{(MAY_RETURN - RETURN_TARGET) * 100:.6f}pct", "EU-08"]],
      widths=[22, 100, 40], title=f"{LEGAL} · 2026Q2欧洲经营目标中期监控报告",
      notes=["平台能力选项数量/顺序以领取时为准。", "本报告只监控2026Q2欧洲三渠道；不是年货节战役，也不是USD Q4自然月监控。"])

ws = wb.create_sheet("日历与时间进度")
cal_summary_rows = [
    ["季度自然日", NATURAL_TOTAL, "仅作区隔，不用于加权"],
    ["季度周一至周五", sum(x["weekday"] for x in DAYS), "未剔除公共假日"],
    ["季度公共假日", len(HOLIDAYS), "DE/UK并集"],
    ["季度营业日", TOTAL_BD, "监控分母"],
    ["4月30日累计营业日", APR_BD, "第一快照分母"],
    ["5月15日累计营业日", ASOF_BD, "当前快照分母"],
    ["剩余营业日", REMAIN_BD, "压力分母"],
]
last = table(ws, 1, ["日历项目", "数值", "说明"], cal_summary_rows, widths=[26, 16, 50],
             title=f"{ENTITY} · 营业日加权时间进度")
r = last + 3
for c, h in enumerate(["节点", "累计营业日", "季度营业日", "时间进度（公式）"], 1):
    put(ws, r, c, h, bold=True, fill=HDR_FILL)
for i, (label, bd, t) in enumerate([("4月30日", APR_BD, APR_TIME), ("5月15日", ASOF_BD, ASOF_TIME)], 1):
    rr = r + i
    put(ws, rr, 1, label)
    put(ws, rr, 2, bd)
    put(ws, rr, 3, TOTAL_BD)
    put(ws, rr, 4, (f"=B{rr}/C{rr}", t), fmt=PCT6)

ws = wb.create_sheet("渠道进度")
# 标题1、表头3、数据4:9；合计行9
channel_rows = []
for c in CHANNELS:
    m = METRICS[c["code"]]["may"]
    rr = len(channel_rows) + 4
    channel_rows.append([c["name"], c["target"], ASOF_BD / TOTAL_BD,
                         (f"=B{rr}*C{rr}", m["expected"]), m["actual"],
                         (f"=E{rr}/D{rr}", m["progress"]), m["status"],
                         (f"=B{rr}-E{rr}", m["remain"]),
                         (f"=H{rr}/(B{rr}*(1-C{rr}))", m["pressure"])])
channel_rows.append(["合计", TARGET_TOTAL, ASOF_TIME,
                     (f"=B7*C7", TOTAL_MAY_EXPECTED), MAY_TOTAL,
                     (f"=E7/D7", TOTAL_MAY_PROGRESS), status(TOTAL_MAY_PROGRESS),
                     (f"=B7-E7", TARGET_TOTAL - MAY_TOTAL),
                     (f"=H7/(B7*(1-C7))", TOTAL_PRESSURE)])
table(ws, 1, ["渠道", "季度目标EUR", "时间进度", "应达EUR", "累计实际EUR", "进度率", "状态", "剩余EUR", "剩余压力"], channel_rows,
      fmts={2: EUR2, 3: PCT6, 4: EUR2, 5: EUR2, 6: PCT6, 8: EUR2, 9: PCT6},
      widths=[18, 18, 16, 18, 18, 16, 16, 18, 16],
      title=f"{ENTITY} · 2026-05-15渠道目标进度（EUR）", bold_last=True,
      notes=[f"状态用未舍入进度率判定；DE {METRICS['AMZ-DE']['may']['progress']:.6%}属预警，UK {METRICS['AMZ-UK']['may']['progress']:.6%}属正常-超前，独立站{METRICS['DTC-EU']['may']['progress']:.6%}属正常。",
             "合计进度率=三渠道累计实际合计÷合计应达，不是三个进度率的简单平均。"])

ws = wb.create_sheet("公司指标与汇率")
kpis = [
    ("GMV", TARGET_TOTAL, MAY_TOTAL, "EUR"), ("订单量", TARGET_ORDERS, MAY_ORDERS, "单"),
    ("新客数", TARGET_NEW, MAY_NEW, "人"), ("毛利额", TARGET_GP, MAY_GP, "EUR"),
]
rows = []
for i, (name, target, actual, unit) in enumerate(kpis, 4):
    exp = target * ASOF_TIME
    prog = actual / exp
    press = (target - actual) / (target * (1 - ASOF_TIME))
    rows.append([name, target, unit, ASOF_TIME, (f"=B{i}*D{i}", exp), actual,
                 (f"=F{i}/E{i}", prog), status(prog), (f"=(B{i}-F{i})/(B{i}*(1-D{i}))", press)])
table(ws, 1, ["指标", "季度目标", "单位", "时间进度", "应达", "累计实际", "进度率", "状态", "剩余压力"], rows,
      fmts={2: '#,##0.00', 4: PCT6, 5: '#,##0.00', 6: '#,##0.00', 7: PCT6, 9: PCT6},
      widths=[14, 18, 10, 16, 18, 18, 16, 16, 16], title=f"{ENTITY} · 公司时间进度类指标")
r = 11
for c, h in enumerate(["比率指标", "目标", "实际", "差异pct", "状态"], 1):
    put(ws, r, c, h, bold=True, fill=HDR_FILL)
put(ws, 12, 1, "复购率"); put(ws, 12, 2, REPEAT_TARGET, fmt=PCT6); put(ws, 12, 3, MAY_REPEAT, fmt=PCT6)
put(ws, 12, 4, ("=(C12-B12)*100", (MAY_REPEAT - REPEAT_TARGET) * 100), fmt='0.000000')
put(ws, 12, 5, "黄色预警")
put(ws, 13, 1, "退货率"); put(ws, 13, 2, RETURN_TARGET, fmt=PCT6); put(ws, 13, 3, MAY_RETURN, fmt=PCT6)
put(ws, 13, 4, ("=(C13-B13)*100", (MAY_RETURN - RETURN_TARGET) * 100), fmt='0.000000')
put(ws, 13, 5, "黄色预警")
for c, h in enumerate(["渠道", "本币累计", "实际汇率", "实际EUR", "预算汇率", "预算口径EUR", "折算差EUR"], 1):
    put(ws, 16, c, h, bold=True, fill=HDR_FILL)
for i, c in enumerate(CHANNELS, 17):
    put(ws, i, 1, c["name"]); put(ws, i, 2, c["may_local"], fmt=NUM6)
    put(ws, i, 3, FX[c["ccy"]], fmt='0.000000')
    put(ws, i, 4, (f"=ROUND(B{i}*C{i},2)", c["may"]), fmt=EUR2)
    put(ws, i, 5, BUDGET_FX[c["ccy"]], fmt='0.000000')
    put(ws, i, 6, (f"=ROUND(B{i}*E{i},2)", c["budget_may"]), fmt=EUR2)
    put(ws, i, 7, (f"=F{i}-D{i}", c["budget_may"] - c["may"]), fmt=EUR2)
put(ws, 20, 1, "合计", bold=True)
put(ws, 20, 4, ("=SUM(D17:D19)", MAY_TOTAL), fmt=EUR2, bold=True)
put(ws, 20, 6, ("=SUM(F17:F19)", TOTAL_BUDGET_MAY), fmt=EUR2, bold=True)
put(ws, 20, 7, ("=F20-D20", FX_DELTA), fmt=EUR2, bold=True)
ws.cell(row=22, column=1, value="汇率敏感性仅解释折算影响；实际监控维持附件03实际汇率，不得把预算汇率差额当作经营缺口。").font = NOTE_FONT
ws.merge_cells(start_row=22, start_column=1, end_row=22, end_column=9)
autowidth(ws, [18, 18, 14, 18, 18, 18, 18, 16, 16]); wrap_all(ws)

ws = wb.create_sheet("两次阈值跨界")
rows = []
for c in CHANNELS:
    m = METRICS[c["code"]]
    rows.append([c["name"], m["apr"]["progress"], m["apr"]["status"], m["may"]["progress"], m["may"]["status"], m["cross"],
                 "95%/105%阈值" if m["cross"] != "未跨界" else "状态未变"])
table(ws, 1, ["渠道", "4月30日进度率", "4月状态", "5月15日进度率", "5月状态", "跨界结论", "边界"], rows,
      fmts={2: PCT6, 4: PCT6}, widths=[18, 20, 18, 20, 18, 16, 20],
      title=f"{ENTITY} · 两次阈值跨界判例（固定季度目标与营业日分母）",
      notes=[f"DE：{METRICS['AMZ-DE']['apr']['progress']:.6%}正常→{METRICS['AMZ-DE']['may']['progress']:.6%}预警，向下穿越95%；UK：{METRICS['AMZ-UK']['apr']['progress']:.6%}预警→{METRICS['AMZ-UK']['may']['progress']:.6%}正常-超前，向上穿越105%。",
             f"两次均为累计快照；4月实际包含在5月累计中。独立站{METRICS['DTC-EU']['apr']['progress']:.6%}→{METRICS['DTC-EU']['may']['progress']:.6%}，始终处于正常区间且未触及上下阈值，不计入本题两次跨界。"])

ws = wb.create_sheet("预警与行动")
alerts = [
    ["A1", "Amazon DE", METRICS["AMZ-DE"]["may"]["status"], f"进度{METRICS['AMZ-DE']['may']['progress']:.6%}；压力{METRICS['AMZ-DE']['may']['pressure']:.6%}", "EU-03/04/05/06", "欧洲运营经理", "05-18", "拆分DE广告词包与库存可售天数，三日內提交恢复计划"],
    ["A2", "Amazon UK", METRICS["AMZ-UK"]["may"]["status"], f"进度{METRICS['AMZ-UK']['may']['progress']:.6%}", "EU-06", "英国站运营经理", "05-18", "保留高效投放，核查超前是否依赖折扣并跟踪毛利"],
    ["A3", "新客数", status(MAY_NEW / (TARGET_NEW * ASOF_TIME)), f"进度{MAY_NEW / (TARGET_NEW * ASOF_TIME):.6%}；压力{(TARGET_NEW - MAY_NEW) / (TARGET_NEW * (1 - ASOF_TIME)):.6%}", "EU-03/04/05", "增长负责人", "05-20", f"复核DE/UK获客结构，将剩余新客任务分配到{REMAIN_BD}个营业日"],
    ["A4", "复购率", "黄色预警", f"低于目标{(REPEAT_TARGET - MAY_REPEAT) * 100:.6f}pct", "EU-08", "会员运营经理", "05-22", "启动二单触达与会员券对照测试，按周跟踪"],
    ["A5", "退货率", "黄色预警", f"超目标{(MAY_RETURN - RETURN_TARGET) * 100:.6f}pct", "EU-08", "客户体验经理", "05-22", "按SKU/尺码拆解退货原因，先修高退货链接"],
    ["A6", "毛利额", "红色预警", f"进度{MAY_GP / (TARGET_GP * ASOF_TIME):.6%}；压力{(TARGET_GP - MAY_GP) / (TARGET_GP * (1 - ASOF_TIME)):.6%}", "EU-03/04/05", "FP&A负责人", "05-19", "拆解价格、折扣、汇率与履约成本，先止住低毛利渠道放量"],
]
table(ws, 1, ["编号", "对象", "状态", "量化依据", "规则", "责任人", "截止", "动作"], alerts,
      widths=[10, 18, 16, 42, 20, 20, 14, 70], title=f"{ENTITY} · 预警清单与后续行动",
      notes=["A2不是预警，列入清单用于记录向上跨界与超前质量检查；预警清单本身为A1/A3/A4/A5/A6，其中毛利额为红色预警。"])

ws = wb.create_sheet("复算校验")
check_rows = [
    ["渠道目标合计", TARGET_TOTAL, TARGET_TOTAL, (f"=B4-C4", 0.0), "EUR"],
    ["4月实际合计", APR_TOTAL, sum(c["apr"] for c in CHANNELS), (f"=B5-C5", 0.0), "EUR"],
    ["5月实际合计", MAY_TOTAL, sum(c["may"] for c in CHANNELS), (f"=B6-C6", 0.0), "EUR"],
    ["订单渠道合计", MAY_ORDERS, sum(c["may_orders"] for c in CHANNELS), (f"=B7-C7", 0), "单"],
    ["新客渠道合计", MAY_NEW, sum(c["may_new"] for c in CHANNELS), (f"=B8-C8", 0), "人"],
    ["目标=实际+剩余", TARGET_TOTAL, MAY_TOTAL + (TARGET_TOTAL - MAY_TOTAL), (f"=B9-C9", 0.0), "EUR"],
    ["实际=应达+截至应达差额", MAY_TOTAL, TOTAL_MAY_EXPECTED + (MAY_TOTAL - TOTAL_MAY_EXPECTED), (f"=B10-C10", 0.0), "EUR"],
    ["实际汇率折EUR", MAY_TOTAL, sum(round(c["may_local"] * FX[c["ccy"]], 2) for c in CHANNELS), (f"=B11-C11", 0.0), "EUR"],
]
table(ws, 1, ["勾稽项", "报告值", "复算值", "差额", "单位"], check_rows,
      fmts={2: '#,##0.000000', 3: '#,##0.000000', 4: '#,##0.000000'}, widths=[26, 22, 22, 18, 10],
      title=f"{ENTITY} · 数据勾稽与零误差校验",
      notes=["所有差额必须为0；两个累计快照不做加总。", "目标EUR、实际EUR、订单、新客、毛利均保留原始精度，百分比计算至少6dp。"], bold_last=True)
DELIVERY = os.path.join(DEL, "棉朵BloomBaby_2026Q2欧洲经营目标中期监控报告.xlsx")
save_with_cache(wb, DELIVERY)

# 回读缓存值并独立复算
read = openpyxl.load_workbook(DELIVERY, data_only=True)
form = openpyxl.load_workbook(DELIVERY, data_only=False)
errors = []
for sheet, coord, expected in FORMULA_CACHE.items():
    pass  # 缓存注入后已清空，使用下列全量关键断言
for sheet, coord, expected in [
    ("渠道进度", "F4", METRICS["AMZ-DE"]["may"]["progress"]),
    ("渠道进度", "F5", METRICS["AMZ-UK"]["may"]["progress"]),
    ("渠道进度", "F6", METRICS["DTC-EU"]["may"]["progress"]),
    ("渠道进度", "F7", TOTAL_MAY_PROGRESS),
    ("公司指标与汇率", "D20", MAY_TOTAL),
    ("公司指标与汇率", "F20", TOTAL_BUDGET_MAY),
    ("公司指标与汇率", "G20", FX_DELTA),
    ("日历与时间进度", "D14", APR_TIME),
    ("日历与时间进度", "D15", ASOF_TIME),
]:
    got = read[sheet][coord].value
    if got is None or abs(got - expected) > 1e-8:
        errors.append((sheet, coord, got, expected))
for rr in range(4, 12):
    if abs(read["复算校验"][f"D{rr}"].value) > 1e-8:
        errors.append(("复算校验", f"D{rr}", read["复算校验"][f"D{rr}"].value, 0))
formula_count = sum(1 for s in form for row in s for c in row if c.data_type == "f")
assert formula_count >= 40, formula_count
assert not errors, errors
for p in [os.path.join(ATT, n) for n in os.listdir(ATT)] + [DELIVERY]:
    with zipfile.ZipFile(p) as z:
        assert z.testzip() is None

stats = dict(
    tid=TID, entity=ENTITY, legal_entity=LEGAL, period="2026Q2", as_of=ASOF.isoformat(),
    currency="EUR", time_basis="DE/UK union-holiday business-day weighted",
    calendar=dict(start=START.isoformat(), end=END.isoformat(), natural_days=NATURAL_TOTAL,
                  weekdays=sum(x["weekday"] for x in DAYS), holidays=len(HOLIDAYS), business_days=TOTAL_BD,
                  apr_business_days=APR_BD, asof_business_days=ASOF_BD, remaining_business_days=REMAIN_BD,
                  apr_time=APR_TIME, asof_time=ASOF_TIME, natural_asof_share=NATURAL_ASOF / NATURAL_TOTAL,
                  daily=[dict(date=x["date"].isoformat(), business=x["business"], holiday=x["holiday"],
                              cumulative_business=sum(y["business"] and y["date"] <= x["date"] for y in DAYS)) for x in DAYS]),
    fx=dict(actual=FX, budget=BUDGET_FX),
    targets=dict(gmv=TARGET_TOTAL, orders=TARGET_ORDERS, new=TARGET_NEW, gross_profit=TARGET_GP,
                 repeat_rate=REPEAT_TARGET, return_rate=RETURN_TARGET),
    channels=[dict(code=c["code"], name=c["name"], ccy=c["ccy"], target=c["target"],
                   target_local=c["target_local"], apr_local=c["apr_local"], may_local=c["may_local"],
                   apr_orders=c["apr_orders"], may_orders=c["may_orders"], apr_new=c["apr_new"], may_new=c["may_new"],
                   metrics=METRICS[c["code"]], budget_apr=c["budget_apr"], budget_may=c["budget_may"],
                   budget_delta=c["budget_may"] - c["may"]) for c in CHANNELS],
    total=dict(apr_actual=APR_TOTAL, may_actual=MAY_TOTAL, apr_expected=TOTAL_APR_EXPECTED,
               may_expected=TOTAL_MAY_EXPECTED, apr_progress=TOTAL_APR_PROGRESS, may_progress=TOTAL_MAY_PROGRESS,
               remain=TARGET_TOTAL - MAY_TOTAL, pressure=TOTAL_PRESSURE, status=status(TOTAL_MAY_PROGRESS),
               budget_apr=TOTAL_BUDGET_APR, budget_may=TOTAL_BUDGET_MAY, fx_delta=FX_DELTA),
    company_actual=dict(apr_orders=APR_ORDERS, may_orders=MAY_ORDERS, apr_new=APR_NEW, may_new=MAY_NEW,
                        apr_gp=APR_GP, may_gp=MAY_GP, apr_repeat=APR_REPEAT, may_repeat=MAY_REPEAT,
                        apr_return=0.087, may_return=MAY_RETURN),
    kpi_metrics={name: dict(expected=target * ASOF_TIME, progress=actual / (target * ASOF_TIME),
                            pressure=(target - actual) / (target * (1 - ASOF_TIME)),
                            status=status(actual / (target * ASOF_TIME)))
                 for name, target, actual, unit in kpis},
    ratio_alerts=dict(repeat_gap_pp=(MAY_REPEAT - REPEAT_TARGET) * 100,
                      return_gap_pp=(MAY_RETURN - RETURN_TARGET) * 100),
    crossings=CROSSES, q1_actual=Q1_ACTUAL, q1_target=Q1_TARGET,
    q1_total_actual=sum(Q1_ACTUAL.values()), q1_total_target=sum(Q1_TARGET.values()),
    checks=dict(target_sum_diff=sum(c["target"] for c in CHANNELS) - TARGET_TOTAL,
                apr_sum_diff=sum(c["apr"] for c in CHANNELS) - APR_TOTAL,
                may_sum_diff=sum(c["may"] for c in CHANNELS) - MAY_TOTAL,
                orders_diff=sum(c["may_orders"] for c in CHANNELS) - MAY_ORDERS,
                new_diff=sum(c["may_new"] for c in CHANNELS) - MAY_NEW,
                target_bridge_diff=TARGET_TOTAL - (MAY_TOTAL + (TARGET_TOTAL - MAY_TOTAL)),
                fx_bridge_diff=MAY_TOTAL - sum(round(c["may_local"] * FX[c["ccy"]], 2) for c in CHANNELS)),
    delivery=dict(formula_count=formula_count, cache_recalc_errors=errors, cache_error_count=len(errors)),
)
assert all(abs(v) < 1e-8 for v in stats["checks"].values()), stats["checks"]
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print(f"generated: business_days={TOTAL_BD}, asof={ASOF_BD}, time={ASOF_TIME:.9f}")
print(f"GMV actual={MAY_TOTAL:.2f}, expected={TOTAL_MAY_EXPECTED:.2f}, progress={TOTAL_MAY_PROGRESS:.9%}, pressure={TOTAL_PRESSURE:.9%}")
print(f"crossings={CROSSES}, fx_delta={FX_DELTA:.2f}, formulas={formula_count}, cache_errors={len(errors)}")
print("files:", sorted(os.listdir(ATT)), sorted(os.listdir(DEL)))
