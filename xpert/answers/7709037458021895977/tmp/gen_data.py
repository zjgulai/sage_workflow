#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037458021895977 品牌定位与传播规划工作流 > 制定品牌传播主题（P2，meta_hit=false）
场景：棉朵BloomBaby 2026 年 618 大促 campaign 主题制定。任务覆盖节日心智借势、主题与满减/赠品/会员日
      促销机制耦合、竞品同期主题避让、多渠道变体和效果预估。与年度品牌大主题明确区隔。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037458021895977"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
CAMPAIGN = "2026-618大促"
CAMPAIGN_START = date(2026, 5, 20)
CAMPAIGN_END = date(2026, 6, 18)
MEMBER_DAY = date(2026, 6, 8)
ANNUAL_THEME = "柔软守护，自在生长"
WINNER_THEME = "轻柔一夏，安心囤货季"
TARGET_GMV = Decimal("6200000")
TARGET_NEW_BUYERS = 11500
MEDIA_TOTAL_COST = Decimal("1638000")

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
NUM1_FMT = "#,##0.0"
RATIO6_FMT = "0.000000"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q6(x):
    return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def q0(x):
    return D(x).quantize(Decimal("1"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写单元格；val=(公式, 缓存值) 时记录 OOXML 缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = fnum(val[1])
    else:
        cell.value = fnum(val)
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center",
                               horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, fmts=None, widths=None, title=None, notes=None,
                bold_last=False):
    """按固定版式写表。返回 (header_row, first_data_row, last_data_row)。"""
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    header_row = r
    for c, h in enumerate(headers, 1):
        put(ws, header_row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[header_row].height = 30
    first_data_row = header_row + 1
    for ri, row in enumerate(rows):
        rr = first_data_row + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows) - 1))
    last_data_row = first_data_row + len(rows) - 1 if rows else header_row
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = last_data_row + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return header_row, first_data_row, last_data_row


def save_with_cache(wb, path):
    """保存 xlsx，并把公式计算结果写入 OOXML cached value。"""
    wb.save(path)
    expected = dict(FORMULA_CACHE)
    if not expected:
        return expected
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for sheet_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[sheet_el.attrib["name"]] = rid_to_target[sheet_el.attrib[f"{{{rel_ns}}}id"]]
    by_xml = defaultdict(dict)
    for (sheet_name, coord), cached_val in expected.items():
        by_xml[sheet_to_xml[sheet_name]][coord] = cached_val
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    FORMULA_CACHE.clear()
    return expected


def verify_formula_cache(path, expected):
    """回读公式与缓存值，要求零误差。"""
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    errors = []
    for (sheet, coord), exp in expected.items():
        fval = wbf[sheet][coord].value
        cval = wbv[sheet][coord].value
        if not (isinstance(fval, str) and fval.startswith("=")):
            errors.append(f"{sheet}!{coord} 未保留公式: {fval!r}")
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors


# ============================================================
# 一、输入主数据：候选主题、竞品、促销机制、渠道
# ============================================================
# 分值是附件输入的评审原始分，不是输出结论。风险点表示合规风险扣分强度。
candidates = [
    dict(id="C01", theme="618柔软囤货季", tokens=["618", "柔软", "囤货", "大促"],
         holiday=D("4.5"), brand=D("4.2"), promo=D("4.4"), channel=D("4.3"), compliance=D("4.8"),
         annual=D("4.0"), risk=1, source="品牌组提案", evidence="直给618与囤货心智，但表达较通用"),
    dict(id="C02", theme="柔软囤货，安心过夏天", tokens=["柔软", "囤货", "安心", "夏日"],
         holiday=D("4.6"), brand=D("4.7"), promo=D("4.5"), channel=D("4.4"), compliance=D("4.9"),
         annual=D("4.5"), risk=0, source="内容组提案", evidence="夏季场景和柔软资产结合较自然"),
    dict(id="C03", theme="宝宝安睡，妈妈省心购", tokens=["安睡", "省心", "宝宝", "购物"],
         holiday=D("3.8"), brand=D("4.6"), promo=D("4.0"), channel=D("4.2"), compliance=D("4.8"),
         annual=D("4.0"), risk=0, source="会员运营提案", evidence="寝居心智强，但618囤货心智偏弱"),
    dict(id="C04", theme="618安心囤货节", tokens=["618", "安心", "囤货", "大促"],
         holiday=D("4.8"), brand=D("4.1"), promo=D("4.7"), channel=D("4.5"), compliance=D("4.8"),
         annual=D("4.0"), risk=1, source="平台运营提案", evidence="转化导向强，但存在同期撞题风险"),
    dict(id="C05", theme=WINNER_THEME, tokens=["轻柔", "夏日", "安心", "囤货"],
         holiday=D("4.9"), brand=D("4.8"), promo=D("4.8"), channel=D("4.6"), compliance=D("4.9"),
         annual=D("4.8"), risk=0, source="联合工作坊提案", evidence="夏季焕新+囤货双心智，保留品牌柔软资产且区别于年度主题"),
    dict(id="C06", theme="自在生长，安心一夏", tokens=["自在生长", "安心", "夏日", "品牌"],
         holiday=D("3.5"), brand=D("4.9"), promo=D("3.4"), channel=D("4.1"), compliance=D("4.9"),
         annual=D("1.5"), risk=0, source="品牌组提案", evidence="品牌一致性强，但过度贴近年度大主题"),
    dict(id="C07", theme="囤货省到底，柔护每一天", tokens=["囤货", "省钱", "柔护", "每日"],
         holiday=D("4.4"), brand=D("3.8"), promo=D("4.6"), channel=D("4.3"), compliance=D("3.2"),
         annual=D("4.0"), risk=3, source="销售运营提案", evidence="促销感强，但“省到底”属于绝对化表达禁区"),
    dict(id="C08", theme="会员宠爱，柔软加倍", tokens=["会员", "宠爱", "柔软", "加倍"],
         holiday=D("3.6"), brand=D("4.4"), promo=D("4.5"), channel=D("4.2"), compliance=D("4.7"),
         annual=D("4.0"), risk=0, source="会员运营提案", evidence="会员机制耦合强，但节日心智不足"),
    dict(id="C09", theme="好眠成长季，安心满减购", tokens=["好眠", "成长", "安心", "满减"],
         holiday=D("4.0"), brand=D("4.5"), promo=D("4.7"), channel=D("4.0"), compliance=D("4.8"),
         annual=D("4.0"), risk=0, source="品类组提案", evidence="寝居品类与满减机制直接，节日心智恰达门槛但主题略显机制化"),
    dict(id="C10", theme="618品质母婴放心购", tokens=["618", "品质", "母婴", "放心"],
         holiday=D("4.5"), brand=D("3.8"), promo=D("4.2"), channel=D("4.1"), compliance=D("3.5"),
         annual=D("3.8"), risk=2, source="平台运营提案", evidence="通用大促表达，品质与放心缺少可证资产支撑"),
    dict(id="C11", theme="夏日柔软补给站", tokens=["夏日", "柔软", "补给", "焕新"],
         holiday=D("4.3"), brand=D("4.6"), promo=D("3.7"), channel=D("4.7"), compliance=D("4.8"),
         annual=D("4.6"), risk=0, source="内容组提案", evidence="内容化表达强，但促销机制指向不足"),
    dict(id="C12", theme="宝宝舒服，妈妈放心买", tokens=["舒服", "放心", "宝宝", "购买"],
         holiday=D("3.7"), brand=D("4.1"), promo=D("3.9"), channel=D("4.0"), compliance=D("4.5"),
         annual=D("3.8"), risk=1, source="客服洞察提案", evidence="消费者语言直白，但品牌识别度和节日心智不足"),
]

competitors = [
    dict(id="P01", theme="618安心囤货节", tokens=["618", "安心", "囤货", "大促"], channel="平台旗舰店", window="2026-05-20至2026-06-18", mechanism="满300减50"),
    dict(id="P02", theme="安心囤宝宝好物", tokens=["安心", "囤货", "宝宝", "好物"], channel="内容电商店", window="2026-05-25至2026-06-18", mechanism="满399赠礼"),
    dict(id="P03", theme="品质母婴放心购", tokens=["品质", "母婴", "放心", "购物"], channel="自营平台店", window="2026-05-31至2026-06-20", mechanism="平台券+满减"),
    dict(id="P04", theme="柔软一夏焕新季", tokens=["柔软", "夏日", "焕新", "大促"], channel="内容电商店", window="2026-05-22至2026-06-18", mechanism="第二件半价"),
    dict(id="P05", theme="会员宠爱日", tokens=["会员", "宠爱", "礼遇", "积分"], channel="会员CRM", window="2026-06-06至2026-06-10", mechanism="会员积分加倍"),
    dict(id="P06", theme="安睡好物省心购", tokens=["安睡", "好物", "省心", "购物"], channel="平台旗舰店", window="2026-05-28至2026-06-18", mechanism="满减+赠品"),
    dict(id="P07", theme="夏日补给站", tokens=["夏日", "补给", "清凉", "焕新"], channel="微信小程序", window="2026-06-01至2026-06-18", mechanism="限时秒杀"),
    dict(id="P08", theme="满减狂欢放心买", tokens=["满减", "狂欢", "放心", "购买"], channel="自营平台店", window="2026-06-01至2026-06-18", mechanism="跨店满减"),
]

mechanisms = [
    dict(id="M01", type="全店满减", copy="满300减50", window="2026-06-01至2026-06-18",
         share=D("0.52"), conv_uplift=D("0.12"), basket_uplift=D("0.09"), cost_rate=D("0.055"),
         logic="囤货心智天然承接凑单门槛，主视觉把“安心囤货季”与满300减50绑定"),
    dict(id="M02", type="满额赠品", copy="满399赠柔护旅行装", window="2026-06-01至2026-06-18",
         share=D("0.27"), conv_uplift=D("0.07"), basket_uplift=D("0.04"), cost_rate=D("0.022"),
         logic="赠品降低夏季新品试用顾虑，与“安心”心智耦合"),
    dict(id="M03", type="会员日", copy="6月8日会员双倍积分+20元券", window="2026-06-08",
         share=D("0.21"), conv_uplift=D("0.16"), basket_uplift=D("0.06"), cost_rate=D("0.031"),
         logic="会员日聚焦复购囤货，主题中的“囤货季”承接积分与券权益"),
]

channels = [
    dict(name="平台旗舰店", impressions=2400000, ctr=D("0.028"), cvr=D("0.085"), aov=D("268"), cost=520000,
         fit=D("1.06"), new_ratio=D("0.58"), inventory=9300, max_chars=30,
         variant="轻柔一夏，安心囤货季｜满300减50", primary="全店满减"),
    dict(name="内容电商店", impressions=3200000, ctr=D("0.021"), cvr=D("0.052"), aov=D("226"), cost=610000,
         fit=D("1.00"), new_ratio=D("0.72"), inventory=4800, max_chars=38,
         variant="轻柔一夏安心囤｜满300减50，满399赠柔护旅行装", primary="满减+赠品"),
    dict(name="自营平台店", impressions=1600000, ctr=D("0.024"), cvr=D("0.071"), aov=D("242"), cost=320000,
         fit=D("0.96"), new_ratio=D("0.61"), inventory=4100, max_chars=26,
         variant="轻柔一夏安心囤｜满300减50", primary="全店满减"),
    dict(name="微信小程序", impressions=720000, ctr=D("0.036"), cvr=D("0.094"), aov=D("286"), cost=96000,
         fit=D("1.03"), new_ratio=D("0.43"), inventory=3800, max_chars=34,
         variant="轻柔一夏，安心囤货季｜会员日双倍积分", primary="会员日"),
    dict(name="社群私域", impressions=380000, ctr=D("0.052"), cvr=D("0.118"), aov=D("238"), cost=54000,
         fit=D("1.08"), new_ratio=D("0.35"), inventory=3300, max_chars=42,
         variant="轻柔一夏安心囤｜满300减50+满399赠礼，会员日积分翻倍", primary="三机制叠加"),
    dict(name="会员CRM", impressions=260000, ctr=D("0.064"), cvr=D("0.139"), aov=D("312"), cost=38000,
         fit=D("1.10"), new_ratio=D("0.12"), inventory=3900, max_chars=50,
         variant="轻柔一夏，安心囤货季｜会员专享券20元，6月8日双倍积分", primary="会员日"),
]

assert len(candidates) == 12
assert len(competitors) == 8
assert len(mechanisms) == 3
assert len(channels) == 6
assert all(len(c["tokens"]) == 4 for c in candidates)
assert all(len(p["tokens"]) == 4 for p in competitors)
assert q6(sum(m["share"] for m in mechanisms)) == Decimal("1.000000")


def wrapped_tokens(tokens):
    return "|" + "|".join(tokens) + "|"


def overlap_count(cand, comp):
    return len(set(cand["tokens"]) & set(comp["tokens"]))


def exact_collision(cand, comp):
    return comp["theme"] in cand["theme"] or cand["theme"] in comp["theme"]


def conflict_level(exact, ratio):
    if exact:
        return "直接撞题"
    if ratio >= D("0.75"):
        return "高冲突"
    if ratio >= D("0.5"):
        return "中冲突"
    if ratio >= D("0.25"):
        return "低冲突"
    return "无冲突"


def calc_candidate(c):
    raw = q2((c["holiday"] * D("0.3") + c["brand"] * D("0.2") + c["promo"] * D("0.25") +
              c["channel"] * D("0.15") + c["compliance"] * D("0.1")) / D(5) * D(100))
    rows = []
    for p in competitors:
        oc = overlap_count(c, p)
        ratio = q6(D(oc) / D(4))
        exact = exact_collision(c, p)
        rows.append(dict(candidate=c, competitor=p, overlap=oc, ratio=ratio, exact=exact,
                         level=conflict_level(exact, ratio)))
    max_ratio = max(r["ratio"] for r in rows)
    first_max = next(r for r in rows if r["ratio"] == max_ratio)
    any_exact = any(r["exact"] for r in rows)
    sim_penalty = q2(max_ratio * D(12))
    comp_penalty = q2(D(c["risk"]) * D(5))
    final = q2(max(Decimal("0"), raw - sim_penalty - comp_penalty))
    length = len(c["theme"])
    gate = "通过" if (not any_exact and c["risk"] < 3 and c["promo"] >= D("4") and c["holiday"] >= D("4")
                    and c["annual"] >= D("3") and 6 <= length <= 16) else "淘汰"
    return dict(rows=rows, raw=raw, max_ratio=max_ratio, first_max=first_max, exact=any_exact,
                sim_penalty=sim_penalty, comp_penalty=comp_penalty, final=final, length=length, gate=gate)


for c in candidates:
    c["calc"] = calc_candidate(c)

for c in candidates:
    c["rank"] = 1 + sum(1 for other in candidates if other["calc"]["final"] > c["calc"]["final"])
for c in candidates:
    if c["rank"] == 1 and c["calc"]["gate"] == "通过":
        c["decision"] = "主主题"
    elif c["rank"] <= 3 and c["calc"]["gate"] == "通过":
        c["decision"] = "备选"
    else:
        c["decision"] = "不采用"
    if c["decision"] == "主主题":
        c["reason"] = "节日心智、品牌资产、机制耦合和合规清晰四项均衡，无直接撞题；保留“安心/囤货”转化词，以“轻柔一夏”建立差异。"
    elif c["decision"] == "备选":
        c["reason"] = "综合得分进入前三且门槛通过，可作为渠道AB测试或主主题舆情风险 fallback。"
    elif c["calc"]["exact"]:
        c["reason"] = "与竞品同期主题存在直接撞题，避让规则一票淘汰。"
    elif c["calc"]["gate"] == "淘汰":
        c["reason"] = "未通过节日心智、机制耦合、年度区隔或合规门槛。"
    else:
        c["reason"] = "门槛通过但综合得分未进入前三，不进入本轮投放。"

winner = next(c for c in candidates if c["decision"] == "主主题")
backups = sorted([c for c in candidates if c["decision"] == "备选"], key=lambda x: x["rank"])
assert winner["id"] == "C05"
assert [c["id"] for c in backups] == ["C02", "C09"]
assert winner["theme"] == WINNER_THEME
winner_score = winner["calc"]["final"]
theme_strength = q6(winner_score / D(100))

weighted_conv = q6(sum(m["share"] * m["conv_uplift"] for m in mechanisms))
weighted_basket = q6(sum(m["share"] * m["basket_uplift"] for m in mechanisms))
weighted_cost = q6(sum(m["share"] * m["cost_rate"] for m in mechanisms))
assert weighted_conv == Decimal("0.114900")
assert weighted_basket == Decimal("0.070200")
assert weighted_cost == Decimal("0.041050")

# 效果预估逐渠道实算。Excel 公式必须与此处 Decimal 结果一致。
for ch in channels:
    ch["adj_ctr"] = q6(ch["ctr"] * (D(1) + D("0.08") * theme_strength * ch["fit"]))
    ch["clicks"] = int(q0(D(ch["impressions"]) * ch["adj_ctr"]))
    ch["adj_cvr"] = q6(ch["cvr"] * (D(1) + weighted_conv * theme_strength * ch["fit"]))
    ch["orders"] = int(q0(D(ch["clicks"]) * ch["adj_cvr"]))
    ch["adj_aov"] = q2(ch["aov"] * (D(1) + weighted_basket))
    ch["gmv"] = q2(D(ch["orders"]) * ch["adj_aov"])
    ch["roi"] = q2(ch["gmv"] / D(ch["cost"]))
    ch["new_buyers"] = int(q0(D(ch["orders"]) * ch["new_ratio"]))
    ch["base_clicks"] = int(q0(D(ch["impressions"]) * ch["ctr"]))
    ch["base_orders"] = int(q0(D(ch["base_clicks"]) * ch["cvr"]))
    ch["base_gmv"] = q2(D(ch["base_orders"]) * ch["aov"])
    ch["increment_gmv"] = q2(ch["gmv"] - ch["base_gmv"])
    ch["increment_rate"] = q6(ch["increment_gmv"] / ch["base_gmv"])
    ch["coverage"] = q2(D(ch["inventory"]) / D(ch["orders"]))
    ch["inventory_status"] = "充足" if ch["coverage"] >= D("1.2") else "紧绷" if ch["coverage"] >= D("1") else "不足"

effect_totals = dict(
    impressions=sum(c["impressions"] for c in channels),
    clicks=sum(c["clicks"] for c in channels),
    orders=sum(c["orders"] for c in channels),
    gmv=sum(c["gmv"] for c in channels),
    cost=sum(D(c["cost"]) for c in channels),
    new_buyers=sum(c["new_buyers"] for c in channels),
    base_clicks=sum(c["base_clicks"] for c in channels),
    base_orders=sum(c["base_orders"] for c in channels),
    base_gmv=sum(c["base_gmv"] for c in channels),
    increment_gmv=sum(c["increment_gmv"] for c in channels),
    inventory=sum(c["inventory"] for c in channels),
)
effect_totals["adj_ctr"] = q6(D(effect_totals["clicks"]) / D(effect_totals["impressions"]))
effect_totals["adj_cvr"] = q6(D(effect_totals["orders"]) / D(effect_totals["clicks"]))
effect_totals["base_aov"] = q2(effect_totals["base_gmv"] / D(effect_totals["base_orders"]))
effect_totals["adj_aov"] = q2(effect_totals["gmv"] / D(effect_totals["orders"]))
effect_totals["roi"] = q2(effect_totals["gmv"] / effect_totals["cost"])
effect_totals["new_ratio"] = q6(D(effect_totals["new_buyers"]) / D(effect_totals["orders"]))
effect_totals["increment_rate"] = q6(effect_totals["increment_gmv"] / effect_totals["base_gmv"])
effect_totals["coverage"] = q2(D(effect_totals["inventory"]) / D(effect_totals["orders"]))
effect_totals["inventory_status"] = "整体充足" if effect_totals["coverage"] >= D("1.2") else "整体紧绷"
assert q2(effect_totals["gmv"] - effect_totals["base_gmv"] - effect_totals["increment_gmv"]) == Decimal("0.00")
assert effect_totals["cost"] == MEDIA_TOTAL_COST

# 机制归因 GMV：前两项四舍五入，最后一项用剩余法，保证金额勾稽差为 0。
mechanisms[0]["attributed_gmv"] = q2(effect_totals["gmv"] * mechanisms[0]["share"])
mechanisms[1]["attributed_gmv"] = q2(effect_totals["gmv"] * mechanisms[1]["share"])
mechanisms[2]["attributed_gmv"] = q2(effect_totals["gmv"] - mechanisms[0]["attributed_gmv"] - mechanisms[1]["attributed_gmv"])
for m in mechanisms:
    m["weighted_conv"] = q6(m["share"] * m["conv_uplift"])
    m["weighted_basket"] = q6(m["share"] * m["basket_uplift"])
    m["weighted_cost"] = q6(m["share"] * m["cost_rate"])
    m["theme_copy"] = f"{winner['theme']}｜{m['copy']}"
    m["copy_check"] = "通过" if m["copy"] in m["theme_copy"] else "缺失"
mechanism_gmv_total = sum(m["attributed_gmv"] for m in mechanisms)
mechanism_gmv_diff = q2(mechanism_gmv_total - effect_totals["gmv"])
assert mechanism_gmv_diff == Decimal("0.00")

# 多渠道变体校验。
for ch in channels:
    text = ch["variant"]
    ch["length"] = len(text)
    ch["length_pass"] = "通过" if ch["length"] <= ch["max_chars"] else "超字数"
    ch["full_reduction_flag"] = "是" if "满300减50" in text else "否"
    ch["gift_flag"] = "是" if ("赠" in text or "礼" in text) else "否"
    ch["member_flag"] = "是" if "会员" in text else "否"
    ch["mechanism_count"] = int(ch["full_reduction_flag"] == "是") + int(ch["gift_flag"] == "是") + int(ch["member_flag"] == "是")
    ch["coupling_pass"] = "通过" if ch["mechanism_count"] >= 1 else "缺失"
    ch["theme_flag"] = "是" if "轻柔" in text else "否"
    ch["overall_pass"] = "通过" if ch["length_pass"] == "通过" and ch["coupling_pass"] == "通过" else "不通过"

variant_counts = dict(
    total=len(channels),
    length_pass=sum(1 for c in channels if c["length_pass"] == "通过"),
    full_reduction=sum(1 for c in channels if c["full_reduction_flag"] == "是"),
    gift=sum(1 for c in channels if c["gift_flag"] == "是"),
    member=sum(1 for c in channels if c["member_flag"] == "是"),
    mechanism_mentions=sum(c["mechanism_count"] for c in channels),
    coupling_pass=sum(1 for c in channels if c["coupling_pass"] == "通过"),
    theme=sum(1 for c in channels if c["theme_flag"] == "是"),
    overall=sum(1 for c in channels if c["overall_pass"] == "通过"),
)

matrix_rows = []
for c in candidates:
    matrix_rows.extend(c["calc"]["rows"])
assert len(matrix_rows) == 96
candidate_counts = dict(
    total=len(candidates),
    gate_pass=sum(1 for c in candidates if c["calc"]["gate"] == "通过"),
    exact=sum(1 for c in candidates if c["calc"]["exact"]),
    main=sum(1 for c in candidates if c["decision"] == "主主题"),
    backup=sum(1 for c in candidates if c["decision"] == "备选"),
    rejected=sum(1 for c in candidates if c["decision"] == "不采用"),
)
assert candidate_counts["total"] == candidate_counts["main"] + candidate_counts["backup"] + candidate_counts["rejected"]
assert candidate_counts["main"] == 1 and candidate_counts["backup"] == 2
conflict_counts = Counter(r["level"] for r in matrix_rows)
competitor_exact_hits = [r for r in matrix_rows if r["exact"]]
assert len(competitor_exact_hits) == 2

promo_cost = q2(effect_totals["gmv"] * weighted_cost)
total_investment = q2(effect_totals["cost"] + promo_cost)
total_roi = q2(effect_totals["gmv"] / total_investment)
gmv_target_rate = q6(effect_totals["gmv"] / TARGET_GMV)
new_buyer_target_rate = q6(D(effect_totals["new_buyers"]) / D(TARGET_NEW_BUYERS))
increment_rate_total = effect_totals["increment_rate"]

# ============================================================
# 二、附件01 618大促业务目标与促销机制输入
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "大促节奏"
phase_rows = [
    ["预热蓄水", date(2026, 5, 20), date(2026, 5, 31), "种草、加购、会员召回", "不公布最终主题评分，只测试素材点击"],
    ["开门红", date(2026, 6, 1), date(2026, 6, 3), "主题首发+满300减50", "平台旗舰店、内容电商店优先"],
    ["品类承接", date(2026, 6, 4), date(2026, 6, 7), "寝居/洗护/棉品分品类承接", "赠品库存逐日监控"],
    ["会员日", MEMBER_DAY, MEMBER_DAY, "会员双倍积分+20元券", "CRM、小程序、社群优先"],
    ["冲刺返场", date(2026, 6, 9), date(2026, 6, 18), "满减+赠品持续，淘汰低效素材", "每日复盘CTR/CVR"],
]
write_table(ws, 1, ["阶段", "开始日期", "结束日期", "运营重点", "备注"], phase_rows,
            fmts={2: DATE_FMT, 3: DATE_FMT}, widths=[14, 12, 12, 46, 52],
            title=f"{ENTITY} · 附件01 {CAMPAIGN} campaign节奏输入",
            notes=["口径：本附件只提供业务目标、节奏、货盘与促销机制输入，不给出候选主题评分或最终主题结论。"])
ws2 = wb.create_sheet("经营目标与约束")
target_rows = [
    ["GMV目标", float(TARGET_GMV), "元", "2026-05-20至2026-06-18全渠道成交目标"],
    ["新客目标", TARGET_NEW_BUYERS, "人", "首次购买用户，按渠道新客占比预估"],
    ["媒体预算", float(MEDIA_TOTAL_COST), "元", "六渠道媒体费用合计，不含促销成本"],
    ["候选主题数", len(candidates), "个", "工作坊冻结的主题池"],
    ["竞品观察数", len(competitors), "个", "同期公开主题与机制观察对象"],
    ["渠道数", len(channels), "个", "需要输出主题变体的渠道"],
    ["年度品牌主题", ANNUAL_THEME, "文本", "全年贯穿，不得被618 campaign主题替代"],
]
write_table(ws2, 1, ["项目", "数值", "单位", "口径说明"], target_rows,
            fmts={2: NUM2_FMT}, widths=[20, 18, 12, 82], title=f"{ENTITY} · 附件01 经营目标与边界约束")
ws3 = wb.create_sheet("促销机制输入")
mech_rows = []
for m in mechanisms:
    mech_rows.append([m["id"], m["type"], m["copy"], m["window"], m["share"], m["conv_uplift"], m["basket_uplift"], m["cost_rate"], m["logic"]])
write_table(ws3, 1,
            ["机制编号", "机制类型", "机制文案", "生效窗口", "主机制归因占比", "转化提升假设", "客单提升假设", "成本率假设", "耦合输入说明"],
            mech_rows, fmts={5: PCT6_FMT, 6: PCT6_FMT, 7: PCT6_FMT, 8: PCT6_FMT},
            widths=[10, 14, 34, 26, 14, 14, 14, 14, 84],
            title=f"{ENTITY} · 附件01 满减/赠品/会员日机制输入",
            notes=["口径：主机制归因占比是互斥归因假设，合计必须为100%；提升率和成本率来自2025年618与2026年38大促回归校准。"])
ws4 = wb.create_sheet("主推货盘")
sku_rows = [
    ["SKU-001", "柔润洗护套组", "婴童洗护", 399, 6200, "满减+赠品", "夏季高频消耗，适合囤货"],
    ["SKU-002", "云感安睡凉席", "寝居用品", 329, 4100, "满减", "夏季应季，内容种草强"],
    ["SKU-003", "柔棉睡袋", "寝居用品", 359, 3600, "满减+会员券", "会员复购占比高"],
    ["SKU-004", "轻薄纱布巾", "棉品服饰", 129, 8800, "赠品凑单", "低客单凑单品"],
    ["SKU-005", "柔护旅行装", "婴童洗护", 69, 5200, "赠品", "只作为赠品与拉新体验装"],
    ["SKU-006", "透气连体衣", "棉品服饰", 199, 5300, "满减", "夏季焕新"],
    ["SKU-007", "喂养便携套组", "喂养用品", 259, 2800, "满减", "出行场景补充"],
    ["SKU-008", "安睡枕", "寝居用品", 229, 2500, "会员券", "会员日主推"],
]
write_table(ws4, 1, ["SKU编号", "SKU名称", "类目", "大促价元", "可售库存件", "适用机制", "备货说明"], sku_rows,
            fmts={4: NUM2_FMT, 5: INT_FMT}, widths=[12, 22, 14, 12, 12, 18, 58],
            title=f"{ENTITY} · 附件01 618主推货盘与库存输入")
wb.save(os.path.join(ATT, "附件01_618大促业务目标与促销机制输入.xlsx"))
print("att01 done")

# ============================================================
# 三、附件02 618节日心智与品牌资产证据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "618心智证据"
mind_rows = [
    ["囤货省心", 486, D("0.385714"), "大促期间一次买齐洗护/寝居消耗品", "搜索词：母婴囤货、618母婴清单"],
    ["夏季焕新", 352, D("0.279365"), "凉席、纱布巾、轻薄衣物需求上升", "搜索词：宝宝夏天、婴儿凉席"],
    ["比价满减", 327, D("0.259524"), "用户主动计算满减门槛和凑单组合", "评论区高频：凑单、满减、到手价"],
    ["赠品试用", 214, D("0.169841"), "旅行装/小样降低新客尝试顾虑", "评论区高频：赠品、试用装"],
    ["会员权益", 176, D("0.139683"), "老客关注积分、券和会员日专属价", "CRM调研：会员日何时开始"],
    ["礼赠场景", 93, D("0.073810"), "送礼不是本题主场景，仅作辅助证据", "搜索词：新生儿礼物"],
]
write_table(ws, 1, ["心智主题", "样本人次", "样本人次占比", "洞察摘要", "证据摘录"], mind_rows,
            fmts={2: INT_FMT, 3: PCT6_FMT}, widths=[18, 12, 14, 64, 68],
            title=f"{ENTITY} · 附件02 618节日心智证据（n=1260，多选）",
            notes=["口径：2026-04-28至2026-05-10站内搜索、问卷和评论语义抽样；多选占比不按100%闭合。"])
ws2 = wb.create_sheet("品牌资产证据")
asset_rows = [
    ["年度品牌主题", ANNUAL_THEME, "全年品牌资产", "表达柔软守护和宝宝自在生长，长周期心智，不直接承担促销转化"],
    ["品牌调性词", "轻柔、柔护、安心、自在", "语言资产", "主题候选应至少承接一项，但不能机械复制年度主题"],
    ["产品证据", "柔润洗护、云感安睡、柔棉睡袋、轻薄纱布", "货品资产", "可支撑夏季轻柔、安睡、囤货场景"],
    ["视觉资产", "浅云白、棉柔粉、低饱和蓝", "视觉资产", "大促视觉需保留品牌识别，不做纯红价签化"],
    ["表达禁区", "医疗功效、绝对化最低价、无法证明的品质第一", "合规边界", "不得写治疗、抗菌保证、全网最低、省到底等不可证或绝对化承诺"],
]
write_table(ws2, 1, ["资产项", "内容", "资产类型", "使用边界"], asset_rows,
            widths=[18, 52, 18, 92], title=f"{ENTITY} · 附件02 品牌资产与表达边界")
ws3 = wb.create_sheet("年度主题区隔")
sep_rows = [
    ["时间跨度", "年度主题贯穿2026全年", "618 campaign仅服务2026-05-20至2026-06-18"],
    ["核心目标", "年度主题建设长期品牌心智", "618主题服务大促转化、加购、凑单和会员复购"],
    ["机制关系", "年度主题不直接绑定价格机制", "618主题必须与满减、赠品、会员日文案自然耦合"],
    ["语言关系", "年度主题使用“柔软守护，自在生长”", "618主题可承接“轻柔/安心”资产，但不得照搬“自在生长”"],
    ["评估重点", "一致性、资产沉淀、跨季度适配", "节日心智、竞品避让、渠道短文案、效果预估"],
]
write_table(ws3, 1, ["维度", "年度品牌大主题", "618大促campaign主题"], sep_rows,
            widths=[18, 70, 82], title=f"{ENTITY} · 附件02 年度主题与大促campaign主题区隔")
wb.save(os.path.join(ATT, "附件02_618节日心智与品牌资产证据.xlsx"))
print("att02 done")

# ============================================================
# 四、附件03 候选主题池与评审原始输入
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "候选主题池"
cand_rows = []
for c in candidates:
    cand_rows.append([c["id"], c["theme"], wrapped_tokens(c["tokens"]), c["holiday"], c["brand"], c["promo"],
                      c["channel"], c["compliance"], c["annual"], c["risk"], c["source"], c["evidence"]])
write_table(ws, 1,
            ["候选编号", "候选主题", "语义标签串", "节日心智分", "品牌一致分", "机制耦合分", "渠道适配分",
             "合规清晰分", "年度区隔分", "合规风险点", "来源", "评审证据摘记"],
            cand_rows,
            fmts={4: NUM1_FMT, 5: NUM1_FMT, 6: NUM1_FMT, 7: NUM1_FMT, 8: NUM1_FMT, 9: NUM1_FMT, 10: INT_FMT},
            widths=[10, 30, 34, 12, 12, 12, 12, 12, 12, 12, 18, 78],
            title=f"{ENTITY} · 附件03 618 campaign候选主题池与评审原始分（12个）",
            notes=["口径：五个0-5分维度为品牌、内容、渠道、会员、合规五方评审均值输入；本附件不提供加权分、排名或采用结论。"])
ws2 = wb.create_sheet("评分权重与门槛")
weight_rows = [
    ["节日心智借势", D("0.30"), "是否承接618囤货、夏季焕新、比价满减等大促心智"],
    ["品牌资产一致", D("0.20"), "是否承接轻柔、柔护、安心等品牌资产且不过度促销化"],
    ["促销机制耦合", D("0.25"), "是否能自然连接满减、赠品、会员日，不变成生硬价签"],
    ["多渠道适配", D("0.15"), "是否能压缩为平台、内容、私域、CRM不同长度变体"],
    ["合规清晰", D("0.10"), "是否表达清楚且无绝对化、医疗化、无法证明承诺"],
]
write_table(ws2, 1, ["评分维度", "权重", "评分口径"], weight_rows,
            fmts={2: PCT6_FMT}, widths=[22, 12, 104], title=f"{ENTITY} · 附件03 主题评分权重输入")
ws3 = wb.create_sheet("入围门槛规则")
gate_rows = [
    ["直接撞题", "与竞品同期主题互相包含或完全相同即淘汰", "一票淘汰"],
    ["合规风险点", "风险点达到3即淘汰；1至2按每点5分扣分", "门槛+扣分"],
    ["机制耦合分", "低于4.0分即不具备大促主题资格", "门槛"],
    ["节日心智分", "低于4.0分即不具备大促主题资格", "门槛"],
    ["年度区隔分", "低于3.0分视为过度贴近年度主题", "门槛"],
    ["主题长度", "6至16个字符；过短缺少心智，过长不利于渠道变体", "门槛"],
    ["扣分规则", "最高竞品语义相似度×12分+合规风险点×5分，从加权原始分扣除", "扣分"],
]
write_table(ws3, 1, ["规则项", "规则口径", "规则类型"], gate_rows,
            widths=[20, 100, 18], title=f"{ENTITY} · 附件03 入围门槛与扣分规则")
wb.save(os.path.join(ATT, "附件03_候选主题池与评审原始输入.xlsx"))
print("att03 done")

# ============================================================
# 五、附件04 竞品同期主题与避让规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "竞品同期主题"
comp_rows = []
for p in competitors:
    comp_rows.append([p["id"], p["theme"], wrapped_tokens(p["tokens"]), p["channel"], p["window"], p["mechanism"],
                      "公开页面/站内广告/会员通知观察"])
write_table(ws, 1, ["竞品编号", "竞品同期主题", "语义标签串", "主要渠道", "观察窗口", "同期机制", "证据来源"], comp_rows,
            widths=[10, 30, 36, 16, 28, 22, 56],
            title=f"{ENTITY} · 附件04 竞品同期主题观察台账（8个）",
            notes=["口径：竞品名称匿名化为P01-P08；只记录公开可见主题、窗口、渠道和机制，不使用爬虫或非公开数据。"])
ws2 = wb.create_sheet("避让评分规则")
avoid_rows = [
    ["直接撞题", "候选主题与竞品主题互相包含或完全相同", "一票淘汰", "即使得分最高也不得采用"],
    ["高冲突", "4个标准化语义标签中重合3至4个，且未直接撞题", "最高相似度≥75%", "需强扣分并原则上避让"],
    ["中冲突", "4个标准化语义标签中重合2个", "最高相似度50%", "可采用但必须保留明确差异词"],
    ["低冲突", "4个标准化语义标签中重合1个", "最高相似度25%", "可接受"],
    ["无冲突", "无标准化语义标签重合", "最高相似度0%", "可接受"],
    ["相似度扣分", "最高相似度×12分", "从加权原始分扣除", "相似度按重合标签数/4计算"],
]
write_table(ws2, 1, ["避让等级", "判定口径", "处理规则", "说明"], avoid_rows,
            widths=[18, 64, 32, 72], title=f"{ENTITY} · 附件04 竞品主题避让规则")
ws3 = wb.create_sheet("语义标签提取口径")
token_rows = [
    ["标准化标签", "每个主题提取4个语义标签，同义词归一，如“囤”“囤货季”归一为“囤货”"],
    ["标签边界", "标签串以竖线包裹，匹配时按完整标签匹配，避免“安心”误命中“安心囤货”组合标签"],
    ["直接撞题", "按主题原文互相包含判断，不按标签相似度替代"],
    ["避让目标", "不是消灭所有转化词，而是避免同期消费者把棉朵BloomBaby主题误认为竞品主题"],
]
write_table(ws3, 1, ["术语", "定义"], token_rows,
            widths=[20, 112], title=f"{ENTITY} · 附件04 语义标签与撞题口径")
wb.save(os.path.join(ATT, "附件04_竞品同期主题与避让规则.xlsx"))
print("att04 done")

# ============================================================
# 六、附件05 渠道约束与效果预测基准
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道基准输入"
ch_rows = []
for ch in channels:
    ch_rows.append([ch["name"], ch["impressions"], ch["ctr"], ch["cvr"], ch["aov"], ch["cost"],
                    ch["fit"], ch["new_ratio"], ch["inventory"], ch["max_chars"]])
write_table(ws, 1,
            ["渠道", "预估曝光量", "基准CTR", "基准CVR", "基准客单价元", "媒体成本元",
             "主题适配系数", "新客占比", "可售库存件", "主题变体字数上限"],
            ch_rows,
            fmts={2: INT_FMT, 3: PCT6_FMT, 4: PCT6_FMT, 5: NUM2_FMT, 6: NUM2_FMT, 7: RATIO6_FMT,
                  8: PCT6_FMT, 9: INT_FMT, 10: INT_FMT},
            widths=[16, 14, 12, 12, 14, 14, 14, 12, 12, 16],
            title=f"{ENTITY} · 附件05 六渠道效果预测基准输入",
            notes=["口径：基准CTR/CVR/AOV来自2025年618同渠道后验分布；主题适配系数表示渠道内容形态对柔性品牌表达的承载能力。渠道可售库存是扣减赠品安全库存和未分配备货后的投放分配量，不与附件01 SKU总库存简单相等。"])
ws2 = wb.create_sheet("效果模型假设")
model_rows = [
    ["主题点击提升上限", D("0.08"), "主主题得分100分且渠道适配系数1.0时，CTR最高提升8%"],
    ["转化提升权重", "按促销机制归因占比加权", "满减52%、赠品27%、会员日21%"],
    ["客单提升权重", "按促销机制归因占比加权", "同一个加权口径同时用于避免机制重复计算"],
    ["库存覆盖", "可售库存/预估订单", "1.2倍以上为充足，1.0至1.2倍为紧绷，低于1.0为不足"],
    ["目标达成", "预估GMV/6200000元；预估新客/11500人", "比例保留6位小数"],
]
write_table(ws2, 1, ["模型项", "输入值", "口径说明"], model_rows,
            fmts={2: PCT6_FMT}, widths=[24, 34, 92], title=f"{ENTITY} · 附件05 效果预测模型假设")
ws3 = wb.create_sheet("渠道文案约束")
copy_rows = [
    ["平台旗舰店", "货架场景，主题+核心满减优先", "不得超过30字符"],
    ["内容电商店", "内容场景，可承接夏季场景和赠品利益点", "不得超过38字符"],
    ["自营平台店", "货架场景，短文案优先", "不得超过26字符"],
    ["微信小程序", "服务通知与首页焦点图，会员权益优先", "不得超过34字符"],
    ["社群私域", "社群海报与接龙，可容纳三机制叠加", "不得超过42字符"],
    ["会员CRM", "短信/企微/会员中心，会员权益前置", "不得超过50字符"],
]
write_table(ws3, 1, ["渠道", "文案场景", "硬性约束"], copy_rows,
            widths=[16, 80, 28], title=f"{ENTITY} · 附件05 渠道文案约束")
wb.save(os.path.join(ATT, "附件05_渠道约束与效果预测基准.xlsx"))
print("att05 done")

# ============================================================
# 七、交付物：618 campaign主题制定报告（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "campaign决策总览"
ws_detail = wb.create_sheet("候选主题评估")
ws_matrix = wb.create_sheet("竞品避让矩阵")
ws_mech = wb.create_sheet("促销机制耦合")
ws_variant = wb.create_sheet("多渠道主题变体")
ws_effect = wb.create_sheet("效果预估模型")
ws_report = wb.create_sheet("主题报告与执行动作")

MATRIX_FIRST = 4
MATRIX_LAST = MATRIX_FIRST + len(matrix_rows) - 1
DETAIL_FIRST = 4
DETAIL_LAST = DETAIL_FIRST + len(candidates) - 1
MECH_FIRST = 4
MECH_LAST = MECH_FIRST + len(mechanisms) - 1
MECH_TOTAL = MECH_LAST + 1
VAR_FIRST = 4
VAR_LAST = VAR_FIRST + len(channels) - 1
VAR_TOTAL = VAR_LAST + 1
EFFECT_FIRST = 5
EFFECT_LAST = EFFECT_FIRST + len(channels) - 1
EFFECT_TOTAL = EFFECT_LAST + 1

# ---- Sheet3 竞品避让矩阵 ----
matrix_header = ["候选编号", "候选主题", "候选语义标签串", "竞品编号", "竞品主题", "竞品标签1", "竞品标签2",
                 "竞品标签3", "竞品标签4", "直接撞题", "重合标签数", "语义相似度", "避让等级", "同期机制"]
for ccol, h in enumerate(matrix_header, 1):
    put(ws_matrix, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_matrix.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 候选主题×竞品同期主题避让矩阵").font = TITLE_FONT
ws_matrix.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(matrix_header))
for ridx, row in enumerate(matrix_rows, MATRIX_FIRST):
    c = row["candidate"]
    p = row["competitor"]
    overlap_formula = "+".join(
        f"IF(ISNUMBER(SEARCH(\"|\"&{get_column_letter(col)}{ridx}&\"|\",C{ridx})),1,0)" for col in range(6, 10)
    )
    vals = [
        c["id"], c["theme"], wrapped_tokens(c["tokens"]), p["id"], p["theme"],
        p["tokens"][0], p["tokens"][1], p["tokens"][2], p["tokens"][3],
        (f"=IF(OR(ISNUMBER(SEARCH(E{ridx},B{ridx})),ISNUMBER(SEARCH(B{ridx},E{ridx}))),\"是\",\"否\")", "是" if row["exact"] else "否"),
        ("=" + overlap_formula, row["overlap"]),
        (f"=ROUND(K{ridx}/4,6)", row["ratio"]),
        (f"=IF(J{ridx}=\"是\",\"直接撞题\",IF(L{ridx}>=0.75,\"高冲突\",IF(L{ridx}>=0.5,\"中冲突\",IF(L{ridx}>=0.25,\"低冲突\",\"无冲突\"))))", row["level"]),
        p["mechanism"],
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col == 11 else PCT6_FMT if col == 12 else None
        put(ws_matrix, ridx, col, val, fmt=fmt)
autowidth(ws_matrix, [10, 30, 36, 10, 30, 14, 14, 14, 14, 10, 12, 12, 12, 22])
wrap_all(ws_matrix)

# ---- Sheet2 候选主题评估 ----
detail_header = ["候选编号", "候选主题", "语义标签串", "节日心智分", "品牌一致分", "机制耦合分", "渠道适配分",
                 "合规清晰分", "年度区隔分", "合规风险点", "主题字数", "加权原始分", "最高相似度", "相似度扣分",
                 "合规扣分", "直接撞题", "入围门槛", "最终得分", "排名", "决策", "最高冲突竞品", "决策理由"]
for ccol, h in enumerate(detail_header, 1):
    put(ws_detail, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_detail.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 候选主题量化评估").font = TITLE_FONT
ws_detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detail_header))
for idx, c in enumerate(candidates):
    r = DETAIL_FIRST + idx
    ms = MATRIX_FIRST + idx * len(competitors)
    me = ms + len(competitors) - 1
    vals = [
        c["id"], c["theme"], wrapped_tokens(c["tokens"]), c["holiday"], c["brand"], c["promo"], c["channel"],
        c["compliance"], c["annual"], c["risk"],
        (f"=LEN(B{r})", c["calc"]["length"]),
        (f"=ROUND((D{r}*0.3+E{r}*0.2+F{r}*0.25+G{r}*0.15+H{r}*0.1)/5*100,2)", c["calc"]["raw"]),
        (f"=ROUND(MAX('竞品避让矩阵'!$L${ms}:$L${me}),6)", c["calc"]["max_ratio"]),
        (f"=ROUND(M{r}*12,2)", c["calc"]["sim_penalty"]),
        (f"=ROUND(J{r}*5,2)", c["calc"]["comp_penalty"]),
        (f"=IF(COUNTIF('竞品避让矩阵'!$J${ms}:$J${me},\"是\")>0,\"是\",\"否\")", "是" if c["calc"]["exact"] else "否"),
        (f"=IF(AND(P{r}=\"否\",J{r}<3,F{r}>=4,D{r}>=4,I{r}>=3,K{r}>=6,K{r}<=16),\"通过\",\"淘汰\")", c["calc"]["gate"]),
        (f"=ROUND(MAX(0,L{r}-N{r}-O{r}),2)", c["calc"]["final"]),
        (f"=SUMPRODUCT(($R${DETAIL_FIRST}:$R${DETAIL_LAST}>R{r})*1)+1", c["rank"]),
        (f"=IF(AND(S{r}=1,Q{r}=\"通过\"),\"主主题\",IF(AND(S{r}<=3,Q{r}=\"通过\"),\"备选\",\"不采用\"))", c["decision"]),
        (f"=INDEX('竞品避让矩阵'!$E${ms}:$E${me},MATCH(M{r},'竞品避让矩阵'!$L${ms}:$L${me},0))", c["calc"]["first_max"]["competitor"]["theme"]),
        c["reason"],
    ]
    for col, val in enumerate(vals, 1):
        if col in {4, 5, 6, 7, 8, 9}:
            fmt = NUM1_FMT
        elif col in {10, 11}:
            fmt = INT_FMT
        elif col in {12, 14, 15, 18, 19}:
            fmt = NUM2_FMT
        elif col == 13:
            fmt = PCT6_FMT
        else:
            fmt = None
        put(ws_detail, r, col, val, fmt=fmt)
autowidth(ws_detail, [10, 30, 36, 12, 12, 12, 12, 12, 12, 12, 10, 12, 12, 12, 10, 10, 10, 12, 8, 10, 30, 88])
wrap_all(ws_detail)

# ---- Sheet6 效果预估模型（先写，供促销机制引用） ----
effect_header = ["渠道", "曝光量", "基准CTR", "主题适配系数", "调整后CTR", "预估点击", "基准CVR", "调整后CVR",
                 "预估订单", "基准客单价元", "调整后客单价元", "预估GMV元", "媒体成本元", "媒体ROI", "新客占比",
                 "预估新客", "基准点击", "基准订单", "基准GMV元", "增量GMV元", "增量率", "可售库存件",
                 "库存覆盖倍数", "库存状态"]
for ccol, h in enumerate(effect_header, 1):
    put(ws_effect, 4, ccol, h, bold=True, fill=HDR_FILL)
ws_effect.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 主题效果预估模型").font = TITLE_FONT
ws_effect.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(effect_header))
summary_inputs = [
    ("主主题得分", (f"=INDEX('候选主题评估'!$R${DETAIL_FIRST}:$R${DETAIL_LAST},MATCH(\"主主题\",'候选主题评估'!$T${DETAIL_FIRST}:$T${DETAIL_LAST},0))", winner_score), NUM2_FMT),
    ("加权转化提升", ("='促销机制耦合'!K7", weighted_conv), PCT6_FMT),
    ("加权客单提升", ("='促销机制耦合'!L7", weighted_basket), PCT6_FMT),
    ("加权成本率", ("='促销机制耦合'!M7", weighted_cost), PCT6_FMT),
    ("GMV目标", TARGET_GMV, NUM2_FMT),
    ("新客目标", TARGET_NEW_BUYERS, INT_FMT),
]
for pair_idx, (label, val, fmt) in enumerate(summary_inputs):
    col = pair_idx * 2 + 1
    put(ws_effect, 2, col, label, bold=True)
    put(ws_effect, 2, col + 1, val, fmt=fmt)
for idx, ch in enumerate(channels):
    r = EFFECT_FIRST + idx
    vals = [
        ch["name"], ch["impressions"], ch["ctr"], ch["fit"],
        (f"=ROUND(C{r}*(1+0.08*$B$2/100*D{r}),6)", ch["adj_ctr"]),
        (f"=ROUND(B{r}*E{r},0)", ch["clicks"]),
        ch["cvr"],
        (f"=ROUND(G{r}*(1+$D$2*$B$2/100*D{r}),6)", ch["adj_cvr"]),
        (f"=ROUND(F{r}*H{r},0)", ch["orders"]),
        ch["aov"],
        (f"=ROUND(J{r}*(1+$F$2),2)", ch["adj_aov"]),
        (f"=ROUND(I{r}*K{r},2)", ch["gmv"]),
        ch["cost"],
        (f"=ROUND(L{r}/M{r},2)", ch["roi"]),
        ch["new_ratio"],
        (f"=ROUND(I{r}*O{r},0)", ch["new_buyers"]),
        (f"=ROUND(B{r}*C{r},0)", ch["base_clicks"]),
        (f"=ROUND(Q{r}*G{r},0)", ch["base_orders"]),
        (f"=ROUND(R{r}*J{r},2)", ch["base_gmv"]),
        (f"=ROUND(L{r}-S{r},2)", ch["increment_gmv"]),
        (f"=ROUND(T{r}/S{r},6)", ch["increment_rate"]),
        ch["inventory"],
        (f"=ROUND(V{r}/I{r},2)", ch["coverage"]),
        (f"=IF(W{r}>=1.2,\"充足\",IF(W{r}>=1,\"紧绷\",\"不足\"))", ch["inventory_status"]),
    ]
    for col, val in enumerate(vals, 1):
        if col in {2, 6, 9, 16, 17, 18, 22}:
            fmt = INT_FMT
        elif col in {3, 5, 7, 8, 15, 21}:
            fmt = PCT6_FMT
        elif col in {4}:
            fmt = RATIO6_FMT
        elif col in {10, 11, 12, 13, 14, 19, 20, 23}:
            fmt = NUM2_FMT
        else:
            fmt = None
        put(ws_effect, r, col, val, fmt=fmt)
# 合计行
r = EFFECT_TOTAL
total_vals = [
    "合计",
    (f"=SUM(B{EFFECT_FIRST}:B{EFFECT_LAST})", effect_totals["impressions"]),
    "",
    "",
    (f"=ROUND(F{r}/B{r},6)", effect_totals["adj_ctr"]),
    (f"=SUM(F{EFFECT_FIRST}:F{EFFECT_LAST})", effect_totals["clicks"]),
    "",
    (f"=ROUND(I{r}/F{r},6)", effect_totals["adj_cvr"]),
    (f"=SUM(I{EFFECT_FIRST}:I{EFFECT_LAST})", effect_totals["orders"]),
    (f"=ROUND(S{r}/R{r},2)", effect_totals["base_aov"]),
    (f"=ROUND(L{r}/I{r},2)", effect_totals["adj_aov"]),
    (f"=SUM(L{EFFECT_FIRST}:L{EFFECT_LAST})", effect_totals["gmv"]),
    (f"=SUM(M{EFFECT_FIRST}:M{EFFECT_LAST})", effect_totals["cost"]),
    (f"=ROUND(L{r}/M{r},2)", effect_totals["roi"]),
    (f"=ROUND(P{r}/I{r},6)", effect_totals["new_ratio"]),
    (f"=SUM(P{EFFECT_FIRST}:P{EFFECT_LAST})", effect_totals["new_buyers"]),
    (f"=SUM(Q{EFFECT_FIRST}:Q{EFFECT_LAST})", effect_totals["base_clicks"]),
    (f"=SUM(R{EFFECT_FIRST}:R{EFFECT_LAST})", effect_totals["base_orders"]),
    (f"=SUM(S{EFFECT_FIRST}:S{EFFECT_LAST})", effect_totals["base_gmv"]),
    (f"=SUM(T{EFFECT_FIRST}:T{EFFECT_LAST})", effect_totals["increment_gmv"]),
    (f"=ROUND(T{r}/S{r},6)", effect_totals["increment_rate"]),
    (f"=SUM(V{EFFECT_FIRST}:V{EFFECT_LAST})", effect_totals["inventory"]),
    (f"=ROUND(V{r}/I{r},2)", effect_totals["coverage"]),
    (f"=IF(W{r}>=1.2,\"整体充足\",\"整体紧绷\")", effect_totals["inventory_status"]),
]
for col, val in enumerate(total_vals, 1):
    if col in {2, 6, 9, 16, 17, 18, 22}:
        fmt = INT_FMT
    elif col in {5, 8, 15, 21}:
        fmt = PCT6_FMT
    elif col in {10, 11, 12, 13, 14, 19, 20, 23}:
        fmt = NUM2_FMT
    else:
        fmt = None
    put(ws_effect, r, col, val, fmt=fmt, bold=True)
autowidth(ws_effect, [16, 14, 12, 14, 12, 12, 12, 12, 12, 14, 14, 16, 14, 10, 12, 12, 12, 12, 16, 16, 12, 12, 14, 12])
wrap_all(ws_effect)

# ---- Sheet4 促销机制耦合 ----
mech_header = ["机制编号", "机制类型", "机制文案", "生效窗口", "主机制归因占比", "转化提升假设", "客单提升假设",
               "成本率假设", "主题耦合文案", "归因GMV元", "加权转化提升", "加权客单提升", "加权成本率", "耦合校验"]
for ccol, h in enumerate(mech_header, 1):
    put(ws_mech, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_mech.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 主题×促销机制耦合").font = TITLE_FONT
ws_mech.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mech_header))
for idx, m in enumerate(mechanisms):
    r = MECH_FIRST + idx
    if idx < 2:
        gmv_formula = (f"=ROUND('效果预估模型'!$L${EFFECT_TOTAL}*E{r},2)", m["attributed_gmv"])
    else:
        gmv_formula = (f"='效果预估模型'!$L${EFFECT_TOTAL}-J{MECH_FIRST}-J{MECH_FIRST+1}", m["attributed_gmv"])
    vals = [
        m["id"], m["type"], m["copy"], m["window"], m["share"], m["conv_uplift"], m["basket_uplift"], m["cost_rate"],
        m["theme_copy"], gmv_formula,
        (f"=ROUND(E{r}*F{r},6)", m["weighted_conv"]),
        (f"=ROUND(E{r}*G{r},6)", m["weighted_basket"]),
        (f"=ROUND(E{r}*H{r},6)", m["weighted_cost"]),
        (f"=IF(ISNUMBER(SEARCH(C{r},I{r})),\"通过\",\"缺失\")", m["copy_check"]),
    ]
    for col, val in enumerate(vals, 1):
        fmt = PCT6_FMT if col in {5, 6, 7, 8, 11, 12, 13} else NUM2_FMT if col == 10 else None
        put(ws_mech, r, col, val, fmt=fmt)
mech_total_vals = [
    "合计/加权", "", "", "",
    (f"=SUM(E{MECH_FIRST}:E{MECH_LAST})", sum(m["share"] for m in mechanisms)),
    "", "", "",
    "归因合计与加权口径",
    (f"=SUM(J{MECH_FIRST}:J{MECH_LAST})", mechanism_gmv_total),
    (f"=SUM(K{MECH_FIRST}:K{MECH_LAST})", weighted_conv),
    (f"=SUM(L{MECH_FIRST}:L{MECH_LAST})", weighted_basket),
    (f"=SUM(M{MECH_FIRST}:M{MECH_LAST})", weighted_cost),
    (f"=IF(AND(ROUND(E{MECH_TOTAL},6)=1,COUNTIF(N{MECH_FIRST}:N{MECH_LAST},\"通过\")=3,ROUND(J{MECH_TOTAL}-'效果预估模型'!$L${EFFECT_TOTAL},2)=0),\"闭合\",\"不闭合\")", "闭合"),
]
for col, val in enumerate(mech_total_vals, 1):
    fmt = PCT6_FMT if col in {5, 11, 12, 13} else NUM2_FMT if col == 10 else None
    put(ws_mech, MECH_TOTAL, col, val, fmt=fmt, bold=True)
autowidth(ws_mech, [10, 14, 36, 24, 14, 14, 14, 14, 72, 16, 14, 14, 14, 12])
wrap_all(ws_mech)

# ---- Sheet5 多渠道主题变体 ----
variant_header = ["渠道", "主题变体文案", "主承接机制", "字数上限", "实际字数", "字数校验", "满减露出", "赠品露出",
                  "会员露出", "机制露出数", "机制耦合校验", "主题词露出", "综合校验", "主题适配系数", "使用说明"]
for ccol, h in enumerate(variant_header, 1):
    put(ws_variant, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_variant.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} 多渠道主题变体").font = TITLE_FONT
ws_variant.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(variant_header))
for idx, ch in enumerate(channels):
    r = VAR_FIRST + idx
    vals = [
        ch["name"], ch["variant"], ch["primary"], ch["max_chars"],
        (f"=LEN(B{r})", ch["length"]),
        (f"=IF(E{r}<=D{r},\"通过\",\"超字数\")", ch["length_pass"]),
        (f"=IF(ISNUMBER(SEARCH(\"满300减50\",B{r})),\"是\",\"否\")", ch["full_reduction_flag"]),
        (f"=IF(OR(ISNUMBER(SEARCH(\"赠\",B{r})),ISNUMBER(SEARCH(\"礼\",B{r}))),\"是\",\"否\")", ch["gift_flag"]),
        (f"=IF(ISNUMBER(SEARCH(\"会员\",B{r})),\"是\",\"否\")", ch["member_flag"]),
        (f"=(G{r}=\"是\")+(H{r}=\"是\")+(I{r}=\"是\")", ch["mechanism_count"]),
        (f"=IF(J{r}>=1,\"通过\",\"缺失\")", ch["coupling_pass"]),
        (f"=IF(ISNUMBER(SEARCH(\"轻柔\",B{r})),\"是\",\"否\")", ch["theme_flag"]),
        (f"=IF(AND(F{r}=\"通过\",K{r}=\"通过\"),\"通过\",\"不通过\")", ch["overall_pass"]),
        ch["fit"],
        "主视觉标题/利益点副标题使用；不得再叠加未经审批的低价承诺",
    ]
    for col, val in enumerate(vals, 1):
        fmt = INT_FMT if col in {4, 5, 10} else RATIO6_FMT if col == 14 else None
        put(ws_variant, r, col, val, fmt=fmt)
variant_total_vals = [
    "合计/闭合", "", "", "",
    (f"=SUM(E{VAR_FIRST}:E{VAR_LAST})", sum(c["length"] for c in channels)),
    (f"=COUNTIF(F{VAR_FIRST}:F{VAR_LAST},\"通过\")", variant_counts["length_pass"]),
    (f"=COUNTIF(G{VAR_FIRST}:G{VAR_LAST},\"是\")", variant_counts["full_reduction"]),
    (f"=COUNTIF(H{VAR_FIRST}:H{VAR_LAST},\"是\")", variant_counts["gift"]),
    (f"=COUNTIF(I{VAR_FIRST}:I{VAR_LAST},\"是\")", variant_counts["member"]),
    (f"=SUM(J{VAR_FIRST}:J{VAR_LAST})", variant_counts["mechanism_mentions"]),
    (f"=COUNTIF(K{VAR_FIRST}:K{VAR_LAST},\"通过\")", variant_counts["coupling_pass"]),
    (f"=COUNTIF(L{VAR_FIRST}:L{VAR_LAST},\"是\")", variant_counts["theme"]),
    (f"=COUNTIF(M{VAR_FIRST}:M{VAR_LAST},\"通过\")", variant_counts["overall"]),
    "",
    (f"=IF(AND(F{VAR_TOTAL}=6,K{VAR_TOTAL}=6,M{VAR_TOTAL}=6),\"闭合\",\"不闭合\")", "闭合"),
]
for col, val in enumerate(variant_total_vals, 1):
    fmt = INT_FMT if col in {5, 6, 7, 8, 9, 10, 11, 12, 13} else None
    put(ws_variant, VAR_TOTAL, col, val, fmt=fmt, bold=True)
autowidth(ws_variant, [16, 72, 18, 10, 10, 10, 10, 10, 10, 12, 14, 12, 12, 14, 76])
wrap_all(ws_variant)

# ---- Sheet1 campaign决策总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {CAMPAIGN} campaign主题制定决策总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)

metric_rows = []
def metric(label, value, unit, note, fmt=None):
    metric_rows.append((label, value, unit, note, fmt))

metric("候选主题总数", (f"=COUNTA('候选主题评估'!$A${DETAIL_FIRST}:$A${DETAIL_LAST})", candidate_counts["total"]), "个", "候选主题池冻结数量", INT_FMT)
metric("入围门槛通过数", (f"=COUNTIF('候选主题评估'!$Q${DETAIL_FIRST}:$Q${DETAIL_LAST},\"通过\")", candidate_counts["gate_pass"]), "个", "无直接撞题且通过合规/心智/机制/区隔/长度门槛", INT_FMT)
metric("主主题数", (f"=COUNTIF('候选主题评估'!$T${DETAIL_FIRST}:$T${DETAIL_LAST},\"主主题\")", candidate_counts["main"]), "个", "最终采用主题只能有1个", INT_FMT)
metric("备选主题数", (f"=COUNTIF('候选主题评估'!$T${DETAIL_FIRST}:$T${DETAIL_LAST},\"备选\")", candidate_counts["backup"]), "个", "排名第2至第3且门槛通过", INT_FMT)
metric("不采用数", (f"=COUNTIF('候选主题评估'!$T${DETAIL_FIRST}:$T${DETAIL_LAST},\"不采用\")", candidate_counts["rejected"]), "个", "未进入主主题或备选", INT_FMT)
metric("决策计数闭合", ("=IF(B4=B6+B7+B8,\"闭合\",\"不闭合\")", "闭合"), "校验", "候选总数=主主题+备选+不采用")
metric("直接撞题候选数", (f"=COUNTIF('候选主题评估'!$P${DETAIL_FIRST}:$P${DETAIL_LAST},\"是\")", candidate_counts["exact"]), "个", "与竞品同期主题互相包含或完全相同", INT_FMT)
metric("竞品避让矩阵行数", (f"=COUNTA('竞品避让矩阵'!$A${MATRIX_FIRST}:$A${MATRIX_LAST})", len(matrix_rows)), "行", "12个候选×8个竞品", INT_FMT)
metric("直接撞题矩阵命中", (f"=COUNTIF('竞品避让矩阵'!$J${MATRIX_FIRST}:$J${MATRIX_LAST},\"是\")", len(competitor_exact_hits)), "组", "候选-竞品直接撞题组合", INT_FMT)
metric("主主题", (f"=INDEX('候选主题评估'!$B${DETAIL_FIRST}:$B${DETAIL_LAST},MATCH(\"主主题\",'候选主题评估'!$T${DETAIL_FIRST}:$T${DETAIL_LAST},0))", winner["theme"]), "文本", "排名第1且入围门槛通过")
metric("主主题最终得分", (f"=INDEX('候选主题评估'!$R${DETAIL_FIRST}:$R${DETAIL_LAST},MATCH(\"主主题\",'候选主题评估'!$T${DETAIL_FIRST}:$T${DETAIL_LAST},0))", winner_score), "分", "加权原始分-相似度扣分-合规扣分", NUM2_FMT)
metric("第一备选主题", (f"=INDEX('候选主题评估'!$B${DETAIL_FIRST}:$B${DETAIL_LAST},MATCH(2,'候选主题评估'!$S${DETAIL_FIRST}:$S${DETAIL_LAST},0))", backups[0]["theme"]), "文本", "排名第2")
metric("第二备选主题", (f"=INDEX('候选主题评估'!$B${DETAIL_FIRST}:$B${DETAIL_LAST},MATCH(3,'候选主题评估'!$S${DETAIL_FIRST}:$S${DETAIL_LAST},0))", backups[1]["theme"]), "文本", "排名第3")
metric("促销机制数", (f"=COUNTA('促销机制耦合'!$A${MECH_FIRST}:$A${MECH_LAST})", len(mechanisms)), "个", "满减、赠品、会员日", INT_FMT)
metric("主机制占比合计", (f"='促销机制耦合'!$E${MECH_TOTAL}", sum(m["share"] for m in mechanisms)), "比例", "互斥归因占比合计应为100%", PCT6_FMT)
metric("机制归因GMV合计", (f"='促销机制耦合'!$J${MECH_TOTAL}", mechanism_gmv_total), "元", "三项机制归因GMV合计", NUM2_FMT)
metric("机制GMV勾稽差", (f"=ROUND('促销机制耦合'!$J${MECH_TOTAL}-'效果预估模型'!$L${EFFECT_TOTAL},2)", mechanism_gmv_diff), "元", "机制归因GMV合计-预估GMV，应为0.00", NUM2_FMT)
metric("渠道变体数", (f"=COUNTA('多渠道主题变体'!$A${VAR_FIRST}:$A${VAR_LAST})", variant_counts["total"]), "个", "需要投放主题变体的渠道数", INT_FMT)
metric("字数校验通过数", (f"='多渠道主题变体'!$F${VAR_TOTAL}", variant_counts["length_pass"]), "个", "主题变体不超过渠道字数上限", INT_FMT)
metric("机制耦合通过数", (f"='多渠道主题变体'!$K${VAR_TOTAL}", variant_counts["coupling_pass"]), "个", "每个变体至少露出一种促销机制", INT_FMT)
metric("渠道变体闭合", (f"='多渠道主题变体'!$O${VAR_TOTAL}", "闭合"), "校验", "字数、机制、综合校验均为6/6")
metric("预估曝光量", (f"='效果预估模型'!$B${EFFECT_TOTAL}", effect_totals["impressions"]), "次", "六渠道曝光量合计", INT_FMT)
metric("预估点击", (f"='效果预估模型'!$F${EFFECT_TOTAL}", effect_totals["clicks"]), "次", "主题调整后CTR×曝光量", INT_FMT)
metric("预估订单", (f"='效果预估模型'!$I${EFFECT_TOTAL}", effect_totals["orders"]), "单", "调整后CVR×预估点击", INT_FMT)
metric("预估GMV", (f"='效果预估模型'!$L${EFFECT_TOTAL}", effect_totals["gmv"]), "元", "六渠道GMV合计", NUM2_FMT)
metric("基准GMV", (f"='效果预估模型'!$S${EFFECT_TOTAL}", effect_totals["base_gmv"]), "元", "不叠加主题和机制提升的基准GMV", NUM2_FMT)
metric("增量GMV", (f"='效果预估模型'!$T${EFFECT_TOTAL}", effect_totals["increment_gmv"]), "元", "预估GMV-基准GMV", NUM2_FMT)
metric("增量GMV勾稽差", (f"=ROUND('效果预估模型'!$L${EFFECT_TOTAL}-'效果预估模型'!$S${EFFECT_TOTAL}-'效果预估模型'!$T${EFFECT_TOTAL},2)", Decimal("0.00")), "元", "预估GMV-基准GMV-增量GMV，应为0.00", NUM2_FMT)
metric("增量率", (f"='效果预估模型'!$U${EFFECT_TOTAL}", increment_rate_total), "比例", "增量GMV/基准GMV", PCT6_FMT)
metric("GMV目标达成率", (f"=ROUND('效果预估模型'!$L${EFFECT_TOTAL}/'效果预估模型'!$J$2,6)", gmv_target_rate), "比例", "预估GMV/6200000元", PCT6_FMT)
metric("预估新客", (f"='效果预估模型'!$P${EFFECT_TOTAL}", effect_totals["new_buyers"]), "人", "按渠道新客占比计算", INT_FMT)
metric("新客目标达成率", (f"=ROUND('效果预估模型'!$P${EFFECT_TOTAL}/'效果预估模型'!$L$2,6)", new_buyer_target_rate), "比例", "预估新客/11500人", PCT6_FMT)
metric("媒体成本", (f"='效果预估模型'!$M${EFFECT_TOTAL}", effect_totals["cost"]), "元", "六渠道媒体成本合计", NUM2_FMT)
metric("媒体ROI", (f"='效果预估模型'!$N${EFFECT_TOTAL}", effect_totals["roi"]), "倍", "预估GMV/媒体成本", NUM2_FMT)
metric("促销成本预估", (f"=ROUND('效果预估模型'!$L${EFFECT_TOTAL}*'效果预估模型'!$H$2,2)", promo_cost), "元", "预估GMV×加权成本率", NUM2_FMT)
metric("总投入", ("=ROUND(B36+B38,2)", total_investment), "元", "媒体成本+促销成本预估", NUM2_FMT)
metric("总投入ROI", (f"=ROUND('效果预估模型'!$L${EFFECT_TOTAL}/B39,2)", total_roi), "倍", "预估GMV/总投入", NUM2_FMT)
metric("库存覆盖倍数", (f"='效果预估模型'!$W${EFFECT_TOTAL}", effect_totals["coverage"]), "倍", "六渠道可售库存合计/预估订单合计", NUM2_FMT)
metric("库存状态", (f"='效果预估模型'!$X${EFFECT_TOTAL}", effect_totals["inventory_status"]), "状态", "整体1.2倍以上为整体充足")

for ri, row in enumerate(metric_rows, 4):
    label, val, unit, note, fmt = row
    put(ws, ri, 1, label)
    put(ws, ri, 2, val, fmt=fmt)
    put(ws, ri, 3, unit)
    put(ws, ri, 4, note)
autowidth(ws, [28, 24, 12, 94])
wrap_all(ws)

# ---- Sheet7 主题报告与执行动作 ----
fmt_money = lambda x: f"{q2(x):.2f}"
report_rows = [
    ["最终主题", f"采用“{winner['theme']}”为{CAMPAIGN}主主题，最终得分{winner_score:.2f}分；第一备选“{backups[0]['theme']}”{backups[0]['calc']['final']:.2f}分，第二备选“{backups[1]['theme']}”{backups[1]['calc']['final']:.2f}分。", "候选主题评估"],
    ["年度主题区隔", f"年度主题“{ANNUAL_THEME}”继续承担全年品牌心智；本主题只服务2026-05-20至2026-06-18大促，转化导向，并与满减、赠品、会员日机制耦合，不替代年度品牌资产。", "附件02年度主题区隔"],
    ["节日心智", "主主题以“轻柔一夏”承接夏季焕新，以“安心囤货季”承接618囤货省心和比价满减心智，避免只写价格而损失品牌资产。", "附件02 618心智证据"],
    ["竞品避让", f"候选×竞品矩阵共{len(matrix_rows)}组，直接撞题候选{candidate_counts['exact']}个；主主题无直接撞题，最高语义相似度{q6(winner['calc']['max_ratio'] * D(100)):.6f}%，为中冲突，差异词为“轻柔一夏”。", "竞品避让矩阵"],
    ["促销耦合", f"满减、赠品、会员日主机制占比为52.000000%/27.000000%/21.000000%，合计100%；机制归因GMV合计{fmt_money(mechanism_gmv_total)}元，与预估GMV勾稽差0.00元。", "促销机制耦合"],
    ["多渠道变体", f"6个渠道变体全部通过字数与机制耦合校验；满减露出{variant_counts['full_reduction']}个渠道、赠品露出{variant_counts['gift']}个渠道、会员露出{variant_counts['member']}个渠道。", "多渠道主题变体"],
    ["效果预估", f"预估GMV {fmt_money(effect_totals['gmv'])}元，目标达成率{pct6_percent(effect_totals['gmv'], TARGET_GMV)}；预估订单{effect_totals['orders']}单，增量GMV {fmt_money(effect_totals['increment_gmv'])}元，增量率{pct6_percent(effect_totals['increment_gmv'], effect_totals['base_gmv'])}。", "效果预估模型"],
    ["新客与投入", f"预估新客{effect_totals['new_buyers']}人，目标达成率{pct6_percent(effect_totals['new_buyers'], TARGET_NEW_BUYERS)}；媒体成本{fmt_money(effect_totals['cost'])}元，促销成本{fmt_money(promo_cost)}元，总投入ROI {total_roi:.2f}倍。", "campaign决策总览"],
    ["新客缺口动作", f"新客目标缺口{TARGET_NEW_BUYERS - effect_totals['new_buyers']}人；6月4日起把内容电商店5%低效曝光改投夏季焕新种草素材，并保留CRM老客权益口径，不得用提高老客复购冒充新客。", "效果预估模型O-P列"],
    ["库存风险", f"整体库存覆盖{effect_totals['coverage']:.2f}倍，状态为{effect_totals['inventory_status']}；内容电商店与社群私域覆盖低于1.20倍，需在开门红后按小时补货或降量。", "效果预估模型V-X列"],
    ["执行动作", "5月20日只用主主题做预热，不公开备选；6月1日主主题全渠道首发；6月8日会员日切换会员权益前置变体；若主主题CTR低于渠道基准95%连续2天，则启用第一备选做50%流量AB替换。", "主题报告与执行动作"],
    ["前置治理", "把直接撞题、相似度75%以上、合规风险点3点、机制耦合分低于4.0、变体超字数写入主题评审门禁；每次大促前更新竞品同期主题观察台账。", "附件03/04规则"],
]
write_table(ws_report, 1, ["主题", "结论与动作", "依据位置"], report_rows,
            widths=[18, 132, 38], title=f"{ENTITY} · {CAMPAIGN} campaign主题报告与执行动作",
            notes=[f"出具主体：{LEGAL_ENTITY}品牌营销策略组；模型输入截止2026-05-15，执行窗口2026-05-20至2026-06-18。"])

# 保存、缓存注入和零误差回读。
deliverable_name = f"{ENTITY}_{CAMPAIGN}campaign主题制定报告.xlsx"
deliverable_path = os.path.join(DEL, deliverable_name)
expected_cache = save_with_cache(wb, deliverable_path)
formula_errors = verify_formula_cache(deliverable_path, expected_cache)
assert not formula_errors, formula_errors[:8]

ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
cached_formula_nodes = 0
with zipfile.ZipFile(deliverable_path) as zf:
    for fn in zf.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(zf.read(fn))
            for c_el in root.iter(f"{{{ns}}}c"):
                if c_el.find(f"{{{ns}}}f") is not None:
                    assert c_el.find(f"{{{ns}}}v") is not None, (fn, c_el.attrib)
                    cached_formula_nodes += 1
assert cached_formula_nodes == len(expected_cache), (cached_formula_nodes, len(expected_cache))
print(f"deliverable done: formulas={len(expected_cache)} cache_errors={len(formula_errors)}")


def validate_deliverable_semantics(path):
    """独立回读交付物缓存，复算主题评分、避让、机制、渠道和效果。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True, read_only=True)
    wbf = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wsm = wbv["竞品避让矩阵"]
    wsd = wbv["候选主题评估"]
    wsp = wbv["促销机制耦合"]
    wsv = wbv["多渠道主题变体"]
    wse = wbv["效果预估模型"]
    wss = wbv["campaign决策总览"]

    row_by_pair = {}
    for r in range(MATRIX_FIRST, MATRIX_LAST + 1):
        cid = wsm.cell(r, 1).value
        pid = wsm.cell(r, 4).value
        c = next(x for x in candidates if x["id"] == cid)
        p = next(x for x in competitors if x["id"] == pid)
        row_by_pair[(cid, pid)] = r
        if int(wsm.cell(r, 11).value) != overlap_count(c, p):
            errors.append(f"{cid}-{pid} 重合标签数错误")
        ratio = q6(D(overlap_count(c, p)) / D(4))
        if q6(D(wsm.cell(r, 12).value)) != ratio:
            errors.append(f"{cid}-{pid} 相似度错误")
        exact = exact_collision(c, p)
        if wsm.cell(r, 10).value != ("是" if exact else "否"):
            errors.append(f"{cid}-{pid} 直接撞题错误")
        if wsm.cell(r, 13).value != conflict_level(exact, ratio):
            errors.append(f"{cid}-{pid} 避让等级错误")

    for idx, c in enumerate(candidates):
        r = DETAIL_FIRST + idx
        calc = calc_candidate(c)
        if int(wsd.cell(r, 11).value) != len(c["theme"]):
            errors.append(f"{c['id']} 字数错误")
        if q2(D(wsd.cell(r, 12).value)) != calc["raw"]:
            errors.append(f"{c['id']} 加权原始分错误")
        if q6(D(wsd.cell(r, 13).value)) != calc["max_ratio"]:
            errors.append(f"{c['id']} 最高相似度错误")
        if q2(D(wsd.cell(r, 14).value)) != calc["sim_penalty"]:
            errors.append(f"{c['id']} 相似度扣分错误")
        if q2(D(wsd.cell(r, 15).value)) != calc["comp_penalty"]:
            errors.append(f"{c['id']} 合规扣分错误")
        if wsd.cell(r, 16).value != ("是" if calc["exact"] else "否"):
            errors.append(f"{c['id']} 撞题汇总错误")
        if wsd.cell(r, 17).value != calc["gate"]:
            errors.append(f"{c['id']} 门槛错误")
        if q2(D(wsd.cell(r, 18).value)) != calc["final"]:
            errors.append(f"{c['id']} 最终得分错误")
        if int(wsd.cell(r, 19).value) != c["rank"]:
            errors.append(f"{c['id']} 排名错误")
        if wsd.cell(r, 20).value != c["decision"]:
            errors.append(f"{c['id']} 决策错误")

    if q6(D(wsp.cell(MECH_TOTAL, 5).value)) != Decimal("1.000000"):
        errors.append("机制占比合计错误")
    if q6(D(wsp.cell(MECH_TOTAL, 11).value)) != weighted_conv:
        errors.append("加权转化提升错误")
    if q6(D(wsp.cell(MECH_TOTAL, 12).value)) != weighted_basket:
        errors.append("加权客单提升错误")
    if q6(D(wsp.cell(MECH_TOTAL, 13).value)) != weighted_cost:
        errors.append("加权成本率错误")
    if q2(D(wsp.cell(MECH_TOTAL, 10).value)) != q2(effect_totals["gmv"]):
        errors.append("机制归因GMV合计错误")
    if wsp.cell(MECH_TOTAL, 14).value != "闭合":
        errors.append("机制耦合闭合错误")

    for idx, ch in enumerate(channels):
        r = VAR_FIRST + idx
        if int(wsv.cell(r, 5).value) != len(ch["variant"]):
            errors.append(f"{ch['name']} 字数错误")
        if wsv.cell(r, 13).value != "通过":
            errors.append(f"{ch['name']} 变体综合校验错误")

    for idx, ch in enumerate(channels):
        r = EFFECT_FIRST + idx
        if int(wse.cell(r, 6).value) != ch["clicks"]:
            errors.append(f"{ch['name']} 点击复算错误")
        if int(wse.cell(r, 9).value) != ch["orders"]:
            errors.append(f"{ch['name']} 订单复算错误")
        if q2(D(wse.cell(r, 12).value)) != ch["gmv"]:
            errors.append(f"{ch['name']} GMV复算错误")
        if q2(D(wse.cell(r, 20).value)) != ch["increment_gmv"]:
            errors.append(f"{ch['name']} 增量GMV复算错误")
    if int(wse.cell(EFFECT_TOTAL, 9).value) != effect_totals["orders"]:
        errors.append("总订单错误")
    if q2(D(wse.cell(EFFECT_TOTAL, 12).value)) != q2(effect_totals["gmv"]):
        errors.append("总GMV错误")
    if q2(D(wse.cell(EFFECT_TOTAL, 19).value)) != q2(effect_totals["base_gmv"]):
        errors.append("基准GMV错误")
    if q2(D(wse.cell(EFFECT_TOTAL, 20).value)) != q2(effect_totals["increment_gmv"]):
        errors.append("总增量GMV错误")

    summary_expect = {
        "B4": candidate_counts["total"], "B5": candidate_counts["gate_pass"], "B6": candidate_counts["main"],
        "B7": candidate_counts["backup"], "B8": candidate_counts["rejected"], "B9": "闭合",
        "B13": winner["theme"], "B14": winner_score, "B19": mechanism_gmv_total,
        "B20": Decimal("0.00"), "B24": "闭合", "B27": effect_totals["orders"],
        "B28": effect_totals["gmv"], "B31": Decimal("0.00"), "B39": total_investment,
    }
    for coord, exp in summary_expect.items():
        val = wss[coord].value
        if isinstance(exp, Decimal):
            ok = q2(D(val)) == q2(exp)
        elif isinstance(exp, float):
            ok = abs(float(val) - exp) < 1e-7
        else:
            ok = val == exp
        if not ok:
            errors.append(f"总览{coord}错误: {val!r} != {exp!r}")
    expected_key_formulas = {
        ("campaign决策总览", "B20"): f"=ROUND('促销机制耦合'!$J${MECH_TOTAL}-'效果预估模型'!$L${EFFECT_TOTAL},2)",
        ("campaign决策总览", "B31"): f"=ROUND('效果预估模型'!$L${EFFECT_TOTAL}-'效果预估模型'!$S${EFFECT_TOTAL}-'效果预估模型'!$T${EFFECT_TOTAL},2)",
        ("促销机制耦合", "N7"): f"=IF(AND(ROUND(E{MECH_TOTAL},6)=1,COUNTIF(N{MECH_FIRST}:N{MECH_LAST},\"通过\")=3,ROUND(J{MECH_TOTAL}-'效果预估模型'!$L${EFFECT_TOTAL},2)=0),\"闭合\",\"不闭合\")",
        ("效果预估模型", "L11"): f"=SUM(L{EFFECT_FIRST}:L{EFFECT_LAST})",
    }
    for (sheet, coord), formula in expected_key_formulas.items():
        if wbf[sheet][coord].value != formula:
            errors.append(f"{sheet}!{coord} 关键公式漂移: {wbf[sheet][coord].value!r}")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 八、附件公式误存扫描、核心统计、spec/TASK/docs
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False, read_only=True)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()

prompt = f"""你是{ENTITY}品牌营销策略组的资深品牌传播campaign策略专家。品牌需要制定2026年618大促 campaign 主题，并输出完整Excel决策报告。请仅依据附件01-05独立完成，不要使用外部资料。

必须完成的工作：
1. 建立12个候选主题、8个竞品同期主题、3个促销机制、6个投放渠道的对象索引，核对语义标签、评审原始分、渠道基准和机制假设。
2. 依据618节日心智证据评估主题借势能力，区分囤货省心、夏季焕新、比价满减、赠品试用、会员权益等心智，并说明本题短周期大促campaign主题与年度品牌大主题的区隔。
3. 按附件03权重计算候选主题加权原始分：节日心智30%、品牌一致20%、促销机制耦合25%、多渠道适配15%、合规清晰10%；按附件04计算竞品语义重合、最高相似度、直接撞题和避让等级；执行入围门槛与扣分，输出最终得分、排名、主主题和两个备选主题。
4. 将主主题与满300减50、满399赠柔护旅行装、6月8日会员双倍积分+20元券耦合，校验主机制归因占比合计100%，实算加权转化提升、加权客单提升、加权成本率和机制归因GMV，金额勾稽差必须为0。
5. 为平台旗舰店、内容电商店、自营平台店、微信小程序、社群私域、会员CRM输出主题变体，逐条校验字数上限、满减/赠品/会员露出、主题词露出和机制耦合。
6. 依据附件05基准CTR、CVR、客单价、媒体成本、主题适配系数、新客占比和库存，实算六渠道点击、订单、GMV、基准GMV、增量GMV、新客、ROI、库存覆盖和目标达成率。
7. 输出一份Excel报告，至少包含campaign决策总览、候选主题评估、竞品避让矩阵、促销机制耦合、多渠道主题变体、效果预估模型、主题报告与执行动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；12个候选=主主题+备选+不采用；12×8竞品避让矩阵闭合；主机制归因占比合计100%；机制归因GMV合计=预估GMV；预估GMV-基准GMV-增量GMV=0；比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键评分、避让、机制、渠道变体、效果预估、计数闭合和金额勾稽使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    "读取附件01大促节奏、经营目标、主推货盘和促销机制输入，锁定2026-05-20至2026-06-18 campaign边界、GMV目标、新客目标和媒体预算。",
    "读取附件02节日心智与品牌资产证据，区分618囤货、夏季焕新、比价满减、赠品试用、会员权益心智，并明确年度大主题与短周期大促campaign主题的区隔。",
    "读取附件03候选主题池、评分权重、入围门槛和扣分规则，建立12个候选主题的评分底稿。",
    "读取附件04竞品同期主题和避让规则，生成12×8语义重合矩阵，识别直接撞题、高/中/低冲突和最高相似度。",
    "计算加权原始分、相似度扣分、合规扣分、入围门槛、最终得分和排名，确定主主题与两个备选主题。",
    "把主主题与满减、赠品、会员日耦合，输出六渠道变体，并按字数、机制露出、主题词露出和库存覆盖逐项校验。",
    "基于渠道基准实算点击、订单、GMV、基准GMV、增量GMV、新客、ROI和库存覆盖，完成计数闭合、金额勾稽和公式缓存校验。",
]

golden = f"""《{ENTITY}_{CAMPAIGN}campaign主题制定报告》目标结论

一、最终主题决策
候选主题池共{len(candidates)}个，入围门槛通过{candidate_counts['gate_pass']}个。最终采用“{winner['theme']}”为2026年618大促 campaign 主主题，最终得分{winner_score:.2f}分。第一备选为“{backups[0]['theme']}”（{backups[0]['calc']['final']:.2f}分），第二备选为“{backups[1]['theme']}”（{backups[1]['calc']['final']:.2f}分）。候选总数=主主题{candidate_counts['main']}个+备选{candidate_counts['backup']}个+不采用{candidate_counts['rejected']}个，决策计数闭合。

二、年度主题与大促campaign主题区隔
年度品牌主题“{ANNUAL_THEME}”继续承担2026全年品牌心智，不被替代。618主题是短周期大促campaign主题，只服务2026-05-20至2026-06-18，目标是转化、加购、凑单和会员复购，必须与满减、赠品、会员日机制耦合。主主题承接“轻柔/安心”品牌资产，但不照搬“自在生长”，避免把年度品牌大主题直接降价化。

三、节日心智借势
主主题用“轻柔一夏”承接夏季焕新和柔性产品心智，用“安心囤货季”承接618囤货省心、比价满减和一次买齐心智。它不是单纯价格口号，能够同时连接品牌资产、夏季场景和大促转化。

四、竞品同期主题避让
12个候选×8个竞品形成{len(matrix_rows)}组避让矩阵。直接撞题候选{candidate_counts['exact']}个，分别是C04“618安心囤货节”和C10“618品质母婴放心购”。主主题无直接撞题，最高语义相似度{q6(winner['calc']['max_ratio'] * D(100)):.6f}%，为中冲突，最高冲突竞品为“{winner['calc']['first_max']['competitor']['theme']}”；由于主主题以“轻柔一夏”建立显著差异且不互相包含，符合避让规则。

五、促销机制耦合
三项主机制归因占比为满减52.000000%、赠品27.000000%、会员日21.000000%，合计100.000000%。加权转化提升{q6(weighted_conv * D(100)):.6f}%，加权客单提升{q6(weighted_basket * D(100)):.6f}%，加权成本率{q6(weighted_cost * D(100)):.6f}%。机制归因GMV合计{fmt_money(mechanism_gmv_total)}元，与预估GMV勾稽差0.00元。

六、多渠道主题变体
6个渠道变体全部通过字数上限和机制耦合校验。满减露出{variant_counts['full_reduction']}个渠道，赠品露出{variant_counts['gift']}个渠道，会员露出{variant_counts['member']}个渠道，机制露出合计{variant_counts['mechanism_mentions']}次。平台旗舰店和自营平台店突出满300减50；内容电商店叠加赠品；微信小程序、社群私域和会员CRM突出会员日权益。

七、效果预估
六渠道预估曝光{effect_totals['impressions']}次、点击{effect_totals['clicks']}次、订单{effect_totals['orders']}单、GMV {fmt_money(effect_totals['gmv'])}元。基准GMV {fmt_money(effect_totals['base_gmv'])}元，增量GMV {fmt_money(effect_totals['increment_gmv'])}元，增量率{pct6_percent(effect_totals['increment_gmv'], effect_totals['base_gmv'])}；预估GMV-基准GMV-增量GMV=0.00元。GMV目标达成率{pct6_percent(effect_totals['gmv'], TARGET_GMV)}，预估新客{effect_totals['new_buyers']}人，新客目标达成率{pct6_percent(effect_totals['new_buyers'], TARGET_NEW_BUYERS)}。媒体ROI {effect_totals['roi']:.2f}倍，促销成本{fmt_money(promo_cost)}元，总投入ROI {total_roi:.2f}倍。

八、库存与执行风险
整体库存覆盖{effect_totals['coverage']:.2f}倍，状态为{effect_totals['inventory_status']}。内容电商店和社群私域库存覆盖低于1.20倍，属于紧绷渠道；开门红后需按小时监控，如果库存覆盖逼近1.00倍，应先降低内容投放加量，再切换备选主题流量测试，不得用超卖换GMV。

九、交付物说明
交付物为《{deliverable_name}》，包含campaign决策总览、候选主题评估、竞品避让矩阵、促销机制耦合、多渠道主题变体、效果预估模型、主题报告与执行动作7张工作表。关键评分、避让、机制耦合、渠道校验、效果预估、计数闭合和金额勾稽使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["campaign对象范围与输入闭合",
     f"正确识别本题对象是{ENTITY}2026年618大促campaign主题制定，完整建立{len(candidates)}个候选主题、{len(competitors)}个竞品同期主题、{len(mechanisms)}个促销机制、{len(channels)}个投放渠道和{len(matrix_rows)}组候选×竞品避让矩阵，无遗漏、无重复、无串项。",
     "大促主题决策的首要控制点是对象边界；候选池、竞品池、机制池或渠道池任何一个不闭合，后续评分、避让、变体和效果预估都会失真。",
     "附件01「经营目标与约束」、附件03「候选主题池」、附件04「竞品同期主题」、附件05「渠道基准输入」；交付物「campaign决策总览」「竞品避让矩阵」。",
     f"候选主题{len(candidates)}个；竞品{len(competitors)}个；机制{len(mechanisms)}个；渠道{len(channels)}个；避让矩阵{len(matrix_rows)}组；索引误差为0。",
     "竞品名称可匿名化处理，但必须保留主题原文、渠道、窗口和机制；渠道表现可基于附件输入复算，不得要求额外外部数据。",
     "把年度品牌主题项目当成本题对象、漏掉候选主题、只做几个竞品、漏掉会员日机制、只写主题文案不建立输入索引。"],
    ["618节日心智借势与年度主题区隔",
     "正确把618大促心智拆分为囤货省心、夏季焕新、比价满减、赠品试用、会员权益，并明确本题是2026-05-20至2026-06-18的短周期转化型campaign主题，不是全年贯穿的年度品牌大主题。",
     "大促主题既要借势节点心智，又不能把长期品牌资产粗暴降价化；区隔不清会导致主题既不像品牌主题，也不能服务转化。",
     "附件02「618心智证据」「品牌资产证据」「年度主题区隔」；交付物「主题报告与执行动作」。",
     "至少覆盖囤货省心、夏季焕新、比价满减、赠品试用、会员权益5类心智；明确年度主题与618主题在时间跨度、目标、机制关系、语言关系和评估重点5个维度的区隔。",
     "可承认赠品试用、礼赠等次要心智权重较低，但不得忽视囤货与夏季焕新两个核心输入。",
     "把年度主题直接当618主题、只写‘618大促快乐’、只讲品牌不讲促销、只讲低价不讲品牌资产、未说明短周期转化导向。"],
    ["候选主题量化评分与入围门槛",
     f"按节日心智30%、品牌一致20%、机制耦合25%、渠道适配15%、合规清晰10%计算加权原始分，再扣除最高相似度×12分和合规风险点×5分；正确得到主主题“{winner['theme']}”{winner_score:.2f}分，第一备选“{backups[0]['theme']}”{backups[0]['calc']['final']:.2f}分，第二备选“{backups[1]['theme']}”{backups[1]['calc']['final']:.2f}分。",
     "主题评分必须把创意判断转成可复核的量化底稿；权重、门槛和扣分缺一不可，否则排名无法审计。",
     "附件03「评分权重与门槛」「入围门槛规则」；交付物「候选主题评估」。",
     f"入围门槛通过{candidate_counts['gate_pass']}个；主主题{candidate_counts['main']}个、备选{candidate_counts['backup']}个、不采用{candidate_counts['rejected']}个，合计{len(candidates)}个；主主题最终得分{winner_score:.2f}分。",
     "等效Excel公式可接受，但必须保持权重、门槛、扣分和排名逻辑一致；同分时应说明 tie-break，本题实际无同分。",
     "只凭主观喜好选主题、漏掉门槛、把合规风险当加分、未扣竞品相似度、主主题超过1个、候选合计不闭合。"],
    ["竞品同期主题避让与撞题识别",
     f"正确生成12×8={len(matrix_rows)}组避让矩阵，按4个标准化语义标签计算重合数与相似度；识别直接撞题候选{candidate_counts['exact']}个（C04、C10），主主题无直接撞题，最高相似度{q6(winner['calc']['max_ratio'] * D(100)):.6f}%，为中冲突但保留‘轻柔一夏’差异词。",
     "同期大促主题的避让目标不是所有转化词都不同，而是避免消费者混淆和直接撞题；必须同时看原文包含关系与语义标签重合。",
     "附件04「竞品同期主题」「避让评分规则」「语义标签提取口径」；交付物「竞品避让矩阵」「候选主题评估」M-U列。",
     f"避让矩阵{len(matrix_rows)}组；直接撞题矩阵命中{len(competitor_exact_hits)}组；C04与P01直接撞题，C10与P03直接撞题；主主题最高相似度50.000000%。",
     "允许‘安心’‘囤货’等大促转化词有限重合，但不得互相包含或直接复制竞品主题；相似度50%可作为中冲突管理，不是一票淘汰。",
     "只看是否完全相同不看包含关系、用相似度替代撞题、漏掉C04/C10、把主主题的中冲突误写成高冲突、没有输出96组矩阵。"],
    ["主题与满减/赠品/会员日机制耦合",
     f"正确把主主题与满300减50、满399赠柔护旅行装、6月8日会员双倍积分+20元券耦合；主机制归因占比52.000000%/27.000000%/21.000000%，合计100.000000%；加权转化提升{q6(weighted_conv * D(100)):.6f}%，加权客单提升{q6(weighted_basket * D(100)):.6f}%，加权成本率{q6(weighted_cost * D(100)):.6f}%。",
     "大促campaign主题不是单纯品牌口号，必须能自然承接促销机制；机制归因和提升权重必须互斥闭合，避免重复计算。",
     "附件01「促销机制输入」、附件05「效果模型假设」；交付物「促销机制耦合」。",
     f"机制数3；归因占比合计100.000000%；机制归因GMV合计{fmt_money(mechanism_gmv_total)}元，与预估GMV勾稽差0.00元；耦合校验3/3通过。",
     "可采用剩余法处理最后一项归因GMV的四舍五入尾差，但必须明确勾稽差为0；不得把机制占比理解为叠加曝光占比。",
     "只把机制文案堆在主题后、三项占比不等于100%、转化/客单/成本率未加权、机制GMV与总GMV不一致、会员日缺失。"],
    ["多渠道主题变体适配",
     f"为6个渠道输出不同主题变体并逐条校验：字数通过{variant_counts['length_pass']}/6，机制耦合通过{variant_counts['coupling_pass']}/6，主题词露出{variant_counts['theme']}/6；满减露出{variant_counts['full_reduction']}个渠道、赠品露出{variant_counts['gift']}个渠道、会员露出{variant_counts['member']}个渠道。",
     "同一主题在不同渠道的字符限制、消费场景和机制重点不同；不变体会造成货架端过长、内容端无场景、私域端权益不清。",
     "附件05「渠道文案约束」；交付物「多渠道主题变体」。",
     f"6个渠道均不超过字数上限；机制露出合计{variant_counts['mechanism_mentions']}次；综合校验{variant_counts['overall']}/6通过。",
     "文案可轻微调整标点或语序，但必须保留‘轻柔’主题词和至少一个机制利益点；不得新增未经审批的绝对化低价承诺。",
     "六个渠道复制同一句、超过字数上限、只写主题不写机制、会员渠道没有会员权益、私域渠道信息过载且未校验。"],
    ["效果预估与目标达成实算",
     f"基于曝光、基准CTR/CVR、客单价、主题适配系数和促销加权假设，正确实算预估GMV {fmt_money(effect_totals['gmv'])}元、订单{effect_totals['orders']}单、点击{effect_totals['clicks']}次、基准GMV {fmt_money(effect_totals['base_gmv'])}元、增量GMV {fmt_money(effect_totals['increment_gmv'])}元、增量率{pct6_percent(effect_totals['increment_gmv'], effect_totals['base_gmv'])}、GMV目标达成率{pct6_percent(effect_totals['gmv'], TARGET_GMV)}。",
     "主题方案必须能被经营效果检验；没有漏斗实算，主题选择只能停留在文案审美，无法支持预算和库存决策。",
     "附件05「渠道基准输入」「效果模型假设」；交付物「效果预估模型」「campaign决策总览」。",
     f"曝光{effect_totals['impressions']}次；点击{effect_totals['clicks']}次；订单{effect_totals['orders']}单；GMV{fmt_money(effect_totals['gmv'])}元；增量GMV{fmt_money(effect_totals['increment_gmv'])}元；比例保留6位小数。",
     "公式可采用等效Excel写法，但不得改变主题点击提升上限8%、促销机制加权口径、渠道适配系数和ROUND_HALF_UP精度。",
     "只写‘预计提升明显’、不区分基准和增量、GMV不闭合、点击率/转化率口径混淆、目标达成率不保留6位小数。"],
    ["新客、ROI、库存约束与风险判断",
     f"正确输出预估新客{effect_totals['new_buyers']}人、新客目标达成率{pct6_percent(effect_totals['new_buyers'], TARGET_NEW_BUYERS)}、媒体ROI {effect_totals['roi']:.2f}倍、促销成本{fmt_money(promo_cost)}元、总投入ROI {total_roi:.2f}倍、整体库存覆盖{effect_totals['coverage']:.2f}倍，并识别内容电商店与社群私域库存紧绷。",
     "效果预估不能只看GMV；新客结构、促销成本、库存覆盖决定campaign能否健康落地，尤其是会员日和赠品机制会放大履约压力。",
     "附件01「主推货盘」、附件05「渠道基准输入」；交付物「效果预估模型」M-X列、「主题报告与执行动作」。",
     f"新客目标{TARGET_NEW_BUYERS}人；媒体成本{fmt_money(effect_totals['cost'])}元；促销成本{fmt_money(promo_cost)}元；总投入{fmt_money(total_investment)}元；库存覆盖{effect_totals['coverage']:.2f}倍。",
     "库存覆盖1.20倍以上为充足、1.00至1.20倍为紧绷；紧绷不等于否定方案，但必须给出补货或降量动作。",
     "只看GMV不看新客、把媒体ROI当总投入ROI、漏掉促销成本、不识别库存紧绷、用超卖假设抬高GMV。"],
    ["公式、计数闭合与金额勾稽",
     "交付物必须使用真实Excel公式计算主题评分、竞品避让、机制加权、渠道变体、效果预估、目标达成、计数闭合和金额勾稽；OOXML缓存回读零误差，公式数与缓存节点一致。",
     "本题交付物是决策底稿而非静态海报文案；公式和缓存保证评审、财务、渠道和供应链可以复算同一套数字。",
     "交付物全部7张工作表；特别是「候选主题评估」「竞品避让矩阵」「促销机制耦合」「效果预估模型」「campaign决策总览」。",
     f"候选决策计数闭合；机制占比100.000000%；机制GMV勾稽差0.00元；增量GMV勾稽差0.00元；公式单元格{len(expected_cache)}个，缓存错误0。",
     "等效公式可接受，但必须有真实公式和可回读缓存；文本说明不能替代公式。",
     "硬编码结果冒充公式、公式无缓存、机制GMV四舍五入后不勾稽、候选计数不闭合、附件中出现答案公式或结论泄漏。"],
    ["大促主题实验与风险治理（加分项）",
     "在完成基础方案外，提出可执行的实验与治理机制：预热期小流量验证、主主题CTR连续低于渠道基准95%两天即启用第一备选50%流量AB替换、会员日切换权益前置变体、库存紧绷渠道按小时补货或降量、每次大促前更新竞品主题台账。",
     "高质量campaign主题制定不是一次性拍板，而是把主题、机制、渠道、库存和竞品避让纳入可回滚的运营治理。",
     "交付物「主题报告与执行动作」；附件03「入围门槛规则」、附件04「避让评分规则」。",
     "至少提出3项可执行改进，且必须与本题主题得分、竞品避让、机制耦合、效果预估或库存覆盖数字直接对应。",
     "实验方案可调整流量比例和观察窗口，但不得破坏主主题唯一性、金额勾稽和竞品直接撞题一票淘汰规则。",
     "泛泛写加强复盘、没有触发阈值、建议超卖、建议直接撞题也上线、把AB测试当成重新改评分规则。"],
]

spec = {
    "tid": TID,
    "s2": "品牌定位与传播规划工作流",
    "s3": "制定品牌传播主题",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "10年以上母婴零售品牌营销策略与大促campaign操盘经验，主导过618、双11等节点主题制定、品牌资产转译、竞品同期避让、满减/赠品/会员日机制耦合、多渠道文案适配和效果预估；熟悉主题评分矩阵、语义撞题识别、投放漏斗测算、库存约束和Excel可审计工作底稿。",
    "prompt": prompt,
    "attach_list": "附件01_618大促业务目标与促销机制输入.xlsx；附件02_618节日心智与品牌资产证据.xlsx；附件03_候选主题池与评审原始输入.xlsx；附件04_竞品同期主题与避让规则.xlsx；附件05_渠道约束与效果预测基准.xlsx",
    "long_attach1": "5份附件分别承载618大促目标/节奏/货盘/促销机制输入、节日心智与品牌资产证据、12个候选主题与评分规则、8个竞品同期主题与避让规则、6个渠道约束和效果预测基准。主题制定必须跨附件关联品牌资产、节点心智、竞品同期主题、促销机制和渠道漏斗，缺少任一附件都无法唯一复算主题得分、撞题风险、机制耦合、变体适配或GMV预估，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel campaign主题制定报告，内含12个候选主题量化评分、96组竞品避让矩阵、促销机制耦合、多渠道主题变体、效果预估、库存风险、计数闭合和金额勾稽，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐组避让证据、机制加权、渠道漏斗和公式审计，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "品牌传播campaign策略专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 制定品牌传播主题 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定品牌传播主题 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 制定品牌传播主题 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} 品牌营销策略组：制定 2026 年 618 大促 campaign 主题。任务链路为节日心智借势→候选主题评分→竞品同期主题避让→主题与满减/赠品/会员日机制耦合→多渠道变体→效果预估。区隔：年度品牌大主题是全年贯穿的长期心智；本题是 2026-05-20 至 2026-06-18 的短周期大促 campaign 主题，转化导向并与促销机制耦合。

meta 说明：本题为 wave_58 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 对象范围：候选主题 {len(candidates)} 个、竞品 {len(competitors)} 个、促销机制 {len(mechanisms)} 个、渠道 {len(channels)} 个、竞品避让矩阵 {len(matrix_rows)} 组。
- 主题决策：主主题“{winner['theme']}” {winner_score:.2f} 分；备选“{backups[0]['theme']}” {backups[0]['calc']['final']:.2f} 分、“{backups[1]['theme']}” {backups[1]['calc']['final']:.2f} 分。
- 入围门槛通过 {candidate_counts['gate_pass']} 个；直接撞题候选 {candidate_counts['exact']} 个；主主题最高语义相似度 {q6(winner['calc']['max_ratio'] * D(100)):.6f}%。
- 机制耦合：满减/赠品/会员日归因占比 52.000000%/27.000000%/21.000000%；加权转化提升 {q6(weighted_conv * D(100)):.6f}%，机制GMV勾稽差 0.00 元。
- 渠道变体：6/6 字数通过、6/6 机制耦合通过；满减露出 {variant_counts['full_reduction']} 渠道、赠品 {variant_counts['gift']}、会员 {variant_counts['member']}。
- 效果预估：GMV {fmt_money(effect_totals['gmv'])} 元，订单 {effect_totals['orders']} 单，增量GMV {fmt_money(effect_totals['increment_gmv'])} 元，GMV目标达成率 {pct6_percent(effect_totals['gmv'], TARGET_GMV)}，总投入ROI {total_roi:.2f} 倍。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_618大促业务目标与促销机制输入.xlsx、附件02_618节日心智与品牌资产证据.xlsx、附件03_候选主题池与评审原始输入.xlsx、附件04_竞品同期主题与避让规则.xlsx、附件05_渠道约束与效果预测基准.xlsx
- `deliverables/`（1）：{deliverable_name}（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 制定品牌传播主题 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 制定品牌传播主题

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 制定品牌传播主题 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} 2026年618大促campaign主题制定：节日心智借势、主题与促销机制耦合、竞品同期主题避让、多渠道变体、效果预估 |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题是**大促节点短周期 campaign 主题制定**，服务 2026-05-20 至 2026-06-18 的 618 转化目标。
- T4 年度品牌大主题全年贯穿，重点是长期品牌资产一致性；本题重点是节点心智借势、促销转化、机制耦合、竞品避让和渠道变体。
- 年度主题“{ANNUAL_THEME}”不消失也不被替代；618 主题“{winner['theme']}”只在大促窗口使用，必须能自然连接满300减50、满399赠柔护旅行装、6月8日会员双倍积分+20元券。
- 效果预估只基于附件给定的渠道基准和模型假设，不使用外部资料。

## 关键数字（tmp/stats.json 实算）

- 对象：候选主题{len(candidates)}个、竞品{len(competitors)}个、机制{len(mechanisms)}个、渠道{len(channels)}个、避让矩阵{len(matrix_rows)}组。
- 决策：主主题{candidate_counts['main']}个、备选{candidate_counts['backup']}个、不采用{candidate_counts['rejected']}个；入围通过{candidate_counts['gate_pass']}个；直接撞题候选{candidate_counts['exact']}个。
- 主主题：“{winner['theme']}”，最终得分{winner_score:.2f}分；最高相似度{q6(winner['calc']['max_ratio'] * D(100)):.6f}%，无直接撞题。
- 备选：“{backups[0]['theme']}”{backups[0]['calc']['final']:.2f}分；“{backups[1]['theme']}”{backups[1]['calc']['final']:.2f}分。
- 机制：归因占比52.000000%/27.000000%/21.000000%；加权转化提升{q6(weighted_conv * D(100)):.6f}%；加权客单提升{q6(weighted_basket * D(100)):.6f}%；加权成本率{q6(weighted_cost * D(100)):.6f}%；机制GMV勾稽差0.00元。
- 变体：字数通过{variant_counts['length_pass']}/6、机制耦合通过{variant_counts['coupling_pass']}/6、主题词露出{variant_counts['theme']}/6。
- 效果：曝光{effect_totals['impressions']}次、点击{effect_totals['clicks']}次、订单{effect_totals['orders']}单、GMV {fmt_money(effect_totals['gmv'])}元、基准GMV {fmt_money(effect_totals['base_gmv'])}元、增量GMV {fmt_money(effect_totals['increment_gmv'])}元、增量GMV勾稽差0.00元。
- 目标：GMV目标达成率{pct6_percent(effect_totals['gmv'], TARGET_GMV)}；新客{effect_totals['new_buyers']}人，新客目标达成率{pct6_percent(effect_totals['new_buyers'], TARGET_NEW_BUYERS)}；总投入ROI {total_roi:.2f}倍。
- 库存：整体覆盖{effect_totals['coverage']:.2f}倍，状态{effect_totals['inventory_status']}；内容电商店与社群私域紧绷。
- 公式质量：交付物{len(expected_cache)}个公式单元格，OOXML缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_618大促业务目标与促销机制输入.xlsx, 附件02_618节日心智与品牌资产证据.xlsx, 附件03_候选主题池与评审原始输入.xlsx, 附件04_竞品同期主题与避让规则.xlsx, 附件05_渠道约束与效果预测基准.xlsx |
| `deliverables/`（GT） | {deliverable_name}（7表：campaign决策总览/候选主题评估/竞品避让矩阵/促销机制耦合/多渠道主题变体/效果预估模型/主题报告与执行动作，含真实Excel公式与OOXML缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

# ============================================================
# 九、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]

def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path):
        paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as zf:
                text = "\n".join(zf.read(n).decode("utf-8", "ignore")
                                 for n in zf.namelist() if n.endswith((".xml", ".rels")))
        else:
            text = open(p, encoding="utf-8", errors="ignore").read()
        lower = text.lower()
        for word in BANNED:
            if word in lower:
                hits.append((os.path.relpath(p, PKG), word))
    return hits

brand_hits = scan_forbidden()
assert not brand_hits, brand_hits[:5]

stats = dict(
    tid=TID,
    entity=ENTITY,
    legal_entity=LEGAL_ENTITY,
    campaign=CAMPAIGN,
    generated_date=TODAY,
    campaign_window=dict(start=CAMPAIGN_START.isoformat(), end=CAMPAIGN_END.isoformat(), member_day=MEMBER_DAY.isoformat()),
    scenario="2026年618大促campaign主题制定：节日心智借势+促销机制耦合+竞品避让+多渠道变体+效果预估",
    annual_theme=ANNUAL_THEME,
    winner_theme=winner["theme"],
    targets=dict(gmv_yuan=float(TARGET_GMV), new_buyers=TARGET_NEW_BUYERS, media_cost_yuan=float(MEDIA_TOTAL_COST)),
    scoring_weights=dict(holiday=0.30, brand=0.20, promotion=0.25, channel=0.15, compliance=0.10),
    candidate_scope=dict(
        total=len(candidates), competitors=len(competitors), mechanisms=len(mechanisms), channels=len(channels),
        matrix_rows=len(matrix_rows), matrix_closure=len(matrix_rows) == len(candidates) * len(competitors),
    ),
    decision=dict(
        gate_pass=candidate_counts["gate_pass"], main=candidate_counts["main"], backup=candidate_counts["backup"],
        rejected=candidate_counts["rejected"], closure=(candidate_counts["main"] + candidate_counts["backup"] + candidate_counts["rejected"] == len(candidates)),
        winner_id=winner["id"], winner_theme=winner["theme"], winner_score=float(winner_score),
        backup_themes=[dict(id=c["id"], theme=c["theme"], score=float(c["calc"]["final"])) for c in backups],
        exact_collision_candidates=[c["id"] for c in candidates if c["calc"]["exact"]],
    ),
    competitor_avoidance=dict(
        conflict_counts=dict(conflict_counts), exact_collision_hits=len(competitor_exact_hits),
        winner_max_similarity=float(winner["calc"]["max_ratio"]),
        winner_max_similarity_percent=float(q6(winner["calc"]["max_ratio"] * D(100))),
        winner_highest_conflict_theme=winner["calc"]["first_max"]["competitor"]["theme"],
        winner_conflict_level=winner["calc"]["first_max"]["level"],
    ),
    promotion_coupling=dict(
        shares={m["type"]: float(m["share"]) for m in mechanisms},
        share_sum=float(sum(m["share"] for m in mechanisms)),
        weighted_conversion_uplift=float(weighted_conv), weighted_basket_uplift=float(weighted_basket),
        weighted_cost_rate=float(weighted_cost), attributed_gmv={m["type"]: float(m["attributed_gmv"]) for m in mechanisms},
        attributed_gmv_total=float(mechanism_gmv_total), gmv_closure_difference=float(mechanism_gmv_diff),
    ),
    channel_variants=dict(
        counts=variant_counts,
        rows=[dict(channel=c["name"], length=c["length"], max_chars=c["max_chars"], mechanism_count=c["mechanism_count"], overall=c["overall_pass"]) for c in channels],
    ),
    effect=dict(
        impressions=effect_totals["impressions"], clicks=effect_totals["clicks"], orders=effect_totals["orders"],
        gmv_yuan=float(q2(effect_totals["gmv"])), baseline_gmv_yuan=float(q2(effect_totals["base_gmv"])),
        increment_gmv_yuan=float(q2(effect_totals["increment_gmv"])), increment_rate=float(effect_totals["increment_rate"]),
        increment_closure_difference=0.0, gmv_target_rate=float(gmv_target_rate),
        new_buyers=effect_totals["new_buyers"], new_buyer_target_rate=float(new_buyer_target_rate),
        media_cost_yuan=float(q2(effect_totals["cost"])), media_roi=float(effect_totals["roi"]),
        promo_cost_yuan=float(promo_cost), total_investment_yuan=float(total_investment), total_roi=float(total_roi),
        inventory_coverage=float(effect_totals["coverage"]), inventory_status=effect_totals["inventory_status"],
        tight_inventory_channels=[c["name"] for c in channels if c["inventory_status"] == "紧绷"],
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths], deliverable=deliverable_name,
        attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    candidates=[dict(
        id=c["id"], theme=c["theme"], raw_score=float(c["calc"]["raw"]), max_similarity=float(c["calc"]["max_ratio"]),
        similarity_penalty=float(c["calc"]["sim_penalty"]), compliance_penalty=float(c["calc"]["comp_penalty"]),
        final_score=float(c["calc"]["final"]), exact_collision=c["calc"]["exact"], gate=c["calc"]["gate"],
        rank=c["rank"], decision=c["decision"],
    ) for c in candidates],
    assertions=dict(
        candidate_total_is_12=len(candidates) == 12,
        competitor_total_is_8=len(competitors) == 8,
        matrix_closure=len(matrix_rows) == len(candidates) * len(competitors),
        decision_closure=(candidate_counts["main"] + candidate_counts["backup"] + candidate_counts["rejected"] == len(candidates)),
        exactly_one_main=candidate_counts["main"] == 1,
        exactly_two_backups=candidate_counts["backup"] == 2,
        winner_is_c05=winner["id"] == "C05",
        exact_collision_count_is_2=len(competitor_exact_hits) == 2,
        mechanism_share_closure=q6(sum(m["share"] for m in mechanisms)) == Decimal("1.000000"),
        mechanism_gmv_closure=mechanism_gmv_diff == Decimal("0.00"),
        channel_count_is_6=len(channels) == 6,
        all_variants_pass=variant_counts["overall"] == len(channels),
        effect_increment_closure=q2(effect_totals["gmv"] - effect_totals["base_gmv"] - effect_totals["increment_gmv"]) == Decimal("0.00"),
        media_cost_closure=effect_totals["cost"] == MEDIA_TOTAL_COST,
        attachment_count_is_5=len(attachment_paths) == 5,
        deliverable_count_is_1=True,
        formula_zero_error=len(formula_errors) == 0,
        formula_cache_count_matches=cached_formula_nodes == len(expected_cache),
        formula_semantics_zero_error=len(semantic_errors) == 0,
        banned_token_scan_clean=not brand_hits,
    ),
)
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json written")
print("core:", json.dumps({
    "candidates": len(candidates), "winner": winner["theme"], "winner_score": float(winner_score),
    "gate_pass": candidate_counts["gate_pass"], "exact_collision_candidates": candidate_counts["exact"],
    "gmv": float(q2(effect_totals["gmv"])), "orders": effect_totals["orders"],
    "increment_gmv": float(q2(effect_totals["increment_gmv"])), "new_buyers": effect_totals["new_buyers"],
    "total_roi": float(total_roi), "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
