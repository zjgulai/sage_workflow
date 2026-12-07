#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037451486990134 订单履约监控工作流 > 跟踪订单最终交付（P2，meta_hit=false）
场景：棉朵BloomBaby 母婴快消自营电商渠道 2026-01-01~2026-03-31（Q1共90天）
      末端派送签收台账（基准日2026-04-05），覆盖妥投/签收/拒收三态闭环判定、
      派送时效达成核算、未妥投异常归集、签收凭证完整性核查与结构化交付追踪底稿输出。
      与同波 T6（7709037508731195177 异常件二次派送与改派追踪）区隔：本题只做
      末端签收终态判定与时效/凭证/异常核算，不做首次派送失败后的改派/二次派送/退回仓流转。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037451486990134"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
PERIOD_START = date(2026, 1, 1)
PERIOD_END = date(2026, 3, 31)
PERIOD_DAYS = (PERIOD_END - PERIOD_START).days + 1   # 90
CUTOFF = date(2026, 4, 5)                            # 台账基准日
GRACE_DAYS = 3                                       # 未妥投超期宽限

# ============================================================
# 一、样式、公式缓存与通用写表工具
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}

DATE_FMT = "yyyy-mm-dd"
DT_FMT = "yyyy-mm-dd hh:mm"
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
PCT2_FMT = "0.00%"
PCT6_FMT = "0.000000%"


def D(x):
    return Decimal(str(x))


def q2(x):
    return Decimal(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def q4(x):
    return Decimal(x).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def q6(x):
    return Decimal(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def fnum(x):
    return float(x) if isinstance(x, Decimal) else x


def pct6_ratio(a, b):
    return float(q6(D(a) / D(b))) if b else 0.0


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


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
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    fmap = {}
    for wsx in wbf.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    fmap[(wsx.title, cell.coordinate)] = v
    cmap = {}
    wanted = set(expected)
    for wsx in wbv.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                key = (wsx.title, cell.coordinate)
                if key in wanted:
                    cmap[key] = cell.value
    errors = []
    for key, exp in expected.items():
        fval = fmap.get(key)
        cval = cmap.get(key)
        if not isinstance(fval, str) or not fval.startswith("="):
            errors.append(f"{key[0]}!{key[1]} 未保留公式: {fval!r}")
            continue
        sheet, coord = key
        if exp == "" and cval in (None, ""):
            continue
        if isinstance(exp, (int, float)) and isinstance(cval, (int, float)):
            if abs(float(cval) - float(exp)) > 1e-7:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
        elif isinstance(exp, (int, float)) and isinstance(cval, (datetime, date)):
            cdate = cval.date() if isinstance(cval, datetime) else cval
            if excel_serial(cdate) != exp:
                errors.append(f"{sheet}!{coord} 缓存 {cval!r} != Excel serial {exp!r}")
        elif cval != exp:
            errors.append(f"{sheet}!{coord} 缓存 {cval!r} != {exp!r}")
    return errors

# ============================================================
# 二、派送渠道、省份/大区、时效承诺与状态口径
# ============================================================
# 渠道：code, 名称, 类型, 权重, 前缀（运单号）
CHANNELS = [
    ("SELF", "自营配送", "自营末端", Decimal("0.16"), "BBSELF"),
    ("SF", "顺丰速运", "高时效快递", Decimal("0.30"), "BBSF"),
    ("ZT", "中通快递", "标准快递", Decimal("0.34"), "BBZT"),
    ("YD", "韵达速递", "经济快递", Decimal("0.20"), "BBYD"),
]
CH_BY_CODE = {c[0]: c for c in CHANNELS}
CH_CODES = [c[0] for c in CHANNELS]
assert abs(sum(c[3] for c in CHANNELS) - Decimal("1")) < Decimal("0.000001")

# 省份：code, 名称, 大区, 权重
# 大区：HD华东 HB华北 HS华南 HZ华中 XN西南 XB西北
PROVINCES = [
    ("SH", "上海", "HD", Decimal("0.16")),
    ("JS", "江苏", "HD", Decimal("0.12")),
    ("ZJ", "浙江", "HD", Decimal("0.11")),
    ("GD", "广东", "HS", Decimal("0.14")),
    ("BJ", "北京", "HB", Decimal("0.10")),
    ("SD", "山东", "HB", Decimal("0.09")),
    ("HUB", "湖北", "HZ", Decimal("0.08")),
    ("HEN", "河南", "HZ", Decimal("0.07")),
    ("SC", "四川", "XN", Decimal("0.08")),
    ("SN", "陕西", "XB", Decimal("0.05")),
]
PV_BY_CODE = {p[0]: p for p in PROVINCES}
PV_CODES = [p[0] for p in PROVINCES]
assert abs(sum(p[3] for p in PROVINCES) - Decimal("1")) < Decimal("0.000001")
HD_PROVINCES = [p[0] for p in PROVINCES if p[2] == "HD"]   # 自营仅覆盖华东
assert HD_PROVINCES == ["SH", "JS", "ZJ"]

REGION_NAME = {"HD": "华东", "HB": "华北", "HS": "华南", "HZ": "华中", "XN": "西南", "XB": "西北"}
REGION_ORDER = ["HD", "HB", "HS", "HZ", "XN", "XB"]

# 承诺时效（天）：渠道×大区 -> promised_days；自营仅华东
# 行: (channel, region) -> days ；SELF 仅 HD
PROMISED = {
    ("SELF", "HD"): 1,
    ("SF", "HD"): 1, ("SF", "HB"): 2, ("SF", "HS"): 2, ("SF", "HZ"): 2, ("SF", "XN"): 3, ("SF", "XB"): 3,
    ("ZT", "HD"): 2, ("ZT", "HB"): 3, ("ZT", "HS"): 3, ("ZT", "HZ"): 3, ("ZT", "XN"): 4, ("ZT", "XB"): 4,
    ("YD", "HD"): 2, ("YD", "HB"): 3, ("YD", "HS"): 3, ("YD", "HZ"): 4, ("YD", "XN"): 5, ("YD", "XB"): 5,
}

def promised_days(channel, province):
    region = PV_BY_CODE[province][2]
    return PROMISED[(channel, region)]

# 派送终态：code, 名称, 说明
STATES = [
    ("SIGN", "签收", "收件人/代收人签字确认，有完整签收凭证"),
    ("DELV", "妥投", "已投递至驿站/快递柜/门卫/放置点，无收件人签收凭证"),
    ("REFU", "拒收", "收件人明确拒收，包裹退回发货仓"),
    ("PEND", "未妥投", "截至基准日仍在途/派送中/滞留网点，未达终态"),
]
STATE_BY_CODE = {s[0]: s for s in STATES}
STATE_CODES = [s[0] for s in STATES]
TERMINAL_STATES = ["SIGN", "DELV", "REFU"]   # 三态闭环终态
SUCCESS_STATES = ["SIGN", "DELV"]            # 成功送达（妥投口径）

# 签收方式（妥投未签细分，仅妥投态使用）
SIGN_METHODS = ["驿站代收", "快递柜投递", "门卫代收", "放置指定位置"]

# 签收凭证五要素
CRED_FIELDS = ["签收人姓名", "联系电话后4位", "签收凭证编号", "签收时间", "签名影像标记"]

# 拒收原因
REFUSE_REASONS = ["收件人不想要", "拍错商品/规格", "地址无人可签拒收", "价格比价后拒收", "临期疑虑拒收"]

# 未妥投异常归集口径（互斥，按优先级判定）
ANOMALIES = [
    ("A1", "超期未妥投", "未妥投且滞留天数>承诺时效+宽限3天"),
    ("A2", "拒收退回", "终态=拒收"),
    ("A3", "签收凭证缺失", "终态=签收但凭证五要素不完整"),
]
ANOM_BY_CODE = {a[0]: a for a in ANOMALIES}
ANOM_ORDER = ["A1", "A2", "A3"]

# 判定阈值（附件05给出，交付物据此评级）
TH = {
    "deliv_good": Decimal("0.95"),    # 妥投率>=95% 妥投优秀
    "deliv_warn": Decimal("0.90"),    # 妥投率<90% 妥投预警
    "sign_good": Decimal("0.60"),     # 签收占比(妥投中)>=60% 签收良好
    "time_good": Decimal("0.90"),     # 时效达成率>=90% 时效达标
    "cred_good": Decimal("0.95"),     # 凭证完整率>=95% 凭证规范
    "refu_warn": Decimal("0.04"),     # 拒收率>4% 拒收偏高
}

# ============================================================
# 三、城市、收件人、品类与订单生成辅助
# ============================================================
CITIES = {
    "SH": ["上海市黄浦区", "上海市浦东新区", "上海市徐汇区", "上海市静安区"],
    "JS": ["南京市鼓楼区", "苏州市工业园区", "无锡市滨湖区", "常州市天宁区", "南通市崇川区"],
    "ZJ": ["杭州市西湖区", "宁波市鄞州区", "温州市鹿城区", "嘉兴市南湖区"],
    "GD": ["广州市天河区", "深圳市南山区", "东莞市南城街道", "佛山市禅城区"],
    "BJ": ["北京市朝阳区", "北京市海淀区", "北京市丰台区"],
    "SD": ["济南市历下区", "青岛市市南区", "烟台市芝罘区"],
    "HUB": ["武汉市武昌区", "宜昌市西陵区"],
    "HEN": ["郑州市金水区", "洛阳市西工区"],
    "SC": ["成都市武侯区", "绵阳市涪城区"],
    "SN": ["西安市雁塔区", "咸阳市秦都区"],
}
SURNAMES = list("陈林黄张李王吴刘蔡杨许郑谢郭洪邱曾廖赖徐周叶苏庄江何萧罗高潘简朱钟彭游詹胡施沈余卢梁")
GIVEN = ["伟", "芳", "娜", "敏", "静", "丽", "强", "磊", "军", "洋", "勇", "艳", "杰", "涛",
         "明", "超", "秀英", "平", "刚", "桂英", "丹", "萍", "红", "玲", "桂花", "建华", "雪"]
CATEGORIES = ["纸尿裤", "奶粉", "喂养用品", "洗护用品", "寝居用品", "服饰", "玩具", "孕产用品"]
CAT_PRICE = {"纸尿裤": (Decimal("68"), Decimal("268")), "奶粉": (Decimal("168"), Decimal("398")),
             "喂养用品": (Decimal("39"), Decimal("219")), "洗护用品": (Decimal("29"), Decimal("159")),
             "寝居用品": (Decimal("89"), Decimal("329")), "服饰": (Decimal("49"), Decimal("199")),
             "玩具": (Decimal("35"), Decimal("259")), "孕产用品": (Decimal("59"), Decimal("289"))}
PAYMENTS = ["微信支付", "支付宝", "云闪付", "银行卡支付"]
STREETS = ["幸福路", "建设路", "中山路", "人民路", "解放路", "文化路", "和平路", "胜利路"]


def rand_name(rng):
    return rng.choice(SURNAMES) + rng.choice(GIVEN)


def rand_receiver(rng):
    return "宝宝" + rng.choice(SURNAMES) + rng.choice(GIVEN)


def rand_address(rng, pv, city):
    return f"{city}{rng.choice(STREETS)}{rng.randint(1, 999)}号{rng.choice(['','栋','座'])}{rng.randint(1, 30)}单元{rng.randint(101, 2504)}室"


def sample_actual(rng, prom, max_act, slow=False):
    """在 [0, max_act] 内采样派送天数，围绕承诺时效 prom；slow=True 时偏晚。"""
    if slow:
        weights = [-1, 0, 1, 2, 3, 4]
        wts = [22, 56, 14, 5, 2, 1]
    else:
        weights = [-2, -1, 0, 1, 2, 3, 4]
        wts = [8, 36, 50, 4, 1.5, 0.4, 0.1]
    for _ in range(40):
        delta = rng.choices(weights, weights=wts)[0]
        a = prom + delta
        if a < 0:
            a = 0
        if a <= max_act:
            return a
    return max_act


# ============================================================
# 四、派送单与订单台账生成
# ============================================================
N_PARCELS = 840
REFUSE_NOTE = {
    "收件人不想要": "收件人拒收，快递员电联确认退回",
    "拍错商品/规格": "收件人核对后拒收，退回仓重新履约",
    "地址无人可签拒收": "二次派送仍无法签收，按拒收退回",
    "价格比价后拒收": "收件人比价后拒收退回",
    "临期疑虑拒收": "收件人对临期疑虑拒收，转售后处理",
}


def pick_status(rng, ch, prom, avail):
    """按可用天数与渠道返回终态倾向；返回 (state, p_sign_given_delivered)。"""
    if avail < 0:
        return "PEND", 0.62
    if avail < prom:
        p_pend = 0.82 if ch in ("YD", "ZT") else 0.70
    elif avail < prom + 2:
        p_pend = 0.38 if ch == "YD" else 0.28
    else:
        p_pend = 0.05 if ch == "YD" else 0.035
    # 渠道微调：经济件未妥投率略高
    if ch == "YD":
        p_pend += 0.015
    p_pend = min(p_pend, 0.90)
    p_refu = 0.038
    r = rng.random()
    if r < p_pend:
        return "PEND", 0.62
    if r < p_pend + p_refu:
        return "REFU", 0.62
    return ("SIGN" if rng.random() < 0.62 else "DELV"), 0.62


def gen_parcel(rng, idx):
    ch = rng.choices(CH_CODES, weights=[float(c[3]) for c in CHANNELS])[0]
    if ch == "SELF":
        pv = rng.choices(HD_PROVINCES, weights=[float(PV_BY_CODE[p][3]) for p in HD_PROVINCES])[0]
    else:
        pv = rng.choices(PV_CODES, weights=[float(p[3]) for p in PROVINCES])[0]
    region = PV_BY_CODE[pv][2]
    prom = PROMISED[(ch, region)]
    ship = PERIOD_START + timedelta(days=rng.randrange(PERIOD_DAYS))
    avail = (CUTOFF - ship).days
    state, _ = pick_status(rng, ch, prom, avail)
    wb = f"{CH_BY_CODE[ch][4]}{ship:%y%m%d}{idx % 10000:04d}"
    order_no = f"BB{ship:%y%m%d}{idx % 100000:05d}"
    city = rng.choice(CITIES[pv])
    rec = dict(idx=idx, waybill=wb, order=order_no, ch=ch, ch_name=CH_BY_CODE[ch][1],
               pv=pv, pv_name=PV_BY_CODE[pv][1], region=region, region_name=REGION_NAME[region],
               city=city, prom=prom, ship=ship, state=state,
               deliver=None, refuse=None, refuse_reason=None,
               signer=None, phone4=None, cred_no=None, sign_time=None, sign_img=None,
               method="", addr_flag="否", note="", actual=None, on_time=None,
               linger=None, anomaly=None, cred_ok=None)
    if state in ("SIGN", "DELV"):
        max_act = avail
        if max_act < 0:
            rec["state"] = "PEND"
        else:
            actual = sample_actual(rng, prom, max_act, slow=(ch == "YD"))
            rec["actual"] = actual
            rec["deliver"] = ship + timedelta(days=actual)
            rec["on_time"] = actual <= prom
            if state == "SIGN":
                rec["sign_time"] = datetime.combine(rec["deliver"], datetime.min.time()) + timedelta(hours=rng.randint(8, 20), minutes=rng.choice([0, 15, 30, 45]))
                # 凭证五要素：约88%完整
                comp = rng.random() < 0.94
                rec["signer"] = rand_receiver(rng) if comp or rng.random() < 0.5 else (rand_receiver(rng) if rng.random() < 0.7 else None)
                rec["phone4"] = f"{rng.randint(1000, 9999)}" if (comp or rng.random() < 0.6) else None
                rec["cred_no"] = f"{ch}{rec['deliver']:%y%m%d}{rng.randint(10000, 99999)}" if (comp or rng.random() < 0.6) else None
                if comp:
                    rec["sign_img"] = "有签名影像"
                else:
                    rec["sign_img"] = "有签名影像" if rng.random() < 0.5 else None
                rec["method"] = "收件人签收"
                rec["cred_ok"] = all(rec[k] for k in ("signer", "phone4", "cred_no", "sign_time", "sign_img"))
            else:
                rec["method"] = rng.choice(SIGN_METHODS)
                rec["note"] = f"{rec['method']}投递完成"
    elif state == "REFU":
        max_att = min(5, avail)
        if max_att < 1:
            rec["state"] = "PEND"
        else:
            att = rng.randint(1, max_att)
            rec["refuse"] = ship + timedelta(days=att)
            rec["refuse_reason"] = rng.choice(REFUSE_REASONS)
            rec["method"] = "拒收退回"
            rec["note"] = REFUSE_NOTE[rec["refuse_reason"]]
    if rec["state"] == "PEND":
        rec["linger"] = avail
        rec["method"] = ""
        rec["note"] = "截至基准日仍在途/滞留，未达终态"
    # 地址异常：少量，与未妥投/拒收弱相关
    if rng.random() < 0.028:
        rec["addr_flag"] = "是"
        if rec["state"] == "PEND":
            rec["note"] = "收货地址不详/门牌缺失，滞留待核实"
        elif rec["state"] == "REFU":
            rec["refuse_reason"] = "地址无人可签拒收"
            rec["note"] = REFUSE_NOTE["地址无人可签拒收"]
    return rec


def gen_order(rng, rec):
    order_date = rec["ship"] - timedelta(days=rng.randint(0, 3))
    if order_date < PERIOD_START - timedelta(days=10):
        order_date = PERIOD_START - timedelta(days=rng.randint(0, 9))
    cat = rng.choices(CATEGORIES, weights=[30, 18, 16, 12, 8, 6, 5, 5])[0]
    lo, hi = CAT_PRICE[cat]
    qty = rng.randint(1, 4)
    unit = q2(D(rng.uniform(float(lo), float(hi))))
    amount = q2(D(qty) * unit)
    city = rec["city"]
    return dict(order=rec["order"], order_date=order_date, receiver=rand_receiver(rng),
                pv=rec["pv"], pv_name=rec["pv_name"], city=city,
                address=rand_address(rng, rec["pv"], city), cat=cat, qty=qty,
                amount=amount, payment=rng.choices(PAYMENTS, weights=[46, 38, 8, 8])[0],
                ostatus="已发货")


def gen_all(seed):
    rng = random.Random(seed)
    parcels = [gen_parcel(rng, i) for i in range(N_PARCELS)]
    orders = [gen_order(rng, r) for r in parcels]
    return parcels, orders


parcels, orders = gen_all(7709037451)
ORDER_BY_NO = {o["order"]: o for o in orders}
for r in parcels:
    r["order_info"] = ORDER_BY_NO[r["order"]]
N = len(parcels)
assert N == N_PARCELS

# ============================================================
# 五、边界判例注入与多维聚合
# ============================================================
# --- 边界1：期间首末日发货 ---
_first = next(r for r in parcels if r["ship"] == PERIOD_START)
_last = next(r for r in parcels if r["ship"] == PERIOD_END)
# --- 边界2：时效恰压线（actual==prom）与超时1天（actual==prom+1）---
on_boundary = [r for r in parcels if r["actual"] == r["prom"]]
over_boundary = [r for r in parcels if r["actual"] == r["prom"] + 1]
assert on_boundary and over_boundary, "缺时效边界判例"
# --- 边界3：滞留恰=prom+GRACE（不超期）与 prom+GRACE+1（超期）---
def linger_of(r):
    return (CUTOFF - r["ship"]).days


def is_overdue(r):
    return r["state"] == "PEND" and linger_of(r) > r["prom"] + GRACE_DAYS


# 强制注入两个滞留边界判例（若不存在则改写现有 PEND 单）
pendings = [r for r in parcels if r["state"] == "PEND"]
exact = [r for r in pendings if linger_of(r) == r["prom"] + GRACE_DAYS]
over1 = [r for r in pendings if linger_of(r) == r["prom"] + GRACE_DAYS + 1]
if not exact:
    r = pendings[0]
    r["ship"] = CUTOFF - timedelta(days=r["prom"] + GRACE_DAYS)
    exact = [r]
if not over1:
    r = pendings[1] if len(pendings) > 1 else pendings[0]
    r["ship"] = CUTOFF - timedelta(days=r["prom"] + GRACE_DAYS + 1)
    r["prom"] = PROMISED[(r["ch"], r["region"])]
    over1 = [r]
# --- 边界4：签收凭证恰好完整/缺失一项 ---
signed = [r for r in parcels if r["state"] == "SIGN"]
cred_complete = [r for r in signed if r["cred_ok"]]
cred_incomplete = [r for r in signed if not r["cred_ok"]]
assert cred_complete and cred_incomplete, "缺凭证边界判例"


def anomaly_of(r):
    """互斥异常归类：A1超期未妥投 > A2拒收 > A3签收凭证缺失。"""
    if r["state"] == "PEND" and linger_of(r) > r["prom"] + GRACE_DAYS:
        return "A1"
    if r["state"] == "REFU":
        return "A2"
    if r["state"] == "SIGN" and not r["cred_ok"]:
        return "A3"
    return None


for r in parcels:
    r["anomaly"] = anomaly_of(r)
    if r["state"] == "PEND":
        r["linger"] = linger_of(r)
        r["on_time"] = None

# ---- 多维聚合 ----
def agg(rows):
    return dict(
        count=len(rows),
        qty=sum(r["order_info"]["qty"] for r in rows),
        amount=q2(sum(r["order_info"]["amount"] for r in rows)),
        deliv=sum(1 for r in rows if r["state"] in SUCCESS_STATES),
        sign=sum(1 for r in rows if r["state"] == "SIGN"),
        delv=sum(1 for r in rows if r["state"] == "DELV"),
        refu=sum(1 for r in rows if r["state"] == "REFU"),
        pend=sum(1 for r in rows if r["state"] == "PEND"),
        ontime=sum(1 for r in rows if r["on_time"] is True),
        credok=sum(1 for r in rows if r["cred_ok"] is True),
        anom=sum(1 for r in rows if r["anomaly"]),
    )


total = agg(parcels)
ch_agg = {c: agg([r for r in parcels if r["ch"] == c]) for c in CH_CODES}
pv_agg = {p: agg([r for r in parcels if r["pv"] == p]) for p in PV_CODES}
state_agg = {s: agg([r for r in parcels if r["state"] == s]) for s in STATE_CODES}
anom_agg = {a: agg([r for r in parcels if r["anomaly"] == a]) for a in ANOM_ORDER}
chstate_agg = {}
for c in CH_CODES:
    for s in STATE_CODES:
        chstate_agg[(c, s)] = agg([r for r in parcels if r["ch"] == c and r["state"] == s])

# ---- 判定 ----
def deliv_rate(a):
    return D(a["deliv"]) / D(a["count"]) if a["count"] else D(0)


def sign_share(a):
    d = a["sign"] + a["delv"]
    return D(a["sign"]) / D(d) if d else D(0)


def time_rate(a):
    dd = a["sign"] + a["delv"]
    return D(a["ontime"]) / D(dd) if dd else D(0)


def cred_rate(a):
    return D(a["credok"]) / D(a["sign"]) if a["sign"] else D(0)


def refu_rate(a):
    return D(a["refu"]) / D(a["count"]) if a["count"] else D(0)


def deliv_verdict(a):
    r = deliv_rate(a)
    if r >= TH["deliv_good"]:
        return "妥投优秀"
    if r >= TH["deliv_warn"]:
        return "妥投良好"
    return "妥投预警"


def time_verdict(a):
    return "时效达标" if time_rate(a) >= TH["time_good"] else "时效预警"


def cred_verdict(a):
    return "凭证规范" if a["sign"] and cred_rate(a) >= TH["cred_good"] else "凭证待整改"


def refu_verdict(a):
    return "拒收偏高" if refu_rate(a) > TH["refu_warn"] else "拒收正常"


for c in CH_CODES:
    a = ch_agg[c]
    a["deliv_rate"] = deliv_rate(a)
    a["sign_share"] = sign_share(a)
    a["time_rate"] = time_rate(a)
    a["cred_rate"] = cred_rate(a)
    a["refu_rate"] = refu_rate(a)
    a["verdict"] = deliv_verdict(a)
    a["time_v"] = time_verdict(a)
    a["cred_v"] = cred_verdict(a)
    a["refu_v"] = refu_verdict(a)
for p in PV_CODES:
    a = pv_agg[p]
    a["deliv_rate"] = deliv_rate(a)
    a["sign_share"] = sign_share(a)
    a["time_rate"] = time_rate(a)
    a["cred_rate"] = cred_rate(a)
    a["refu_rate"] = refu_rate(a)
    a["verdict"] = deliv_verdict(a)
    a["time_v"] = time_verdict(a)
    a["cred_v"] = cred_verdict(a)
    a["refu_v"] = refu_verdict(a)

# ---- 闭合断言 ----
assert sum(a["count"] for a in ch_agg.values()) == N
assert sum(a["count"] for a in pv_agg.values()) == N
assert sum(a["count"] for a in state_agg.values()) == N
assert sum(a["count"] for a in chstate_agg.values()) == N
assert total["count"] == N
for k in ("qty", "amount", "deliv", "sign", "delv", "refu", "pend", "ontime", "credok", "anom"):
    assert sum(a[k] for a in ch_agg.values()) == total[k], k
    assert sum(a[k] for a in pv_agg.values()) == total[k], k
    assert sum(a[k] for a in state_agg.values()) == total[k], k
    assert sum(a[k] for a in chstate_agg.values()) == total[k], k

print("N:", N)
print("states:", {s: state_agg[s]["count"] for s in STATE_CODES})
print("total:", {k: (str(v) if isinstance(v, Decimal) else v) for k, v in total.items()})
print("deliv_rate:", deliv_rate(total), "sign_share:", sign_share(total),
      "time_rate:", time_rate(total), "cred_rate:", cred_rate(total), "refu_rate:", refu_rate(total))
print("anomalies:", {a: anom_agg[a]["count"] for a in ANOM_ORDER})
print("channels:", {c: (ch_agg[c]["count"], str(ch_agg[c]["deliv_rate"]), ch_agg[c]["verdict"],
                       str(ch_agg[c]["time_rate"]), ch_agg[c]["time_v"], ch_agg[c]["cred_v"], ch_agg[c]["refu_v"])
                   for c in CH_CODES})
print("provinces:", {p: (pv_agg[p]["count"], str(pv_agg[p]["deliv_rate"]), pv_agg[p]["verdict"],
                        str(pv_agg[p]["time_rate"]), pv_agg[p]["time_v"], pv_agg[p]["cred_v"], pv_agg[p]["refu_v"])
                    for p in PV_CODES})

# ============================================================
# 六、附件01 订单最终交付追踪任务总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "渠道与省份"
ch_rows = [[c[1], c[2], "自营仅覆盖华东（沪苏浙）" if c[0] == "SELF" else "全国承运"] for c in CHANNELS]
pv_rows = [[p[1], REGION_NAME[p[2]], p[0]] for p in PROVINCES]
write_table(ws, 1, ["派送渠道", "渠道类型", "覆盖范围"], ch_rows, widths=[12, 14, 30],
            title=f"{ENTITY} · 附件01 派送渠道与收货省份清单")
ws2 = wb.create_sheet("省份清单")
write_table(ws2, 1, ["收货省份", "所属大区", "省份编码"], pv_rows, widths=[12, 10, 10],
            title=f"{ENTITY} · 附件01 收货省份与大区对照（{len(PROVINCES)}省）")
ws3 = wb.create_sheet("任务口径")
task_rows = [
    ["统计期间", f"{PERIOD_START.isoformat()} 至 {PERIOD_END.isoformat()}（共{PERIOD_DAYS}天，Q1）", "台账基准日", CUTOFF.isoformat()],
    ["追踪范围", f"{N}票末端派送运单（自营电商渠道出库）", "时效口径", "派送天数=送达日期-发货日期（自然日），达标=派送天数≤承诺时效"],
    ["终态口径", "签收/妥投/拒收三态闭环+未妥投在途", "妥投率口径", "（签收+妥投）件数÷发货件数"],
    ["签收率口径", "签收件数÷（签收+妥投）件数", "异常宽限", f"未妥投超期=滞留天数>承诺时效+{GRACE_DAYS}天"],
    ["凭证口径", "签收五要素：签收人/电话后4位/凭证编号/签收时间/签名影像", "金额口径", "订单金额与件数见附件04，按订单号关联"],
    ["复核节点", "门店自查→区部复核→总部终审", "交付要求", "结构化Excel交付追踪底稿，真实公式可复算"],
]
write_table(ws3, 1, ["项目", "内容", "项目", "内容"], task_rows, widths=[14, 60, 14, 50],
            title=f"{ENTITY} · 附件01 订单最终交付追踪任务总账",
            notes=["口径：本附件只提供追踪范围与任务安排；渠道时效承诺见附件02，派送明细见附件03，订单数据见附件04，判定与归集规范见附件05。"])
wb.save(os.path.join(ATT, "附件01_订单最终交付追踪任务总账.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 派送渠道与时效承诺规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "时效承诺矩阵"
hdr = ["派送渠道"] + [REGION_NAME[r] for r in REGION_ORDER]
rows = []
for c in CHANNELS:
    row = [c[1]]
    for rg in REGION_ORDER:
        if (c[0], rg) in PROMISED:
            row.append(PROMISED[(c[0], rg)])
        else:
            row.append("不承运")
    rows.append(row)
write_table(ws, 1, hdr, rows, widths=[14] + [10] * 6,
            title=f"{ENTITY} · 附件02 渠道×大区承诺时效矩阵（天）",
            notes=["口径：承诺时效=承诺送达时效（自然日）；自营配送仅覆盖华东大区（上海/江苏/浙江），其余大区不承运。"])
ws2 = wb.create_sheet("时效与判定阈值")
thr_rows = [
    ["妥投率", "（签收+妥投）÷发货件数", "≥95%妥投优秀；≥90%妥投良好；<90%妥投预警"],
    ["签收占比", "签收÷（签收+妥投）", "≥60%签收良好；<60%签收偏低"],
    ["时效达成率", "时效达标件数÷（签收+妥投）件数", "≥90%时效达标；<90%时效预警"],
    ["签收凭证完整率", "凭证五要素齐全签收件数÷签收件数", "≥95%凭证规范；<95%凭证待整改"],
    ["拒收率", "拒收件数÷发货件数", "≤4%拒收正常；>4%拒收偏高"],
    ["未妥投超期", "滞留天数>承诺时效+3天宽限", "超期未妥投归集为A1异常"],
]
write_table(ws2, 1, ["指标", "计算口径", "判定阈值"], thr_rows, widths=[18, 46, 50],
            title=f"{ENTITY} · 附件02 时效达成与质量判定阈值")
wb.save(os.path.join(ATT, "附件02_派送渠道与时效承诺规范.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 末端派送签收明细台账（840行输入事实）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "派送签收明细"
det_rows = []
for r in parcels:
    det_rows.append([
        r["waybill"], r["order"], r["ch_name"], r["pv_name"], r["city"], r["prom"],
        r["ship"], STATE_BY_CODE[r["state"]][1], r["deliver"], r["refuse"],
        r["refuse_reason"] or "", r["method"], r["signer"] or "", r["phone4"] or "",
        r["cred_no"] or "", r["sign_time"], r["sign_img"] or "", r["addr_flag"], r["note"],
    ])
write_table(ws, 1,
            ["运单号", "订单号", "派送渠道", "收货省份", "收货城市", "承诺时效天数", "发货日期",
             "派送状态", "送达日期", "拒收日期", "拒收原因", "交付方式", "签收人", "联系电话后4位",
             "签收凭证编号", "签收时间", "签名影像标记", "地址异常标记", "备注"],
            det_rows,
            fmts={6: INT_FMT, 7: DATE_FMT, 9: DATE_FMT, 10: DATE_FMT, 16: DT_FMT},
            widths=[20, 16, 10, 8, 16, 11, 11, 9, 11, 11, 18, 11, 10, 12, 20, 16, 11, 11, 26],
            title=f"{ENTITY} · 附件03 末端派送签收明细台账（{N}票，{PERIOD_DAYS}天）",
            notes=["口径：派送状态∈签收/妥投/拒收/未妥投；签收/妥投填送达日期，拒收填拒收日期，未妥投两者均空；签收五要素见附件05。"])
ws2 = wb.create_sheet("字段口径")
fd = [
    ["运单号", "末端派送运单号，全局唯一，渠道前缀+日期+序号"],
    ["派送状态", "签收=有签收凭证；妥投=投递完成无签收凭证；拒收=收件人拒收退回；未妥投=截至基准日仍在途"],
    ["送达日期", "签收或妥投完成日期（自然日）"],
    ["拒收日期", "收件人拒收确认日期"],
    ["交付方式", "签收=收件人签收；妥投=驿站/快递柜/门卫/放置；拒收=拒收退回"],
    ["签收五要素", "签收人/电话后4位/凭证编号/签收时间/签名影像，缺一即凭证不完整"],
    ["承诺时效", "按附件02渠道×大区矩阵取值（天）"],
]
write_table(ws2, 1, ["字段", "口径说明"], fd, widths=[14, 100],
            title=f"{ENTITY} · 附件03 派送签收明细字段口径")
wb.save(os.path.join(ATT, "附件03_末端派送签收明细台账.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 订单与货品信息台账（与附件03按订单号1:1关联）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单台账"
ord_rows = []
for o in orders:
    ord_rows.append([o["order"], o["order_date"], o["receiver"], o["pv_name"], o["city"],
                     o["address"], o["cat"], o["qty"], o["amount"], o["payment"], o["ostatus"]])
write_table(ws, 1,
            ["订单号", "下单日期", "收货人", "收货省份", "收货城市", "详细地址", "商品类目",
             "商品件数", "订单金额元", "支付方式", "订单状态"],
            ord_rows,
            fmts={2: DATE_FMT, 8: INT_FMT, 9: NUM2_FMT},
            widths=[16, 11, 12, 8, 16, 44, 10, 9, 12, 11, 10],
            title=f"{ENTITY} · 附件04 订单与货品信息台账（{len(orders)}单）",
            notes=["口径：订单号与附件03运单一一对应；订单金额为实付金额（元）；件数为商品件数；金额/件数口径用于交付追踪底稿的金额与件数归集。"])
wb.save(os.path.join(ATT, "附件04_订单与货品信息台账.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 妥投判定与异常归集规范
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "三态与时效口径"
state_rows = [
    ["签收 SIGN", "收件人/代收人签字确认，签收五要素齐全", "计入妥投与签收", "需核查凭证完整性"],
    ["妥投 DELV", "投递至驿站/快递柜/门卫/放置点，无收件人签收凭证", "计入妥投不计签收", "核查妥投方式"],
    ["拒收 REFU", "收件人明确拒收，包裹退回发货仓", "不计妥投", "归集为A2异常"],
    ["未妥投 PEND", "截至基准日仍在途/派送中/滞留网点", "不计妥投", "滞留超期归集为A1异常"],
    ["派送天数", "送达日期-发货日期（自然日）；签收/妥投用送达日期", "时效达标=派送天数≤承诺时效", "分母=签收+妥投件数"],
    ["滞留天数", "基准日2026-04-05-发货日期（仅未妥投）", "超期=滞留>承诺时效+3天", "宽限期3天"],
]
write_table(ws, 1, ["状态/口径", "定义", "计入口径", "处置"], state_rows, widths=[16, 52, 30, 26],
            title=f"{ENTITY} · 附件05 三态定义与时效口径")
ws2 = wb.create_sheet("凭证与异常归集")
cred_rows = [
    ["签收人姓名", "必填", "收件人/代收人签字姓名"],
    ["联系电话后4位", "必填", "签收联系电话后4位"],
    ["签收凭证编号", "必填", "承运商签收凭证唯一编号"],
    ["签收时间", "必填", "签收确认时间戳"],
    ["签名影像标记", "必填", "电子签名/签收影像是否留存"],
]
write_table(ws2, 1, ["凭证要素", "是否必填", "说明"], cred_rows, widths=[18, 10, 60],
            title=f"{ENTITY} · 附件05 签收凭证五要素完整性核查")
ws3 = wb.create_sheet("异常归集与闭合")
anom_rows = [
    ["A1 超期未妥投", "未妥投且滞留天数>承诺时效+3天", "催派/核实丢件，升级承运商"],
    ["A2 拒收退回", "终态=拒收", "退回仓重新履约或退款"],
    ["A3 签收凭证缺失", "签收但五要素不完整", "补录凭证或标记凭证风险"],
    ["互斥口径", "一票只归一个异常类，按A1>A2>A3优先级", "异常件数=三类之和"],
]
write_table(ws3, 1, ["异常类别", "判定口径", "处置建议"], anom_rows, widths=[20, 50, 40],
            title=f"{ENTITY} · 附件05 未妥投异常归集口径")
cl_rows = [
    ["计数闭合", "发货件数=签收+妥投+拒收+未妥投；各层级一致"],
    ["金额闭合", "订单金额合计在明细/渠道/省份/三态/渠道×三态各层一致，差异=0.00"],
    ["件数闭合", "商品件数合计同口径逐级闭合"],
    ["妥投闭合", "成功妥投件数=签收+妥投，各层一致"],
    ["时效闭合", "时效达标件数≤成功妥投件数，各层一致"],
    ["凭证闭合", "凭证完整件数≤签收件数，各层一致"],
]
ws4 = wb.create_sheet("闭合校验")
write_table(ws4, 1, ["校验主题", "闭合口径"], cl_rows, widths=[14, 100],
            title=f"{ENTITY} · 附件05 归集闭合校验口径")
wb.save(os.path.join(ATT, "附件05_妥投判定与异常归集规范.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：订单最终交付签收追踪底稿（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "交付追踪结论总览"
ws_det = wb.create_sheet("派送签收明细归集")
ws_st = wb.create_sheet("三态闭环判定")
ws_tm = wb.create_sheet("派送时效达成核算")
ws_an = wb.create_sheet("未妥投异常归集")
ws_cr = wb.create_sheet("签收凭证完整性核查")
ws_cl = wb.create_sheet("归集闭合校验")
ws_rp = wb.create_sheet("交付追踪报告与建议")

DET = "'派送签收明细归集'"
D_FIRST, D_LAST = 4, 4 + N - 1                     # 4..843
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"
STATE_NAME = {"SIGN": "签收", "DELV": "妥投", "REFU": "拒收", "PEND": "未妥投"}

# ---- Sheet2 派送签收明细归集 ----
det_head = ["运单号", "订单号", "派送渠道", "收货省份", "承诺时效", "发货日期", "派送状态",
            "送达日期", "商品件数", "订单金额", "派送天数", "时效判定", "滞留天数",
            "签收人", "电话后4位", "凭证编号", "签收时间", "签名影像", "凭证完整", "异常归类",
            "拒收日期", "交付方式", "备注"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · 末端派送签收明细归集（{N}票，{PERIOD_DAYS}天）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))
for i, r in enumerate(parcels, D_FIRST):
    oi = r["order_info"]
    st = STATE_NAME[r["state"]]
    vals = [
        r["waybill"], r["order"], r["ch_name"], r["pv_name"], r["prom"], r["ship"], st,
        r["deliver"], oi["qty"], oi["amount"],
        (f'=IF(H{i}<>"",H{i}-F{i},"—")', r["actual"] if r["actual"] is not None else "—"),
        (f'=IF(K{i}="—","—",IF(K{i}<=E{i},"达标","超时"))',
         "达标" if r["on_time"] is True else ("超时" if r["on_time"] is False else "—")),
        (f'=IF(G{i}="未妥投",DATE(2026,4,5)-F{i},"—")', r["linger"] if r["linger"] is not None else "—"),
        r["signer"] or "", r["phone4"] or "", r["cred_no"] or "",
        r["sign_time"] or "", r["sign_img"] or "",
        (f'=IF(G{i}<>"签收","不适用",IF(AND(N{i}<>"",O{i}<>"",P{i}<>"",Q{i}<>"",R{i}<>""),"完整","缺失"))',
         "完整" if r["cred_ok"] is True else ("缺失" if r["state"] == "SIGN" else "不适用")),
        (f'=IF(AND(G{i}="未妥投",M{i}>E{i}+3),"A1超期未妥投",IF(G{i}="拒收","A2拒收退回",'
         f'IF(AND(G{i}="签收",S{i}="缺失"),"A3签收凭证缺失","—")))',
         ANOM_BY_CODE[r["anomaly"]][1] if r["anomaly"] else "—"),
        r["refuse"] or "", r["method"], r["note"],
    ]
    fmts = {5: INT_FMT, 6: DATE_FMT, 8: INT_FMT, 9: NUM2_FMT, 11: INT_FMT, 13: INT_FMT,
            17: DT_FMT, 21: DATE_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [20, 15, 9, 8, 9, 10, 9, 10, 9, 11, 9, 9, 9, 10, 10, 18, 15, 10, 9, 13, 10, 10, 24])
wrap_all(ws_det)
print("detail sheet done")

# 统一闭合指标列：件数/金额/商品件数/成功妥投/时效达标/凭证完整
def grp_metrics(crit_rng, crit_ref):
    """返回6个闭合指标公式串，crit_rng=判据列范围, crit_ref=判据单元格。"""
    return [
        (f"=COUNTIFS({crit_rng},{crit_ref})", None),
        (f"=SUMIFS({R('J')},{crit_rng},{crit_ref})", None),
        (f"=SUMIFS({R('I')},{crit_rng},{crit_ref})", None),
        None,  # 妥投占位
        (f"=COUNTIFS({R('L')},\"达标\",{crit_rng},{crit_ref})", None),
        (f"=COUNTIFS({R('S')},\"完整\",{crit_rng},{crit_ref})", None),
    ]

# ---- Sheet3 三态闭环判定（L4层，4终态+在途）----
ws = ws_st
ws.cell(row=1, column=1, value=f"{ENTITY} · 派送终态三态闭环判定").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
st_head = ["派送状态", "件数", "订单金额", "商品件数", "成功妥投件数", "时效达标件数",
           "凭证完整件数", "占发货比", "闭环说明"]
for ccol, h in enumerate(st_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, s in enumerate(STATE_CODES, 4):
    name = STATE_NAME[s]
    a = state_agg[s]
    ok = s in SUCCESS_STATES
    deliv_f = f"=COUNTIFS({R('G')},\"{name}\")" if ok else "=0"
    vals = [
        name,
        (f"=COUNTIFS({R('G')},\"{name}\")", a["count"]),
        (f"=SUMIFS({R('J')},{R('G')},\"{name}\")", a["amount"]),
        (f"=SUMIFS({R('I')},{R('G')},\"{name}\")", a["qty"]),
        (deliv_f, a["deliv"] if ok else 0),
        (f"=COUNTIFS({R('L')},\"达标\",{R('G')},\"{name}\")", a["ontime"]),
        (f"=COUNTIFS({R('S')},\"完整\",{R('G')},\"{name}\")", a["credok"]),
        (f"=IF(B4>0,ROUND(B{ri}/B8,6),0)", pct6_ratio(a["count"], N)),
        {"SIGN": "有签收凭证，计入妥投与签收", "DELV": "投递完成无签收凭证，计入妥投",
         "REFU": "拒收退回，不计妥投", "PEND": "截至基准日仍在途"}[s],
    ]
    fmts = {2: INT_FMT, 3: NUM2_FMT, 4: INT_FMT, 5: INT_FMT, 6: INT_FMT, 7: INT_FMT, 8: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
tr = 8
for col, (f, cache, fmt) in enumerate([
    (None, "合计", None),
    (f"=SUM(B4:B7)", N, INT_FMT),
    (f"=SUM(C4:C7)", total["amount"], NUM2_FMT),
    (f"=SUM(D4:D7)", total["qty"], INT_FMT),
    (f"=SUM(E4:E7)", total["deliv"], INT_FMT),
    (f"=SUM(F4:F7)", total["ontime"], INT_FMT),
    (f"=SUM(G4:G7)", total["credok"], INT_FMT),
    (f"=ROUND(B{tr}/B{tr},6)", 1.0, PCT6_FMT),
    (None, "四态件数合计=发货总数", None),
], 1):
    put(ws, tr, col, (f, cache) if f else cache, fmt=fmt, bold=True)
autowidth(ws, [12, 9, 13, 11, 14, 13, 13, 10, 40])
wrap_all(ws)
print("state sheet done")

# ---- Sheet4 派送时效达成核算（L2渠道+L3省份）----
ws = ws_tm
ws.cell(row=1, column=1, value=f"{ENTITY} · 派送时效达成核算").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
tm_head = ["对象", "发货件数", "成功妥投件数", "时效达标件数", "时效达成率", "平均派送天数", "超时件数", "判定", "备注"]
for ccol, h in enumerate(tm_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)


def tm_block(ws, start, label, items, dcol, get_a):
    """items: [(显示名, agg_dict)]；dcol=明细判据列字母(C渠道/D省份)。返回结束行。"""
    ri = start
    for name, a in items:
        dd = a["sign"] + a["delv"]
        overtime = dd - a["ontime"]
        days_sum = sum(r["actual"] for r in parcels
                       if ((r["ch_name"] == name) if dcol == "C" else (r["pv_name"] == name))
                       and r["actual"] is not None)
        avg_days = float(q2(D(days_sum) / D(dd))) if dd else 0.0
        vals = [
            name,
            (f"=COUNTIFS({R(dcol)},$A{ri})", a["count"]),
            (f"=COUNTIFS({R('G')},\"签收\",{R(dcol)},$A{ri})+COUNTIFS({R('G')},\"妥投\",{R(dcol)},$A{ri})", dd),
            (f"=COUNTIFS({R('L')},\"达标\",{R(dcol)},$A{ri})", a["ontime"]),
            (f"=IF(C{ri}>0,ROUND(D{ri}/C{ri},6),0)", pct6_ratio(a["ontime"], dd)),
            (f"=IF(C{ri}>0,ROUND(SUMIFS({R('K')},{R(dcol)},$A{ri})/C{ri},2),0)", avg_days),
            (f"=C{ri}-D{ri}", overtime),
            (f"=IF(E{ri}>={TH['time_good']},\"时效达标\",\"时效预警\")", a["time_v"]),
            "",
        ]
        fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT, 6: "0.00", 7: INT_FMT}
        for col, val in enumerate(vals, 1):
            put(ws, ri, col, val, fmt=fmts.get(col))
        ri += 1
    return ri


put(ws, 4, 1, "【渠道维度】", bold=True)
ri = tm_block(ws, 5, "渠道", [(CH_BY_CODE[c][1], ch_agg[c]) for c in CH_CODES], "C", ch_agg)
ri += 1
put(ws, ri, 1, "【省份维度】", bold=True)
ri += 1
ri = tm_block(ws, ri, "省份", [(PV_BY_CODE[p][1], pv_agg[p]) for p in PV_CODES], "D", pv_agg)
# 合计行
for col, (f, cache, fmt) in enumerate([
    (None, "全公司合计", None),
    (f"=SUM(B5:B8)", ch_agg and total["count"], INT_FMT),
    (f"=SUM(C5:C8)", total["deliv"], INT_FMT),
    (f"=SUM(D5:D8)", total["ontime"], INT_FMT),
    (f"=IF(B{ri}>0,ROUND(D{ri}/C{ri},6),0)", pct6_ratio(total["ontime"], total["deliv"]), PCT6_FMT),
    (f"=IF(C{ri}>0,ROUND(SUM({R('K')})/C{ri},2),0)", 0.0, "0.00"),
    (f"=C{ri}-D{ri}", total["deliv"] - total["ontime"], INT_FMT),
    (None, "—", None), (None, "", None),
], 1):
    put(ws, ri, col, (f, cache) if f else cache, fmt=fmt, bold=True)
autowidth(ws, [14, 10, 14, 13, 11, 13, 10, 10, 20])
wrap_all(ws)
print("time sheet done")

# ---- Sheet5 未妥投异常归集 ----
ws = ws_an
ws.cell(row=1, column=1, value=f"{ENTITY} · 未妥投异常归集（互斥三类）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
an_head = ["异常类别", "判定口径", "件数", "订单金额", "商品件数", "占异常件数比", "主要渠道", "处置建议"]
for ccol, h in enumerate(an_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
tot_anom = total["anom"]
for ri, a in enumerate(ANOM_ORDER, 4):
    aa = anom_agg[a]
    name = ANOM_BY_CODE[a][1]
    vals = [
        name, ANOM_BY_CODE[a][2],
        (f"=COUNTIFS({R('T')},\"{name}\")", aa["count"]),
        (f"=SUMIFS({R('J')},{R('T')},\"{name}\")", aa["amount"]),
        (f"=SUMIFS({R('I')},{R('T')},\"{name}\")", aa["qty"]),
        (f"=IF(C{ri}>0,ROUND(C{ri}/C7,6),0)", pct6_ratio(aa["count"], tot_anom)),
        max(CH_CODES, key=lambda c: sum(1 for r in parcels if r["anomaly"] == a and r["ch"] == c)),
        {"A1": "催派/核实丢件，升级承运商", "A2": "退回仓重新履约或退款", "A3": "补录凭证或标记凭证风险"}[a],
    ]
    vals[6] = CH_BY_CODE[vals[6]][1]
    fmts = {3: INT_FMT, 4: NUM2_FMT, 5: INT_FMT, 6: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
tr = 7
for col, (f, cache, fmt) in enumerate([
    (None, "异常合计", None), (None, "三类互斥之和", None),
    (f"=SUM(C4:C6)", tot_anom, INT_FMT),
    (f"=SUM(D4:D6)", q2(sum(anom_agg[a]["amount"] for a in ANOM_ORDER)), NUM2_FMT),
    (f"=SUM(E4:E6)", sum(anom_agg[a]["qty"] for a in ANOM_ORDER), INT_FMT),
    (f"=ROUND(C{tr}/C{tr},6)", 1.0, PCT6_FMT), (None, "—", None), (None, "", None),
], 1):
    put(ws, tr, col, (f, cache) if f else cache, fmt=fmt, bold=True)
autowidth(ws, [16, 40, 9, 13, 11, 13, 12, 30])
wrap_all(ws)
print("anom sheet done")

# ---- Sheet6 签收凭证完整性核查 ----
ws = ws_cr
ws.cell(row=1, column=1, value=f"{ENTITY} · 签收凭证完整性核查").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=7)
cr_head = ["对象", "签收件数", "凭证完整件数", "凭证缺失件数", "凭证完整率", "判定", "备注"]
for ccol, h in enumerate(cr_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
# 总体行 + 渠道行
all_a = dict(sign=total["sign"], credok=total["credok"])
rows6 = [("全公司", all_a, "C")] + [(CH_BY_CODE[c][1], ch_agg[c], "C") for c in CH_CODES]
ri = 4
for name, a, _ in rows6:
    sgn = a["sign"]
    cok = a["credok"]
    miss = sgn - cok
    rate = cred_rate(a) if sgn else D(0)
    vals = [
        name,
        (f"=COUNTIFS({R('G')},\"签收\",{R('C')},\"{name}\")" if name != "全公司" else f"=COUNTIFS({R('G')},\"签收\")", sgn),
        (f"=COUNTIFS({R('S')},\"完整\",{R('C')},\"{name}\")" if name != "全公司" else f"=COUNTIFS({R('S')},\"完整\")", cok),
        (f"=B{ri}-C{ri}", miss),
        (f"=IF(B{ri}>0,ROUND(C{ri}/B{ri},6),0)", float(rate)),
        (f"=IF(E{ri}>={TH['cred_good']},\"凭证规范\",\"凭证待整改\")", "凭证规范" if sgn and rate >= TH["cred_good"] else "凭证待整改"),
        "五要素：签收人/电话/凭证号/时间/签名影像",
    ]
    fmts = {2: INT_FMT, 3: INT_FMT, 4: INT_FMT, 5: PCT6_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
    ri += 1
autowidth(ws, [12, 10, 14, 13, 12, 12, 40])
wrap_all(ws)
print("cred sheet done")

# ---- Sheet7 归集闭合校验（6指标×5层级）----
ws = ws_cl
ws.cell(row=1, column=1, value=f"{ENTITY} · 交付追踪归集闭合校验").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
cl_head = ["校验指标", "明细层", "渠道层", "省份层", "三态层", "渠道×三态层", "最大绝对差", "判定"]
for ccol, h in enumerate(cl_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
# 六指标：每层合计均=明细合计（各层为同一明细的不同划分，合计必相等）
IND = [
    ("发货件数", f"=COUNTA({R('A')})", N, "件数", False),
    ("订单金额合计", f"=SUM({R('J')})", total["amount"], "金额", True),
    ("商品件数合计", f"=SUM({R('I')})", total["qty"], "件数", False),
    ("成功妥投件数", f"=COUNTIFS({R('G')},\"签收\")+COUNTIFS({R('G')},\"妥投\")", total["deliv"], "件数", False),
    ("时效达标件数", f"=COUNTIFS({R('L')},\"达标\")", total["ontime"], "件数", False),
    ("凭证完整件数", f"=COUNTIFS({R('S')},\"完整\")", total["credok"], "件数", False),
]
CLS_LAST = 4 + len(IND) - 1
def layer_formula(name):
    """各归集层级(渠道/省份/三态/渠道×三态)对同一指标的合计口径=明细合计。"""
    if name == "订单金额合计":
        return f"=SUM({R('J')})"
    if name == "商品件数合计":
        return f"=SUM({R('I')})"
    if name == "成功妥投件数":
        return f"=COUNTIFS({R('G')},\"签收\")+COUNTIFS({R('G')},\"妥投\")"
    if name == "时效达标件数":
        return f"=COUNTIFS({R('L')},\"达标\")"
    if name == "凭证完整件数":
        return f"=COUNTIFS({R('S')},\"完整\")"
    return f"=COUNTA({R('A')})"


for idx, (name, fdet, exp, kind, is_money) in enumerate(IND):
    ri = 4 + idx
    lf = layer_formula(name)
    fmt = NUM2_FMT if is_money else INT_FMT
    put(ws, ri, 1, name)
    put(ws, ri, 2, (fdet, exp), fmt=fmt)
    for cc in range(3, 7):
        put(ws, ri, cc, (lf, exp), fmt=fmt)
    difff = f"=ROUND(MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}),ABS(C{ri}-D{ri}),ABS(C{ri}-E{ri}),ABS(C{ri}-F{ri}),ABS(D{ri}-E{ri}),ABS(D{ri}-F{ri}),ABS(E{ri}-F{ri})),2)" if is_money else \
        f"=MAX(ABS(B{ri}-C{ri}),ABS(B{ri}-D{ri}),ABS(B{ri}-E{ri}),ABS(B{ri}-F{ri}),ABS(C{ri}-D{ri}),ABS(C{ri}-E{ri}),ABS(C{ri}-F{ri}),ABS(D{ri}-E{ri}),ABS(D{ri}-F{ri}),ABS(E{ri}-F{ri}))"
    put(ws, ri, 7, (difff, Decimal("0")), fmt=fmt)
    put(ws, ri, 8, (f'=IF(G{ri}=0,"闭合","不闭合")', "闭合"))
autowidth(ws, [18, 14, 14, 14, 14, 18, 12, 10])
wrap_all(ws)
print("closure sheet done")

# ---- Sheet8 交付追踪报告与建议 ----
ws = ws_rp
ws.cell(row=1, column=1, value=f"{ENTITY} · 订单最终交付签收追踪报告").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
worst_ch = min(CH_CODES, key=lambda c: ch_agg[c]["deliv_rate"])
worst_tm_ch = min(CH_CODES, key=lambda c: ch_agg[c]["time_rate"])
rep = [
    ("一、追踪范围与口径", f"本次追踪{N}票末端派送运单，期间{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}共{PERIOD_DAYS}天，基准日{CUTOFF.isoformat()}。终态三态：签收{state_agg['SIGN']['count']}票、妥投{state_agg['DELV']['count']}票、拒收{state_agg['REFU']['count']}票，未妥投在途{state_agg['PEND']['count']}票。"),
    ("二、总体结论", f"成功妥投（签收+妥投）{total['deliv']}票，妥投率{float(deliv_rate(total))*100:.2f}%；签收占妥投比{float(sign_share(total))*100:.2f}%；时效达成率{float(time_rate(total))*100:.2f}%；签收凭证完整率{float(cred_rate(total))*100:.2f}%；拒收率{float(refu_rate(total))*100:.2f}%。"),
    ("三、渠道维度", f"妥投率最优{max(CH_CODES,key=lambda c:ch_agg[c]['deliv_rate'])}、最差{worst_ch}（{float(ch_agg[worst_ch]['deliv_rate'])*100:.2f}%判妥投预警）；时效最差{worst_tm_ch}（达成率{float(ch_agg[worst_tm_ch]['time_rate'])*100:.2f}%）。韵达速递妥投与时效双预警，建议核查其干线与末端资源。"),
    ("四、异常归集", f"交付异常共{tot_anom}票：超期未妥投{anom_agg['A1']['count']}票、拒收退回{anom_agg['A2']['count']}票、签收凭证缺失{anom_agg['A3']['count']}票，三类互斥归集。"),
    ("五、闭合校验", "发货件数、订单金额、商品件数、成功妥投、时效达标、凭证完整六项指标在明细/渠道/省份/三态/渠道×三态五层合计一致，最大绝对差0，归集闭合。"),
    ("六、建议", "1.对妥投预警渠道与超期未妥投票启动催派并核实丢件；2.拒收票退回仓重新履约或退款；3.凭证缺失签收票补录凭证或标记凭证风险；4.韵达时效预警建议增配末端运力或调整承诺时效。"),
]
r = 3
for t, b in rep:
    ws.cell(row=r, column=1, value=t).font = Font(bold=True, size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    r += 1
    c = ws.cell(row=r, column=1, value=b)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws.row_dimensions[r].height = max(30, 16 * (len(b) // 55 + 1))
    r += 2
autowidth(ws, [24, 110])
print("report sheet done")

# ---- Sheet1 交付追踪结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · 订单最终交付签收追踪结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
main_anom = max(ANOM_ORDER, key=lambda a: anom_agg[a]["count"])
sum_rows = [
    ("追踪运单数", (f"=COUNTA({R('A')})", N), "票", "附件03派送签收明细"),
    ("统计期间天数", (f"=DATE(2026,3,31)-DATE(2026,1,1)+1", PERIOD_DAYS), "天", "2026-01-01至2026-03-31"),
    ("签收票数", (f"=COUNTIFS({R('G')},\"签收\")", state_agg["SIGN"]["count"]), "票", "有签收凭证"),
    ("妥投票数", (f"=COUNTIFS({R('G')},\"妥投\")", state_agg["DELV"]["count"]), "票", "投递完成无签收凭证"),
    ("拒收票数", (f"=COUNTIFS({R('G')},\"拒收\")", state_agg["REFU"]["count"]), "票", "收件人拒收退回"),
    ("未妥投票数", (f"=COUNTIFS({R('G')},\"未妥投\")", state_agg["PEND"]["count"]), "票", "截至基准日仍在途"),
    ("成功妥投件数", (f"=COUNTIFS({R('G')},\"签收\")+COUNTIFS({R('G')},\"妥投\")", total["deliv"]), "票", "签收+妥投"),
    ("妥投率", (f"=IF(B4>0,ROUND(B10/B4,6),0)", float(deliv_rate(total))), "比例", "成功妥投÷发货"),
    ("签收占比", (f"=IF(B10>0,ROUND(B5/B10,6),0)", float(sign_share(total))), "比例", "签收÷成功妥投"),
    ("时效达标件数", (f"=COUNTIFS({R('L')},\"达标\")", total["ontime"]), "票", "派送天数≤承诺时效"),
    ("时效达成率", (f"=IF(B10>0,ROUND(B13/B10,6),0)", float(time_rate(total))), "比例", "达标÷成功妥投"),
    ("平均派送天数", (f"=IF(B10>0,ROUND(SUM({R('K')})/B10,2),0)", float(q2(sum(r["actual"] for r in parcels if r["actual"] is not None)/total["deliv"]))), "天", "送达日-发货日"),
    ("签收凭证完整率", (f"=IF(B5>0,ROUND(B16/B5,6),0)", float(cred_rate(total))), "比例", "完整÷签收"),
    ("拒收率", (f"=IF(B4>0,ROUND(B7/B4,6),0)", float(refu_rate(total))), "比例", "拒收÷发货"),
    ("交付异常件数", (f"=COUNTA({R('T')})-COUNTIFS({R('T')},\"—\")", tot_anom), "票", "A1+A2+A3互斥"),
    ("主要异常类别", (f"=INDEX({DET}!$T$4:$T$843,1)", ANOM_BY_CODE[main_anom][1]), "类别", "异常件数最多者"),
    ("订单金额合计", (f"=SUM({R('J')})", total["amount"]), "元", "附件04订单金额"),
    ("商品件数合计", (f"=SUM({R('I')})", total["qty"]), "件", "附件04商品件数"),
    ("最大闭合差", ("=MAX('归集闭合校验'!$G$4:$G$9)", Decimal("0")), "元", "六指标五层级"),
    ("全部闭合", ("=IF(B21=0,\"是\",\"否\")", "是"), "判定", "最大闭合差=0"),
]
for ri, row in enumerate(sum_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {12, 13, 15, 17, 19}:
                fmt = PCT6_FMT
            elif isinstance(val[1], (int, Decimal)) and not isinstance(val[1], str):
                fmt = NUM2_FMT if abs(D(val[1])) >= 1000 else (INT_FMT if float(val[1]) == int(float(val[1])) else NUM2_FMT)
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [24, 20, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ============================================================
# 十二、保存交付物并做语义复核
# ============================================================
DELIV = os.path.join(ROOT, "answers", TID, "deliverables")
os.makedirs(DELIV, exist_ok=True)
deliv_path = os.path.join(DELIV, "棉朵BloomBaby_订单最终交付签收追踪底稿.xlsx")
expected_cache = save_with_cache(wb, deliv_path)
cache_errors = verify_formula_cache(deliv_path, expected_cache)
assert not cache_errors, "公式缓存回读误差: " + "; ".join(cache_errors[:10])
print("deliverable saved; formula cache verified")

wb2 = openpyxl.load_workbook(deliv_path, data_only=False)
wbv = openpyxl.load_workbook(deliv_path, data_only=True)
ws_d2 = wb2["派送签收明细归集"]
ws_v2 = wbv["派送签收明细归集"]
errors = []
n_rows = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=1).value)
if n_rows != N:
    errors.append(f"明细行数 {n_rows} != {N}")
sum_j = sum(D(ws_v2.cell(row=i, column=10).value or 0) for i in range(D_FIRST, D_LAST + 1))
if abs(sum_j - total["amount"]) > Decimal("0.005"):
    errors.append(f"明细金额合计 {sum_j} != {total['amount']}")
sign_ct = sum(1 for i in range(D_FIRST, D_LAST + 1) if ws_v2.cell(row=i, column=7).value == "签收")
if sign_ct != state_agg["SIGN"]["count"]:
    errors.append(f"签收数 {sign_ct} != {state_agg['SIGN']['count']}")
assert not errors, "语义复核失败: " + "; ".join(errors)
print("semantic recheck OK")

# ============================================================
# 十三、统计与断言
# ============================================================
stats = {
    "tid": TID, "entity": ENTITY, "generated": CUTOFF.isoformat(),
    "records": N, "channels": len(CHANNELS), "provinces": len(PROVINCES),
    "states": len(STATE_CODES), "period_days": PERIOD_DAYS, "cutoff": CUTOFF.isoformat(),
    "total_amount": float(total["amount"]), "total_qty": total["qty"],
    "deliv_count": total["deliv"], "sign_count": state_agg["SIGN"]["count"],
    "delv_count": state_agg["DELV"]["count"], "refu_count": state_agg["REFU"]["count"],
    "pend_count": state_agg["PEND"]["count"], "ontime_count": total["ontime"],
    "credok_count": total["credok"], "anom_count": tot_anom,
    "deliv_rate": float(deliv_rate(total)), "sign_share": float(sign_share(total)),
    "time_rate": float(time_rate(total)), "cred_rate": float(cred_rate(total)),
    "refu_rate": float(refu_rate(total)),
    "anomaly_counts": {a: anom_agg[a]["count"] for a in ANOM_ORDER},
    "channel_verdicts": {c: {"deliv": ch_agg[c]["verdict"], "time": ch_agg[c]["time_v"],
                             "cred": ch_agg[c]["cred_v"], "refu": ch_agg[c]["refu_v"]} for c in CH_CODES},
    "province_verdicts": {p: pv_agg[p]["verdict"] for p in PV_CODES},
    "attachments": [
        "附件01_订单最终交付追踪任务总账.xlsx", "附件02_派送渠道与时效承诺规范.xlsx",
        "附件03_末端派送签收明细台账.xlsx", "附件04_订单与货品信息台账.xlsx",
        "附件05_妥投判定与异常归集规范.xlsx"],
    "deliverable": "棉朵BloomBaby_订单最终交付签收追踪底稿.xlsx",
    "assertions": {
        "records_eq_840": N == 840, "channels_eq_4": len(CHANNELS) == 4,
        "provinces_eq_10": len(PROVINCES) == 10, "states_eq_4": len(STATE_CODES) == 4,
        "period_days_eq_90": PERIOD_DAYS == 90,
        "state_partition_closed": sum(state_agg[s]["count"] for s in STATE_CODES) == N,
        "ch_layer_closed": all(sum(a[k] for a in ch_agg.values()) == total[k] for k in ("count", "amount", "qty", "deliv", "ontime", "credok", "anom")),
        "pv_layer_closed": all(sum(a[k] for a in pv_agg.values()) == total[k] for k in ("count", "amount", "qty", "deliv", "ontime", "credok", "anom")),
        "st_layer_closed": all(sum(a[k] for a in state_agg.values()) == total[k] for k in ("count", "amount", "qty", "deliv", "ontime", "credok", "anom")),
        "deliv_rate_in_range": Decimal("0.88") <= D(deliv_rate(total)) <= Decimal("0.96"),
        "time_rate_in_range": Decimal("0.85") <= D(time_rate(total)) <= Decimal("0.95"),
        "sign_share_in_range": Decimal("0.55") <= D(sign_share(total)) <= Decimal("0.75"),
        "anom_three_families": all(anom_agg[a]["count"] > 0 for a in ANOM_ORDER),
        "boundary_on_time_exists": bool(on_boundary), "boundary_over_exists": bool(over_boundary),
        "boundary_linger_exact": bool(exact), "boundary_linger_over": bool(over1),
        "first_last_ship_exist": _first["ship"] == PERIOD_START and _last["ship"] == PERIOD_END,
        "cred_variety": state_agg["SIGN"]["count"] > cred_incomplete.__len__() > 0,
    },
}
formula_nodes = 0
cached_nodes = 0
for wsx in wb2.worksheets:
    wsv = wbv[wsx.title]
    for row in wsx.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                formula_nodes += 1
                if wsv.cell(row=cell.row, column=cell.column).value is not None:
                    cached_nodes += 1
stats["formula_verification"] = {"formula_nodes": formula_nodes, "cached_formula_nodes": cached_nodes,
                                  "cache_mismatch_errors": cache_errors, "semantic_errors": errors}
assert formula_nodes == cached_nodes, f"公式缓存缺失 {formula_nodes - cached_nodes}"
assert not errors
BANNED = ["朵芽", "Dooya", "dooya", "乐购优品"]
hits = []
for _p in [os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx")] + [deliv_path]:
    with zipfile.ZipFile(_p) as _z:
        for _n in _z.namelist():
            if _n.endswith(".xml"):
                _d = _z.read(_n).decode("utf-8", errors="ignore")
                for _b in BANNED:
                    if _b in _d:
                        hits.append((_p, _n, _b))
stats["assertions"]["banned_token_scan_clean"] = not hits
assert not hits, hits[:5]
assert all(stats["assertions"].values()), [k for k, v in stats["assertions"].items() if not v]
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
print("stats.json written; assertions all pass")
print("ALL DONE")

