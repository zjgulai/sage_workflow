#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037538740457257 客户流失预警与召回工作流 > 筛选高风险客户（P2，meta_hit=false）
场景：棉朵BloomBaby 客户运营中心。Q4 流失预警名单（480 人，高/中风险）已生成，
      冬季关怀召回战役（2025-11-29~12-06）首轮结果已回传；在启动第二轮召回触达前，
      对预警名单做可触达精筛：逐条核验黑名单/客诉处理中/已召回成功/在途订单未完成/
      无效联系方式五类剔除情形，按优先级归因剔除原因，输出最终可触达预警名单
      及剔除原因分布。
      与同 s3 的 T5 题区隔：T5=风险评分分级全量名单；本题=T5 式评分基础上的
      可触达精筛（不重算风险评分，只做可触达性过滤）。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx + tmp/stats.json
"""
import json
import os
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

TID = "7709037538740457257"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
POOL = 480
BATCH = "LL-2025Q4-W01"
LIST_DATE = date(2025, 11, 28)          # 预警名单生成基准日
CAMPAIGN = "冬季关怀召回战役"
CAMPAIGN_BATCH = "JH-2025-W49"
CAMPAIGN_START = date(2025, 11, 29)
CAMPAIGN_END = date(2025, 12, 6)
SCREEN_DATE = date(2025, 12, 8)        # 精筛基准日
CONTACT_CHECK_DATE = date(2025, 12, 7) # 联系方式核验日

# ============ 剔除规则与优先级（附件02口径） ============
# 优先级：黑名单 > 客诉处理中 > 已召回成功 > 在途订单未完成 > 无效联系方式
RULES = [
    ("R-01", "黑名单剔除", "客户存在黑名单状态=「生效中」的名单记录（营销黑名单/风控黑名单/客诉升级黑名单任一）；已解除记录不计", "剔除-黑名单", 1),
    ("R-02", "客诉处理中剔除", "客户存在工单状态=「处理中」的客诉工单；已结案/已关闭/已撤销不计", "剔除-客诉处理中", 2),
    ("R-03", "已召回成功剔除", "召回战役结果=「已召回」（战役窗口内触达后7日内复购）；已触达未转化/触达失败不剔除", "剔除-已召回成功", 3),
    ("R-04", "在途订单未完成剔除", "客户存在订单状态∈{运输中,派送中,待收货}的订单（已发货未签收）；待付款/待发货/已完成/已取消/已关闭不计", "剔除-在途订单未完成", 4),
    ("R-05", "无效联系方式剔除", "可触达渠道数=0（手机号≠有效 且 企微≠有效 且 邮件≠有效 且 Push≠已授权）或 全渠道退订=是", "剔除-无效联系方式", 5),
]
IN_TRANSIT_STATUS = {"运输中", "派送中", "待收货"}
ORDER_STATUSES = ["待付款", "待发货", "运输中", "派送中", "待收货", "已完成", "已取消", "已关闭"]
TICKET_STATUSES_OPEN = {"处理中"}
TICKET_STATUSES_ALL = ["处理中", "已结案", "已关闭", "已撤销"]
BL_TYPES = ["营销黑名单", "风控黑名单", "客诉升级黑名单"]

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
INT_FMT = "#,##0"
NUM2_FMT = "#,##0.00"
RATIO4_FMT = "0.0000"
RATIO6_FMT = "0.000000"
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
            continue  # 空串缓存在 OOXML 中回读为 None，视为一致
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
# 二、客户池生成（480 人：高风险 300 / 中风险 180）
# ============================================================
SEGS = [("孕产期家庭", 80), ("新生儿家庭", 130), ("婴儿期家庭", 170), ("幼儿期家庭", 100)]
SEG_CUM = []
_acc = 0
for _n, _c in SEGS:
    SEG_CUM.append((_acc, _acc + _c))
    _acc += _c
assert _acc == POOL
SEG_NAMES = [s[0] for s in SEGS]
TIERS = ["普通会员", "银卡", "金卡", "铂金"]
CHANNELS = ["短信", "企业微信", "App Push", "邮件"]


def seg_of(i):
    for si, (lo, hi) in enumerate(SEG_CUM):
        if lo <= i < hi:
            return si
    raise AssertionError(i)


def spread(n_total, k, offset=0):
    """从 range(n_total) 等距取 k 个互不相同的下标。"""
    out = sorted({(offset + (i * n_total) // k) % n_total for i in range(k)})
    while len(out) < k:  # 极端情况下补足
        for j in range(n_total):
            if j not in out:
                out.append(j)
                out.sort()
                if len(out) == k:
                    return out
    return out[:k]


def gen_customers():
    """生成 480 个预警客户主数据（输入事实，不含精筛结论）。"""
    cust = []
    for i in range(POOL):
        si = seg_of(i)
        seg = SEGS[si][0]
        level = "高风险" if i % 8 < 5 else "中风险"   # 300/180
        if level == "高风险":
            score = 80 + (i * 13 + si * 7) % 19      # 80-98
            last = 91 + (i * 29 + si * 13) % 150     # 91-240
            gmv = (i * 37 + si * 11) % 601           # 0-600
        else:
            score = 60 + (i * 11 + si * 5) % 20      # 60-79
            last = 46 + (i * 23 + si * 11) % 105     # 46-150
            gmv = 100 + (i * 37 + si * 11) % 1401    # 100-1500
        r = (i * 17 + si * 5) % 100
        tier = TIERS[0] if r < 55 else (TIERS[1] if r < 85 else (TIERS[2] if r < 97 else TIERS[3]))
        cust.append(dict(
            idx=i, cid=f"MB2511{i + 1:04d}", seg=seg, si=si, tier=tier,
            level=level, score=score, last=last,
            ord90=(i * 7 + si * 3) % 6, gmv=gmv,
            channel=CHANNELS[(i * 3 + si) % 4],
            batch=BATCH, list_date=LIST_DATE,
        ))
    # 恰压线判例：i=0 高风险 score=80（%8=0<5 → 高，80+(0)%19=80 已是 80）；
    # 再找一个中风险客户强制 score=60（等级边界判例）。
    mid = next(c for c in cust if c["level"] == "中风险" and c["score"] != 60)
    mid["score"] = 60
    high_edge = next(c for c in cust if c["level"] == "高风险" and c["score"] != 80)
    high_edge["score"] = 80
    # 校验等级与分数一致（口径：≥80 高风险，60-79 中风险）
    for c in cust:
        expect = "高风险" if c["score"] >= 80 else "中风险"
        assert c["level"] == expect, (c["cid"], c["score"], c["level"])
        assert 60 <= c["score"] <= 98
    return cust


customers = gen_customers()
BY_ID = {c["cid"]: c for c in customers}
IDX = {c["cid"]: c["idx"] for c in customers}

# ============================================================
# 三、五类剔除维度数据生成（黑名单/客诉/召回/在途订单/联系方式）
# ============================================================
# ---- 3.1 黑名单：36 生效中 + 8 已解除（互不重叠，已解除不计入剔除） ----
_bl_active_idx = spread(POOL, 36, offset=3)
_bl_active_idx_set = set(_bl_active_idx)
_bl_rest = [i for i in range(POOL) if i not in _bl_active_idx_set]
_bl_released_idx = sorted((_bl_rest[(j * len(_bl_rest)) // 8] for j in range(8)))
assert len(set(_bl_released_idx)) == 8 and not (set(_bl_released_idx) & _bl_active_idx_set)
blacklist_rows = []   # (cid, 类型, 列入原因, 列入日期, 状态, 解除日期)
BL_REASON = {"营销黑名单": "多渠道退订且投诉升级，营销触达全面停止",
             "风控黑名单": "疑似批量注册/羊毛党风控处置",
             "客诉升级黑名单": "重大客诉升级处理期间暂停主动营销"}
for k, i in enumerate(_bl_active_idx):
    c = customers[i]
    bl_type = BL_TYPES[k % 3]
    blacklist_rows.append((c["cid"], bl_type, BL_REASON[bl_type],
                           date(2025, 11, 20) + timedelta(days=(i * 7) % 18),
                           "生效中", ""))
for k, i in enumerate(_bl_released_idx):
    c = customers[i]
    bl_type = BL_TYPES[(k + 1) % 3]
    blacklist_rows.append((c["cid"], bl_type, BL_REASON[bl_type] + "（期满解除）",
                           date(2025, 9, 1) + timedelta(days=(i * 5) % 30),
                           "已解除", date(2025, 11, 15) + timedelta(days=(i * 3) % 12)))
blacklist_rows.sort(key=lambda r: (r[4] == "已解除", r[0]))
BL_ACTIVE_CIDS = {r[0] for r in blacklist_rows if r[4] == "生效中"}
assert len(BL_ACTIVE_CIDS) == 36

# ---- 3.2 客诉工单：46 名客户处理中（55 张工单，8 人 2 单）+ 12 张已结案/关闭/撤销 ----
# 处理中客户偏向高风险
_open_cand = [i for i in range(POOL) if customers[i]["level"] == "高风险"]
_open_fill = [i for i in range(POOL) if customers[i]["level"] == "中风险"]
_compl_idx = sorted(set(_open_cand[::2][:40] + _open_fill[::4][:20]))[:46]
assert len(_compl_idx) == 46
_compl_set = set(_compl_idx)
# 8 个客户给 2 张工单（46+9=55 张处理中工单）
_two = set(_compl_idx[::5][:9])
ticket_rows = []
_tk_seq = 0
ticket_types = ["物流延误投诉", "商品质量问题", "退款纠纷", "退换货纠纷", "价格异议", "其他"]
for rank, i in enumerate(_compl_idx):
    c = customers[i]
    n_tk = 2 if i in _two else 1
    for t in range(n_tk):
        _tk_seq += 1
        tk_id = f"KF2512{_tk_seq:04d}"
        submit = date(2025, 11, 10) + timedelta(days=(i * 11 + t * 5) % 28)
        ticket_rows.append((tk_id, c["cid"], ticket_types[(i + t) % 6], submit,
                            "处理中", "", "售后一组"))
# 解耦判例：12 张非处理中工单（已结案/已关闭/已撤销），客户与处理中集合尽量不重叠
_decoy_cand = [i for i in range(POOL) if i not in _compl_set]
_decoy_idx = [_decoy_cand[(j * len(_decoy_cand)) // 12] for j in range(12)]
_decoy_status = ["已结案", "已结案", "已关闭", "已撤销", "已结案", "已关闭",
                 "已结案", "已撤销", "已结案", "已关闭", "已结案", "已撤销"]
for j, i in enumerate(_decoy_idx):
    c = customers[i]
    _tk_seq += 1
    tk_id = f"KF2512{_tk_seq:04d}"
    submit = date(2025, 10, 15) + timedelta(days=(i * 7) % 30)
    close = submit + timedelta(days=3 + (i * 3) % 10)
    ticket_rows.append((tk_id, c["cid"], ticket_types[(i + 2) % 6], submit,
                        _decoy_status[j], close if _decoy_status[j] != "已撤销" else "", "售后一组"))
ticket_rows.sort(key=lambda r: (r[4] != "处理中", r[3], r[0]))
COMPL_OPEN_CIDS = {r[1] for r in ticket_rows if r[4] == "处理中"}
assert len(COMPL_OPEN_CIDS) == 46
N_OPEN_TICKETS = sum(1 for r in ticket_rows if r[4] == "处理中")
assert N_OPEN_TICKETS == 55

# ---- 3.3 联系方式核验：无效联系方式 = 全渠道退订 或 四渠道全不可用 ----
# U=全渠道退订(30，其中4人与V重叠)；V=四渠道全不可用(56)；并集82
_v_idx = spread(POOL, 56, offset=11)
_v_set = set(_v_idx)
_u_rest = [i for i in range(POOL) if i not in _v_set]
_u_idx = sorted(set(_u_rest[(j * len(_u_rest)) // 26] for j in range(26)) | set(_v_idx[:4]))
assert len(_u_idx) == 30 and len(set(_u_idx) & _v_set) == 4
contact_invalid_idx = sorted(_v_set | set(_u_idx))
assert len(contact_invalid_idx) == 82
contact_invalid_set = set(contact_invalid_idx)
# 部分失效判例（非无效）：约70人有1-2个渠道失效但至少1个可用
_partial_cand = [i for i in range(POOL) if i not in contact_invalid_set]
_partial_idx = [_partial_cand[(j * len(_partial_cand)) // 70] for j in range(70)]
_partial_set = set(_partial_idx)
assert len(_partial_set) == 70

PHONE_ST = ["有效", "停机", "空号", "未登记"]
WC_ST = ["有效", "已删除", "未绑定"]
MAIL_ST = ["有效", "无效", "未登记"]
PUSH_ST = ["已授权", "已关闭", "未安装App"]


def phone_mask(i):
    return f"1{30 + i % 9}{(i * 7) % 10}{(i * 13) % 10}****{(i * 17) % 10000:04d}"


contact_rows = []
for i, c in enumerate(customers):
    cid = c["cid"]
    unsub = "是" if i in set(_u_idx) else "否"
    if i in _v_set:
        phone_st, wc_st, mail_st, push_st = "停机", "已删除", "无效", "已关闭"
    elif i in _partial_set:
        # 1-2 个渠道失效，其余有效（保证至少1个可触达渠道）
        k = i % 3 + 1
        bad = {(i * 5 + si) % 4 for si in range(k)} if k > 0 else set()
        # bad 是渠道下标集合：0=手机 1=企微 2=邮件 3=Push
        sts = [["有效", "停机", "空号"], ["有效", "已删除", "未绑定"],
               ["有效", "无效", "未登记"], ["已授权", "已关闭", "未安装App"]]
        phone_st = sts[0][1 + (i % 2)] if 0 in bad else "有效"
        wc_st = sts[1][1 + ((i + 1) % 2)] if 1 in bad else "有效"
        mail_st = sts[2][1 + (i % 2)] if 2 in bad else "有效"
        push_st = sts[3][1 + ((i + 1) % 2)] if 3 in bad else "已授权"
        # 保证至少一个有效：若恰好全失效则恢复 Push
        if (phone_st != "有效" and wc_st != "有效" and mail_st != "有效"
                and push_st != "已授权"):
            push_st = "已授权"
    else:
        # 默认全有效；少量单渠道失效噪声
        phone_st = "有效" if i % 23 else "停机"
        wc_st = "有效" if i % 19 else "已删除"
        mail_st = "有效" if i % 17 else "无效"
        push_st = "已授权" if i % 13 else "已关闭"
        if (phone_st != "有效" and wc_st != "有效" and mail_st != "有效"
                and push_st != "已授权"):
            mail_st = "有效"
    contact_rows.append((cid, phone_mask(i) if phone_st != "未登记" else "未登记",
                         phone_st, wc_st, mail_st, push_st, unsub))
assert len(contact_rows) == POOL

# ---- 3.4 召回战役结果：72 已召回（偏中风险+近期购买+高等级）+ 触达失败~40（偏无效联系方式）+ 已触达未转化其余 ----
_recall_cand = [i for i in range(POOL)
                if customers[i]["level"] == "中风险" and customers[i]["last"] <= 140]
if len(_recall_cand) < 72:
    _recall_cand += [i for i in range(POOL)
                     if customers[i]["level"] == "高风险" and customers[i]["last"] <= 110
                     and i not in _recall_cand]
_recall_idx = sorted({_recall_cand[(j * len(_recall_cand)) // 72] for j in range(72)})
assert len(_recall_idx) == 72, len(_recall_idx)
_recall_set = set(_recall_idx)
# 触达失败-渠道不可达：优先从无效联系方式池取 ~34，补 ~8
_fail_pool = sorted(contact_invalid_set - _recall_set)
_fail_idx = sorted({_fail_pool[(j * len(_fail_pool)) // 34] for j in range(34)})
_fail_rest = [i for i in range(POOL) if i not in _recall_set and i not in set(_fail_idx)]
_fail_idx += sorted({_fail_rest[(j * len(_fail_rest)) // 8] for j in range(8)})
_fail_set = set(_fail_idx)
assert len(_fail_set) == 42

recall_rows = []   # (cid, 触达渠道, 首触时间, 末触时间, 结果, 复购订单号, 复购时间, 备注)
for i, c in enumerate(customers):
    cid = c["cid"]
    touch_ch = c["channel"] if i % 3 else "短信+企业微信"
    first_t = CAMPAIGN_START + timedelta(days=(i * 5) % (CAMPAIGN_END - CAMPAIGN_START).days)
    last_t = min(first_t + timedelta(days=1 + (i * 3) % 4), CAMPAIGN_END)
    if i in _recall_set:
        result = "已召回"
        rep_no = f"MD2512{9000 + i:05d}"
        rep_t = date(2025, 12, 1) + timedelta(days=(i * 7) % 6)
        note = "触达后7日内复购，召回成功"
        recall_rows.append((cid, touch_ch, first_t, last_t, result, rep_no, rep_t, note))
    elif i in _fail_set:
        result = "触达失败-渠道不可达"
        recall_rows.append((cid, touch_ch, first_t, last_t, result, "", "", "全部触达渠道不可达"))
    else:
        result = "已触达未转化"
        recall_rows.append((cid, touch_ch, first_t, last_t, result, "", "", "已触达但7日内未复购"))
assert len(recall_rows) == POOL
RECALLED_CIDS = {r[0] for r in recall_rows if r[4] == "已召回"}
assert len(RECALLED_CIDS) == 72

# ---- 3.5 在途订单：召回客户复购单(72) + 非召回客户在途旧单(~80人95单) + 干扰单(~70) ----
order_rows = []   # (订单号, cid, 下单时间, 状态, 金额, 承诺送达, 来源)
_order_seq = 0


def next_order_no():
    global _order_seq
    _order_seq += 1
    return f"MD2512{_order_seq:05d}"


def order_amount(i, salt=0):
    return 89 + (i * 37 + salt * 11) % 810  # 89-898 元


# 3.5.1 召回客户复购订单：状态按 j%10 分布（60% 在途口径状态）
for rank, i in enumerate(_recall_idx):
    c = customers[i]
    # rank%10: 0,1,2→运输中; 3,4→派送中; 5→待收货; 6-9→已完成（60% 在途口径状态）
    st = (["运输中"] * 3 + ["派送中"] * 2 + ["待收货"] + ["已完成"] * 4)[rank % 10]
    rep_no = f"MD2512{9000 + i:05d}"
    rep_t = date(2025, 12, 1) + timedelta(days=(i * 7) % 6)
    # 复购单与召回结果台账订单号一致：订单号=复购订单号
    order_rows.append((rep_no, c["cid"], rep_t, st, order_amount(i, 1),
                       rep_t + timedelta(days=3 + i % 4), "召回专属链接"))

# 3.5.2 非召回客户在途旧单：80 人，15 人第二单
_transit_cand = [i for i in range(POOL) if i not in _recall_set]
_transit_idx = sorted({_transit_cand[(j * len(_transit_cand)) // 80] for j in range(80)})
assert len(_transit_idx) == 80
_transit_set = set(_transit_idx)
_transit_status_cycle = ["运输中", "派送中", "待收货"]
for rank, i in enumerate(_transit_idx):
    c = customers[i]
    st = _transit_status_cycle[rank % 3]
    od = date(2025, 11, 18) + timedelta(days=(i * 5) % 20)
    order_rows.append((next_order_no(), c["cid"], od, st, order_amount(i, 2),
                       od + timedelta(days=4 + i % 5), ["官网", "App", "小程序", "直播间"][(i + rank) % 4]))
# 15 个客户第二张在途单
_two_transit = set(_transit_idx[::6][:15])
for rank, i in enumerate(sorted(_two_transit)):
    c = customers[i]
    od = date(2025, 11, 20) + timedelta(days=(i * 3) % 15)
    order_rows.append((next_order_no(), c["cid"], od, _transit_status_cycle[(rank + 1) % 3],
                       order_amount(i, 5), od + timedelta(days=3 + (i + rank) % 6), "官网"))

# 3.5.3 干扰订单：非在途状态（待付款/待发货/已完成/已取消/已关闭），55 人 ~70 单
_decoy_cand = [i for i in range(POOL) if i not in _recall_set and i not in _transit_set]
_decoy_idx = sorted({_decoy_cand[(j * len(_decoy_cand)) // 55] for j in range(55)})
assert len(_decoy_idx) == 55
_nontransit_st = ["待付款", "待发货", "已完成", "已取消", "已关闭"]
for rank, i in enumerate(_decoy_idx):
    c = customers[i]
    st = _nontransit_st[rank % 5]
    od = date(2025, 10, 20) + timedelta(days=(i * 7) % 45)
    if rank % 4 == 3:  # 约 1/4 客户第二单
        st2 = _nontransit_st[(rank + 2) % 5]
        order_rows.append((next_order_no(), c["cid"], od + timedelta(days=2), st2,
                           order_amount(i, 7), od + timedelta(days=6), "小程序"))
    order_rows.append((next_order_no(), c["cid"], od, st, order_amount(i, 3),
                       od + timedelta(days=5 + i % 5), ["官网", "App", "小程序"][(i + rank) % 3]))
order_rows.sort(key=lambda r: (r[2], r[0]))

# ---- 汇总派生：每客户维度命中 ----
# 在途订单数/金额（仅运输中/派送中/待收货）
intransit_cnt = Counter()
intransit_amt = defaultdict(int)
for ono, cid, od, st, amt, eta, src in order_rows:
    if st in IN_TRANSIT_STATUS:
        intransit_cnt[cid] += 1
        intransit_amt[cid] += amt
# 处理中客诉工单数
compl_cnt = Counter(r[1] for r in ticket_rows if r[4] == "处理中")
# 黑名单生效条数
bl_cnt = Counter(r[0] for r in blacklist_rows if r[4] == "生效中")
# 可触达渠道数 / 无效联系方式
ch_ok = {"有效", "有效", "有效", "已授权"}


def reachable_channels(row):
    _, _, ps, ws, ms, pus, _unsub = row
    return (1 if ps == "有效" else 0) + (1 if ws == "有效" else 0) \
        + (1 if ms == "有效" else 0) + (1 if pus == "已授权" else 0)


contact_map = {r[0]: r for r in contact_rows}

# 五标记（与交付物公式同口径）
def flags_of(c):
    cid = c["cid"]
    crow = contact_map[cid]
    v = reachable_channels(crow)
    f_bl = bl_cnt.get(cid, 0) > 0
    f_cp = compl_cnt.get(cid, 0) > 0
    f_rc = cid in RECALLED_CIDS
    f_tr = intransit_cnt.get(cid, 0) > 0
    f_ct = (v == 0) or (crow[6] == "是")
    return dict(bl=f_bl, cp=f_cp, rc=f_rc, tr=f_tr, ct=f_ct,
                v=v, l=intransit_cnt.get(cid, 0), m=intransit_amt.get(cid, 0),
                n=compl_cnt.get(cid, 0), o=bl_cnt.get(cid, 0))


REASON_TEXT = {"bl": "剔除-黑名单", "cp": "剔除-客诉处理中", "rc": "剔除-已召回成功",
               "tr": "剔除-在途订单未完成", "ct": "剔除-无效联系方式"}
REASON_PRIORITY = ["bl", "cp", "rc", "tr", "ct"]   # 黑名单>客诉>已召回>在途>无效联系方式


def verdict_of(c):
    f = flags_of(c)
    if not any(f[k] for k in REASON_PRIORITY):
        return "可触达", "", 0
    reason = next(k for k in REASON_PRIORITY if f[k])
    dim = sum(1 for k in REASON_PRIORITY if f[k])
    return "剔除", REASON_TEXT[reason], dim


for c in customers:
    c["flags"] = flags_of(c)
    c["verdict"], c["reason"], c["dim"] = verdict_of(c)

sel = [c for c in customers if c["verdict"] == "可触达"]
exc = [c for c in customers if c["verdict"] == "剔除"]
reason_cnt = Counter(c["reason"] for c in exc)
dim_cnt = Counter(c["dim"] for c in exc)
raw_hit = {k: sum(1 for c in customers if c["flags"][k]) for k in REASON_PRIORITY}

# ---- 闭合断言 ----
assert len(sel) + len(exc) == POOL
assert sum(reason_cnt.values()) == len(exc)
assert sum(dim_cnt.values()) == len(exc)
for c in exc:
    assert c["dim"] >= 1 and c["dim"] <= 5
    # 归因原因必须是命中维度中优先级最高者
    hits = [k for k in REASON_PRIORITY if c["flags"][k]]
    assert REASON_TEXT[hits[0]] == c["reason"], (c["cid"], hits, c["reason"])
for c in sel:
    assert not any(c["flags"][k] for k in REASON_PRIORITY)
# 维度原始命中数与附件行数勾稽
assert raw_hit["bl"] == len(BL_ACTIVE_CIDS) == 36
assert raw_hit["cp"] == len(COMPL_OPEN_CIDS) == 46
assert raw_hit["rc"] == 72
assert raw_hit["ct"] == len(contact_invalid_set) == 82
print("pool:", POOL, "| reachable:", len(sel), "| excluded:", len(exc))
print("reasons:", dict(reason_cnt))
print("dims:", dict(dim_cnt), "| raw hits:", raw_hit)
print("in-transit orders:", sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS),
      "| order rows:", len(order_rows))
print("tickets:", len(ticket_rows), "open:", N_OPEN_TICKETS,
      "| blacklist:", len(blacklist_rows), "active:", len(BL_ACTIVE_CIDS))

# ============================================================
# 四、附件01 流失预警名单总账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "预警名单总账"
rows = []
for c in customers:
    rows.append([c["cid"], c["tier"], c["seg"], c["score"], c["level"],
                 c["last"], c["ord90"], c["gmv"], c["channel"],
                 c["batch"], c["list_date"], f"CRM/预警名单/R{c['idx'] + 2:04d}"])
write_table(ws, 1,
            ["客户编号", "会员等级", "生命周期阶段", "流失风险评分", "风险等级", "最近购买距今天数",
             "近90天订单数", "近90天GMV元", "首选联系渠道", "预警批次", "名单生成基准日", "证据位置"],
            rows,
            fmts={4: "0.0", 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 11: DATE_FMT},
            widths=[14, 10, 12, 12, 10, 14, 12, 12, 12, 14, 14, 26],
            title=f"{ENTITY} · 附件01 Q4流失预警名单总账（{POOL}人，批次{BATCH}）",
            notes=[f"口径：名单生成基准日{LIST_DATE.isoformat()}；流失风险评分沿用上游T5式风险评分卡口径输出（≥80高风险、60-79中风险），本任务不重算评分，只做可触达精筛。"])
ws2 = wb.create_sheet("名单口径")
cal_rows = [
    ["预警名单批次", BATCH, "Q4第1周流失预警名单，覆盖高风险与中风险客户"],
    ["名单生成基准日", LIST_DATE, "风险评分与名单冻结时点；最近购买距今天数以此为基准"],
    ["名单规模", f"{POOL}人", "高风险300人+中风险180人；低风险客户不进入预警名单"],
    ["召回战役", f"{CAMPAIGN}（{CAMPAIGN_BATCH}）", f"窗口{CAMPAIGN_START.isoformat()}~{CAMPAIGN_END.isoformat()}，名单全员触达"],
    ["精筛基准日", SCREEN_DATE, "五类剔除情形以本日系统状态为准"],
    ["联系方式核验日", CONTACT_CHECK_DATE, "四渠道有效性核验时点"],
    ["精筛责任组", "客户运营中心-召回策略组", "输出可触达预警名单与剔除原因分布"],
]
write_table(ws2, 1, ["项目", "内容", "说明"], cal_rows, fmts={2: DATE_FMT},
            widths=[18, 40, 80], title=f"{ENTITY} · 附件01 名单口径与批次信息")
ws3 = wb.create_sheet("风险评分口径")
sc_rows = [
    ["高风险", "流失风险评分≥80", "进入本预警名单；评分由上游风险评分卡产出，本任务沿用不重算"],
    ["中风险", "流失风险评分60-79", "进入本预警名单；恰=60按中风险、恰=80按高风险（闭区间下界）"],
    ["低风险", "流失风险评分<60", "不进入预警名单，不在本任务范围"],
    ["评分用途声明", "风险评分仅用于名单圈定与分层统计", "可触达精筛不改变风险等级判定；剔除与否不影响评分"],
]
write_table(ws3, 1, ["风险等级", "评分区间", "口径说明"], sc_rows, widths=[14, 30, 90],
            title=f"{ENTITY} · 附件01 风险评分口径（上游产出，沿用）")
wb.save(os.path.join(ATT, "附件01_流失预警名单总账.xlsx"))
print("att01 done")

# ============================================================
# 五、附件02 精筛规则与判定口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "精筛规则"
rule_rows = [[r[0], r[1], r[2], r[3], r[4]] for r in RULES]
write_table(ws, 1, ["规则编号", "剔除维度", "判定口径", "剔除原因文本", "归因优先级"],
            rule_rows, widths=[10, 20, 100, 22, 12],
            title=f"{ENTITY} · 附件02 可触达精筛五项剔除规则（{SCREEN_DATE.isoformat()}基准）",
            notes=["口径：五项规则为析取关系，命中任一即剔除；同一客户可命中多项，剔除原因按归因优先级取最高优先级命中项；命中维度数=命中规则数（0-5）。"])
ws2 = wb.create_sheet("判定口径")
crit_rows = [
    ["剔除判定", "五项规则任一命中→剔除；全部不命中→可触达；名单总数=可触达+剔除"],
    ["归因优先级", "黑名单(1)>客诉处理中(2)>已召回成功(3)>在途订单未完成(4)>无效联系方式(5)；多命中客户剔除原因取优先级最高者，命中维度数仍计全部命中"],
    ["恰压线口径", "订单状态恰=运输中/派送中/待收货按在途剔除；恰=待发货/待付款/已完成/已取消/已关闭不计；工单恰=处理中剔除、已结案/已关闭/已撤销不计；黑名单恰=生效中剔除、已解除不计"],
    ["已召回成功", "召回结果恰=已召回剔除；已触达未转化/触达失败-渠道不可达不因本规则剔除（触达失败客户若联系方式无效仍按R-05判定）"],
    ["无效联系方式", "可触达渠道数=手机号有效+企微有效+邮件有效+Push已授权，恰=0 或 全渠道退订=是 即无效；恰=1个有效渠道仍可触达"],
    ["在途订单口径", "在途订单=已发货未签收（运输中/派送中/待收货）；同一客户多张在途订单分别计数，金额合计"],
    ["名单闭合", "480=可触达+剔除；剔除=五类剔除原因合计；各维度原始命中数≥对应归因数（差值=被更高优先级归因的复合命中）"],
    ["精度口径", "占比保留6位小数；金额用Decimal与ROUND_HALF_UP保留2位；评分不重算"],
]
write_table(ws2, 1, ["判定主题", "口径说明"], crit_rows, widths=[18, 120],
            title=f"{ENTITY} · 附件02 精筛判定口径")
ws3 = wb.create_sheet("战役与基准")
cb_rows = [
    ["预警名单批次", BATCH, "名单生成基准日" + LIST_DATE.isoformat()],
    ["召回战役", f"{CAMPAIGN}（{CAMPAIGN_BATCH}）", f"{CAMPAIGN_START.isoformat()}~{CAMPAIGN_END.isoformat()}，名单全员触达"],
    ["已召回定义", "触达后7日内复购", "复购订单见附件03订单状态台账"],
    ["精筛基准日", SCREEN_DATE, "客诉/黑名单/订单/联系方式状态以本日为准"],
    ["触达渠道", "短信/企业微信/App Push/邮件", "可触达渠道数=四渠道中有效渠道计数"],
    ["第二轮召回计划", "2025-12-15启动", "仅对可触达预警名单执行"],
]
write_table(ws3, 1, ["项目", "内容", "口径"], cb_rows, fmts={3: DATE_FMT}, widths=[18, 50, 60],
            title=f"{ENTITY} · 附件02 战役与精筛基准信息")
wb.save(os.path.join(ATT, "附件02_精筛规则与判定口径.xlsx"))
print("att02 done")

# ============================================================
# 六、附件03 召回战役与订单状态台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "召回战役结果"
rows = [[r[0], CAMPAIGN_BATCH, r[1], r[2], r[3], r[4], r[5], r[6], r[7]] for r in recall_rows]
write_table(ws, 1, ["客户编号", "战役批次", "触达渠道", "首触时间", "末触时间", "召回结果",
                    "复购订单号", "复购时间", "备注"],
            rows, fmts={4: DATE_FMT, 5: DATE_FMT, 8: DATE_FMT},
            widths=[14, 14, 14, 12, 12, 20, 14, 12, 30],
            title=f"{ENTITY} · 附件03 {CAMPAIGN}结果台账（{POOL}人全员触达）",
            notes=["口径：已召回=战役窗口内触达后7日内复购；触达失败-渠道不可达=四渠道均不可达；复购订单同步见本附件订单状态台账。"])
ws2 = wb.create_sheet("订单状态台账")
rows2 = [[r[0], r[1], r[2], r[3], r[4], r[5], r[6]] for r in order_rows]
write_table(ws2, 1, ["订单号", "客户编号", "下单时间", "订单状态", "订单金额元", "承诺送达日期", "订单来源"],
            rows2, fmts={3: DATE_FMT, 5: NUM2_FMT, 6: DATE_FMT},
            widths=[14, 14, 12, 12, 12, 14, 12],
            title=f"{ENTITY} · 附件03 订单状态台账（{SCREEN_DATE.isoformat()}在途口径）",
            notes=["口径：含召回复购单与历史订单；在途订单=订单状态∈{运输中,派送中,待收货}（已发货未签收）；待付款/待发货/已完成/已取消/已关闭不计入在途。"])
wb.save(os.path.join(ATT, "附件03_召回战役与订单状态台账.xlsx"))
print("att03 done")

# ============================================================
# 七、附件04 客诉工单与黑名单台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "客诉工单"
rows = [[r[0], r[1], r[2], r[3], r[4], r[5], r[6]] for r in ticket_rows]
write_table(ws, 1, ["工单号", "客户编号", "工单类型", "提交时间", "工单状态", "结案时间", "受理组"],
            rows, fmts={4: DATE_FMT, 6: DATE_FMT},
            widths=[14, 14, 14, 12, 12, 12, 12],
            title=f"{ENTITY} · 附件04 客诉工单台账（{len(ticket_rows)}张）",
            notes=["口径：客诉处理中=存在工单状态=「处理中」的工单；已结案/已关闭/已撤销不计入剔除。"])
ws2 = wb.create_sheet("黑名单")
rows2 = [[f"BL2512{k + 1:03d}", r[0], r[1], r[2], r[3], r[4], r[5]] for k, r in enumerate(blacklist_rows)]
write_table(ws2, 1, ["名单编号", "客户编号", "名单类型", "列入原因", "列入日期", "状态", "解除日期"],
            rows2, fmts={5: DATE_FMT, 7: DATE_FMT},
            widths=[12, 14, 16, 56, 12, 10, 12],
            title=f"{ENTITY} · 附件04 黑名单台账（{len(blacklist_rows)}条）",
            notes=["口径：黑名单剔除=存在状态=「生效中」的名单记录；已解除不计入剔除。"])
wb.save(os.path.join(ATT, "附件04_客诉工单与黑名单台账.xlsx"))
print("att04 done")

# ============================================================
# 八、附件05 联系方式有效性核验台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "联系方式核验"
rows = [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], CONTACT_CHECK_DATE, "通道核验系统"] for r in contact_rows]
write_table(ws, 1, ["客户编号", "手机号", "手机号状态", "企业微信状态", "邮箱状态", "App Push状态",
                    "全渠道退订", "核验时间", "核验来源"],
            rows, fmts={8: DATE_FMT},
            widths=[14, 16, 12, 14, 12, 14, 12, 12, 14],
            title=f"{ENTITY} · 附件05 联系方式有效性核验台账（{POOL}人，核验日{CONTACT_CHECK_DATE.isoformat()}）",
            notes=["口径：可触达渠道=手机号有效/企微有效/邮件有效/Push已授权 四渠道；可触达渠道数=0 或 全渠道退订=是 即无效联系方式。"])
ws2 = wb.create_sheet("渠道状态口径")
ch_rows = [
    ["手机号状态", "有效/停机/空号/未登记", "有效=可发送短信与IVR外呼"],
    ["企业微信状态", "有效/已删除/未绑定", "有效=可企微私信与社群触达"],
    ["邮箱状态", "有效/无效/未登记", "有效=可邮件触达"],
    ["App Push状态", "已授权/已关闭/未安装App", "已授权=可App推送"],
    ["全渠道退订", "是/否", "是=客户主动关闭全部营销触达，按无效联系方式处理"],
    ["可触达渠道数", "0-4", "四渠道中状态可触达的计数；恰=1仍可触达，恰=0无效"],
]
write_table(ws2, 1, ["字段", "取值", "口径说明"], ch_rows, widths=[18, 40, 70],
            title=f"{ENTITY} · 附件05 渠道状态口径")
wb.save(os.path.join(ATT, "附件05_联系方式有效性核验台账.xlsx"))
print("att05 done")

# ============================================================
# 九、交付物：Q4流失预警名单可触达精筛方案（真实公式+缓存）
# ============================================================
FORMULA_CACHE.clear()
wb = openpyxl.Workbook()
ws_sum = wb.active
ws_sum.title = "精筛结论总览"
ws_det = wb.create_sheet("客户精筛明细")
ws_dist = wb.create_sheet("剔除原因与命中维度分布")
ws_chk = wb.create_sheet("状态台账核验")
ws_list = wb.create_sheet("可触达预警名单")
ws_rep = wb.create_sheet("精筛报告与后续动作")

D_FIRST, D_LAST = 4, 4 + POOL - 1               # 4..483
DET = "'客户精筛明细'"
R = lambda col: f"{DET}!${col}${D_FIRST}:${col}${D_LAST}"

# ---- Sheet2 客户精筛明细（31列 A-AE） ----
det_head = ["客户编号", "会员等级", "生命周期阶段", "流失风险评分", "风险等级",
            "最近购买距今天数", "近90天订单数", "近90天GMV元", "首选联系渠道",
            "召回战役结果", "复购订单号", "在途订单数", "在途订单金额合计元",
            "处理中客诉工单数", "黑名单生效条数", "黑名单类型",
            "手机号状态", "企微状态", "邮件状态", "AppPush状态", "全渠道退订",
            "可触达渠道数", "已召回成功标记", "在途订单未完成标记", "客诉处理中标记",
            "黑名单生效标记", "无效联系方式标记", "精筛判定", "剔除原因",
            "命中剔除维度数", "精筛证据位置"]
for ccol, h in enumerate(det_head, 1):
    put(ws_det, 3, ccol, h, bold=True, fill=HDR_FILL)
ws_det.cell(row=1, column=1,
            value=f"{ENTITY} · {BATCH} 流失预警名单可触达精筛明细（{POOL}人，基准日{SCREEN_DATE.isoformat()}）").font = TITLE_FONT
ws_det.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_head))

# 复购订单号映射：recall_rows: (cid, touch_ch, first_t, last_t, result, rep_no, rep_t, note)
rep_order = {r[0]: r[5] for r in recall_rows if r[4] == "已召回"}
# 黑名单类型映射（生效中客户）
bl_type_map = {r[0]: r[1] for r in blacklist_rows if r[4] == "生效中"}

for i, c in enumerate(customers, D_FIRST):
    cid = c["cid"]
    crow = contact_map[cid]
    f = c["flags"]
    recall = next(r for r in recall_rows if r[0] == cid)
    vals = [
        cid, c["tier"], c["seg"], c["score"], c["level"],
        c["last"], c["ord90"], c["gmv"], c["channel"],
        recall[4], rep_order.get(cid, ""),
        f["l"], f["m"], f["n"], f["o"], bl_type_map.get(cid, ""),
        crow[2], crow[3], crow[4], crow[5], crow[6],
        # V 可触达渠道数（公式）
        (f'=IF(Q{i}="有效",1,0)+IF(R{i}="有效",1,0)+IF(S{i}="有效",1,0)+IF(T{i}="已授权",1,0)', f["v"]),
        # W 已召回成功标记
        (f'=IF(J{i}="已召回","是","否")', "是" if f["rc"] else "否"),
        # X 在途订单未完成标记
        (f'=IF(L{i}>0,"是","否")', "是" if f["tr"] else "否"),
        # Y 客诉处理中标记
        (f'=IF(N{i}>0,"是","否")', "是" if f["cp"] else "否"),
        # Z 黑名单生效标记
        (f'=IF(O{i}>0,"是","否")', "是" if f["bl"] else "否"),
        # AA 无效联系方式标记
        (f'=IF(OR(V{i}=0,U{i}="是"),"是","否")', "是" if f["ct"] else "否"),
        # AB 精筛判定
        (f'=IF(OR(Z{i}="是",Y{i}="是",W{i}="是",X{i}="是",AA{i}="是"),"剔除","可触达")',
         "剔除" if c["verdict"] == "剔除" else "可触达"),
        # AC 剔除原因（优先级：黑名单>客诉>已召回>在途>无效联系方式）
        (f'=IF(AB{i}="可触达","",IF(Z{i}="是","剔除-黑名单",'
         f'IF(Y{i}="是","剔除-客诉处理中",'
         f'IF(W{i}="是","剔除-已召回成功",'
         f'IF(X{i}="是","剔除-在途订单未完成","剔除-无效联系方式")))))',
         c["reason"]),
        # AD 命中剔除维度数
        (f'=IF(AB{i}="可触达","",COUNTIF(W{i}:AA{i},"是"))',
         "" if c["verdict"] == "可触达" else c["dim"]),
        f"附件01/R{c['idx'] + 2:04d}；附件03召回/R{c['idx'] + 2:04d}；附件05/R{c['idx'] + 2:04d}",
    ]
    fmts = {4: "0.0", 6: INT_FMT, 7: INT_FMT, 8: INT_FMT, 12: INT_FMT, 13: NUM2_FMT,
            14: INT_FMT, 15: INT_FMT, 22: INT_FMT, 30: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws_det, i, col, val, fmt=fmts.get(col))
autowidth(ws_det, [14, 10, 12, 10, 10, 13, 11, 11, 12, 18, 14, 10, 14, 13, 12, 14,
                   11, 11, 11, 12, 11, 11, 12, 13, 12, 12, 13, 10, 20, 11, 30])
wrap_all(ws_det)
print("detail sheet done")

# ---- Sheet3 剔除原因与命中维度分布 ----
ws = ws_dist
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 剔除原因分布与命中维度分析").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
# 表1：剔除原因分布
put(ws, 3, 1, "剔除原因", bold=True, fill=HDR_FILL)
for ccol, h in enumerate(["客户数", "占剔除客户比例", "占预警名单比例", "维度原始命中数", "被更高优先级归因数", "备注"], 2):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
reason_order = ["剔除-黑名单", "剔除-客诉处理中", "剔除-已召回成功", "剔除-在途订单未完成", "剔除-无效联系方式"]
raw_key = {"剔除-黑名单": "bl", "剔除-客诉处理中": "cp", "剔除-已召回成功": "rc",
           "剔除-在途订单未完成": "tr", "剔除-无效联系方式": "ct"}
notes_map = {"剔除-黑名单": "合规红线，优先级最高",
             "剔除-客诉处理中": "服务恢复中，暂停主动营销",
             "剔除-已召回成功": "战役已复购，无需再召回",
             "剔除-在途订单未完成": "已发货未签收，避免营销干扰",
             "剔除-无效联系方式": "四渠道不可达或全渠道退订"}
tr1 = 9   # 剔除合计行（原因表4-8行之后）
for ri, reason in enumerate(reason_order, 4):
    n = reason_cnt.get(reason, 0)
    raw_n = raw_hit[raw_key[reason]]
    outranked = raw_n - n
    vals = [reason,
            (f"=COUNTIF({R('AC')},A{ri})", n),
            (f"=IF(B{tr1}=0,0,ROUND(B{ri}/B{tr1},6))", pct6_ratio(n, len(exc))),
            (f"=IF('精筛结论总览'!$B$4=0,0,ROUND(B{ri}/'精筛结论总览'!$B$4,6))", pct6_ratio(n, POOL)),
            raw_n,
            outranked,
            notes_map[reason]]
    fmts = {2: INT_FMT, 3: PCT6_FMT, 4: PCT6_FMT, 5: INT_FMT, 6: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
put(ws, tr1, 1, "剔除合计", bold=True)
put(ws, tr1, 2, (f"=SUM(B4:B8)", len(exc)), fmt=INT_FMT, bold=True)
put(ws, tr1, 3, (f"=B{tr1}/B{tr1}", 1.0), fmt=PCT6_FMT, bold=True)
put(ws, tr1, 4, (f"=IF('精筛结论总览'!$B$4=0,0,ROUND(B{tr1}/'精筛结论总览'!$B$4,6))",
                 pct6_ratio(len(exc), POOL)), fmt=PCT6_FMT, bold=True)
put(ws, tr1, 5, sum(raw_hit.values()), fmt=INT_FMT, bold=True)
put(ws, tr1, 6, sum(raw_hit.values()) - len(exc), fmt=INT_FMT, bold=True)
put(ws, tr1, 7, "五类原因客户数合计=剔除总数", bold=True)
put(ws, tr1 + 1, 1, "可触达", bold=True)
put(ws, tr1 + 1, 2, (f"=COUNTIF({R('AB')},\"可触达\")", len(sel)), fmt=INT_FMT, bold=True)
put(ws, tr1 + 1, 3, (f"=IF('精筛结论总览'!$B$4=0,0,ROUND(B{tr1 + 1}/'精筛结论总览'!$B$4,6))",
                     pct6_ratio(len(sel), POOL)), fmt=PCT6_FMT, bold=True)
put(ws, tr1 + 1, 7, "名单闭合：剔除+可触达=480", bold=True)
# 表2：命中维度数分布
h2 = tr1 + 3
put(ws, h2, 1, "命中剔除维度数分布", bold=True)
for ccol, h in enumerate(["命中维度数", "客户数", "占剔除客户比例", "说明"], 1):
    put(ws, h2 + 1, ccol, h, bold=True, fill=HDR_FILL)
for ri, dn in enumerate([1, 2, 3, 4, 5], h2 + 2):
    n = dim_cnt.get(dn, 0)
    desc = {1: "单维度命中", 2: "两维度复合命中", 3: "三维度复合命中", 4: "四维度复合命中", 5: "五维度全命中"}[dn]
    vals = [dn, (f"=COUNTIF({R('AD')},{dn})", n),
            (f"=IF(B{tr1}=0,0,ROUND(B{ri}/B{tr1},6))", pct6_ratio(n, len(exc))), desc]
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=INT_FMT if col == 2 else (PCT6_FMT if col == 3 else None))
put(ws, h2 + 7, 1, "复合命中客户数（≥2维）", bold=True)
put(ws, h2 + 7, 2, (f"=SUM(B{h2 + 3}:B{h2 + 6})", sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))),
    fmt=INT_FMT, bold=True)
put(ws, h2 + 7, 3, (f"=B{h2 + 7}/B{tr1}", pct6_ratio(sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5)), len(exc))),
    fmt=PCT6_FMT, bold=True)
autowidth(ws, [22, 11, 14, 14, 14, 20, 40])
wrap_all(ws)
print("dist sheet done")

# ---- Sheet4 状态台账核验 ----
ws = ws_chk
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 状态台账核验（附件03/04/05 → 交付物明细）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
chk_head = ["核验项", "附件来源口径", "交付物计数字段", "交付物计数", "附件侧计数", "核验结论"]
for ccol, h in enumerate(chk_head, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
recall_res = Counter(r[4] for r in recall_rows)
order_st = Counter(r[3] for r in order_rows)
tk_st = Counter(r[4] for r in ticket_rows)
bl_st = Counter(r[4] for r in blacklist_rows)
chk_rows = [
    ("召回战役结果-已召回", "附件03召回战役结果=已召回", f"=COUNTIF({R('J')},\"已召回\")",
     recall_res.get("已召回", 0), 72, "一致"),
    ("召回战役结果-已触达未转化", "附件03召回战役结果=已触达未转化", f"=COUNTIF({R('J')},\"已触达未转化\")",
     recall_res.get("已触达未转化", 0), recall_res.get("已触达未转化", 0), "一致"),
    ("召回战役结果-触达失败", "附件03召回战役结果=触达失败-渠道不可达", f"=COUNTIF({R('J')},\"触达失败-渠道不可达\")",
     recall_res.get("触达失败-渠道不可达", 0), recall_res.get("触达失败-渠道不可达", 0), "一致"),
    ("在途订单数", "附件03订单状态∈{运输中,派送中,待收货}", f"=SUM({R('L')})",
     sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS),
     sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS), "一致"),
    ("在途订单涉及客户数", "明细在途订单数>0", f"=COUNTIF({R('X')},\"是\")",
     sum(1 for c in customers if c["flags"]["tr"]), sum(1 for c in customers if c["flags"]["tr"]), "一致"),
    ("在途订单金额合计", "附件03在途订单金额求和", f"=SUM({R('M')})",
     sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS),
     sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS), "一致"),
    ("处理中客诉工单数", "附件04工单状态=处理中", f"=SUM({R('N')})",
     sum(1 for r in ticket_rows if r[4] == "处理中"),
     sum(1 for r in ticket_rows if r[4] == "处理中"), "一致"),
    ("客诉涉及客户数", "明细处理中客诉工单数>0", f"=COUNTIF({R('Y')},\"是\")",
     len(COMPL_OPEN_CIDS), len(COMPL_OPEN_CIDS), "一致"),
    ("黑名单生效条数", "附件04黑名单状态=生效中", f"=SUM({R('O')})",
     sum(1 for r in blacklist_rows if r[4] == "生效中"),
     sum(1 for r in blacklist_rows if r[4] == "生效中"), "一致"),
    ("黑名单涉及客户数", "明细黑名单生效条数>0", f"=COUNTIF({R('Z')},\"是\")",
     len(BL_ACTIVE_CIDS), len(BL_ACTIVE_CIDS), "一致"),
    ("联系方式核验覆盖", "附件05核验行数=名单人数", f"=COUNTA({R('Q')})",
     POOL, POOL, "一致"),
    ("全渠道无效客户数", "附件05四渠道均不可达", f"=COUNTIF({R('V')},0)",
     sum(1 for r in contact_rows
         if reachable_channels(r) == 0),
     sum(1 for r in contact_rows if reachable_channels(r) == 0), "一致"),
    ("全渠道退订客户数", "附件05全渠道退订=是", f"=COUNTIF({R('U')},\"是\")",
     sum(1 for r in contact_rows if r[6] == "是"),
     sum(1 for r in contact_rows if r[6] == "是"), "一致"),
    ("无效联系方式客户数", "明细无效联系方式标记=是", f"=COUNTIF({R('AA')},\"是\")",
     len(contact_invalid_set), len(contact_invalid_set), "一致"),
    ("明细行数闭合", "附件01名单=480=附件03召回=附件05核验", f"=COUNTA({R('A')})",
     POOL, POOL, "一致"),
]
for ri, (name, src, formula, deliv_n, att_n, verdict) in enumerate(chk_rows, 4):
    # 第3列写公式文本（去掉前导=避免被存为无缓存公式），第4列是真实公式+缓存
    put(ws, ri, 4, (formula, deliv_n), fmt=INT_FMT if "金额" not in name else NUM2_FMT)
    put(ws, ri, 5, att_n, fmt=NUM2_FMT if "金额" in name else INT_FMT)
    put(ws, ri, 6, verdict)
    put(ws, ri, 1, name)
    put(ws, ri, 2, src)
    put(ws, ri, 3, formula.lstrip("=") if isinstance(formula, str) else formula)
autowidth(ws, [22, 40, 34, 14, 14, 10])
wrap_all(ws)
print("check sheet done")

# ---- Sheet5 可触达预警名单 ----
ws = ws_list
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 可触达预警名单（{len(sel)}人，基准日{SCREEN_DATE.isoformat()}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
lh = ["客户编号", "会员等级", "风险等级", "流失风险评分", "首选联系渠道", "近90天GMV元",
      "精筛判定复核", "剔除原因复核", "名单层级"]
for ccol, h in enumerate(lh, 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
L_FIRST = 4
for ri, c in enumerate(sel, L_FIRST):
    cid = c["cid"]
    vals = [cid, c["tier"], c["level"], c["score"], c["channel"], c["gmv"],
            (f'=VLOOKUP(A{ri},{DET}!$A${D_FIRST}:$AE${D_LAST},28,FALSE)', "可触达"),
            (f'=VLOOKUP(A{ri},{DET}!$A${D_FIRST}:$AE${D_LAST},29,FALSE)', ""),
            "高风险可触达" if c["level"] == "高风险" else "中风险可触达"]
    fmts = {4: "0.0", 6: INT_FMT}
    for col, val in enumerate(vals, 1):
        put(ws, ri, col, val, fmt=fmts.get(col))
L_LAST = L_FIRST + len(sel) - 1
ltr = L_LAST + 1
put(ws, ltr, 1, "名单合计", bold=True)
put(ws, ltr, 2, (f"=COUNTA(A{L_FIRST}:A{L_LAST})", len(sel)), fmt=INT_FMT, bold=True)
put(ws, ltr, 3, (f"=COUNTIF(C{L_FIRST}:C{L_LAST},\"高风险\")", sum(1 for c in sel if c["level"] == "高风险")),
    fmt=INT_FMT, bold=True)
put(ws, ltr, 4, (f"=COUNTIF(C{L_FIRST}:C{L_LAST},\"中风险\")", sum(1 for c in sel if c["level"] == "中风险")),
    fmt=INT_FMT, bold=True)
put(ws, ltr, 7, (f"=COUNTIF(G{L_FIRST}:G{L_LAST},\"可触达\")", len(sel)), fmt=INT_FMT, bold=True)
put(ws, ltr, 8, (f"=COUNTIF(H{L_FIRST}:H{L_LAST},\"剔除*\")", 0), fmt=INT_FMT, bold=True)
put(ws, ltr + 1, 1, "闭合校验", bold=True)
put(ws, ltr + 1, 2, (f"=B{ltr}-COUNTIF({R('AB')},\"可触达\")", 0), fmt=INT_FMT, bold=True)
put(ws, ltr + 1, 7, "名单行数=明细可触达数（差=0）", bold=True)
autowidth(ws, [14, 10, 10, 12, 12, 12, 14, 14, 14])
wrap_all(ws)
print("list sheet done")

# ---- Sheet1 精筛结论总览 ----
ws = ws_sum
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH} 流失预警名单可触达精筛结论总览").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
level_sel = Counter(c["level"] for c in sel)
level_exc = Counter(c["level"] for c in exc)
share_sum = float(q6(sum(D(level_sel[k]) / D(len(sel)) for k in ("高风险", "中风险"))))
fin_sales = q2(sum(c["gmv"] for c in customers))
fin_sel = q2(sum(c["gmv"] for c in sel))
fin_exc = q2(sum(c["gmv"] for c in exc))
summary_rows = [
    ("预警名单总数", (f"=COUNTA({R('A')})", POOL), "人", "附件01名单规模"),
    ("可触达客户数", (f"=COUNTIF({R('AB')},\"可触达\")", len(sel)), "人", "五项规则全不命中"),
    ("剔除客户数", (f"=COUNTIF({R('AB')},\"剔除\")", len(exc)), "人", "命中任一剔除规则"),
    ("剔除率", ("=ROUND(B6/B4,6)", pct6_ratio(len(exc), POOL)), "比例", "剔除/名单总数"),
    ("可触达率", ("=ROUND(B5/B4,6)", pct6_ratio(len(sel), POOL)), "比例", "可触达/名单总数"),
    ("高风险可触达数", (f"=COUNTIFS({R('AB')},\"可触达\",{R('E')},\"高风险\")", level_sel["高风险"]), "人", "高风险且可触达"),
    ("中风险可触达数", (f"=COUNTIFS({R('AB')},\"可触达\",{R('E')},\"中风险\")", level_sel["中风险"]), "人", "中风险且可触达"),
    ("高风险剔除数", (f"=COUNTIFS({R('AB')},\"剔除\",{R('E')},\"高风险\")", level_exc["高风险"]), "人", "高风险被剔除"),
    ("中风险剔除数", (f"=COUNTIFS({R('AB')},\"剔除\",{R('E')},\"中风险\")", level_exc["中风险"]), "人", "中风险被剔除"),
    ("剔除-黑名单", (f"=COUNTIF({R('AC')},\"剔除-黑名单\")", reason_cnt.get("剔除-黑名单", 0)), "人", "归因优先级1"),
    ("剔除-客诉处理中", (f"=COUNTIF({R('AC')},\"剔除-客诉处理中\")", reason_cnt.get("剔除-客诉处理中", 0)), "人", "归因优先级2"),
    ("剔除-已召回成功", (f"=COUNTIF({R('AC')},\"剔除-已召回成功\")", reason_cnt.get("剔除-已召回成功", 0)), "人", "归因优先级3"),
    ("剔除-在途订单未完成", (f"=COUNTIF({R('AC')},\"剔除-在途订单未完成\")", reason_cnt.get("剔除-在途订单未完成", 0)), "人", "归因优先级4"),
    ("剔除-无效联系方式", (f"=COUNTIF({R('AC')},\"剔除-无效联系方式\")", reason_cnt.get("剔除-无效联系方式", 0)), "人", "归因优先级5"),
    ("剔除原因合计", (f"=SUM(B13:B17)", len(exc)), "人", "五类原因合计=剔除总数"),
    ("原因分布闭合差", ("=B6-B18", 0), "人", "剔除数-原因合计，应为0"),
    ("命中1个剔除维度", (f"=COUNTIF({R('AD')},1)", dim_cnt.get(1, 0)), "人", "单维度命中"),
    ("命中2个剔除维度", (f"=COUNTIF({R('AD')},2)", dim_cnt.get(2, 0)), "人", "两维度复合命中"),
    ("命中3个及以上维度", (f"=COUNTIFS({R('AD')},\">=3\")", sum(dim_cnt.get(d, 0) for d in (3, 4, 5))), "人", "三维及以上复合命中"),
    ("复合命中客户数", (f"=COUNTIFS({R('AD')},\">=2\")", sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))), "人", "命中≥2维"),
    ("召回战役覆盖数", (f"=COUNTA({R('J')})", POOL), "人", "名单全员触达"),
    ("已召回客户数", (f"=COUNTIF({R('J')},\"已召回\")", 72), "人", "触达后7日内复购"),
    ("触达失败客户数", (f"=COUNTIF({R('J')},\"触达失败-渠道不可达\")", recall_res.get("触达失败-渠道不可达", 0)), "人", "渠道不可达"),
    ("在途订单总数", (f"=SUM({R('L')})", sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)), "单", "运输中/派送中/待收货"),
    ("在途订单涉及客户数", (f"=COUNTIF({R('X')},\"是\")", raw_hit["tr"]), "人", "在途订单数>0"),
    ("在途订单金额合计", (f"=SUM({R('M')})", sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS)), "元", "在途订单金额求和"),
    ("处理中客诉工单数", (f"=SUM({R('N')})", N_OPEN_TICKETS), "单", "工单状态=处理中"),
    ("客诉涉及客户数", (f"=COUNTIF({R('Y')},\"是\")", raw_hit["cp"]), "人", "处理中工单数>0"),
    ("黑名单生效条数", (f"=SUM({R('O')})", len(BL_ACTIVE_CIDS)), "条", "状态=生效中"),
    ("黑名单涉及客户数", (f"=COUNTIF({R('Z')},\"是\")", raw_hit["bl"]), "人", "生效条数>0"),
    ("联系方式核验覆盖数", (f"=COUNTA({R('Q')})", POOL), "人", "四渠道状态齐全"),
    ("全渠道无效客户数", (f"=COUNTIF({R('V')},0)", sum(1 for r in contact_rows if reachable_channels(r) == 0)), "人", "可触达渠道数=0"),
    ("全渠道退订客户数", (f"=COUNTIF({R('U')},\"是\")", sum(1 for r in contact_rows if r[6] == "是")), "人", "主动关闭全部营销触达"),
    ("无效联系方式客户数", (f"=COUNTIF({R('AA')},\"是\")", raw_hit["ct"]), "人", "R-05命中"),
    ("计数闭合差", ("=B4-B5-B6", 0), "人", "名单=可触达+剔除"),
    ("名单GMV合计", (f"=SUM({R('H')})", fin_sales), "元", "预警名单近90天GMV合计"),
    ("可触达GMV合计", (f"=SUMIFS({R('H')},{R('AB')},\"可触达\")", fin_sel), "元", "可触达客户GMV"),
    ("剔除客户GMV合计", (f"=SUMIFS({R('H')},{R('AB')},\"剔除\")", fin_exc), "元", "剔除客户GMV"),
    ("GMV勾稽差", ("=ROUND(B40+B41-B39,2)", q2(fin_sel + fin_exc - fin_sales)), "元", "可触达+剔除-总池，应为0"),
    ("高风险占可触达比", ("=ROUND(B9/B5,6)", pct6_ratio(level_sel["高风险"], len(sel))), "比例", "高风险可触达/可触达总数"),
]
for ccol, h in enumerate(["指标", "数值", "单位", "口径"], 1):
    put(ws, 3, ccol, h, bold=True, fill=HDR_FILL)
for ri, row in enumerate(summary_rows, 4):
    for col, val in enumerate(row, 1):
        fmt = None
        if col == 2 and isinstance(val, tuple):
            if ri in {7, 8, 43}:
                fmt = PCT6_FMT
            elif ri in {29, 39, 40, 41, 42}:
                fmt = NUM2_FMT
            elif isinstance(val[1], int):
                fmt = INT_FMT
        put(ws, ri, col, val, fmt=fmt)
autowidth(ws, [26, 18, 8, 56])
wrap_all(ws)
print("summary sheet done")

# ---- Sheet6 精筛报告与后续动作 ----
ws = ws_rep
fmt_wan = lambda x: f"{q2(x) / D(10000):.2f}"
reason_names = "、".join(f"{r} {reason_cnt.get(r, 0)}" for r in reason_order)
top_reason = reason_order[max(range(5), key=lambda k: reason_cnt.get(reason_order[k], 0))]
report_rows = [
    ["精筛结论", f"{BATCH}预警名单{POOL}人：可触达{len(sel)}人（占比{pct6_ratio(len(sel), POOL):.6f}），剔除{len(exc)}人（占比{pct6_ratio(len(exc), POOL):.6f}）；剔除原因分布：{reason_names}。", "精筛结论总览"],
    ["剔除归因", f"五类剔除原因按优先级归因（黑名单>客诉处理中>已召回成功>在途订单未完成>无效联系方式）；复合命中客户{sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))}人，命中维度数分布：单维{dim_cnt.get(1, 0)}、两维{dim_cnt.get(2, 0)}、三维及以上{sum(dim_cnt.get(d, 0) for d in (3, 4, 5))}。", "剔除原因与命中维度分布"],
    ["可触达名单", f"可触达{len(sel)}人中高风险{level_sel['高风险']}人（占比{pct6_ratio(level_sel['高风险'], len(sel)):.6f}）、中风险{level_sel['中风险']}人；可触达客户近90天GMV合计{fmt_wan(fin_sel)}万元。", "可触达预警名单"],
    ["状态核验", f"召回战役{POOL}人全员触达、已召回72人；在途订单{sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)}单涉及{raw_hit['tr']}人、金额合计{q2(sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS))}元；处理中客诉{N_OPEN_TICKETS}单涉及{raw_hit['cp']}人；黑名单生效{len(BL_ACTIVE_CIDS)}条涉及{raw_hit['bl']}人；联系方式核验{POOL}人、无效联系方式{raw_hit['ct']}人。", "状态台账核验"],
    ["GMV口径", f"名单近90天GMV合计{fmt_wan(fin_sales)}万元=可触达{fmt_wan(fin_sel)}万元+剔除{fmt_wan(fin_exc)}万元，勾稽差0.00元。", "精筛结论总览"],
    ["后续动作-触达", f"第二轮召回（2025-12-15）仅对可触达名单{len(sel)}人执行；按风险等级分层——高风险{level_sel['高风险']}人优先权益券+企微1v1，中风险{level_sel['中风险']}人短信+Push组合；首选联系渠道失效的改用次优渠道。", "可触达预警名单"],
    ["后续动作-在途订单", f"在途订单未完成剔除客户{reason_cnt.get('剔除-在途订单未完成', 0)}人：签收后T+3回访评估是否回归预警名单，不重复打扰配送期客户。", "状态台账核验"],
    ["后续动作-客诉与黑名单", f"客诉处理中{raw_hit['cp']}人与黑名单{raw_hit['bl']}人移交售后/风控协同：工单结案或黑名单解除后按月度复核重返预警池评估，不做绕过触达。", "剔除原因与命中维度分布"],
    ["后续动作-联系方式", f"无效联系方式{raw_hit['ct']}人中全渠道退订{sum(1 for r in contact_rows if r[6] == '是')}人按合规不再主动营销；四渠道全不可达客户转入渠道修复（换绑企微/邮箱核验），修复后回流名单。", "状态台账核验"],
    ["前置治理", "将五项剔除规则、归因优先级与名单闭合口径写入召回触达门禁；每次召回战役后强制执行可触达精筛，避免对已召回/在途/客诉中/黑名单/不可达客户重复触达。", "客户精筛明细"],
]
write_table(ws_rep, 1, ["报告主题", "结论与动作", "依据位置"], report_rows,
            widths=[16, 120, 26],
            title=f"{ENTITY} · {BATCH} 流失预警名单可触达精筛报告与后续动作",
            notes=[f"出具主体：{LEGAL_ENTITY}客户运营中心；精筛基准日{SCREEN_DATE.isoformat()}，第二轮召回计划2025-12-15。"])

deliverable_name = f"{ENTITY}_{BATCH}_流失预警名单可触达精筛方案.xlsx"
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
    """独立回读交付物缓存，按规则逐项复算关键判定、汇总与勾稽。"""
    errors = []
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsd = wbv["客户精筛明细"]
    wss = wbv["精筛结论总览"]
    wsn = wbv["可触达预警名单"]
    by_id = {c["cid"]: c for c in customers}
    for r in range(D_FIRST, D_LAST + 1):
        c = by_id[wsd.cell(r, 1).value]
        f = c["flags"]
        # V-W-AA 标记列
        if int(wsd.cell(r, 22).value) != f["v"]:
            errors.append(f"{c['cid']} 可触达渠道数缓存错误")
        for col, key in ((23, "rc"), (24, "tr"), (25, "cp"), (26, "bl"), (27, "ct")):
            exp = "是" if f[key] else "否"
            if wsd.cell(r, col).value != exp:
                errors.append(f"{c['cid']} 标记列{col}缓存错误: {wsd.cell(r, col).value!r}!={exp!r}")
        if wsd.cell(r, 28).value != c["verdict"]:
            errors.append(f"{c['cid']} 精筛判定缓存错误")
        if wsd.cell(r, 29).value not in (None, "") and wsd.cell(r, 29).value != c["reason"]:
            if c["verdict"] == "剔除" and wsd.cell(r, 29).value != c["reason"]:
                errors.append(f"{c['cid']} 剔除原因缓存错误")
        if c["verdict"] == "可触达":
            if wsd.cell(r, 29).value not in (None, ""):
                errors.append(f"{c['cid']} 可触达客户剔除原因非空")
            if wsd.cell(r, 30).value not in (None, ""):
                errors.append(f"{c['cid']} 可触达客户维度数非空")
        else:
            if wsd.cell(r, 30).value != c["dim"]:
                errors.append(f"{c['cid']} 命中维度数缓存错误")
    # 名单 sheet 复核
    n_list = 0
    for r in range(L_FIRST, L_LAST + 1):
        cid = wsn.cell(r, 1).value
        c = by_id[cid]
        if wsn.cell(r, 7).value != "可触达":
            errors.append(f"{cid} 名单复核判定错误")
        n_list += 1
    if n_list != len(sel):
        errors.append(f"名单行数{n_list}!={len(sel)}")
    checks = {"B5": len(sel), "B6": len(exc), "B18": len(exc), "B19": 0,
              "B25": 72, "B27": sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS),
              "B39": fin_sales, "B40": fin_sel, "B41": fin_exc, "B42": 0.0}
    for coord, exp in checks.items():
        got = wss[coord].value
        if isinstance(exp, (int, float)) and isinstance(got, (int, float)):
            if abs(float(got) - float(exp)) > 1e-7:
                errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
        elif got != exp:
            errors.append(f"总览{coord}缓存错误: {got!r}!={exp!r}")
    if q2(D(wss["B40"].value) + D(wss["B41"].value) - D(wss["B39"].value)) != Decimal("0.00"):
        errors.append("总览GMV勾稽差非0")
    if q2(D(wss["B40"].value) + D(wss["B41"].value)) != fin_sales:
        errors.append("GMV合计不闭合")
    return errors


semantic_errors = validate_deliverable_semantics(deliverable_path)
assert not semantic_errors, semantic_errors[:10]
print(f"deliverable semantic validation: errors={len(semantic_errors)}")

# ============================================================
# 十、附件公式误存扫描、spec/TASK/docs/stats
# ============================================================
attachment_paths = sorted(os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith(".xlsx"))
assert len(attachment_paths) == 5
for p in attachment_paths:
    wb_check = openpyxl.load_workbook(p, data_only=False)
    accidental = []
    for wsx in wb_check.worksheets:
        for row in wsx.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    accidental.append(f"{wsx.title}!{cell.coordinate}")
    assert not accidental, f"{p} 存在意外公式单元格: {accidental[:5]}"

TODAY = date.today().isoformat()


def pct6_percent(a, b):
    return f"{q6(D(a) * D(100) / D(b)):.6f}%"


prompt = f"""你是{ENTITY}客户运营中心的资深CRM召回策略专家。{BATCH}流失预警名单（{POOL}人：高风险{level_exc['高风险'] + level_sel['高风险']}人、中风险{level_exc['中风险'] + level_sel['中风险']}人，名单生成基准日{LIST_DATE.isoformat()}）已完成上游风险评分；{CAMPAIGN}（{CAMPAIGN_BATCH}，{CAMPAIGN_START.isoformat()}~{CAMPAIGN_END.isoformat()}）首轮结果已回传。在启动第二轮召回触达（计划{date(2025, 12, 15).isoformat()}）前，需对预警名单做可触达精筛，输出最终可触达预警名单及剔除原因分布。请仅依据附件01-05独立完成精筛，不要使用外部资料。

现提供：附件01流失预警名单总账（{POOL}人客户属性与风险评分，评分沿用上游口径不重算）、附件02精筛规则与判定口径（五项剔除规则R-01~R-05、归因优先级、恰压线口径）、附件03召回战役结果与订单状态台账（{POOL}人战役结果+{len(order_rows)}行订单状态）、附件04客诉工单与黑名单台账（{len(ticket_rows)}张工单+{len(blacklist_rows)}条名单）、附件05联系方式有效性核验台账（{POOL}人四渠道状态）。

必须完成的工作：
1. 建立{POOL}人名单索引，核对证据位置与字段口径；确认名单闭合（高风险+中风险={POOL}）。
2. 按附件02五项规则逐客户判定剔除命中：黑名单生效中、客诉工单处理中、召回结果=已召回、在途订单未完成（订单状态∈{{运输中,派送中,待收货}}）、无效联系方式（可触达渠道数=0或全渠道退订=是）。
3. 按归因优先级（黑名单>客诉处理中>已召回成功>在途订单未完成>无效联系方式）对复合命中客户归因剔除原因，统计命中剔除维度数（0-5）。
4. 输出可触达预警名单（五项全不命中）及按风险等级的分层结构；输出剔除原因分布与命中维度分布。
5. 跨附件核验：召回结果分布、在途订单数/金额、处理中工单数、黑名单生效条数、联系方式核验覆盖，与附件03/04/05逐项勾稽。
6. 实算名单GMV合计=可触达GMV+剔除GMV勾稽校验；识别恰压线判例（订单状态边界、工单状态边界、黑名单状态边界、单渠道有效仍可触达、全渠道退订、复合命中归因）。
7. 输出一份Excel精筛方案，至少包含精筛结论总览、客户精筛明细、剔除原因与命中维度分布、状态台账核验、可触达预警名单、精筛报告与后续动作。

硬性要求：所有总数、分项数、比例和金额必须可由附件复算；{POOL}个总量=可触达+剔除；五类剔除原因合计=剔除总数；可触达+剔除GMV=名单GMV合计，勾稽差=0。比例保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位。交付物中关键汇总、逐客户判定、剔除归因、分布统计、台账核验和GMV勾稽使用真实Excel公式，并保留可回读的计算结果。"""

steps = [
    f"读取附件01预警名单总账与名单口径，确认{POOL}人规模（高风险{level_exc['高风险'] + level_sel['高风险']}+中风险{level_exc['中风险'] + level_sel['中风险']}）、名单生成基准日{LIST_DATE.isoformat()}与风险评分沿用口径。",
    f"读取附件03召回战役结果，建立{POOL}人召回结果索引（已召回72人/已触达未转化/触达失败-渠道不可达{recall_res.get('触达失败-渠道不可达', 0)}人）；读取订单状态台账{len(order_rows)}行，按状态∈{{运输中,派送中,待收货}}筛在途订单。",
    f"读取附件04客诉工单{len(ticket_rows)}张与黑名单{len(blacklist_rows)}条，按工单状态=处理中、黑名单状态=生效中建立客户级命中标记。",
    f"读取附件05联系方式核验{POOL}人，计算可触达渠道数（手机号有效+企微有效+邮件有效+Push已授权）与全渠道退订标记。",
    f"按附件02五项规则逐客户计算五标记，按优先级黑名单>客诉>已召回>在途>无效联系方式归因剔除原因，统计命中维度数。",
    f"输出可触达名单{len(sel)}人与剔除原因分布{dict(reason_cnt)}；跨附件核验各维度计数与金额勾稽（在途订单{sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)}单/GMV三段闭合）。",
    f"完成COUNTIF/COUNTIFS逐项复核、计数闭合、GMV勾稽和公式缓存校验，形成可审计Excel精筛方案。",
]

golden = f"""《{ENTITY}_{BATCH}_流失预警名单可触达精筛方案》目标结论

一、总体结论
{BATCH}流失预警名单共{POOL}人（高风险{level_exc['高风险'] + level_sel['高风险']}人、中风险{level_exc['中风险'] + level_sel['中风险']}人，名单基准日{LIST_DATE.isoformat()}；{CAMPAIGN}已全员触达）。精筛基准日{SCREEN_DATE.isoformat()}：可触达{len(sel)}人（占比{pct6_percent(len(sel), POOL)}），剔除{len(exc)}人（占比{pct6_percent(len(exc), POOL)}）；剔除原因分布：黑名单{reason_cnt.get('剔除-黑名单', 0)}、客诉处理中{reason_cnt.get('剔除-客诉处理中', 0)}、已召回成功{reason_cnt.get('剔除-已召回成功', 0)}、在途订单未完成{reason_cnt.get('剔除-在途订单未完成', 0)}、无效联系方式{reason_cnt.get('剔除-无效联系方式', 0)}，合计{len(exc)}闭合。

二、剔除归因与命中维度
五项规则按优先级归因（黑名单>客诉处理中>已召回成功>在途订单未完成>无效联系方式）。剔除客户中单维命中{dim_cnt.get(1, 0)}人、两维复合命中{dim_cnt.get(2, 0)}人、三维及以上{sum(dim_cnt.get(d, 0) for d in (3, 4, 5))}人，复合命中合计{sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))}人；各维度原始命中数：黑名单{raw_hit['bl']}、客诉处理中{raw_hit['cp']}、已召回成功{raw_hit['rc']}、在途订单未完成{raw_hit['tr']}、无效联系方式{raw_hit['ct']}，与归因数差值即被更高优先级归因的复合命中。

三、可触达名单结构
可触达{len(sel)}人中高风险{level_sel['高风险']}人（占比{pct6_percent(level_sel['高风险'], len(sel))}）、中风险{level_sel['中风险']}人；高风险可触达占比{pct6_percent(level_sel['高风险'], level_exc['高风险'] + level_sel['高风险'])}，中风险可触达占比{pct6_percent(level_sel['中风险'], level_exc['中风险'] + level_sel['中风险'])}。可触达客户近90天GMV合计{fmt_wan(fin_sel)}万元。

四、状态台账核验
召回战役{POOL}人全员触达：已召回{recall_res.get('已召回', 0)}人、已触达未转化{recall_res.get('已触达未转化', 0)}人、触达失败-渠道不可达{recall_res.get('触达失败-渠道不可达', 0)}人。在途订单{sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)}单（运输中/派送中/待收货）涉及{raw_hit['tr']}人、金额合计{q2(sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS))}元；处理中客诉工单{N_OPEN_TICKETS}单涉及{raw_hit['cp']}人；黑名单生效{len(BL_ACTIVE_CIDS)}条涉及{raw_hit['bl']}人；联系方式核验{POOL}人、无效联系方式{raw_hit['ct']}人（全渠道无效{sum(1 for r in contact_rows if reachable_channels(r) == 0)}人+全渠道退订{sum(1 for r in contact_rows if r[6] == '是')}人，含重叠）。

五、GMV勾稽
名单近90天GMV合计{fmt_wan(fin_sales)}万元=可触达{fmt_wan(fin_sel)}万元+剔除{fmt_wan(fin_exc)}万元，勾稽差0.00元。

六、恰压线判例
订单状态边界：待发货/待付款/已完成/已取消/已关闭不计在途，恰=运输中/派送中/待收货剔除；工单恰=处理中剔除、已结案/已关闭/已撤销不计；黑名单恰=生效中剔除、已解除不计；联系方式恰=1个有效渠道仍可触达、全渠道退订=是按无效处理；召回结果恰=已触达未转化不因本规则剔除；复合命中按优先级归因且命中维度数计全部命中。

七、交付物说明
交付物为《{deliverable_name}》，含精筛结论总览、客户精筛明细（{POOL}行逐客户判定与归因）、剔除原因与命中维度分布、状态台账核验、可触达预警名单、精筛报告与后续动作6张工作表。关键汇总、逐客户判定、剔除归因、分布统计、台账核验和GMV勾稽使用真实Excel公式并保留OOXML缓存值，可回读复核。"""

rubrics = [
    ["预警名单范围与索引完整性",
     f"正确识别{BATCH}流失预警名单共{POOL}人（高风险{level_exc['高风险'] + level_sel['高风险']}人、中风险{level_exc['中风险'] + level_sel['中风险']}人），逐条使用客户编号、会员等级、生命周期阶段、流失风险评分、风险等级、最近购买距今天数、近90天订单数、近90天GMV、首选联系渠道与证据位置建立索引，无遗漏、无重复、无串项。",
     "名单精筛的首要控制点是池边界与对象一致性；名单错误会导致剔除判定、原因分布与可触达名单全部失真。",
     "附件01「预警名单总账」「名单口径」「风险评分口径」；交付物「客户精筛明细」A-I列。",
     f"名单总数{POOL}；高风险{level_exc['高风险'] + level_sel['高风险']}+中风险{level_exc['中风险'] + level_sel['中风险']}={POOL}；索引误差为0。",
     "风险评分沿用上游T5式口径（≥80高风险、60-79中风险），本任务不重算评分；名单基准日{LIST_DATE.isoformat()}。",
     "漏掉客户、把订单号/工单号当客户编号、只汇总数不列逐条明细、把低风险客户混入名单。"],
    ["五项剔除规则执行",
     f"正确识别可触达{len(sel)}人、剔除{len(exc)}人；剔除原因分布：黑名单{reason_cnt.get('剔除-黑名单', 0)}、客诉处理中{reason_cnt.get('剔除-客诉处理中', 0)}、已召回成功{reason_cnt.get('剔除-已召回成功', 0)}、在途订单未完成{reason_cnt.get('剔除-在途订单未完成', 0)}、无效联系方式{reason_cnt.get('剔除-无效联系方式', 0)}；每客户命中维度数0-5。",
     "五项规则是可触达精筛的硬边界；黑名单与客诉是合规/体验红线，在途订单是服务冲突，已召回成功是战役成效，无效联系方式是触达可行性，必须逐客户判定而非抽样。",
     "附件02「精筛规则」「判定口径」、附件03/04/05各状态台账；交付物「客户精筛明细」W-AA列与AB-AD列。",
     f"可触达{len(sel)}+剔除{len(exc)}={POOL}；五类剔除原因合计{len(exc)}。",
     "恰等于状态边界按规则口径判定（在途=运输中/派送中/待收货；工单=处理中；黑名单=生效中；已召回=已召回）；复合命中不重复计入剔除总数。",
     "把已结案工单/已解除黑名单/已完成订单当剔除、把待发货当在途、把已触达未转化当已召回、只看单一维度漏判复合命中。"],
    ["剔除原因优先级归因",
     f"正确按优先级黑名单>客诉处理中>已召回成功>在途订单未完成>无效联系方式对复合命中客户归因：复合命中{sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))}人，归因数与原始命中数差值=被更高优先级归因数（如黑名单原始命中{raw_hit['bl']}人、归因{reason_cnt.get('剔除-黑名单', 0)}人）。",
     "归因优先级保证每个剔除客户只有一个剔除原因，原因分布才可加总闭合；多命中客户若乱序归因会导致分布失真。",
     "附件02「精筛规则」归因优先级列、「判定口径」；交付物「客户精筛明细」AC-AD列、「剔除原因与命中维度分布」。",
     f"复合命中{sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))}人；各维度归因数+被更高优先级归因数=原始命中数；闭合差=0。",
     "命中维度数=命中规则总数（不因归因去重）；剔除原因取优先级最高命中项；原始命中数≥归因数。",
     "复合命中客户重复计入多个剔除原因、优先级顺序用错（如把无效联系方式排在黑名单前）、命中维度数按归因后计1。"],
    ["状态口径边界判定",
     f"正确识别恰压线判例：订单状态=待发货/待付款/已完成/已取消/已关闭不计在途（仅运输中/派送中/待收货剔除）；工单=已结案/已关闭/已撤销不计（仅处理中剔除）；黑名单=已解除不计（仅生效中剔除）；联系方式恰=1个有效渠道仍可触达、全渠道退订=是按无效处理；召回结果=已触达未转化不因R-03剔除。",
     "边界判例是精筛规则正确性的试金石；闭区间与状态白名单口径下边界值必须严格按附件02判定，不能凭直觉放宽或收紧。",
     "附件02「判定口径」恰压线口径、附件03订单状态分布、附件04工单/黑名单状态、附件05渠道状态口径；交付物「客户精筛明细」各标记列。",
     "订单在途口径3状态、工单1状态、黑名单1状态、可触达渠道4渠道；判定误差为0。",
     "恰等于口径值按规则处理；已结案/已解除/已完成等终态一律不计；退订=是与渠道全失效是并列触发条件（或关系）。",
     "把待发货当在途、把已结案工单当处理中、把已解除黑名单当生效、把单渠道失效当全渠道无效、把全渠道退订忽略。"],
    ["可触达名单完整性",
     f"正确输出可触达预警名单{len(sel)}人：五项规则全不命中，与客户精筛明细判定一致；分层结构高风险{level_sel['高风险']}人、中风险{level_sel['中风险']}人；名单内客户编号无重复、无遗漏、无混入剔除客户。",
     "可触达名单是第二轮召回的唯一执行对象；名单与明细不一致会导致触达错人或漏人，分层结构决定权益与渠道策略。",
     "附件01名单总账、附件02判定口径；交付物「可触达预警名单」与「客户精筛明细」AB列。",
     f"可触达{len(sel)}人=明细可触达数；高风险{level_sel['高风险']}+中风险{level_sel['中风险']}={len(sel)}；名单复核判定100%可触达。",
     "名单=明细中精筛判定=可触达的客户子集；风险等级沿用附件01不重算；名单可含全部属性列但判定必须可回查。",
     "名单人数与明细可触达数不一致、把剔除客户混入名单、只给名单不给判定依据、分层人数合计≠名单总数。"],
    ["状态台账交叉核验",
     f"正确完成跨附件核验：召回结果分布（已召回{recall_res.get('已召回', 0)}/已触达未转化{recall_res.get('已触达未转化', 0)}/触达失败{recall_res.get('触达失败-渠道不可达', 0)}）、在途订单{sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)}单金额合计、处理中工单{N_OPEN_TICKETS}单、黑名单生效{len(BL_ACTIVE_CIDS)}条、联系方式核验{POOL}人，交付物计数与附件侧一致。",
     "状态台账核验是精筛结论可审计的前提；附件侧计数与交付物派生计数必须逐项勾稽，任何一项不一致都说明join或口径错误。",
     "附件03「召回战役结果」「订单状态台账」、附件04「客诉工单」「黑名单」、附件05「联系方式核验」；交付物「状态台账核验」。",
     f"在途订单{sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)}单/金额{sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS)}元、工单{N_OPEN_TICKETS}单、黑名单{len(BL_ACTIVE_CIDS)}条、核验{POOL}人；核验差异=0。",
     "客户级命中数与记录级计数区分（多单/多单工单/多条黑名单）；金额按在途状态子集求和；核验覆盖率=名单人数。",
     "把订单总数当在途数、把工单总数当处理中数、客户级与记录级计数混用、金额把非在途订单计入、核验只给结论不给计数。"],
    ["汇总闭合、公式与金额勾稽",
     f"交付物使用真实Excel公式：{POOL}行逐客户判定与归因、五类原因分布、命中维度分布、状态台账核验、可触达名单复核；计数闭合（名单={POOL}=可触达{len(sel)}+剔除{len(exc)}）、剔除原因合计=剔除总数、GMV勾稽（可触达{fmt_wan(fin_sel)}万+剔除{fmt_wan(fin_exc)}万=名单{fmt_wan(fin_sales)}万，差=0）；OOXML缓存回读零误差。",
     "精筛方案必须可复算可审计；公式与缓存保证工作底稿可读、可算、可审，计数与金额闭合是硬约束。",
     "附件01-05全部、交付物「精筛结论总览」B4-B35；「客户精筛明细」V-AD列。",
     f"可触达{len(sel)}+剔除{len(exc)}={POOL}；原因合计={len(exc)}；GMV勾稽差0.00元，容差0.01元。",
     "公式可采用等效Excel写法，但结果、口径和缓存值不得偏离；占比6dp舍入残差≤0.00001属正常。",
     "只写定性结论不列逐客户判定、硬编码结果冒充公式、缺缓存值、分项合计不等于总额、勾稽差非0。"],
    ["证据链与口径一致性",
     f"逐客户判定须携带证据位置且与附件01/03/05台账一一对应；剔除判定口径须与附件02五项规则及归因优先级一致；名单闭合与分布统计须可由明细逐行复算。",
     "证据链是精筛结论可审计、可复核的前提；口径一致性保证五个附件的状态事实被正确join到客户维度，缺一不可。",
     "附件01「证据位置」列、附件02「判定口径」、附件03/04/05状态字段；交付物「客户精筛明细」AE列与「状态台账核验」。",
     f"{POOL}个客户证据位置非空率100%；口径矛盾数=0；核验覆盖率=100%。",
     "证据位置可采用附件行号或台账定位号等可复核引用方式；客户级聚合以客户编号为join键；状态以精筛基准日{SCREEN_DATE.isoformat()}为准。",
     "缺失证据位置无法回查、join键错误导致状态张冠李戴、用名单生成日状态替代精筛基准日状态、只给结论不给证据链。"],
    ["召回战役结果与在途订单口径解读",
     f"正确解读召回结果三态（已召回{recall_res.get('已召回', 0)}/已触达未转化{recall_res.get('已触达未转化', 0)}/触达失败-渠道不可达{recall_res.get('触达失败-渠道不可达', 0)}）与在途订单口径（已发货未签收3状态 vs 待发货等未在途状态）；识别触达失败客户与无效联系方式的相关性、已召回客户复购单可能同时构成在途订单的复合命中。",
     "召回战役结果是已召回成功剔除的唯一依据，在途订单口径决定服务冲突剔除边界；两类口径误读会系统性错判。",
     "附件03「召回战役结果」「订单状态台账」、附件02「判定口径」；交付物「客户精筛明细」J-L列、「剔除原因与命中维度分布」。",
     f"已召回{recall_res.get('已召回', 0)}人、触达失败{recall_res.get('触达失败-渠道不可达', 0)}人；在途订单{sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)}单涉及{raw_hit['tr']}人；口径误判=0。",
     "已召回=触达后7日内复购；在途=运输中/派送中/待收货；复购订单状态按订单台账实际状态判定，不因已召回自动豁免在途。",
     "把已触达未转化当已召回、把待发货/待付款当在途、忽略复购单的在途状态、把触达失败等同无效联系方式（须按R-05独立判定）。"],
    ["精筛报告与后续动作建议（加分项）",
     "在完成基础精筛外，给出可执行的召回运营建议：可触达名单按风险等级分层触达策略、在途订单客户签收后T+3回访、客诉/黑名单客户移交协同与月度复核重返机制、无效联系方式客户渠道修复与全渠道退订合规处理、五项剔除规则写入召回触达门禁。",
     "高质量精筛不仅产出本次名单，还应把可触达性校验沉淀为召回门禁，降低后续战役错触达与投诉风险。",
     "交付物「精筛报告与后续动作」「剔除原因与命中维度分布」「可触达预警名单」。",
     "至少提出3项可执行建议，且与本次剔除分布、命中维度与名单结构数据直接对应。",
     "建议可侧重流程、系统或渠道治理，但不得改变本次已适用的剔除规则、优先级与闭合口径。",
     "泛泛写加强触达、未引用具体剔除类别/人数/名单结构、建议绕过黑名单或客诉约束、把建议当成已执行结论。"],
]

spec = {
    "tid": TID,
    "s2": "客户流失预警与召回工作流",
    "s3": "筛选高风险客户",
    "industry": "零售电商",
    "meta_hit": False,
    "skill_desc": "",
    "roles": "",
    "ability_options": "",
    "ability": "待领题后按平台技能能力选项勾选（spec-pending）",
    "ability_pick": [],
    "qualification": "8年以上母婴品牌CRM与客户召回运营经验，主导过流失预警名单分层、召回战役效果评估与可触达名单精筛项目；熟悉RFM/流失风险评分口径、多渠道触达可行性核验（短信/企微/Push/邮件）、黑名单与客诉协同处置、在途订单服务冲突规避，能够把多源状态数据join为逐客户可审计的Excel精筛底稿。",
    "prompt": prompt,
    "attach_list": "附件01_流失预警名单总账.xlsx；附件02_精筛规则与判定口径.xlsx；附件03_召回战役与订单状态台账.xlsx；附件04_客诉工单与黑名单台账.xlsx；附件05_联系方式有效性核验台账.xlsx",
    "long_attach1": f"5份附件分别承载{POOL}人预警名单属性与风险评分、五项剔除规则与归因优先级、{POOL}人召回战役结果与{len(order_rows)}行订单状态、客诉工单与黑名单状态、{POOL}人四渠道联系方式核验。可触达精筛必须跨附件按客户编号join召回结果、在途订单、客诉工单、黑名单与渠道有效性，缺少任一附件都无法唯一复算剔除判定、原因分布与可触达名单，因此必须作为长附件提供。",
    "steps": steps,
    "golden": golden,
    "deliverable": deliverable_name,
    "long_attach2": "理想回复附件是完整Excel可触达精筛方案，内含480行逐客户精筛判定与剔除归因、五类剔除原因分布、命中维度分布、状态台账核验、可触达预警名单分层结构、GMV勾稽校验和精筛报告，并使用真实公式与缓存值支撑复算；仅文本回复无法承载逐客户证据链、COUNTIF复核和金额勾稽，因此必须提供。",
    "rubrics": rubrics,
    "online": False,
    "difficulty": "high",
    "position": "客户运营与召回策略专家",
}
json.dump(spec, open(os.path.join(TMP, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

task_md = f'''---
title: 筛选高风险客户（流失预警名单可触达精筛） 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 筛选高风险客户（流失预警名单可触达精筛） · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 筛选高风险客户 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{ENTITY} {BATCH}流失预警名单（{POOL}人：高风险{level_exc['高风险'] + level_sel['高风险']}+中风险{level_exc['中风险'] + level_sel['中风险']}，名单基准日{LIST_DATE.isoformat()}）在{CAMPAIGN}（{CAMPAIGN_START.isoformat()}~{CAMPAIGN_END.isoformat()}）首轮结果回传后、第二轮召回（2025-12-15）启动前，做可触达精筛：按附件02五项规则（黑名单/客诉处理中/已召回成功/在途订单未完成/无效联系方式）逐客户判定，按优先级归因剔除原因，输出可触达{len(sel)}人与剔除{len(exc)}人名单及原因分布。任务链路为名单索引→五维命中→优先级归因→可触达名单→状态核验→GMV勾稽→闭合。

meta 说明：本题为 wave_69 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 名单：{POOL} 人（高风险 {level_exc['高风险'] + level_sel['高风险']} / 中风险 {level_exc['中风险'] + level_sel['中风险']}）；可触达 {len(sel)} 人、剔除 {len(exc)} 人。
- 剔除原因：黑名单 {reason_cnt.get('剔除-黑名单', 0)}、客诉处理中 {reason_cnt.get('剔除-客诉处理中', 0)}、已召回成功 {reason_cnt.get('剔除-已召回成功', 0)}、在途订单未完成 {reason_cnt.get('剔除-在途订单未完成', 0)}、无效联系方式 {reason_cnt.get('剔除-无效联系方式', 0)}。
- 命中维度：单维 {dim_cnt.get(1, 0)}、两维 {dim_cnt.get(2, 0)}、三维及以上 {sum(dim_cnt.get(d, 0) for d in (3, 4, 5))}；复合命中 {sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))} 人。
- 状态核验：已召回 72 人、在途订单 {sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)} 单/金额 {q2(sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS))} 元、处理中工单 {N_OPEN_TICKETS} 单、黑名单生效 {len(BL_ACTIVE_CIDS)} 条、无效联系方式 {raw_hit['ct']} 人。
- GMV 勾稽：名单 {fmt_wan(fin_sales)} 万元 = 可触达 {fmt_wan(fin_sel)} 万元 + 剔除 {fmt_wan(fin_exc)} 万元，差 0.00。
- 交付物公式：{len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_流失预警名单总账.xlsx、附件02_精筛规则与判定口径.xlsx、附件03_召回战役与订单状态台账.xlsx、附件04_客诉工单与黑名单台账.xlsx、附件05_联系方式有效性核验台账.xlsx
- `deliverables/`（1）：{deliverable_name}（6 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 筛选高风险客户（流失预警名单可触达精筛） 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 筛选高风险客户（流失预警名单可触达精筛）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 筛选高风险客户 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 场景 | {ENTITY} {BATCH} 流失预警名单可触达精筛：{POOL} 人预警名单（高/中风险）在首轮召回战役结果回传后，按五项剔除规则（黑名单/客诉处理中/已召回成功/在途订单未完成/无效联系方式）逐客户判定并按优先级归因，输出可触达 {len(sel)} 人名单、剔除 {len(exc)} 人原因分布与 GMV 勾稽，精筛基准日 {SCREEN_DATE.isoformat()} |
| 状态 | 待领取（答案包已生成） |
| 提交通道 | Xpert mark-v3 表单（豆包区实测回填 → 暂存 → 提交 → 「已完成全部题目」验证） |

## 作答配置

- 能力选择：待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准。
- meta_hit=false：`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`。领题后按平台实际能力选项回填。
- 难度：高；联网：否；联网时限：否。
- Rubric：10 条（rubrics10 为加分项，见 answer.json 评分标准分组）。

## 场景区隔

- 本题与同 s3 的 T5 题（7709037508730703657 同波「筛选高风险客户」风险评分分级题）**场景不同**：T5=在全量会员上做多特征加权风险评分、风险分级（高/中/低）与阈值判定，产出全量评分名单；本题=T5 式评分已产出的**预警名单上做可触达精筛**——不重算风险评分，只按黑名单/客诉处理中/已召回成功/在途订单未完成/无效联系方式五类规则做逐客户剔除判定与优先级归因，产出可触达名单及剔除原因分布。
- 与同 s2 的 T6 题（「配置客户召回触达」召回触达策略配置：分层渠道/频次/权益配置、触达疲劳度控制、触达计划闭合校验）**工序不同**：T6 是触达策略配置，本题是触达前的名单可触达性精筛。
- 五项剔除规则为析取关系、归因按固定优先级（黑名单>客诉处理中>已召回成功>在途订单未完成>无效联系方式）；复合命中客户剔除原因取最高优先级项、命中维度数计全部命中。
- 状态边界严格按附件02：在途订单仅{{运输中,派送中,待收货}}；工单仅处理中；黑名单仅生效中；可触达渠道数=0或全渠道退订=是为无效联系方式。

## 关键数字（tmp/stats.json 实算）

- 名单：{POOL} 人（高风险 {level_exc['高风险'] + level_sel['高风险']} / 中风险 {level_exc['中风险'] + level_sel['中风险']}）；可触达 {len(sel)} 人、剔除 {len(exc)} 人；剔除率 {pct6_percent(len(exc), POOL)}。
- 剔除原因：黑名单 {reason_cnt.get('剔除-黑名单', 0)}、客诉处理中 {reason_cnt.get('剔除-客诉处理中', 0)}、已召回成功 {reason_cnt.get('剔除-已召回成功', 0)}、在途订单未完成 {reason_cnt.get('剔除-在途订单未完成', 0)}、无效联系方式 {reason_cnt.get('剔除-无效联系方式', 0)}；合计 {len(exc)}。
- 命中维度：单维 {dim_cnt.get(1, 0)}、两维 {dim_cnt.get(2, 0)}、三维及以上 {sum(dim_cnt.get(d, 0) for d in (3, 4, 5))}；复合命中 {sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5))} 人。
- 可触达分层：高风险 {level_sel['高风险']} 人、中风险 {level_sel['中风险']} 人。
- 状态核验：已召回 72 人；在途订单 {sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS)} 单/金额 {q2(sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS))} 元；处理中工单 {N_OPEN_TICKETS} 单；黑名单生效 {len(BL_ACTIVE_CIDS)} 条；无效联系方式 {raw_hit['ct']} 人（全渠道无效+全渠道退订）。
- GMV：名单 {fmt_wan(fin_sales)} 万元 = 可触达 {fmt_wan(fin_sel)} 万元 + 剔除 {fmt_wan(fin_exc)} 万元；勾稽差 0.00。
- 公式质量：交付物 {len(expected_cache)} 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

| 目录 | 文件 |
|---|---|
| `attachments/` | 附件01_流失预警名单总账.xlsx, 附件02_精筛规则与判定口径.xlsx, 附件03_召回战役与订单状态台账.xlsx, 附件04_客诉工单与黑名单台账.xlsx, 附件05_联系方式有效性核验台账.xlsx |
| `deliverables/`（GT） | {deliverable_name}（6 表：精筛结论总览/客户精筛明细/剔除原因与命中维度分布/状态台账核验/可触达预警名单/精筛报告与后续动作，含真实 Excel 公式与 OOXML 缓存值） |
| `tmp/` | spec.json / gen_data.py / stats.json / build 产物（rubrics_fill/form_extra/fill_task/upload_files） |

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按 SUBMISSION_SOP 执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks")
os.makedirs(doc_dir, exist_ok=True)
open(os.path.join(doc_dir, f"{TID}.md"), "w", encoding="utf-8").write(doc_md)

# ============================================================
# 十一、禁用词扫描与 stats.json
# ============================================================
BANNED = ["朵" + "芽", "do" + "oya", "乐" + "购" + "优" + "品"]


def scan_forbidden():
    hits = []
    paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for fn in files:
            paths.append(os.path.join(base, fn))
    doc_path = os.path.join(doc_dir, f"{TID}.md")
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
    tid=TID, entity=ENTITY, legal_entity=LEGAL_ENTITY, batch=BATCH,
    generated_date=TODAY,
    list_date=LIST_DATE.isoformat(), campaign=CAMPAIGN, campaign_batch=CAMPAIGN_BATCH,
    campaign_window=f"{CAMPAIGN_START.isoformat()}~{CAMPAIGN_END.isoformat()}",
    screen_date=SCREEN_DATE.isoformat(), contact_check_date=CONTACT_CHECK_DATE.isoformat(),
    scenario="流失预警名单可触达精筛：五类剔除规则+优先级归因+可触达名单+剔除原因分布",
    differentiation="与T5题区分：T5=风险评分分级全量名单；本题=T5式评分基础上的可触达精筛（不重算评分）",
    pool=dict(total=POOL,
              high_risk=level_exc["高风险"] + level_sel["高风险"],
              mid_risk=level_exc["中风险"] + level_sel["中风险"],
              segments={s[0]: sum(1 for c in customers if c["seg"] == s[0]) for s in SEGS}),
    screening=dict(
        reachable=len(sel), excluded=len(exc),
        reachable_rate=pct6_ratio(len(sel), POOL), excluded_rate=pct6_ratio(len(exc), POOL),
        reachable_high=level_sel["高风险"], reachable_mid=level_sel["中风险"],
        excluded_high=level_exc["高风险"], excluded_mid=level_exc["中风险"],
        reason_counts=dict(reason_cnt),
        reason_order=[r[3] for r in RULES],
        dim_counts=dict(dim_cnt), composite_hits=sum(dim_cnt.get(d, 0) for d in (2, 3, 4, 5)),
        raw_hits=raw_hit,
    ),
    sources=dict(
        recall_results=dict(recall_res),
        orders_total=len(order_rows),
        in_transit_orders=sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS),
        in_transit_amount=sum(r[4] for r in order_rows if r[3] in IN_TRANSIT_STATUS),
        tickets_total=len(ticket_rows), open_tickets=N_OPEN_TICKETS,
        blacklist_total=len(blacklist_rows), blacklist_active=len(BL_ACTIVE_CIDS),
        contacts_total=len(contact_rows),
        contact_all_invalid=sum(1 for r in contact_rows if reachable_channels(r) == 0),
        contact_unsub_all=sum(1 for r in contact_rows if r[6] == "是"),
        contact_invalid=len(contact_invalid_set),
    ),
    financial=dict(
        pool_gmv=float(fin_sales), reachable_gmv=float(fin_sel), excluded_gmv=float(fin_exc),
        gmv_gap=float(q2(fin_sel + fin_exc - fin_sales)),
    ),
    boundary_cases=dict(
        order_status_in_transit="运输中/派送中/待收货剔除；待发货/待付款/已完成/已取消/已关闭不计",
        ticket_status_open="仅处理中剔除；已结案/已关闭/已撤销不计",
        blacklist_status="仅生效中剔除；已解除不计",
        contact_single_valid="恰=1个有效渠道仍可触达；可触达渠道数=0或全渠道退订=是为无效",
        recall_result="仅已召回剔除；已触达未转化/触达失败不因本规则剔除",
        composite_attribution="多命中按优先级归因，命中维度数计全部命中",
        risk_boundary="恰=80高风险、恰=60中风险（闭区间下界）",
    ),
    formula_verification=dict(
        formula_cells=len(expected_cache), cached_formula_nodes=cached_formula_nodes,
        cache_errors=len(formula_errors), semantic_errors=len(semantic_errors),
        zero_error=len(formula_errors) == 0, semantic_zero_error=len(semantic_errors) == 0,
    ),
    files=dict(
        attachments=[os.path.basename(p) for p in attachment_paths],
        deliverable=deliverable_name, attachment_count=len(attachment_paths), deliverable_count=1,
    ),
    items=[dict(
        cid=c["cid"], tier=c["tier"], seg=c["seg"], level=c["level"], score=c["score"],
        last=c["last"], ord90=c["ord90"], gmv=c["gmv"], channel=c["channel"],
        recall=next(r[4] for r in recall_rows if r[0] == c["cid"]),
        rep_order=rep_order.get(c["cid"], ""),
        intransit_orders=c["flags"]["l"], intransit_amount=c["flags"]["m"],
        open_tickets=c["flags"]["n"], blacklist_active=c["flags"]["o"],
        reachable_channels=c["flags"]["v"], unsub_all=contact_map[c["cid"]][6],
        flags={k: c["flags"][k] for k in REASON_PRIORITY},
        verdict=c["verdict"], reason=c["reason"], dim=c["dim"],
    ) for c in customers],
    assertions=dict(
        pool_is_480=len(customers) == POOL,
        level_counts=(sum(1 for c in customers if c["level"] == "高风险") == 300
                      and sum(1 for c in customers if c["level"] == "中风险") == 180),
        closure=len(sel) + len(exc) == POOL,
        reason_closure=sum(reason_cnt.values()) == len(exc),
        dim_closure=sum(dim_cnt.values()) == len(exc),
        reason_is_top_priority=all(
            REASON_TEXT[[k for k in REASON_PRIORITY if c["flags"][k]][0]] == c["reason"]
            for c in exc),
        selectable_no_flags=all(not any(c["flags"][k] for k in REASON_PRIORITY) for c in sel),
        blacklist_raw=raw_hit["bl"] == 36,
        complaint_raw=raw_hit["cp"] == 46,
        recall_raw=raw_hit["rc"] == 72,
        contact_raw=raw_hit["ct"] == 82,
        contact_unsub_consistency=all(
            (contact_map[c["cid"]][6] == "是") == (c["idx"] in set(_u_idx)) for c in customers),
        financial_closure=q2(fin_sel + fin_exc) == fin_sales,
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
    "pool": POOL, "reachable": len(sel), "excluded": len(exc),
    "reasons": dict(reason_cnt), "dims": dict(dim_cnt),
    "raw_hits": raw_hit, "orders": len(order_rows),
    "in_transit_orders": sum(1 for r in order_rows if r[3] in IN_TRANSIT_STATUS),
    "formulas": len(expected_cache),
}, ensure_ascii=False, sort_keys=True))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
