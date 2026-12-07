#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037385124024106 舆情与危机沟通工作流 > 跟踪危机处置效果（P1，meta_hit=true）
场景：2026 Q1 棉朵BloomBaby 北美 Amazon US & TikTok Shop US 旗舰安全座椅（CS-200）
      卡扣误报退货危机处置后 14 天声量回落、情感修复、评分/转化率恢复与合作门店
      （LA-P01 / NY-P01 / SEA-P01）客诉复盘跟踪。
币种口径：USD 主核算，同步按固定汇率锚点 USD/CNY = 7.10 折算人民币对照。
时间口径：基线期 2026-02-01~02-10（10天）｜爆发与处置期 02-11~02-18（8天）｜
          处置后14天恢复期 02-19~03-04（14天，含前半程D1-D7 02-19~02-25 与后半程D8-D14 02-26~03-04）。
产出：attachments/ 5份xlsx + deliverables/ 北美安全座椅危机处置效果跟踪报告.xlsx（10-Sheet 真实公式驱动）+ tmp/stats.json
"""
import json
import os
import random
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, write_title

TID = "7709037385124024106"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-04"
REPORT_DATE = "2026-03-05"
FX_USD_CNY = Decimal("7.10")
RNG = random.Random(20260305)

# ============ 样式与精度工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
TOTAL_FILL = PatternFill("solid", fgColor="EAF1FB")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
FAIL_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN_BORDER = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def d4(val):
    return Decimal(str(val)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def f4(val):
    return float(d4(val))


def usd_to_cny(usd_val):
    return float((Decimal(str(usd_val)) * FX_USD_CNY).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def put_note(ws, row, text, ncol=10):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    return row + 1


def write_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                formula_cache=None, sheet_name=None):
    """写标准带框表头与数据行，支持 (formula_str, cached_val) 元组写 Excel 公式并登记缓存值"""
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[start_row].height = 28

    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                f_str, c_val = val
                cell = ws.cell(row=r, column=c_idx, value=f_str)
                if formula_cache is not None and sheet_name is not None:
                    formula_cache[(sheet_name, f"{get_column_letter(c_idx)}{r}")] = c_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if is_last:
                cell.font = Font(bold=True, size=10, color="1F4E78")
                cell.fill = TOTAL_FILL
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
            cell.alignment = Alignment(
                wrap_text=True,
                vertical="center",
                horizontal="right" if (fmts and c_idx in fmts) else "left",
            )
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + len(rows)


def save_workbook_with_cache(wb, path, formula_cache):
    """注入 OOXML <v> 缓存值，确保 openpyxl data_only=True/False 双模式可读"""
    wb.save(path)
    if not formula_cache:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)

    with zipfile.ZipFile(path, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt

    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        name = s_el.attrib["name"]
        rid = s_el.attrib[f"{{{R_NS}}}id"]
        sheet_to_xml[name] = rid_to_target[rid]

    by_xml = defaultdict(dict)
    for (sname, coord), cval in formula_cache.items():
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
        for name, content in files.items():
            zout.writestr(name, content)


# ============ 1. 期间定义与全局维度 ============
START_DATE = date(2026, 2, 1)
DATES = [(START_DATE + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(32)]


def get_period(ds):
    if ds <= "2026-02-10":
        return "基线期"
    if ds <= "2026-02-18":
        return "爆发处置期"
    return "恢复14天"


def get_subperiod(ds):
    if ds <= "2026-02-10":
        return "基线期"
    if ds <= "2026-02-18":
        return "爆发处置期"
    if ds <= "2026-02-25":
        return "恢复D1-D7"
    return "恢复D8-D14"


PERIOD_DAYS = {"基线期": 10, "爆发处置期": 8, "恢复14天": 14, "恢复D1-D7": 7, "恢复D8-D14": 7}

SOURCES = [
    "Amazon US 评论与问答区",
    "TikTok Shop US 短视频与评论区",
    "Reddit 母婴社区",
    "Trustpilot 与北美社媒综合",
]

PLATFORMS = ["Amazon US", "TikTok Shop US"]

SKUS = [
    ("CS-200", "提篮式安全座椅", "危机主品", 58.00, 139.00, 9.00, 16.50, 3.20, "出厂安全标准FMVSS213"),
    ("BB-1000", "轻便婴儿车", "对照组", 86.00, 199.00, 14.00, 22.00, 0.00, "同出行品类对照"),
    ("MB-300", "新生儿提篮", "对照组", 45.00, 119.00, 7.00, 13.50, 0.00, "同安全出行系列对照"),
]
SKU_MAP = {
    s[0]: {
        "sku": s[0], "name": s[1], "role": s[2], "cogs": s[3], "msrp": s[4],
        "headhaul": s[5], "rev_ship": s[6], "cap_cost": s[7], "note": s[8]
    }
    for s in SKUS
}

STORES = [
    ("LA-P01", "洛杉矶母婴体验合作店", "美西-洛杉矶", 3, "2026-02-14", 68, "美西核心旗舰合作店，TikTok同城触达率高，技师响应最快"),
    ("NY-P01", "纽约曼哈顿母婴精品合作店", "美东-纽约", 2, "2026-02-14", 54, "高客单精品渠道，Amazon高分买家集中，退换诉求偏刚性"),
    ("SEA-P01", "西雅图北区母婴精选合作店", "美西北-西雅图", 1, "2026-02-17", 40, "仅1名专职技师且检核台晚3天落地，导致部分工单积压超48h"),
]
STORE_MAP = {
    st[0]: {
        "store_id": st[0], "store_name": st[1], "region": st[2], "tech_cnt": st[3],
        "booth_date": st[4], "base_month_sales": st[5], "desc": st[6]
    }
    for st in STORES
}

TIMELINE = [
    ("T-01", "2026-02-11", "信号爆发", "TikTok Shop US + Reddit", "危机管理专员",
     "TikTok母婴达人发布视频误称CS-200五点卡扣“单手按压卡滞”；Reddit搬运后单日声量冲破300条，预防性退货抬头"),
    ("T-02", "2026-02-12", "在库抽检与送检", "美西/美东FBA及合作门店", "供应链质检主管",
     "抽检在库批次CS200-2601A/B共120台并加急送交第三方FMVSS 213实验室复测解锁力与防误开双按结构"),
    ("T-03", "2026-02-13", "官方声明与报告公示", "Amazon US / TikTok Shop US / Reddit", "品牌公关经理",
     "发布双平台官方澄清声明与实验室全项合格报告：卡扣需“先下压防误开锁舌再前推”设计，系说明不够直观引发误报"),
    ("T-04", "2026-02-14", "3秒解锁视频与门店检核台上线", "TikTok Shop US / Amazon A+ / LA-P01 / NY-P01", "内容运营与零售经理",
     "上线3秒单手解锁演示视频、更新Amazon US A+首页首图提示；LA-P01与NY-P01同步启用现场卡扣实操检核台"),
    ("T-05", "2026-02-16", "专项安抚与延保上线", "Amazon US / TikTok Shop US", "客服运营经理",
     "向疑虑已购客群推出“免费寄送防滑按压辅助帽+无忧退换延保30天+$15善意体验券”引导自操保留方案"),
    ("T-06", "2026-02-17", "SEA-P01 门店检核台补齐上线", "SEA-P01 西雅图合作店", "海外零售支持专员",
     "因门店仅1名技师调班滞后，SEA-P01晚于LA/NY店3天完成培训并启用现场检核台"),
    ("T-07", "2026-02-18", "集中处置闭环节点", "全渠道与北美3门店", "危机管理组",
     "完成首批集中高风险客诉回访与达人澄清置顶；自2026-02-19起正式进入处置后14天恢复跟踪期（D1-D14）"),
    ("T-08", "2026-02-22", "恢复期D4阶段排查", "Amazon US 评论区", "舆情监测分析师",
     "发现Amazon US仍存在前期在途订单收货后留评导致的差评滞后释放，TikTok Shop US已率先回稳"),
    ("T-09", "2026-02-27", "恢复期D9社区长尾扰动", "Reddit 母婴社区", "品牌公关专员",
     "Reddit出现单日长尾旧帖追问导致当日社区声量短暂抬升至35条；品牌官方账号当日贴出实测动图次日即平息"),
    ("T-10", "2026-03-04", "14天恢复期跟踪截点", "全渠道 + 3合作门店", "危机管理专员",
     "完成14天完整数据截数与K-01~K-06恢复标准评估，出具分级解禁与SEA-P01专项补课建议"),
]


# ============ 2. 生成 附件01 舆情声量与情感监测日报（128行） ============
def gen_sentiment_rows():
    rows = []
    # (tot_base, pos_r, neg_r) per source per subperiod
    # 目标：基线日均~48(负面~10%, NSR~+48%); 爆发日均~312(负面~49%, NSR~-24%);
    # 恢复D1-D7日均~122(负面~17.5%, NSR~+33%); 恢复D8-D14日均~65(负面~11.2%, NSR~+46%)
    # 合并恢复14天日均~93.5 -> 回落率 ~70% (>=60% K-01达标); 负面~15.3% (<=16% K-02达标)
    PROFILE = {
        "Amazon US 评论与问答区": {
            "基线期": (15, 0.56, 0.11),
            "爆发处置期": (96, 0.18, 0.50),
            "恢复D1-D7": (46, 0.50, 0.21),
            "恢复D8-D14": (23, 0.56, 0.13),
        },
        "TikTok Shop US 短视频与评论区": {
            "基线期": (18, 0.62, 0.08),
            "爆发处置期": (124, 0.28, 0.45),
            "恢复D1-D7": (40, 0.63, 0.11),
            "恢复D8-D14": (22, 0.67, 0.07),
        },
        "Reddit 母婴社区": {
            "基线期": (8, 0.50, 0.13),
            "爆发处置期": (58, 0.17, 0.56),
            "恢复D1-D7": (22, 0.48, 0.22),
            "恢复D8-D14": (12, 0.53, 0.15),
        },
        "Trustpilot 与北美社媒综合": {
            "基线期": (7, 0.60, 0.09),
            "爆发处置期": (34, 0.24, 0.47),
            "恢复D1-D7": (14, 0.56, 0.15),
            "恢复D8-D14": (8, 0.61, 0.10),
        },
    }

    for d_idx, ds in enumerate(DATES):
        per = get_period(ds)
        sub = get_subperiod(ds)
        for src in SOURCES:
            mean_tot, pos_r, neg_r = PROFILE[src][sub]
            # 构造现实日波动：爆发头3天脉冲峰值，恢复期逐日递减，02-27 Reddit长尾小波峰
            mult = 1.0
            if sub == "爆发处置期":
                # 02-11~02-18 (d_idx 10..17)
                day_in_outbreak = d_idx - 10
                mult = [1.22, 1.38, 1.28, 1.05, 0.92, 0.80, 0.72, 0.63][day_in_outbreak]
            elif sub == "恢复D1-D7":
                # 02-19~02-25 (d_idx 18..24)
                day_in_r1 = d_idx - 18
                mult = [1.24, 1.15, 1.08, 1.00, 0.92, 0.85, 0.76][day_in_r1]
            elif sub == "恢复D8-D14":
                # 02-26~03-04 (d_idx 25..31)
                day_in_r2 = d_idx - 25
                mult = [1.08, 1.02, 0.98, 0.95, 0.93, 0.91, 0.88][day_in_r2]
                if ds == "2026-02-27" and src == "Reddit 母婴社区":
                    mult = 2.90  # 社区长尾追问单日波峰，次日回落
                    neg_r = 0.24
                    pos_r = 0.38
            else:
                mult = RNG.uniform(0.86, 1.15)

            tot = max(3, int(round(mean_tot * mult + RNG.randint(-2, 2))))
            if sub == "爆发处置期" and ds in ("2026-02-12", "2026-02-13"):
                neg_r_eff = min(0.65, neg_r + 0.05)
                pos_r_eff = max(0.12, pos_r - 0.04)
            elif sub == "恢复D1-D7":
                # 恢复前半程负面逐日温和收敛
                day_in_r1 = d_idx - 18
                neg_r_eff = max(0.08, neg_r + (3 - day_in_r1) * 0.015)
                pos_r_eff = min(0.65, pos_r - (3 - day_in_r1) * 0.015)
            else:
                neg_r_eff = neg_r
                pos_r_eff = pos_r

            pos = max(0, min(tot, int(round(tot * pos_r_eff + RNG.uniform(-0.6, 0.6)))))
            neg = max(0, min(tot - pos, int(round(tot * neg_r_eff + RNG.uniform(-0.6, 0.6)))))
            neu = tot - pos - neg
            eng = tot * RNG.randint(18, 42) if sub != "爆发处置期" else tot * RNG.randint(55, 110)
            hot_flag = "是-峰值预警" if (sub == "爆发处置期" and tot >= 110) or (ds == "2026-02-27" and src == "Reddit 母婴社区") else "否"
            remark = ""
            if ds == "2026-02-12" and src == "TikTok Shop US 短视频与评论区":
                remark = "误报短视频扩散峰值日"
            elif ds == "2026-02-14" and src == "TikTok Shop US 短视频与评论区":
                remark = "3秒解锁示范视频置顶上线"
            elif ds == "2026-02-27" and src == "Reddit 母婴社区":
                remark = "次生旧帖长尾追问小幅抬升，官方次日澄清平息"
            rows.append({
                "date": ds, "source": src, "sku": "CS-200",
                "total": tot, "pos": pos, "neu": neu, "neg": neg,
                "engagement": eng, "hot_flag": hot_flag, "remark": remark,
                "period": per, "subperiod": sub,
            })
    return rows


# ============ 3. 生成 附件02 双平台日度经营表现（192行）与退货流水 ============
def gen_platform_daily():
    rows = []
    # (uv, cvr, deliv_ratio, rev_rate, target_rating, low_star_prob)
    PLAT_CFG = {
        ("CS-200", "Amazon US"): {
            "基线期": (1450, 0.056, 0.94, 0.068, 4.62, 0.045),
            "爆发处置期": (2100, 0.029, 0.88, 0.088, 3.25, 0.390),
            "恢复D1-D7": (1620, 0.047, 0.92, 0.075, 3.72, 0.250),  # Amazon 评分与差评明显滞后
            "恢复D8-D14": (1520, 0.053, 0.94, 0.068, 4.24, 0.110),
        },
        ("CS-200", "TikTok Shop US"): {
            "基线期": (1280, 0.061, 0.95, 0.072, 4.65, 0.045),
            "爆发处置期": (2550, 0.035, 0.89, 0.092, 3.55, 0.300),
            "恢复D1-D7": (1580, 0.057, 0.93, 0.076, 4.32, 0.095),
            "恢复D8-D14": (1480, 0.063, 0.95, 0.072, 4.64, 0.045),  # TikTok 率先恢复
        },
        ("BB-1000", "Amazon US"): {
            "基线期": (980, 0.045, 0.95, 0.075, 4.55, 0.055),
            "爆发处置期": (970, 0.044, 0.95, 0.075, 4.52, 0.058),
            "恢复D1-D7": (990, 0.045, 0.95, 0.075, 4.54, 0.055),
            "恢复D8-D14": (1010, 0.046, 0.95, 0.075, 4.56, 0.052),
        },
        ("BB-1000", "TikTok Shop US"): {
            "基线期": (760, 0.048, 0.94, 0.080, 4.58, 0.050),
            "爆发处置期": (750, 0.047, 0.94, 0.080, 4.55, 0.055),
            "恢复D1-D7": (770, 0.048, 0.94, 0.080, 4.57, 0.052),
            "恢复D8-D14": (785, 0.049, 0.95, 0.080, 4.59, 0.048),
        },
        ("MB-300", "Amazon US"): {
            "基线期": (820, 0.051, 0.95, 0.080, 4.50, 0.060),
            "爆发处置期": (815, 0.049, 0.95, 0.080, 4.48, 0.062),
            "恢复D1-D7": (830, 0.050, 0.95, 0.080, 4.49, 0.060),
            "恢复D8-D14": (840, 0.051, 0.95, 0.080, 4.52, 0.058),
        },
        ("MB-300", "TikTok Shop US"): {
            "基线期": (640, 0.053, 0.94, 0.085, 4.54, 0.055),
            "爆发处置期": (635, 0.052, 0.94, 0.085, 4.52, 0.058),
            "恢复D1-D7": (650, 0.053, 0.94, 0.085, 4.53, 0.055),
            "恢复D8-D14": (660, 0.054, 0.95, 0.085, 4.56, 0.052),
        },
    }

    # 先生成每天 UV/订单/妥投/新增评论数，再按 (sku, plat, subperiod) 分桶分层分配真实整数星级以消除小样本毛刺
    raw_days = []
    bucket_revs = defaultdict(list)
    for ds in DATES:
        per = get_period(ds)
        sub = get_subperiod(ds)
        for plat in PLATFORMS:
            for sku, sname, srole, _, msrp, *_ in SKUS:
                uv_m, cvr_m, deliv_r, rev_r, rating_m, low_p = PLAT_CFG[(sku, plat)][sub]
                uv = int(round(uv_m * RNG.uniform(0.92, 1.08)))
                orders = max(5, int(round(uv * cvr_m * RNG.uniform(0.93, 1.07))))
                delivered = max(5, int(round(orders * deliv_r)))
                gmv = f2(orders * msrp)
                new_revs = max(2, int(round(delivered * rev_r * RNG.uniform(0.88, 1.12))))
                rec = {
                    "date": ds, "platform": plat, "sku": sku, "sku_name": sname, "role": srole,
                    "uv": uv, "orders": orders, "delivered": delivered, "gmv_usd": gmv,
                    "new_revs": new_revs, "low_star_cnt": 0, "star_sum": 0,
                    "period": per, "subperiod": sub,
                }
                idx = len(raw_days)
                raw_days.append(rec)
                bucket_revs[(sku, plat, sub)].append(idx)

    for (sku, plat, sub), idxs in bucket_revs.items():
        _, _, _, _, rating_m, low_p = PLAT_CFG[(sku, plat)][sub]
        tot_revs = sum(raw_days[i]["new_revs"] for i in idxs)
        n_low = max(1, int(round(tot_revs * low_p)))
        # 构造目标整数星级列表，平均分严密贴合 rating_m
        stars_pool = []
        for k in range(n_low):
            stars_pool.append(1 if (k % 2 == 0 and rating_m < 4.0) or (k % 3 == 0 and rating_m >= 4.0) else 2)
        rem = tot_revs - n_low
        # 求解剩余 rem 条星级均值以达成整体 sum ≈ rating_m * tot_revs
        target_sum = int(round(rating_m * tot_revs))
        rem_sum = target_sum - sum(stars_pool)
        # 在 [3, 5] 范围内分配剩余评分
        base_s = max(3, min(5, rem_sum // rem)) if rem else 5
        rem_vals = [base_s] * rem
        diff = rem_sum - sum(rem_vals)
        step = 1 if diff > 0 else -1
        pos_i = 0
        while diff != 0 and pos_i < rem * 3:
            j = pos_i % rem
            if 3 <= rem_vals[j] + step <= 5:
                rem_vals[j] += step
                diff -= step
            pos_i += 1
        stars_pool.extend(rem_vals)
        RNG.shuffle(stars_pool)

        cursor = 0
        for idx in idxs:
            cnt = raw_days[idx]["new_revs"]
            sl = stars_pool[cursor:cursor + cnt]
            cursor += cnt
            raw_days[idx]["low_star_cnt"] = sum(1 for x in sl if x <= 2)
            raw_days[idx]["star_sum"] = sum(sl)
        rows = raw_days
    return rows


def gen_return_rows(plat_daily):
    """根据平台妥投订单数确定性生成逐单退货与安抚保留流水"""
    rows = []
    # 计算每个 (subperiod, platform, sku) 妥投总数，按真实目标退货率生成有效退货 + 保留订单 + 剔除重复单
    deliv_bucket = defaultdict(int)
    for r in plat_daily:
        deliv_bucket[(r["subperiod"], r["platform"], r["sku"])] += r["delivered"]

    # 目标有效退货率 & 引导自操保留率 & 卡扣误报占退货比
    # CS-200 基线退货率 ~4.2% (Amz 4.1% / TT 4.3%); 爆发 ~16.5%; 恢复14天 ~9.3% (> 基线4.2%+3.0%=7.2% -> K-05未达标!)
    # 恢复D1-D7 ~11.8%, 恢复D8-D14 ~6.7%; 对照组维持 ~3.8%~4.4%
    SPEC = {
        ("CS-200", "Amazon US"): {
            "基线期": (0.041, 0.000, 0.05, 1),
            "爆发处置期": (0.172, 0.036, 0.76, 2),
            "恢复D1-D7": (0.128, 0.048, 0.62, 2),
            "恢复D8-D14": (0.072, 0.034, 0.45, 1),
        },
        ("CS-200", "TikTok Shop US"): {
            "基线期": (0.043, 0.000, 0.06, 0),
            "爆发处置期": (0.158, 0.046, 0.78, 1),
            "恢复D1-D7": (0.102, 0.054, 0.56, 1),
            "恢复D8-D14": (0.056, 0.030, 0.35, 0),
        },
        ("BB-1000", "Amazon US"): {
            "基线期": (0.038, 0.0, 0.0, 0), "爆发处置期": (0.039, 0.0, 0.0, 0),
            "恢复D1-D7": (0.040, 0.0, 0.0, 0), "恢复D8-D14": (0.039, 0.0, 0.0, 0),
        },
        ("BB-1000", "TikTok Shop US"): {
            "基线期": (0.042, 0.0, 0.0, 0), "爆发处置期": (0.041, 0.0, 0.0, 0),
            "恢复D1-D7": (0.043, 0.0, 0.0, 0), "恢复D8-D14": (0.041, 0.0, 0.0, 0),
        },
        ("MB-300", "Amazon US"): {
            "基线期": (0.040, 0.0, 0.0, 0), "爆发处置期": (0.041, 0.0, 0.0, 0),
            "恢复D1-D7": (0.042, 0.0, 0.0, 0), "恢复D8-D14": (0.040, 0.0, 0.0, 0),
        },
        ("MB-300", "TikTok Shop US"): {
            "基线期": (0.043, 0.0, 0.0, 0), "爆发处置期": (0.042, 0.0, 0.0, 0),
            "恢复D1-D7": (0.044, 0.0, 0.0, 0), "恢复D8-D14": (0.042, 0.0, 0.0, 0),
        },
    }

    SUB_DATES = {
        "基线期": DATES[0:10],
        "爆发处置期": DATES[10:18],
        "恢复D1-D7": DATES[18:25],
        "恢复D8-D14": DATES[25:32],
    }

    seq = 1
    for sub in ("基线期", "爆发处置期", "恢复D1-D7", "恢复D8-D14"):
        ds_pool = SUB_DATES[sub]
        for plat in PLATFORMS:
            for sku, sname, srole, cogs, msrp, headhaul, rev_ship, cap_cost, _ in SKUS:
                deliv_n = deliv_bucket[(sub, plat, sku)]
                ret_r, save_r, buckle_share, dup_cnt = SPEC[(sku, plat)][sub]
                n_ret = max(1, int(round(deliv_n * ret_r)))
                n_save = int(round(deliv_n * save_r))
                n_buckle = int(round(n_ret * buckle_share))

                # 1) 有效退货单
                for i in range(n_ret):
                    ds = ds_pool[i % len(ds_pool)]
                    is_buckle = "是" if i < n_buckle else "否"
                    if is_buckle == "是":
                        reason = "卡扣误报/操作疑虑"
                    else:
                        reason = RNG.choice(["尺码/车型不匹配", "物流外箱挤压", "家人重复购买", "常规七天无理由"])
                    # 处置方式：退货退款(78%) / 仅退款小额折让(10%) / 换货重发(12%)
                    p_disp = RNG.random()
                    if p_disp < 0.78:
                        disp = "退货退款"
                        refund = msrp
                        goodwill = 10.00 if (sku == "CS-200" and sub != "基线期" and RNG.random() < 0.35) else 0.00
                        extra_cost = rev_ship
                    elif p_disp < 0.88:
                        disp = "部分仅退款"
                        refund = f2(msrp * 0.35)
                        goodwill = 0.00
                        extra_cost = 0.00
                    else:
                        disp = "换货重发"
                        refund = 0.00
                        goodwill = 10.00 if (sku == "CS-200" and sub != "基线期") else 0.00
                        extra_cost = f2(cogs + headhaul + rev_ship)

                    rows.append({
                        "ret_id": f"RT-{seq:04d}", "date": ds, "platform": plat, "sku": sku,
                        "order_amt": msrp, "reason": reason, "is_buckle": is_buckle,
                        "status": "有效计入", "disp": disp, "refund_usd": refund,
                        "goodwill_usd": goodwill, "ship_replace_usd": extra_cost,
                        "period": get_period(ds), "subperiod": sub,
                    })
                    seq += 1

                # 2) 引导自操保留订单（仅 CS-200 爆发与恢复期，不计退货分母，计挽回GMV与安抚补贴/辅助帽费用）
                for i in range(n_save):
                    ds = ds_pool[(i * 2) % len(ds_pool)]
                    rows.append({
                        "ret_id": f"RT-{seq:04d}", "date": ds, "platform": plat, "sku": sku,
                        "order_amt": msrp, "reason": "卡扣误报/操作疑虑", "is_buckle": "是",
                        "status": "有效计入", "disp": "引导自操保留订单", "refund_usd": 0.00,
                        "goodwill_usd": 15.00, "ship_replace_usd": f2(cap_cost + 4.80),  # 辅助帽$3.20+寄送$4.80=$8.00
                        "period": get_period(ds), "subperiod": sub,
                    })
                    seq += 1

                # 3) 重复撤销剔除单（边界噪声样本）
                for i in range(dup_cnt):
                    ds = ds_pool[i % len(ds_pool)]
                    rows.append({
                        "ret_id": f"RT-{seq:04d}", "date": ds, "platform": plat, "sku": sku,
                        "order_amt": msrp, "reason": "卡扣误报/操作疑虑" if sub != "基线期" else "物流延迟撤销",
                        "is_buckle": "是" if sub != "基线期" else "否",
                        "status": "重复撤销剔除", "disp": "买家重复申请后撤销", "refund_usd": msrp,
                        "goodwill_usd": 0.00, "ship_replace_usd": 0.00,
                        "period": get_period(ds), "subperiod": sub,
                    })
                    seq += 1
    return rows


# ============ 4. 生成 附件03 北美合作门店日度销售与客诉工单（LA-P01 / NY-P01 / SEA-P01） ============
def gen_store_data():
    daily_rows = []
    for ds in DATES:
        per = get_period(ds)
        sub = get_subperiod(ds)
        for sid, sname, region, tech_cnt, booth_date, m_sales, _ in STORES:
            base_foot = {"LA-P01": 82, "NY-P01": 66, "SEA-P01": 48}[sid]
            base_cs = {"LA-P01": 2.3, "NY-P01": 1.8, "SEA-P01": 1.3}[sid]
            mult = {"基线期": 1.0, "爆发处置期": 0.78, "恢复D1-D7": 0.90, "恢复D8-D14": 1.02}[sub]
            foot = int(round(base_foot * RNG.uniform(0.88, 1.12)))
            cs_sold = max(1, int(round(base_cs * mult + RNG.uniform(-0.4, 0.6))))
            demo_cnt = 0
            if ds >= booth_date:
                demo_cnt = max(2, int(round(cs_sold * RNG.uniform(1.8, 3.2) + tech_cnt)))
            daily_rows.append({
                "date": ds, "store_id": sid, "store_name": sname, "footfall": foot,
                "cs200_sold": cs_sold, "demo_cnt": demo_cnt,
                "period": per, "subperiod": sub,
            })

    # 门店客诉与现场复盘工单（LA-P01 / NY-P01 / SEA-P01）
    # 目标 K-06 验证：
    # - 基线期 10 天：3店合计约 10 单 (1.0单/日 -> 阈值 <= 1.30单/日)
    # - 爆发期 8 天：3店合计约 36 单 (4.5单/日)
    # - 恢复期 14 天：3店合计 18 单 (1.29单/日 <= 1.30单/日 -> 日均量达标!)
    #   分店恢复期工单：LA-P01=7单 (7/7 48h闭环=100%, CSAT ~4.74),
    #                 NY-P01=6单 (6/6 48h闭环=100%, CSAT ~4.50),
    #                 SEA-P01=5单 (仅2/5 48h内闭环=40.0%, 3单超48h其中2单待随访, CSAT ~3.88)
    #   三店恢复期合并48h闭环率 = 15/18 = 83.3% (< 90.0% -> K-06 未达标!)
    #   三店恢复期合并CSAT = (7*4.74 + 6*4.50 + 5*3.88)/18 ≈ 4.42 (>= 4.40 -> CSAT子项险过!)
    tickets = []
    SUB_DATES = {
        "基线期": DATES[0:10],
        "爆发处置期": DATES[10:18],
        "恢复D1-D7": DATES[18:25],
        "恢复D8-D14": DATES[25:32],
    }

    # (store_id, subperiod, count, buckle_cnt, demo_save_cnt, swap_save_cnt, refund_cnt, xfer_online_cnt, over48_cnt, pending_cnt, csat_pool)
    PLAN = [
        # 基线期 (10天: 4 + 4 + 2 = 10单, 1.00单/日)
        ("LA-P01", "基线期", 4, 0, 1, 1, 1, 1, 0, 0, [4.6, 4.7, 4.8, 4.7]),
        ("NY-P01", "基线期", 4, 0, 1, 1, 2, 0, 0, 0, [4.5, 4.6, 4.5, 4.6]),
        ("SEA-P01", "基线期", 2, 0, 1, 0, 1, 0, 0, 0, [4.5, 4.6]),
        # 爆发处置期 (8天: 14 + 13 + 9 = 36单, 4.50单/日)
        ("LA-P01", "爆发处置期", 14, 12, 8, 3, 2, 1, 1, 0, [4.3, 4.5, 4.4, 4.6, 4.2]),
        ("NY-P01", "爆发处置期", 13, 11, 5, 3, 3, 2, 1, 0, [4.0, 4.2, 4.1, 4.3, 4.0]),
        ("SEA-P01", "爆发处置期", 9, 8, 2, 2, 3, 2, 4, 0, [3.4, 3.6, 3.5, 3.8, 3.7]),
        # 恢复D1-D7 (7天: 5 + 4 + 3 = 12单)
        ("LA-P01", "恢复D1-D7", 5, 4, 4, 1, 0, 0, 0, 0, [4.7, 4.8, 4.7, 4.6, 4.8]),
        ("NY-P01", "恢复D1-D7", 4, 3, 2, 1, 1, 0, 0, 0, [4.4, 4.5, 4.5, 4.6]),
        ("SEA-P01", "恢复D1-D7", 3, 3, 1, 0, 1, 1, 2, 1, [3.6, 3.8, 3.9]),
        # 恢复D8-D14 (7天: 2 + 2 + 2 = 6单) -> 恢复14天合计 18单 (1.29单/日)
        ("LA-P01", "恢复D8-D14", 2, 1, 2, 0, 0, 0, 0, 0, [4.8, 4.9]),
        ("NY-P01", "恢复D8-D14", 2, 1, 1, 1, 0, 0, 0, 0, [4.6, 4.5]),
        ("SEA-P01", "恢复D8-D14", 2, 2, 1, 0, 0, 1, 1, 1, [4.0, 4.1]),
    ]

    t_seq = 1
    for sid, sub, cnt, b_cnt, d_save, sw_save, ref_cnt, xfer_cnt, over48, pend_cnt, c_pool in PLAN:
        assert d_save + sw_save + ref_cnt + xfer_cnt == cnt
        ds_pool = SUB_DATES[sub]
        outcomes = (["现场演示消除疑虑-保留"] * d_save +
                    ["免费更换配件-保留"] * sw_save +
                    ["门店退货退款"] * ref_cnt +
                    ["转线上售后"] * xfer_cnt)
        for idx in range(cnt):
            ds = ds_pool[idx % len(ds_pool)]
            is_buckle = idx < b_cnt
            outc = outcomes[idx]
            if is_buckle:
                ptype = "卡扣解锁操作误报"
                src = "Amazon线上下单到店复检" if (idx % 3 == 0) else ("TikTok引流到店" if idx % 3 == 1 else "门店购买")
                root = "双按防误开操作说明未充分可视化"
            else:
                ptype = RNG.choice(["安装底座咨询", "织带调节咨询", "常规外观微瑕"])
                src = "门店购买"
                root = "常规使用指导与个体预期差异"

            is_over48 = idx < over48
            is_pend = idx < pend_cnt
            resp_h = round(RNG.uniform(1.5, 4.5), 1) if sid != "SEA-P01" else round(RNG.uniform(4.5, 11.0), 1)
            close_h = round(RNG.uniform(52.0, 74.0), 1) if is_over48 else round(RNG.uniform(6.0, 36.0), 1)
            csat = c_pool[idx % len(c_pool)]

            if outc == "现场演示消除疑虑-保留":
                cost_usd = 15.00 if is_buckle else 0.00  # $15 门店礼券
            elif outc == "免费更换配件-保留":
                cost_usd = 18.20  # $3.20 辅压帽/配件 + $15.00 礼券
            elif outc == "门店退货退款":
                cost_usd = 155.50  # $139 退款 + $16.50 合作店回收折损处置
            else:  # 转线上售后
                cost_usd = 0.00  # 金额归口附件02线上退货流水，门店不重复计钱

            tickets.append({
                "ticket_id": f"ST-{t_seq:04d}", "store_id": sid, "date": ds, "sku": "CS-200",
                "buyer_source": src, "problem_type": ptype,
                "is_buckle": "是" if is_buckle else "否",
                "outcome": outc, "resp_h": resp_h, "close_h": close_h,
                "csat": csat, "cost_usd": f2(cost_usd), "order_amt": 139.00,
                "root": root, "status": "待二次随访" if is_pend else "已闭环",
                "period": get_period(ds), "subperiod": sub,
            })
            t_seq += 1

    return daily_rows, tickets


# ============ 5. 危机专项干预投入台账（12项，附件04） ============
INTERVENTION_SPEND = [
    ("INV-01", "2026-02-12", "全局质量认证", "检测认证费", "FMVSS 213 第三方实验室卡扣解锁拉力加急复测", 2400.00),
    ("INV-02", "2026-02-13", "TikTok Shop US", "达人澄清与内容", "3秒单手解锁官方短视频拍摄剪辑与5位腰部母婴达人协同辟谣", 3200.00),
    ("INV-03", "2026-02-14", "TikTok Shop US", "置顶信息流投流", "解锁教学短视频TikTok精准定向投流（覆盖近60天CS-200触达受众）", 2850.00),
    ("INV-04", "2026-02-14", "Amazon US", "页面重构与A+", "Amazon US Listing主图角标/A+页面双按解锁分步动图更新", 950.00),
    ("INV-05", "2026-02-15", "Amazon US", "问答置顶与客服外包", "美西外包客服专项排队增援与Amazon QA权威回复置顶", 1650.00),
    ("INV-06", "2026-02-14", "LA-P01", "门店检核台与物料", "洛杉矶门店现场实操展示架、宣传单及技师激励补贴", 680.00),
    ("INV-07", "2026-02-14", "NY-P01", "门店检核台与物料", "纽约门店现场实操展示架、宣传单及技师激励补贴", 650.00),
    ("INV-08", "2026-02-17", "SEA-P01", "门店检核台与物料", "西雅图门店现场实操展示架与加急培训支援物料", 520.00),
    ("INV-09", "2026-02-16", "全局客服配件储备", "辅助帽模具与空运", "防滑按压辅助硅胶帽2000套加急生产与空运至美西FBA/合作店", 2600.00),
    ("INV-10", "2026-02-18", "Reddit/Trustpilot", "社媒答疑与监测", "Reddit社区认证官方答疑账号与舆情24h实时抓取加配", 1100.00),
    ("INV-11", "2026-02-23", "Amazon US", "签收后指引触达", "在途及新签收买家站内信《安全座椅卡扣防误开使用小贴士》触发", 750.00),
    ("INV-12", "2026-02-27", "Reddit/Trustpilot", "次生长尾澄清", "D9 Reddit旧帖追问专题图解澄清与舆情延长监测预算", 450.00),
]


# ============ 6. 执行生成并落盘 5 个附件 ============
SENTIMENT_ROWS = gen_sentiment_rows()
PLAT_DAILY = gen_platform_daily()
RET_ROWS = gen_return_rows(PLAT_DAILY)
STORE_DAILY, STORE_TICKETS = gen_store_data()

# 写附件01
wb1 = openpyxl.Workbook()
ws1_0 = wb1.active
ws1_0.title = "口径说明"
write_title(ws1_0, "附件01 · 北美CS-200安全座椅卡扣误报危机舆情声量与情感监测日报", 6)
put_note(ws1_0, 2, "监测周期：2026-02-01 ~ 2026-03-04（共32天，UTC时间）；覆盖Amazon US、TikTok Shop US、Reddit母婴社区、Trustpilot综合4大来源。", 6)
put_note(ws1_0, 3, "声量口径：单日 总提及声量 = 正面声量 + 中性声量 + 负面声量；净情感指数 NSR = (正面 - 负面) / 总提及声量。", 6)

ws1_1 = wb1.create_sheet("舆情监测日报明细")
write_title(ws1_1, "舆情监测日粒度明细（32天 × 4来源 = 128行）", 10)
write_table(
    ws1_1, 3,
    ["监测日期UTC", "渠道来源", "关联SKU", "总提及声量", "正面声量", "中性声量", "负面声量", "互动量", "高热预警标记", "备注说明"],
    [[r["date"], r["source"], r["sku"], r["total"], r["pos"], r["neu"], r["neg"],
      r["engagement"], r["hot_flag"], r["remark"]] for r in SENTIMENT_ROWS],
    widths=[13, 30, 10, 12, 10, 10, 10, 11, 14, 38],
    fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0"},
)

ws1_2 = wb1.create_sheet("危机处置时间线")
write_title(ws1_2, "2026 Q1 CS-200 卡扣误报危机关键处置节点台账（10节点）", 6)
write_table(
    ws1_2, 3,
    ["节点ID", "日期UTC", "阶段标签", "覆盖渠道与门店", "责任角色", "关键动作与业务说明"],
    TIMELINE,
    widths=[9, 13, 18, 32, 16, 62],
)
wb1.save(os.path.join(ATT, "附件01_舆情声量与情感监测日报.xlsx"))

# 写附件02
wb2 = openpyxl.Workbook()
ws2_0 = wb2.active
ws2_0.title = "口径说明"
write_title(ws2_0, "附件02 · 北美双平台（Amazon US / TikTok Shop US）经营表现与退货流水", 8)
put_note(ws2_0, 2, "主品CS-200，对照品BB-1000（轻便婴儿车）与MB-300（新生儿提篮），用于区分事件特异性滞后与Q1北美大盘波动。", 8)
put_note(ws2_0, 3, "退货流水口径：须剔除 核验状态='重复撤销剔除'；'引导自操保留订单'不计入退货率分子，单列挽回保留订单与善意补贴成本。", 8)

ws2_1 = wb2.create_sheet("平台日度经营表现明细")
write_title(ws2_1, "双平台分SKU日度经营与评论星级明细（32天 × 2平台 × 3SKU = 192行）", 12)
write_table(
    ws2_1, 3,
    ["日期UTC", "平台渠道", "SKU编码", "商品名称", "产品角色", "日访客UV", "支付订单数", "妥投订单数",
     "日GMV_USD", "新增评论数", "新增1至2星差评数", "新增评论星级总和"],
    [[r["date"], r["platform"], r["sku"], r["sku_name"], r["role"], r["uv"], r["orders"],
      r["delivered"], r["gmv_usd"], r["new_revs"], r["low_star_cnt"], r["star_sum"]] for r in PLAT_DAILY],
    widths=[13, 16, 10, 18, 11, 11, 11, 11, 13, 11, 16, 16],
    fmts={6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0.00", 10: "#,##0", 11: "#,##0", 12: "#,##0"},
)

ws2_2 = wb2.create_sheet("双平台退货与处置赔付明细")
write_title(ws2_2, f"双平台退货与安抚保留流水明细（共{len(RET_ROWS)}条，含剔除与保留边界样本）", 12)
write_table(
    ws2_2, 3,
    ["退货单号", "申请日期UTC", "平台渠道", "SKU编码", "订单金额USD", "退货原因", "是否卡扣误报关联",
     "核验状态", "处置方式", "退款金额USD", "善意补偿USD", "补寄与逆向物流成本USD"],
    [[r["ret_id"], r["date"], r["platform"], r["sku"], r["order_amt"], r["reason"], r["is_buckle"],
      r["status"], r["disp"], r["refund_usd"], r["goodwill_usd"], r["ship_replace_usd"]] for r in RET_ROWS],
    widths=[11, 13, 16, 10, 13, 20, 16, 14, 20, 13, 13, 22],
    fmts={5: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00"},
)
wb2.save(os.path.join(ATT, "附件02_双平台评分转化与退货流水.xlsx"))

# 写附件03
wb3 = openpyxl.Workbook()
ws3_0 = wb3.active
ws3_0.title = "合作门店档案"
write_title(ws3_0, "附件03 · 北美合作门店（LA-P01 / NY-P01 / SEA-P01）档案与客诉处置台账", 7)
put_note(ws3_0, 2, "三家线下合作门店承担本地买家的实操试装、卡扣排查与线上引流复检。注意：'转线上售后'工单金额归口附件02，不重复计门店直接退款损失。", 7)
write_table(
    ws3_0, 4,
    ["门店代码", "门店名称", "所在区域", "配备技师数", "检核台启用日期", "月均CS-200销量", "门店特征与风险说明"],
    STORES,
    widths=[10, 26, 15, 11, 15, 15, 52],
)

ws3_1 = wb3.create_sheet("门店日度销售与演示台账")
write_title(ws3_1, "合作门店日度到店客流、CS-200销售与卡扣演示明细（32天 × 3店 = 96行）", 6)
write_table(
    ws3_1, 3,
    ["日期UTC", "门店代码", "门店名称", "日到店客流", "CS-200售出核销台数", "现场卡扣演示体验人次"],
    [[r["date"], r["store_id"], r["store_name"], r["footfall"], r["cs200_sold"], r["demo_cnt"]] for r in STORE_DAILY],
    widths=[13, 10, 26, 12, 18, 20],
    fmts={4: "#,##0", 5: "#,##0", 6: "#,##0"},
)

ws3_2 = wb3.create_sheet("门店客诉与复盘工单明细")
write_title(ws3_2, f"合作门店客诉受理与现场复盘明细（共{len(STORE_TICKETS)}单，含跨渠道到店核验）", 15)
write_table(
    ws3_2, 3,
    ["工单ID", "门店代码", "登记日期UTC", "关联SKU", "客诉来源", "问题分类", "是否卡扣误报",
     "处理结果", "首次响应h", "闭环时长h", "CSAT评分", "门店直出成本USD", "关联订单额USD", "根因归类", "当前状态"],
    [[t["ticket_id"], t["store_id"], t["date"], t["sku"], t["buyer_source"], t["problem_type"],
      t["is_buckle"], t["outcome"], t["resp_h"], t["close_h"], t["csat"], t["cost_usd"],
      t["order_amt"], t["root"], t["status"]] for t in STORE_TICKETS],
    widths=[10, 10, 13, 10, 22, 18, 12, 22, 11, 11, 10, 16, 15, 28, 12],
    fmts={9: "0.0", 10: "0.0", 11: "0.0", 12: "#,##0.00", 13: "#,##0.00"},
)
wb3.save(os.path.join(ATT, "附件03_北美合作门店客诉与处置台账.xlsx"))

# 写附件04
wb4 = openpyxl.Workbook()
ws4_0 = wb4.active
ws4_0.title = "SKU成本与残值口径"
write_title(ws4_0, "附件04 · SKU单位经济口径、安全座椅退货残值与危机处置投入台账", 9)
put_note(ws4_0, 2, "北美儿童安全座椅法规约束：已开箱寄回的CS-200退货件不可二次作为新品销售（残值为0），退货按实付退款+逆向物流/报废处理费$16.50计全损；汇率锚点 USD/CNY = 7.10。", 9)
write_table(
    ws4_0, 4,
    ["SKU编码", "商品名称", "角色", "采购成本USD", "建议零售价USD", "头程运费USD", "单件逆向物流报废费USD", "辅助帽单套成本USD", "安全与合规备注"],
    [[s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8]] for s in SKUS],
    widths=[10, 18, 10, 14, 15, 13, 22, 18, 28],
    fmts={4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"},
)

ws4_1 = wb4.create_sheet("危机专项处置投入台账")
write_title(ws4_1, "2026 Q1 CS-200危机处置专项投入明细（USD主核算 + USD/CNY=7.10对照）", 7)
inv_rows = [[i[0], i[1], i[2], i[3], i[4], i[5], usd_to_cny(i[5])] for i in INTERVENTION_SPEND]
write_table(
    ws4_1, 3,
    ["费用ID", "发生日期UTC", "归属渠道/门店", "费用类别", "具体投入事项说明", "支出金额USD", "折算CNY"],
    inv_rows,
    widths=[9, 13, 20, 18, 52, 14, 14],
    fmts={6: "#,##0.00", 7: "#,##0.00"},
)
wb4.save(os.path.join(ATT, "附件04_商品成本与危机处置投入台账.xlsx"))

# 写附件05（规则、指标口径、K阈值与验收标准）
wb5 = openpyxl.Workbook()
ws5_0 = wb5.active
ws5_0.title = "评价口径与全局规则"
write_title(ws5_0, "附件05 · 危机处置效果跟踪评估口径、恢复标准与验收规范（唯一判定依据）", 4)
RULES_DATA = [
    ("R-01", "基准时间与双币口径",
     "评估数据截至 2026-03-04 23:59 UTC（复盘报告基准日 2026-03-05）。主核算货币为 USD，按固定汇率锚点 USD/CNY = 7.10 同步折算 CNY（逐项四舍五入至分 round(USD×7.10, 2)）。",
     "全流程"),
    ("R-02", "三期间与恢复分段划分",
     "①基线期：2026-02-01~02-10（10天）；②爆发与集中处置期：2026-02-11~02-18（8天）；③处置后14天恢复期：2026-02-19~03-04（14天），须同步拆分为恢复前半程 D1-D7（02-19~02-25，7天）与后半程 D8-D14（02-26~03-04，7天）检验末尾趋势与反弹风险。",
     "附件01~03全部明细"),
    ("R-03", "异常与跨表去重规则",
     "①附件02退货流水须剔除 核验状态='重复撤销剔除' 的记录，且'引导自操保留订单'不计入退货率分子（仅统计为挽回保留订单并计提其善意补贴与补寄成本）；②附件03门店'转线上售后'工单仅统计门店受理量、48h闭环率与CSAT，金额归口附件02不重复计门店成本；③D8-D14个别社区长尾讨论须结合分段趋势识别是否构成反弹。",
     "附件01/02/03"),
    ("R-04", "对照组对比归因规则",
     "以同出行品类 BB-1000（轻便婴儿车）与 MB-300（新生儿提篮）作为北美双平台对照组，同步测算三期间评分、低星差评占比、转化率及退货率；若对照组指标保持稳定而 CS-200 仍显著偏离基线，则确认为卡扣误报事件特异性滞后而非 Q1 大盘波动。",
     "附件02对照组"),
    ("R-05", "危机恢复标准K-01~K-06",
     "严格按表《恢复标准与K阈值》逐项判定：K-01声量回落（回落率>=60.0% 且 D8-D14日均<=基线×1.50）、K-02情感修复（恢复14天负面占比<=基线+6.0pct 且 D8-D14负面<=基线+3.0pct 且 NSR>=基线-10.0pct）、K-03评分修复（加权均分>=基线-0.25分 且 <=2星占比<=基线+5.0pct）、K-04转化率恢复（恢复14天CVR>=基线×90.0% 且 D8-D14>=基线×95.0%）、K-05退货率回落（有效退货率<=基线+3.0pct）、K-06合作门店闭环（3店合并日均客诉<=基线×1.30 且 48h闭环率>=90.0% 且 CSAT>=4.40，须三项同达标）。",
     "K判定矩阵"),
    ("R-06", "危机损益与干预ROI口径",
     "①危机显性总支出(爆发+恢复14天) = CS-200线上有效退货及保留单合计(退款+善意+补寄逆向) + 3门店直出成本 + 附件04专项危机投入(12项)；②CS-200挽回保留总额 = (线上引导自操保留订单+门店演示/换件保留订单)的订单实付额合计 + 避免逆向物流报废损失(每保留1单免损$16.50)；③净挽回价值 = 避免退货与逆向损失 - 挽回相关补贴及配件成本 - 专项干预投入；④干预挽回费效比 = 挽回GMV ÷ 专项危机投入；净ROI = 净挽回价值 ÷ 专项危机投入。",
     "财务与ROI核算"),
    ("R-07", "综合判定分级与解禁标准",
     "①全面恢复：K-01~K-06 全部达标(6/6)且D8-D14无反弹→解除监测全量恢复推广；②部分生效-持续监测：达标3~5项且D8-D14无整体反弹→维持二级监测14天，已达标平台/门店恢复常态投放，未达标平台/门店（如Amazon评价/退货滞后、SEA-P01闭环滞后）执行定向控投或驻点补课并设定量化解锁门槛；③处置失效-升级响应：达标<=2项或D8-D14核心指标二次恶化超爆发期→启动一级应急预案。",
     "综合结论与决策"),
]
write_table(ws5_0, 3, ["规则编号", "规则名称", "权威口径与计算公式", "适用范围"], RULES_DATA, widths=[10, 22, 92, 18])

ws5_1 = wb5.create_sheet("恢复标准与K阈值")
write_title(ws5_1, "K-01 ~ K-06 恢复标准明细与分母/阈值定义", 6)
K_SPEC = [
    ("K-01", "声量回落", "日均提及声量=期间总提及÷期间天数；回落率=(爆发日均-恢复日均)÷爆发日均", "回落率>=60.0% 且 D8-D14日均<=基线×1.50", "附件01(128行)", "整体声量"),
    ("K-02", "情感修复", "负面占比=Σ负面÷Σ总提及；NSR=(Σ正面-Σ负面)÷Σ总提及", "恢复14天负面<=基线+6.0pct 且 D8-D14<=基线+3.0pct 且 恢复14天NSR>=基线-10.0pct", "附件01(128行)", "情感分布"),
    ("K-03", "评分与低星恢复", "加权均分=Σ新增评论星级总和÷Σ新增评论数；<=2星占比=Σ(1-2星)÷Σ新增评论数", "恢复14天均分>=基线-0.25分 且 <=2星占比<=基线+5.0pct", "附件02(CS-200双平台合并)", "口碑评价"),
    ("K-04", "转化率CVR恢复", "CVR=Σ支付订单÷ΣUV；相对恢复度=恢复CVR÷基线CVR", "恢复14天CVR>=基线×90.0% 且 D8-D14>=基线×95.0%", "附件02(CS-200双平台合并)", "流量转化"),
    ("K-05", "有效退货率回落", "有效退货率=Σ有效退货单(剔除重复与保留单)÷Σ妥投订单", "恢复14天有效退货率<=基线+3.0pct", "附件02(CS-200退货流水)", "售后退货"),
    ("K-06", "合作门店客诉闭环", "日均客诉=恢复工单÷14；48h闭环率=(闭环<=48h单)÷总工单；CSAT=平均分", "3店合并日均<=基线×1.30 且 48h闭环率>=90.0% 且 CSAT>=4.40", "附件03(LA/NY/SEA三店合并)", "门店履约"),
]
write_table(ws5_1, 3, ["标准编号", "考核维度", "指标公式与分母口径", "达标判定阈值（全满足才算达标）", "数据源", "归口板块"],
            K_SPEC, widths=[10, 18, 44, 48, 22, 12])

ws5_2 = wb5.create_sheet("验收标准")
write_title(ws5_2, "交付物验收标准（AC-01 ~ AC-08）", 3)
AC_SPEC = [
    ("AC-01", "期间与数据源完整", "严格按02-01~02-10/02-11~02-18/02-19~03-04与D1-D7/D8-D14分段；覆盖全部4舆情源、2平台3SKU、3合作门店"),
    ("AC-02", "舆情声量与情感复算", "K-01与K-02实测值、4来源分拆、02-27 Reddit单日长尾扰动识别均可由附件01 128行复算"),
    ("AC-03", "评分转化与对照归因", "CS-200双平台合计及Amazon/TikTok分平台CVR/加权评分/低星占比与BB-1000/MB-300对照均精确可复算"),
    ("AC-04", "退货过滤与边界准确", "准确剔除重复撤销单并单列引导自操保留订单，有效退货率与卡扣误报退货率计算无误"),
    ("AC-05", "合作门店复盘与不重算", "LA-P01/NY-P01/SEA-P01逐店及三店合并日均客诉、48h闭环率、CSAT准确；转线上工单不重算金额"),
    ("AC-06", "K-01~K-06与R-07判定", "6项标准逐项列示实测值 vs 阈值并准确判定，R-07综合结论分级与达标项数严格一致"),
    ("AC-07", "双币损益与ROI精算", "USD主核算与USD/CNY=7.10折算逐项精确到分；显性处置支出、挽回价值与净ROI逻辑闭环"),
    ("AC-08", "多Sheet公式驱动交付", "交付工作簿含真实Excel公式（SUMIFS/COUNTIFS/SUM/IF/ROUND）连接底表，无硬编码断链"),
]
write_table(ws5_2, 3, ["验收项", "模块", "验收标准描述"], AC_SPEC, widths=[10, 22, 92])
wb5.save(os.path.join(ATT, "附件05_危机跟踪评估口径与验收规则.xlsx"))


# ============ 7. 从落盘附件01~04独立重算全量统计引擎 ============
def compute_engine_from_disk():
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_舆情声量与情感监测日报.xlsx"), data_only=True)
    w2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_双平台评分转化与退货流水.xlsx"), data_only=True)
    w3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_北美合作门店客诉与处置台账.xlsx"), data_only=True)
    w4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_商品成本与危机处置投入台账.xlsx"), data_only=True)

    s_rows = []
    for r in w1["舆情监测日报明细"].iter_rows(min_row=4, values_only=True):
        if not r[0]:
            continue
        assert r[3] == r[4] + r[5] + r[6], f"Sentiment sum mismatch on {r[0]} {r[1]}"
        s_rows.append({
            "date": r[0], "source": r[1], "sku": r[2], "total": int(r[3]),
            "pos": int(r[4]), "neu": int(r[5]), "neg": int(r[6]),
            "eng": int(r[7]), "hot": r[8], "remark": r[9] or "",
            "period": get_period(r[0]), "subperiod": get_subperiod(r[0]),
        })

    p_rows = []
    for r in w2["平台日度经营表现明细"].iter_rows(min_row=4, values_only=True):
        if not r[0]:
            continue
        p_rows.append({
            "date": r[0], "platform": r[1], "sku": r[2], "sku_name": r[3], "role": r[4],
            "uv": int(r[5]), "orders": int(r[6]), "delivered": int(r[7]), "gmv_usd": float(r[8]),
            "new_revs": int(r[9]), "low_star": int(r[10]), "star_sum": int(r[11]),
            "period": get_period(r[0]), "subperiod": get_subperiod(r[0]),
        })

    ret_rows = []
    for r in w2["双平台退货与处置赔付明细"].iter_rows(min_row=4, values_only=True):
        if not r[0]:
            continue
        ret_rows.append({
            "ret_id": r[0], "date": r[1], "platform": r[2], "sku": r[3],
            "order_amt": float(r[4]), "reason": r[5], "is_buckle": r[6],
            "status": r[7], "disp": r[8], "refund_usd": float(r[9]),
            "goodwill_usd": float(r[10]), "ship_replace_usd": float(r[11]),
            "period": get_period(r[1]), "subperiod": get_subperiod(r[1]),
        })

    st_daily = []
    for r in w3["门店日度销售与演示台账"].iter_rows(min_row=4, values_only=True):
        if not r[0]:
            continue
        st_daily.append({
            "date": r[0], "store_id": r[1], "store_name": r[2],
            "footfall": int(r[3]), "cs200_sold": int(r[4]), "demo_cnt": int(r[5]),
            "period": get_period(r[0]), "subperiod": get_subperiod(r[0]),
        })

    st_tickets = []
    for r in w3["门店客诉与复盘工单明细"].iter_rows(min_row=4, values_only=True):
        if not r[0]:
            continue
        st_tickets.append({
            "ticket_id": r[0], "store_id": r[1], "date": r[2], "sku": r[3],
            "buyer_source": r[4], "problem_type": r[5], "is_buckle": r[6],
            "outcome": r[7], "resp_h": float(r[8]), "close_h": float(r[9]),
            "csat": float(r[10]), "cost_usd": float(r[11]), "order_amt": float(r[12]),
            "root": r[13], "status": r[14],
            "period": get_period(r[2]), "subperiod": get_subperiod(r[2]),
        })

    inv_rows = []
    for r in w4["危机专项处置投入台账"].iter_rows(min_row=4, values_only=True):
        if not r[0]:
            continue
        inv_rows.append({
            "inv_id": r[0], "date": r[1], "owner": r[2], "cat": r[3], "desc": r[4],
            "usd": float(r[5]), "cny": float(r[6]),
        })

    # --- 1) 舆情声量与情感统计 ---
    def agg_sent(sub_rows, days):
        tot = sum(x["total"] for x in sub_rows)
        pos = sum(x["pos"] for x in sub_rows)
        neu = sum(x["neu"] for x in sub_rows)
        neg = sum(x["neg"] for x in sub_rows)
        eng = sum(x["eng"] for x in sub_rows)
        return {
            "days": days, "total": tot, "daily_avg": round(tot / days, 1),
            "pos": pos, "neu": neu, "neg": neg, "eng": eng,
            "pos_pct": round(pos / tot * 100, 2) if tot else 0.0,
            "neg_pct": round(neg / tot * 100, 2) if tot else 0.0,
            "nsr_pct": round((pos - neg) / tot * 100, 2) if tot else 0.0,
        }

    sent_by_key = {}
    for k, field in [("基线期", "period"), ("爆发处置期", "period"), ("恢复14天", "period"),
                     ("恢复D1-D7", "subperiod"), ("恢复D8-D14", "subperiod")]:
        sent_by_key[k] = agg_sent([x for x in s_rows if x[field] == k], PERIOD_DAYS[k])

    sent_by_src = {}
    for src in SOURCES:
        sent_by_src[src] = {}
        for k, field in [("基线期", "period"), ("爆发处置期", "period"), ("恢复14天", "period"),
                         ("恢复D1-D7", "subperiod"), ("恢复D8-D14", "subperiod")]:
            sent_by_src[src][k] = agg_sent([x for x in s_rows if x["source"] == src and x[field] == k], PERIOD_DAYS[k])

    # 单日声量峰值
    daily_tot_map = defaultdict(int)
    for x in s_rows:
        daily_tot_map[x["date"]] += x["total"]
    peak_day, peak_vol = max(daily_tot_map.items(), key=lambda kv: kv[1])
    reddit_d27 = next(x for x in s_rows if x["date"] == "2026-02-27" and x["source"] == "Reddit 母婴社区")

    # --- 2) 双平台评分、转化与对照组 ---
    def agg_plat(sub_rows):
        uv = sum(x["uv"] for x in sub_rows)
        orders = sum(x["orders"] for x in sub_rows)
        delivered = sum(x["delivered"] for x in sub_rows)
        gmv_usd = sum2(x["gmv_usd"] for x in sub_rows)
        revs = sum(x["new_revs"] for x in sub_rows)
        lows = sum(x["low_star"] for x in sub_rows)
        stars = sum(x["star_sum"] for x in sub_rows)
        return {
            "uv": uv, "orders": orders, "delivered": delivered,
            "gmv_usd": gmv_usd, "gmv_cny": usd_to_cny(gmv_usd),
            "cvr_pct": round(orders / uv * 100, 2) if uv else 0.0,
            "new_revs": revs, "low_star": lows, "star_sum": stars,
            "avg_rating": round(stars / revs, 2) if revs else 0.0,
            "low_star_pct": round(lows / revs * 100, 2) if revs else 0.0,
        }

    plat_agg = {}
    for sku in ("CS-200", "BB-1000", "MB-300"):
        plat_agg[sku] = {}
        for scope in ("ALL", "Amazon US", "TikTok Shop US"):
            plat_agg[sku][scope] = {}
            for k, field in [("基线期", "period"), ("爆发处置期", "period"), ("恢复14天", "period"),
                             ("恢复D1-D7", "subperiod"), ("恢复D8-D14", "subperiod")]:
                flt = [x for x in p_rows if x["sku"] == sku and x[field] == k and (scope == "ALL" or x["platform"] == scope)]
                plat_agg[sku][scope][k] = agg_plat(flt)

    # --- 3) 退货归因与损益ROI ---
    ret_agg = {}
    for sku in ("CS-200", "BB-1000", "MB-300"):
        ret_agg[sku] = {}
        for scope in ("ALL", "Amazon US", "TikTok Shop US"):
            ret_agg[sku][scope] = {}
            for k, field in [("基线期", "period"), ("爆发处置期", "period"), ("恢复14天", "period"),
                             ("恢复D1-D7", "subperiod"), ("恢复D8-D14", "subperiod")]:
                flt = [x for x in ret_rows if x["sku"] == sku and x[field] == k and (scope == "ALL" or x["platform"] == scope)]
                eff_ret = [x for x in flt if x["status"] == "有效计入" and x["disp"] != "引导自操保留订单"]
                saved = [x for x in flt if x["status"] == "有效计入" and x["disp"] == "引导自操保留订单"]
                excluded = [x for x in flt if x["status"] == "重复撤销剔除"]
                buckle_ret = [x for x in eff_ret if x["is_buckle"] == "是"]
                deliv = plat_agg[sku][scope][k]["delivered"]

                ret_cost_usd = sum2(x["refund_usd"] + x["goodwill_usd"] + x["ship_replace_usd"] for x in eff_ret)
                save_cost_usd = sum2(x["goodwill_usd"] + x["ship_replace_usd"] for x in saved)
                tot_cost_usd = sum2([ret_cost_usd, save_cost_usd])
                saved_gmv_usd = sum2(x["order_amt"] for x in saved)
                avoid_rev_ship_usd = f2(len(saved) * SKU_MAP[sku]["rev_ship"])

                ret_agg[sku][scope][k] = {
                    "delivered": deliv,
                    "valid_ret_cnt": len(eff_ret),
                    "buckle_ret_cnt": len(buckle_ret),
                    "saved_cnt": len(saved),
                    "excluded_cnt": len(excluded),
                    "ret_rate_pct": round(len(eff_ret) / deliv * 100, 2) if deliv else 0.0,
                    "buckle_ret_rate_pct": round(len(buckle_ret) / deliv * 100, 2) if deliv else 0.0,
                    "ret_cost_usd": ret_cost_usd, "ret_cost_cny": usd_to_cny(ret_cost_usd),
                    "save_cost_usd": save_cost_usd, "save_cost_cny": usd_to_cny(save_cost_usd),
                    "tot_cost_usd": tot_cost_usd, "tot_cost_cny": usd_to_cny(tot_cost_usd),
                    "saved_gmv_usd": saved_gmv_usd, "saved_gmv_cny": usd_to_cny(saved_gmv_usd),
                    "avoid_rev_ship_usd": avoid_rev_ship_usd,
                }

    # --- 4) 合作门店复盘汇总 ---
    store_agg = {}
    for scope in ("ALL", "LA-P01", "NY-P01", "SEA-P01"):
        store_agg[scope] = {}
        for k, field in [("基线期", "period"), ("爆发处置期", "period"), ("恢复14天", "period"),
                         ("恢复D1-D7", "subperiod"), ("恢复D8-D14", "subperiod")]:
            days = PERIOD_DAYS[k]
            tks = [x for x in st_tickets if x[field] == k and (scope == "ALL" or x["store_id"] == scope)]
            dly = [x for x in st_daily if x[field] == k and (scope == "ALL" or x["store_id"] == scope)]
            n_tk = len(tks)
            n_buckle = sum(1 for x in tks if x["is_buckle"] == "是")
            n_saved = sum(1 for x in tks if x["outcome"] in ("现场演示消除疑虑-保留", "免费更换配件-保留"))
            n_ref = sum(1 for x in tks if x["outcome"] == "门店退货退款")
            n_xfer = sum(1 for x in tks if x["outcome"] == "转线上售后")
            n_48h = sum(1 for x in tks if x["close_h"] <= 48.0)
            n_pend = sum(1 for x in tks if x["status"] == "待二次随访")
            n_xchan = sum(1 for x in tks if x["buyer_source"] != "门店购买")
            avg_resp = round(sum(x["resp_h"] for x in tks) / n_tk, 1) if n_tk else 0.0
            avg_close = round(sum(x["close_h"] for x in tks) / n_tk, 1) if n_tk else 0.0
            avg_csat = round(sum(x["csat"] for x in tks) / n_tk, 2) if n_tk else 0.0
            cost_usd = sum2(x["cost_usd"] for x in tks)
            saved_tks = [x for x in tks if x["outcome"] in ("现场演示消除疑虑-保留", "免费更换配件-保留") and x["is_buckle"] == "是"]
            saved_gmv_usd = sum2(x["order_amt"] for x in saved_tks)
            saved_cost_usd = sum2(x["cost_usd"] for x in saved_tks)
            store_agg[scope][k] = {
                "days": days,
                "footfall": sum(x["footfall"] for x in dly),
                "cs200_sold": sum(x["cs200_sold"] for x in dly),
                "demo_cnt": sum(x["demo_cnt"] for x in dly),
                "tickets": n_tk,
                "daily_tickets": round(n_tk / days, 2),
                "buckle_cnt": n_buckle,
                "saved_cnt": n_saved,
                "refund_cnt": n_ref,
                "xfer_online_cnt": n_xfer,
                "xchan_cnt": n_xchan,
                "closed_48h_cnt": n_48h,
                "closed_48h_pct": round(n_48h / n_tk * 100, 1) if n_tk else 0.0,
                "pending_cnt": n_pend,
                "avg_resp_h": avg_resp,
                "avg_close_h": avg_close,
                "avg_csat": avg_csat,
                "cost_usd": cost_usd, "cost_cny": usd_to_cny(cost_usd),
                "saved_buckle_cnt": len(saved_tks),
                "saved_gmv_usd": saved_gmv_usd, "saved_gmv_cny": usd_to_cny(saved_gmv_usd),
                "saved_cost_usd": saved_cost_usd,
            }

    # --- 5) K-01 ~ K-06 逐项判定 ---
    sb, so, sr, sr2 = sent_by_key["基线期"], sent_by_key["爆发处置期"], sent_by_key["恢复14天"], sent_by_key["恢复D8-D14"]
    k1_drop = round((so["daily_avg"] - sr["daily_avg"]) / so["daily_avg"] * 100, 1)
    k1_mult = round(sr2["daily_avg"] / sb["daily_avg"], 2)
    k1_pass = (k1_drop >= 60.0) and (sr2["daily_avg"] <= round(sb["daily_avg"] * 1.50, 2))

    k2_neg_th = round(sb["neg_pct"] + 6.0, 2)
    k2_d2_th = round(sb["neg_pct"] + 3.0, 2)
    k2_nsr_th = round(sb["nsr_pct"] - 10.0, 2)
    k2_pass = (sr["neg_pct"] <= k2_neg_th) and (sr2["neg_pct"] <= k2_d2_th) and (sr["nsr_pct"] >= k2_nsr_th)

    pb, po, pr, pr2 = (plat_agg["CS-200"]["ALL"][k] for k in ("基线期", "爆发处置期", "恢复14天", "恢复D8-D14"))
    k3_rate_th = round(pb["avg_rating"] - 0.25, 2)
    k3_low_th = round(pb["low_star_pct"] + 5.0, 2)
    k3_pass = (pr["avg_rating"] >= k3_rate_th) and (pr["low_star_pct"] <= k3_low_th)

    k4_cvr_th = round(pb["cvr_pct"] * 0.90, 2)
    k4_d2_th = round(pb["cvr_pct"] * 0.95, 2)
    k4_rel = round(pr["cvr_pct"] / pb["cvr_pct"] * 100, 1)
    k4_d2_rel = round(pr2["cvr_pct"] / pb["cvr_pct"] * 100, 1)
    k4_pass = (pr["cvr_pct"] >= k4_cvr_th) and (pr2["cvr_pct"] >= k4_d2_th)

    rb, ro, rr_, rr2 = (ret_agg["CS-200"]["ALL"][k] for k in ("基线期", "爆发处置期", "恢复14天", "恢复D8-D14"))
    k5_th = round(rb["ret_rate_pct"] + 3.0, 2)
    k5_pass = rr_["ret_rate_pct"] <= k5_th

    stb, str_ = store_agg["ALL"]["基线期"], store_agg["ALL"]["恢复14天"]
    k6_daily_th = round(stb["daily_tickets"] * 1.30, 2)
    k6_pass = (str_["daily_tickets"] <= k6_daily_th) and (str_["closed_48h_pct"] >= 90.0) and (str_["avg_csat"] >= 4.40)

    k_results = [
        {"kid": "K-01", "name": "声量回落", "passed": k1_pass,
         "actual": f"回落{k1_drop:.1f}%（{so['daily_avg']}→{sr['daily_avg']}条/日）；D8-D14 {sr2['daily_avg']}条/日（基线{k1_mult:.2f}倍）",
         "thresh": f"回落>=60.0% 且 D8-D14<={sb['daily_avg']*1.5:.1f}条/日"},
        {"kid": "K-02", "name": "情感修复", "passed": k2_pass,
         "actual": f"恢复负面{sr['neg_pct']:.2f}% / D8-D14 {sr2['neg_pct']:.2f}% / NSR {sr['nsr_pct']:+.2f}%",
         "thresh": f"恢复负面<={k2_neg_th:.2f}% 且 D8-D14<={k2_d2_th:.2f}% 且 NSR>={k2_nsr_th:+.2f}%"},
        {"kid": "K-03", "name": "评分与低星恢复", "passed": k3_pass,
         "actual": f"恢复均分{pr['avg_rating']:.2f} / <=2星占比{pr['low_star_pct']:.2f}%（D8-D14均分{pr2['avg_rating']:.2f}）",
         "thresh": f"均分>={k3_rate_th:.2f} 且 <=2星占比<={k3_low_th:.2f}%"},
        {"kid": "K-04", "name": "转化率CVR恢复", "passed": k4_pass,
         "actual": f"恢复CVR {pr['cvr_pct']:.2f}%（基线{k4_rel:.1f}%）/ D8-D14 {pr2['cvr_pct']:.2f}%（{k4_d2_rel:.1f}%）",
         "thresh": f"恢复CVR>={k4_cvr_th:.2f}% 且 D8-D14>={k4_d2_th:.2f}%"},
        {"kid": "K-05", "name": "有效退货率回落", "passed": k5_pass,
         "actual": f"恢复退货率{rr_['ret_rate_pct']:.2f}%（D8-D14 {rr2['ret_rate_pct']:.2f}%）",
         "thresh": f"恢复退货率<={k5_th:.2f}%"},
        {"kid": "K-06", "name": "合作门店客诉闭环", "passed": k6_pass,
         "actual": f"日均{str_['daily_tickets']:.2f}单 / 48h闭环{str_['closed_48h_pct']:.1f}% / CSAT {str_['avg_csat']:.2f}",
         "thresh": f"日均<={k6_daily_th:.2f} 且 48h闭环>=90.0% 且 CSAT>=4.40"},
    ]
    pass_cnt = sum(1 for k in k_results if k["passed"])
    assert k1_pass and k2_pass and k4_pass, f"Expected K1/K2/K4 pass: {k_results}"
    assert (not k3_pass) and (not k5_pass) and (not k6_pass), f"Expected K3/K5/K6 fail: {k_results}"
    verdict = "部分生效-持续监测（维持二级监测14天，分级解禁推广）"

    # --- 6) 双币财务损益与干预ROI（爆发期+恢复14天合并口径） ---
    inv_tot_usd = sum2(x["usd"] for x in inv_rows)
    inv_tot_cny = sum2(x["cny"] for x in inv_rows)
    online_cs_loss_usd = sum2([ro["tot_cost_usd"], rr_["tot_cost_usd"]])
    online_cs_loss_cny = usd_to_cny(online_cs_loss_usd)
    store_loss_usd = sum2([store_agg["ALL"]["爆发处置期"]["cost_usd"], store_agg["ALL"]["恢复14天"]["cost_usd"]])
    store_loss_cny = usd_to_cny(store_loss_usd)
    grand_crisis_cost_usd = sum2([online_cs_loss_usd, store_loss_usd, inv_tot_usd])
    grand_crisis_cost_cny = usd_to_cny(grand_crisis_cost_usd)

    online_saved_cnt = ro["saved_cnt"] + rr_["saved_cnt"]
    online_saved_gmv_usd = sum2([ro["saved_gmv_usd"], rr_["saved_gmv_usd"]])
    online_saved_cost_usd = sum2([ro["save_cost_usd"], rr_["save_cost_usd"]])
    store_saved_cnt = store_agg["ALL"]["爆发处置期"]["saved_buckle_cnt"] + store_agg["ALL"]["恢复14天"]["saved_buckle_cnt"]
    store_saved_gmv_usd = sum2([store_agg["ALL"]["爆发处置期"]["saved_gmv_usd"], store_agg["ALL"]["恢复14天"]["saved_gmv_usd"]])
    store_saved_cost_usd = sum2([store_agg["ALL"]["爆发处置期"]["saved_cost_usd"], store_agg["ALL"]["恢复14天"]["saved_cost_usd"]])

    tot_saved_cnt = online_saved_cnt + store_saved_cnt
    tot_saved_gmv_usd = sum2([online_saved_gmv_usd, store_saved_gmv_usd])
    tot_avoid_ship_usd = f2(tot_saved_cnt * SKU_MAP["CS-200"]["rev_ship"])
    tot_avoid_gross_usd = sum2([tot_saved_gmv_usd, tot_avoid_ship_usd])
    tot_saved_sub_cost_usd = sum2([online_saved_cost_usd, store_saved_cost_usd])
    net_salvage_usd = f2(tot_avoid_gross_usd - tot_saved_sub_cost_usd - inv_tot_usd)
    salvage_spend_ratio = round(tot_saved_gmv_usd / inv_tot_usd, 2)
    net_roi = round(net_salvage_usd / inv_tot_usd, 2)

    return {
        "s_rows": s_rows, "p_rows": p_rows, "ret_rows": ret_rows,
        "st_daily": st_daily, "st_tickets": st_tickets, "inv_rows": inv_rows,
        "sent_by_key": sent_by_key, "sent_by_src": sent_by_src,
        "peak_day": peak_day, "peak_vol": peak_vol,
        "reddit_d27_vol": reddit_d27["total"], "reddit_d27_neg": reddit_d27["neg"],
        "plat_agg": plat_agg, "ret_agg": ret_agg, "store_agg": store_agg,
        "k_results": k_results, "pass_cnt": pass_cnt, "verdict": verdict,
        "k_metrics": {
            "k1_drop_pct": k1_drop, "k1_mult": k1_mult,
            "k2_neg_th": k2_neg_th, "k2_d2_th": k2_d2_th, "k2_nsr_th": k2_nsr_th,
            "k3_rate_th": k3_rate_th, "k3_low_th": k3_low_th,
            "k4_cvr_th": k4_cvr_th, "k4_d2_th": k4_d2_th, "k4_rel_pct": k4_rel, "k4_d2_rel_pct": k4_d2_rel,
            "k5_th": k5_th, "k6_daily_th": k6_daily_th,
        },
        "finance": {
            "inv_tot_usd": inv_tot_usd, "inv_tot_cny": inv_tot_cny,
            "online_cs_loss_usd": online_cs_loss_usd, "online_cs_loss_cny": online_cs_loss_cny,
            "store_loss_usd": store_loss_usd, "store_loss_cny": store_loss_cny,
            "grand_crisis_cost_usd": grand_crisis_cost_usd, "grand_crisis_cost_cny": grand_crisis_cost_cny,
            "online_saved_cnt": online_saved_cnt, "store_saved_cnt": store_saved_cnt,
            "tot_saved_cnt": tot_saved_cnt,
            "tot_saved_gmv_usd": tot_saved_gmv_usd, "tot_saved_gmv_cny": usd_to_cny(tot_saved_gmv_usd),
            "tot_avoid_ship_usd": tot_avoid_ship_usd,
            "tot_avoid_gross_usd": tot_avoid_gross_usd, "tot_avoid_gross_cny": usd_to_cny(tot_avoid_gross_usd),
            "tot_saved_sub_cost_usd": tot_saved_sub_cost_usd,
            "net_salvage_usd": net_salvage_usd, "net_salvage_cny": usd_to_cny(net_salvage_usd),
            "salvage_spend_ratio": salvage_spend_ratio, "net_roi": net_roi,
            "excluded_dup_total": sum(1 for x in ret_rows if x["status"] == "重复撤销剔除"),
            "excluded_dup_cs200": sum(1 for x in ret_rows if x["status"] == "重复撤销剔除" and x["sku"] == "CS-200"),
        },
    }


E = compute_engine_from_disk()


# ============ 8. 生成 10-Sheet 公式驱动交付工作簿 ============
def build_deliverable():
    wb = openpyxl.Workbook()
    fcache = {}

    # 预先创建10个Sheet占位
    ws1 = wb.active
    ws1.title = "汇总指标与K判定"
    ws2 = wb.create_sheet("舆情声量与情感分析")
    ws3 = wb.create_sheet("评分转化与对照组分析")
    ws4 = wb.create_sheet("退货归因与损益ROI")
    ws5 = wb.create_sheet("合作门店客诉复盘")
    ws6 = wb.create_sheet("分渠道策略与行动清单")
    ws7 = wb.create_sheet("明细_舆情监测日报")
    ws8 = wb.create_sheet("明细_双平台日度经营")
    ws9 = wb.create_sheet("明细_退货流水")
    ws10 = wb.create_sheet("明细_合作门店工单")

    # ------------------------------------------------------------
    # Sheet 7: 明细_舆情监测日报 (rows 4..131)
    # ------------------------------------------------------------
    write_title(ws7, "明细_舆情监测日报（128行，带公式校验合计与期间标签）", 13)
    put_note(ws7, 2, "D列总声量=E+F+G公式核验，L/M列由A列日期自动映射期间与细分时段，供前序分析表SUMIFS动态引用。", 13)
    s7_rows = []
    for idx, r in enumerate(E["s_rows"]):
        rr = 4 + idx
        nsr_v = round((r["pos"] - r["neg"]) / r["total"], 4)
        s7_rows.append([
            r["date"], r["source"], r["sku"],
            (f"=E{rr}+F{rr}+G{rr}", r["total"]),
            r["pos"], r["neu"], r["neg"], r["eng"], r["hot"], r["remark"],
            (f"=ROUND((E{rr}-G{rr})/D{rr},4)", nsr_v),
            (f'=IF(A{rr}<="2026-02-10","基线期",IF(A{rr}<="2026-02-18","爆发处置期","恢复14天"))', r["period"]),
            (f'=IF(A{rr}<="2026-02-10","基线期",IF(A{rr}<="2026-02-18","爆发处置期",IF(A{rr}<="2026-02-25","恢复D1-D7","恢复D8-D14")))', r["subperiod"]),
        ])
    s7_end = write_table(
        ws7, 3,
        ["监测日期UTC", "渠道来源", "关联SKU", "总提及声量", "正面声量", "中性声量", "负面声量",
         "互动量", "高热预警", "备注说明", "净情感NSR", "期间", "细分时段"],
        s7_rows, widths=[12, 28, 9, 11, 9, 9, 9, 10, 13, 34, 10, 12, 12],
        fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 11: "0.0%"},
        formula_cache=fcache, sheet_name="明细_舆情监测日报",
    )

    # ------------------------------------------------------------
    # Sheet 8: 明细_双平台日度经营 (rows 4..195)
    # ------------------------------------------------------------
    write_title(ws8, "明细_双平台日度经营（192行，含公式CVR与新增评论加权均分）", 16)
    put_note(ws8, 2, "M/N/O/P列由Excel公式动态计算当日转化率、新增评论均分及期间/细分时段标签。", 16)
    s8_rows = []
    for idx, r in enumerate(E["p_rows"]):
        rr = 4 + idx
        cvr_v = round(r["orders"] / r["uv"], 4) if r["uv"] else 0.0
        rat_v = round(r["star_sum"] / r["new_revs"], 2) if r["new_revs"] else 0.0
        s8_rows.append([
            r["date"], r["platform"], r["sku"], r["sku_name"], r["role"],
            r["uv"], r["orders"], r["delivered"], r["gmv_usd"], r["new_revs"], r["low_star"], r["star_sum"],
            (f"=IF(F{rr}>0,ROUND(G{rr}/F{rr},4),0)", cvr_v),
            (f"=IF(J{rr}>0,ROUND(L{rr}/J{rr},2),0)", rat_v),
            (f'=IF(A{rr}<="2026-02-10","基线期",IF(A{rr}<="2026-02-18","爆发处置期","恢复14天"))', r["period"]),
            (f'=IF(A{rr}<="2026-02-10","基线期",IF(A{rr}<="2026-02-18","爆发处置期",IF(A{rr}<="2026-02-25","恢复D1-D7","恢复D8-D14")))', r["subperiod"]),
        ])
    s8_end = write_table(
        ws8, 3,
        ["日期UTC", "平台渠道", "SKU编码", "商品名称", "产品角色", "UV", "订单数", "妥投数",
         "GMV_USD", "新增评论数", "1-2星差评数", "评论星级总和", "日CVR", "当日评均分", "期间", "细分时段"],
        s8_rows, widths=[12, 16, 10, 16, 10, 9, 9, 9, 12, 11, 12, 12, 9, 11, 12, 12],
        fmts={6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "#,##0.00", 10: "#,##0", 11: "#,##0", 12: "#,##0", 13: "0.00%", 14: "0.00"},
        formula_cache=fcache, sheet_name="明细_双平台日度经营",
    )

    # ------------------------------------------------------------
    # Sheet 9: 明细_退货流水 (rows 4..s9_end)
    # ------------------------------------------------------------
    write_title(ws9, f"明细_退货与安抚保留流水（{len(E['ret_rows'])}条，含剔除与保留规则标识公式）", 18)
    put_note(ws9, 2, "M/N/O/P/Q/R列由Excel公式动态判定有效退货/挽回保留/剔除状态与双币成本（USD×7.10）。", 18)
    s9_rows = []
    for idx, r in enumerate(E["ret_rows"]):
        rr = 4 + idx
        ret_flag = "有效退货" if (r["status"] == "有效计入" and r["disp"] != "引导自操保留订单") else "不计退货"
        save_flag = "挽回保留" if (r["status"] == "有效计入" and r["disp"] == "引导自操保留订单") else "否"
        tot_u = f2(r["refund_usd"] + r["goodwill_usd"] + r["ship_replace_usd"]) if r["status"] == "有效计入" else 0.00
        tot_c = usd_to_cny(tot_u)
        s9_rows.append([
            r["ret_id"], r["date"], r["platform"], r["sku"], r["order_amt"], r["reason"], r["is_buckle"],
            r["status"], r["disp"], r["refund_usd"], r["goodwill_usd"], r["ship_replace_usd"],
            (f'=IF(AND(H{rr}="有效计入",I{rr}<>"引导自操保留订单"),"有效退货","不计退货")', ret_flag),
            (f'=IF(AND(H{rr}="有效计入",I{rr}="引导自操保留订单"),"挽回保留","否")', save_flag),
            (f'=IF(H{rr}="有效计入",ROUND(J{rr}+K{rr}+L{rr},2),0)', tot_u),
            (f"=ROUND(O{rr}*7.1,2)", tot_c),
            (f'=IF(B{rr}<="2026-02-10","基线期",IF(B{rr}<="2026-02-18","爆发处置期","恢复14天"))', r["period"]),
            (f'=IF(B{rr}<="2026-02-10","基线期",IF(B{rr}<="2026-02-18","爆发处置期",IF(B{rr}<="2026-02-25","恢复D1-D7","恢复D8-D14")))', r["subperiod"]),
        ])
    s9_end = write_table(
        ws9, 3,
        ["退货单号", "申请日期UTC", "平台渠道", "SKU编码", "订单额USD", "退货原因", "卡扣误报关联",
         "核验状态", "处置方式", "退款USD", "善意补偿USD", "补寄逆向USD",
         "计入退货标识", "保留订单标识", "有效总成本USD", "有效总成本CNY", "期间", "细分时段"],
        s9_rows, widths=[11, 12, 16, 10, 11, 18, 13, 13, 19, 11, 12, 12, 13, 13, 13, 13, 12, 12],
        fmts={5: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 15: "#,##0.00", 16: "#,##0.00"},
        formula_cache=fcache, sheet_name="明细_退货流水",
    )

    # ------------------------------------------------------------
    # Sheet 10: 明细_合作门店工单 (rows 4..s10_end)
    # ------------------------------------------------------------
    write_title(ws10, f"明细_合作门店客诉工单（{len(E['st_tickets'])}单，LA-P01 / NY-P01 / SEA-P01）", 20)
    put_note(ws10, 2, "P/Q/R/S/T列由公式自动计算48h闭环标识、门店挽回保留标识、CNY成本及期间归属。", 20)
    s10_rows = []
    for idx, t in enumerate(E["st_tickets"]):
        rr = 4 + idx
        c48 = "是" if t["close_h"] <= 48.0 else "否"
        s_save = "门店挽回保留" if (t["outcome"] in ("现场演示消除疑虑-保留", "免费更换配件-保留") and t["is_buckle"] == "是") else "否"
        c_cny = usd_to_cny(t["cost_usd"])
        s10_rows.append([
            t["ticket_id"], t["store_id"], t["date"], t["sku"], t["buyer_source"], t["problem_type"],
            t["is_buckle"], t["outcome"], t["resp_h"], t["close_h"], t["csat"], t["cost_usd"], t["order_amt"],
            t["root"], t["status"],
            (f'=IF(J{rr}<=48,"是","否")', c48),
            (f'=IF(AND(OR(H{rr}="现场演示消除疑虑-保留",H{rr}="免费更换配件-保留"),G{rr}="是"),"门店挽回保留","否")', s_save),
            (f"=ROUND(L{rr}*7.1,2)", c_cny),
            (f'=IF(C{rr}<="2026-02-10","基线期",IF(C{rr}<="2026-02-18","爆发处置期","恢复14天"))', t["period"]),
            (f'=IF(C{rr}<="2026-02-10","基线期",IF(C{rr}<="2026-02-18","爆发处置期",IF(C{rr}<="2026-02-25","恢复D1-D7","恢复D8-D14")))', t["subperiod"]),
        ])
    s10_end = write_table(
        ws10, 3,
        ["工单ID", "门店代码", "登记日期UTC", "SKU", "客诉来源", "问题分类", "卡扣误报",
         "处理结果", "响应h", "闭环h", "CSAT", "直出成本USD", "关联订单USD", "根因归类", "当前状态",
         "48h闭环", "门店误报挽回", "直出成本CNY", "期间", "细分时段"],
        s10_rows, widths=[10, 9, 12, 9, 20, 17, 9, 21, 8, 8, 8, 12, 12, 24, 11, 9, 13, 12, 12, 12],
        fmts={9: "0.0", 10: "0.0", 11: "0.0", 12: "#,##0.00", 13: "#,##0.00", 18: "#,##0.00"},
        formula_cache=fcache, sheet_name="明细_合作门店工单",
    )

    # ------------------------------------------------------------
    # Sheet 2: 舆情声量与情感分析 (引用 Sheet 7)
    # ------------------------------------------------------------
    write_title(ws2, "舆情声量回落与情感修复趋势分析（由明细_舆情监测日报SUMIFS汇总）", 9)
    put_note(ws2, 2, "表2A展示整体三期间及恢复分段（D1-D7/D8-D14）走势；表2B展示4大监测来源结构分化与02-27 Reddit长尾扰动识别。", 9)

    ws2.cell(row=4, column=1, value="表2A：整体舆情声量与情感修复矩阵（分母=期间总提及声量）").font = SECT_FONT
    t2a_defs = [
        ("基线期", 10, "L", "2026-02-01~02-10"),
        ("爆发处置期", 8, "L", "2026-02-11~02-18"),
        ("恢复14天", 14, "L", "2026-02-19~03-04"),
        ("恢复D1-D7", 7, "M", "2026-02-19~02-25"),
        ("恢复D8-D14", 7, "M", "2026-02-26~03-04"),
    ]
    t2a_rows = []
    t2a_row_map = {}
    for idx, (pname, days, pcol, drange) in enumerate(t2a_defs):
        rr = 6 + idx
        t2a_row_map[pname] = rr
        sv = E["sent_by_key"][pname]
        t2a_rows.append([
            pname, drange, days,
            (f"=SUMIFS(明细_舆情监测日报!$D$4:$D${s7_end},明细_舆情监测日报!${pcol}$4:${pcol}${s7_end},A{rr})", sv["total"]),
            (f"=ROUND(D{rr}/C{rr},1)", sv["daily_avg"]),
            (f"=SUMIFS(明细_舆情监测日报!$E$4:$E${s7_end},明细_舆情监测日报!${pcol}$4:${pcol}${s7_end},A{rr})", sv["pos"]),
            (f"=SUMIFS(明细_舆情监测日报!$F$4:$F${s7_end},明细_舆情监测日报!${pcol}$4:${pcol}${s7_end},A{rr})", sv["neu"]),
            (f"=SUMIFS(明细_舆情监测日报!$G$4:$G${s7_end},明细_舆情监测日报!${pcol}$4:${pcol}${s7_end},A{rr})", sv["neg"]),
            (f"=ROUND(H{rr}/D{rr},4)", round(sv["neg_pct"] / 100.0, 4)),
            (f"=ROUND((F{rr}-H{rr})/D{rr},4)", round(sv["nsr_pct"] / 100.0, 4)),
        ])
    r2_end = write_table(
        ws2, 5,
        ["期间阶段", "日期范围", "天数", "总提及声量", "日均声量", "正面声量", "中性声量", "负面声量", "负面占比", "净情感NSR"],
        t2a_rows, widths=[14, 18, 7, 12, 11, 11, 11, 11, 11, 11],
        fmts={4: "#,##0", 5: "0.0", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "0.00%", 10: "+0.00%;-0.00%;0.00%"},
        formula_cache=fcache, sheet_name="舆情声量与情感分析",
    )

    r2b_start = r2_end + 2
    ws2.cell(row=r2b_start, column=1, value="表2B：4大声量来源分期修复明细（验证TikTok快修复与Reddit/Amazon长尾差异）").font = SECT_FONT
    t2b_rows = []
    idx_2b = 0
    for src in SOURCES:
        for pname, days, pcol, _ in [("基线期", 10, "L", ""), ("爆发处置期", 8, "L", ""), ("恢复14天", 14, "L", "")]:
            rr = r2b_start + 2 + idx_2b
            sv = E["sent_by_src"][src][pname]
            t2b_rows.append([
                src, pname, days,
                (f"=SUMIFS(明细_舆情监测日报!$D$4:$D${s7_end},明细_舆情监测日报!$B$4:$B${s7_end},A{rr},明细_舆情监测日报!${pcol}$4:${pcol}${s7_end},B{rr})", sv["total"]),
                (f"=ROUND(D{rr}/C{rr},1)", sv["daily_avg"]),
                (f"=SUMIFS(明细_舆情监测日报!$E$4:$E${s7_end},明细_舆情监测日报!$B$4:$B${s7_end},A{rr},明细_舆情监测日报!${pcol}$4:${pcol}${s7_end},B{rr})", sv["pos"]),
                (f"=SUMIFS(明细_舆情监测日报!$G$4:$G${s7_end},明细_舆情监测日报!$B$4:$B${s7_end},A{rr},明细_舆情监测日报!${pcol}$4:${pcol}${s7_end},B{rr})", sv["neg"]),
                (f"=ROUND(G{rr}/D{rr},4)", round(sv["neg_pct"] / 100.0, 4)),
                (f"=ROUND((F{rr}-G{rr})/D{rr},4)", round(sv["nsr_pct"] / 100.0, 4)),
            ])
            idx_2b += 1
    write_table(
        ws2, r2b_start + 1,
        ["渠道来源", "期间", "天数", "总提及声量", "日均声量", "正面声量", "负面声量", "负面占比", "净情感NSR"],
        t2b_rows, widths=[28, 13, 7, 12, 11, 11, 11, 11, 11],
        fmts={4: "#,##0", 5: "0.0", 6: "#,##0", 7: "#,##0", 8: "0.00%", 9: "+0.00%;-0.00%;0.00%"},
        formula_cache=fcache, sheet_name="舆情声量与情感分析",
    )

    # ------------------------------------------------------------
    # Sheet 3: 评分转化与对照组分析 (引用 Sheet 8)
    # ------------------------------------------------------------
    write_title(ws3, "双平台评分、低星差评、转化率恢复与对照组归因分析（SUMIFS实时联动）", 12)
    put_note(ws3, 2, "表3A为CS-200合并与分平台（Amazon US vs TikTok Shop US）走势；表3B为BB-1000与MB-300对照组同期对比，确认事件特异性滞后。", 12)

    ws3.cell(row=4, column=1, value="表3A：危机主品 CS-200 双平台合并及分平台表现").font = SECT_FONT
    t3a_rows = []
    t3a_map = {}
    idx_3a = 0
    for scope in ("ALL", "Amazon US", "TikTok Shop US"):
        for pname, pcol in [("基线期", "O"), ("爆发处置期", "O"), ("恢复14天", "O"), ("恢复D1-D7", "P"), ("恢复D8-D14", "P")]:
            rr = 6 + idx_3a
            t3a_map[(scope, pname)] = rr
            pv = E["plat_agg"]["CS-200"][scope][pname]
            plat_cond = "" if scope == "ALL" else f',明细_双平台日度经营!$B$4:$B${s8_end},B{rr}'
            t3a_rows.append([
                "CS-200", scope, pname,
                (f'=SUMIFS(明细_双平台日度经营!$F$4:$F${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_cond},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["uv"]),
                (f'=SUMIFS(明细_双平台日度经营!$G$4:$G${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_cond},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["orders"]),
                (f'=SUMIFS(明细_双平台日度经营!$H$4:$H${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_cond},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["delivered"]),
                (f'=SUMIFS(明细_双平台日度经营!$I$4:$I${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_cond},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["gmv_usd"]),
                (f"=ROUND(G{rr}*7.1,2)", pv["gmv_cny"]),
                (f"=ROUND(E{rr}/D{rr},4)", round(pv["cvr_pct"] / 100.0, 4)),
                (f'=SUMIFS(明细_双平台日度经营!$J$4:$J${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_cond},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["new_revs"]),
                (f'=SUMIFS(明细_双平台日度经营!$K$4:$K${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_cond},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["low_star"]),
                (f'=SUMIFS(明细_双平台日度经营!$L$4:$L${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_cond},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["star_sum"]),
                (f"=ROUND(L{rr}/J{rr},2)", pv["avg_rating"]),
                (f"=ROUND(K{rr}/J{rr},4)", round(pv["low_star_pct"] / 100.0, 4)),
            ])
            idx_3a += 1
    r3a_end = write_table(
        ws3, 5,
        ["SKU", "平台口径", "期间", "访客UV", "支付订单", "妥投订单", "GMV_USD", "GMV_CNY",
         "转化率CVR", "新增评论", "1-2星数", "星级总和", "加权均分", "1-2星占比"],
        t3a_rows, widths=[9, 15, 13, 11, 10, 10, 14, 14, 11, 10, 10, 10, 10, 11],
        fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "#,##0.00", 8: "#,##0.00",
              9: "0.00%", 10: "#,##0", 11: "#,##0", 12: "#,##0", 13: "0.00", 14: "0.00%"},
        formula_cache=fcache, sheet_name="评分转化与对照组分析",
    )

    r3b_start = r3a_end + 2
    ws3.cell(row=r3b_start, column=1, value="表3B：对照组（BB-1000 轻便婴儿车 & MB-300 新生儿提篮）双平台合并对比").font = SECT_FONT
    t3b_rows = []
    idx_3b = 0
    for sku in ("BB-1000", "MB-300"):
        for pname, pcol in [("基线期", "O"), ("爆发处置期", "O"), ("恢复14天", "O")]:
            rr = r3b_start + 2 + idx_3b
            pv = E["plat_agg"][sku]["ALL"][pname]
            t3b_rows.append([
                sku, SKU_MAP[sku]["name"], pname,
                (f'=SUMIFS(明细_双平台日度经营!$F$4:$F${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["uv"]),
                (f'=SUMIFS(明细_双平台日度经营!$G$4:$G${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["orders"]),
                (f'=SUMIFS(明细_双平台日度经营!$H$4:$H${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["delivered"]),
                (f"=ROUND(E{rr}/D{rr},4)", round(pv["cvr_pct"] / 100.0, 4)),
                (f'=SUMIFS(明细_双平台日度经营!$J$4:$J${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["new_revs"]),
                (f'=SUMIFS(明细_双平台日度经营!$K$4:$K${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["low_star"]),
                (f'=SUMIFS(明细_双平台日度经营!$L$4:$L${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr},明细_双平台日度经营!${pcol}$4:${pcol}${s8_end},C{rr})', pv["star_sum"]),
                (f"=ROUND(J{rr}/H{rr},2)", pv["avg_rating"]),
                (f"=ROUND(I{rr}/H{rr},4)", round(pv["low_star_pct"] / 100.0, 4)),
            ])
            idx_3b += 1
    write_table(
        ws3, r3b_start + 1,
        ["SKU", "商品名称", "期间", "访客UV", "支付订单", "妥投订单", "转化率CVR",
         "新增评论", "1-2星数", "星级总和", "加权均分", "1-2星占比"],
        t3b_rows, widths=[9, 16, 13, 11, 10, 10, 11, 10, 10, 10, 10, 11],
        fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "0.00%", 8: "#,##0", 9: "#,##0", 10: "#,##0", 11: "0.00", 12: "0.00%"},
        formula_cache=fcache, sheet_name="评分转化与对照组分析",
    )

    # ------------------------------------------------------------
    # Sheet 4: 退货归因与损益ROI (引用 Sheet 8 / 9 / 10 + 12项专项投入)
    # ------------------------------------------------------------
    write_title(ws4, "退货率归因对比、危机显性赔付损益与处置干预ROI精算（USD主核算 / 7.10对照）", 13)
    put_note(ws4, 2, "表4A自动剔除'重复撤销剔除'与'引导自操保留订单'计算有效退货率；表4B列示12项专项投入；表4C汇总显性危机成本、挽回GMV与净ROI。", 13)

    ws4.cell(row=4, column=1, value="表4A：CS-200（含分平台）与对照组有效退货率、误报拆分与安抚保留汇总").font = SECT_FONT
    t4a_defs = [
        ("CS-200", "ALL", "基线期", "Q"), ("CS-200", "ALL", "爆发处置期", "Q"), ("CS-200", "ALL", "恢复14天", "Q"),
        ("CS-200", "ALL", "恢复D1-D7", "R"), ("CS-200", "ALL", "恢复D8-D14", "R"),
        ("CS-200", "Amazon US", "恢复14天", "Q"), ("CS-200", "TikTok Shop US", "恢复14天", "Q"),
        ("BB-1000", "ALL", "基线期", "Q"), ("BB-1000", "ALL", "爆发处置期", "Q"), ("BB-1000", "ALL", "恢复14天", "Q"),
        ("MB-300", "ALL", "基线期", "Q"), ("MB-300", "ALL", "爆发处置期", "Q"), ("MB-300", "ALL", "恢复14天", "Q"),
    ]
    t4a_rows = []
    t4a_map = {}
    for idx, (sku, scope, pname, rcol) in enumerate(t4a_defs):
        rr = 6 + idx
        t4a_map[(sku, scope, pname)] = rr
        rv = E["ret_agg"][sku][scope][pname]
        pcol_s8 = "O" if rcol == "Q" else "P"
        plat_s8 = "" if scope == "ALL" else f',明细_双平台日度经营!$B$4:$B${s8_end},B{rr}'
        plat_s9 = "" if scope == "ALL" else f',明细_退货流水!$C$4:$C${s9_end},B{rr}'
        t4a_rows.append([
            sku, scope, pname,
            (f'=SUMIFS(明细_双平台日度经营!$H$4:$H${s8_end},明细_双平台日度经营!$C$4:$C${s8_end},A{rr}{plat_s8},明细_双平台日度经营!${pcol_s8}$4:${pcol_s8}${s8_end},C{rr})', rv["delivered"]),
            (f'=COUNTIFS(明细_退货流水!$D$4:$D${s9_end},A{rr}{plat_s9},明细_退货流水!${rcol}$4:${rcol}${s9_end},C{rr},明细_退货流水!$M$4:$M${s9_end},"有效退货")', rv["valid_ret_cnt"]),
            (f'=COUNTIFS(明细_退货流水!$D$4:$D${s9_end},A{rr}{plat_s9},明细_退货流水!${rcol}$4:${rcol}${s9_end},C{rr},明细_退货流水!$M$4:$M${s9_end},"有效退货",明细_退货流水!$G$4:$G${s9_end},"是")', rv["buckle_ret_cnt"]),
            (f"=ROUND(E{rr}/D{rr},4)", round(rv["ret_rate_pct"] / 100.0, 4)),
            (f"=ROUND(F{rr}/D{rr},4)", round(rv["buckle_ret_rate_pct"] / 100.0, 4)),
            (f'=COUNTIFS(明细_退货流水!$D$4:$D${s9_end},A{rr}{plat_s9},明细_退货流水!${rcol}$4:${rcol}${s9_end},C{rr},明细_退货流水!$N$4:$N${s9_end},"挽回保留")', rv["saved_cnt"]),
            (f'=COUNTIFS(明细_退货流水!$D$4:$D${s9_end},A{rr}{plat_s9},明细_退货流水!${rcol}$4:${rcol}${s9_end},C{rr},明细_退货流水!$H$4:$H${s9_end},"重复撤销剔除")', rv["excluded_cnt"]),
            (f'=SUMIFS(明细_退货流水!$O$4:$O${s9_end},明细_退货流水!$D$4:$D${s9_end},A{rr}{plat_s9},明细_退货流水!${rcol}$4:${rcol}${s9_end},C{rr})', rv["tot_cost_usd"]),
            (f"=ROUND(K{rr}*7.1,2)", rv["tot_cost_cny"]),
            (f'=SUMIFS(明细_退货流水!$E$4:$E${s9_end},明细_退货流水!$D$4:$D${s9_end},A{rr}{plat_s9},明细_退货流水!${rcol}$4:${rcol}${s9_end},C{rr},明细_退货流水!$N$4:$N${s9_end},"挽回保留")', rv["saved_gmv_usd"]),
        ])
    r4a_end = write_table(
        ws4, 5,
        ["SKU", "平台口径", "期间", "妥投订单数", "有效退货单", "卡扣误报退货", "有效退货率",
         "卡扣误报退货率", "自操保留单", "剔除重复单", "线上赔付成本USD", "线上赔付成本CNY", "线上挽回GMV_USD"],
        t4a_rows, widths=[9, 15, 13, 11, 11, 13, 11, 14, 11, 11, 15, 15, 15],
        fmts={4: "#,##0", 5: "#,##0", 6: "#,##0", 7: "0.00%", 8: "0.00%", 9: "#,##0", 10: "#,##0",
              11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00"},
        formula_cache=fcache, sheet_name="退货归因与损益ROI",
    )

    # 表4B: 12项专项处置投入明细
    r4b_title = r4a_end + 2
    ws4.cell(row=r4b_title, column=1, value="表4B：2026 Q1 危机专项干预投入明细（12项，对应附件04）").font = SECT_FONT
    inv_start_r = r4b_title + 2
    t4b_rows = []
    for idx, inv in enumerate(E["inv_rows"]):
        rr = inv_start_r + idx
        t4b_rows.append([
            inv["inv_id"], inv["date"], inv["owner"], inv["cat"], inv["desc"],
            inv["usd"], (f"=ROUND(F{rr}*7.1,2)", inv["cny"])
        ])
    inv_end_r = inv_start_r + len(t4b_rows) - 1
    fin = E["finance"]
    t4b_rows.append([
        "合计", "-", "全渠道/门店", "12项专项投入总计", "专项监测、检测、内容投流与门店物料总投入",
        (f"=SUM(F{inv_start_r}:F{inv_end_r})", fin["inv_tot_usd"]),
        (f"=SUM(G{inv_start_r}:G{inv_end_r})", fin["inv_tot_cny"]),
    ])
    r4b_end = write_table(
        ws4, r4b_title + 1,
        ["费用ID", "日期", "归属范围", "费用类别", "专项投入说明", "支出金额USD", "折算CNY"],
        t4b_rows, widths=[9, 12, 18, 17, 50, 14, 14],
        fmts={6: "#,##0.00", 7: "#,##0.00"}, bold_last=True,
        formula_cache=fcache, sheet_name="退货归因与损益ROI",
    )

    # 表4C: 危机处置显性损益与干预ROI核算（在合作门店明细写完后亦可引用；此处先用动态引用Sheet10范围!）
    r4c_title = r4b_end + 2
    ws4.cell(row=r4c_title, column=1, value="表4C：CS-200 危机期（爆发8天+恢复14天）综合损益与挽回ROI精算").font = SECT_FONT
    r_out_4a = t4a_map[("CS-200", "ALL", "爆发处置期")]
    r_rec_4a = t4a_map[("CS-200", "ALL", "恢复14天")]
    r_inv_tot = r4b_end
    # Sheet10 门店爆发+恢复成本 & 挽回订单公式
    f_st_cost = f'=SUMIFS(明细_合作门店工单!$L$4:$L${s10_end},明细_合作门店工单!$S$4:$S${s10_end},"爆发处置期")+SUMIFS(明细_合作门店工单!$L$4:$L${s10_end},明细_合作门店工单!$S$4:$S${s10_end},"恢复14天")'
    f_st_saved_cnt = f'=COUNTIFS(明细_合作门店工单!$Q$4:$Q${s10_end},"门店挽回保留",明细_合作门店工单!$S$4:$S${s10_end},"爆发处置期")+COUNTIFS(明细_合作门店工单!$Q$4:$Q${s10_end},"门店挽回保留",明细_合作门店工单!$S$4:$S${s10_end},"恢复14天")'
    f_st_saved_gmv = f'=SUMIFS(明细_合作门店工单!$M$4:$M${s10_end},明细_合作门店工单!$Q$4:$Q${s10_end},"门店挽回保留",明细_合作门店工单!$S$4:$S${s10_end},"爆发处置期")+SUMIFS(明细_合作门店工单!$M$4:$M${s10_end},明细_合作门店工单!$Q$4:$Q${s10_end},"门店挽回保留",明细_合作门店工单!$S$4:$S${s10_end},"恢复14天")'
    f_st_saved_cost = f'=SUMIFS(明细_合作门店工单!$L$4:$L${s10_end},明细_合作门店工单!$Q$4:$Q${s10_end},"门店挽回保留",明细_合作门店工单!$S$4:$S${s10_end},"爆发处置期")+SUMIFS(明细_合作门店工单!$L$4:$L${s10_end},明细_合作门店工单!$Q$4:$Q${s10_end},"门店挽回保留",明细_合作门店工单!$S$4:$S${s10_end},"恢复14天")'
    f_onl_saved_cost = f'=SUMIFS(明细_退货流水!$O$4:$O${s9_end},明细_退货流水!$D$4:$D${s9_end},"CS-200",明细_退货流水!$N$4:$N${s9_end},"挽回保留",明细_退货流水!$Q$4:$Q${s9_end},"爆发处置期")+SUMIFS(明细_退货流水!$O$4:$O${s9_end},明细_退货流水!$D$4:$D${s9_end},"CS-200",明细_退货流水!$N$4:$N${s9_end},"挽回保留",明细_退货流水!$Q$4:$Q${s9_end},"恢复14天")'

    r4c_start = r4c_title + 2  # first data row
    r_onl_loss = r4c_start
    r_st_loss = r4c_start + 1
    r_sp_inv = r4c_start + 2
    r_tot_cost = r4c_start + 3
    r_sav_cnt = r4c_start + 4
    r_sav_gmv = r4c_start + 5
    r_av_ship = r4c_start + 6
    r_sub_cost = r4c_start + 7
    r_net_salv = r4c_start + 8
    r_roi_gmv = r4c_start + 9
    r_roi_net = r4c_start + 10

    t4c_rows = [
        ["CS-200线上赔付及保留总支出（爆发+恢复）",
         (f"=ROUND(K{r_out_4a}+K{r_rec_4a},2)", fin["online_cs_loss_usd"]),
         (f"=ROUND(B{r_onl_loss}*7.1,2)", fin["online_cs_loss_cny"]),
         "含退款+善意+补寄及逆向物流（不含已剔除重复单）"],
        ["合作门店直出赔付及补贴支出（爆发+恢复）",
         (f_st_cost, fin["store_loss_usd"]),
         (f"=ROUND(B{r_st_loss}*7.1,2)", fin["store_loss_cny"]),
         "LA/NY/SEA门店直接退款及补贴（不含转线上售后防重算）"],
        ["危机专项干预投入（12项合计）",
         (f"=F{r_inv_tot}", fin["inv_tot_usd"]),
         (f"=ROUND(B{r_sp_inv}*7.1,2)", fin["inv_tot_cny"]),
         "第三方检测+3秒视频投流+A+改版+门店物料+辅助帽采购"],
        ["危机处置显性总成本合计",
         (f"=ROUND(SUM(B{r_onl_loss}:B{r_sp_inv}),2)", fin["grand_crisis_cost_usd"]),
         (f"=ROUND(B{r_tot_cost}*7.1,2)", fin["grand_crisis_cost_cny"]),
         "线上赔付支出 + 门店直出支出 + 专项干预投入"],
        ["安抚/门店现场挽回保留CS-200总单数（单）",
         (f"=I{r_out_4a}+I{r_rec_4a}+({f_st_saved_cnt.lstrip('=')})", fin["tot_saved_cnt"]),
         "-",
         f"线上自操保留{fin['online_saved_cnt']}单 + 门店演示/换件保留{fin['store_saved_cnt']}单"],
        ["挽回保留GMV总额（避免退款损失）",
         (f"=ROUND(M{r_out_4a}+M{r_rec_4a}+({f_st_saved_gmv.lstrip('=')}),2)", fin["tot_saved_gmv_usd"]),
         (f"=ROUND(B{r_sav_gmv}*7.1,2)", fin["tot_saved_gmv_cny"]),
         "安全座椅开箱不可二次售卖，保留1单即全额避损实付GMV"],
        ["避免逆向物流与报废处置损失（$16.50/单）",
         (f"=ROUND(B{r_sav_cnt}*16.5,2)", fin["tot_avoid_ship_usd"]),
         (f"=ROUND(B{r_av_ship}*7.1,2)", usd_to_cny(fin["tot_avoid_ship_usd"])),
         "每挽回1单免损$16.50逆向物流与报废处理费"],
        ["挽回订单附带补贴及辅助帽寄送成本",
         (f"=ROUND(({f_onl_saved_cost.lstrip('=')})+({f_st_saved_cost.lstrip('=')}),2)", fin["tot_saved_sub_cost_usd"]),
         (f"=ROUND(B{r_sub_cost}*7.1,2)", usd_to_cny(fin["tot_saved_sub_cost_usd"])),
         "线上$15券+$8辅帽寄送 + 门店挽回补贴/配件"],
        ["危机干预净挽回价值",
         (f"=ROUND(B{r_sav_gmv}+B{r_av_ship}-B{r_sub_cost}-B{r_sp_inv},2)", fin["net_salvage_usd"]),
         (f"=ROUND(B{r_net_salv}*7.1,2)", fin["net_salvage_cny"]),
         "挽回GMV + 避损逆向物流 - 挽回附带成本 - 专项干预投入"],
        ["挽回GMV对专项投入费效比（倍）",
         (f"=ROUND(B{r_sav_gmv}/B{r_sp_inv},2)", fin["salvage_spend_ratio"]),
         "-",
         "挽回GMV总额 ÷ 12项专项干预投入"],
        ["危机干预净ROI（倍）",
         (f"=ROUND(B{r_net_salv}/B{r_sp_inv},2)", fin["net_roi"]),
         "-",
         "净挽回价值 ÷ 12项专项干预投入"],
    ]
    r4c_end = write_table(
        ws4, r4c_title + 1,
        ["财务损益与ROI指标", "数值(USD/单/倍)", "折算CNY", "口径与计算逻辑说明"],
        t4c_rows, widths=[38, 18, 16, 56],
        fmts={2: "#,##0.00", 3: "#,##0.00"},
        formula_cache=fcache, sheet_name="退货归因与损益ROI",
    )
    # 修正单数行和倍数行格式
    ws4.cell(row=r_sav_cnt, column=2).number_format = "#,##0"
    ws4.cell(row=r_roi_gmv, column=2).number_format = "0.00"
    ws4.cell(row=r_roi_net, column=2).number_format = "0.00"

    # ------------------------------------------------------------
    # Sheet 5: 合作门店客诉复盘 (引用 Sheet 10)
    # ------------------------------------------------------------
    write_title(ws5, "北美合作门店（LA-P01 / NY-P01 / SEA-P01）客诉复盘与SLA闭环分析", 13)
    put_note(ws5, 2, "由明细_合作门店工单通过COUNTIFS/SUMIFS/AVERAGEIFS实时聚合；K-06考核三店合并日均客诉<=基线×1.30、48h闭环率>=90.0%、CSAT>=4.40。", 13)
    ws5.cell(row=4, column=1, value="表5A：三店合并及逐店分期客诉处置明细对比").font = SECT_FONT

    t5_defs = [
        ("ALL", "基线期", "S"), ("ALL", "爆发处置期", "S"), ("ALL", "恢复14天", "S"),
        ("ALL", "恢复D1-D7", "T"), ("ALL", "恢复D8-D14", "T"),
        ("LA-P01", "基线期", "S"), ("LA-P01", "爆发处置期", "S"), ("LA-P01", "恢复14天", "S"),
        ("NY-P01", "基线期", "S"), ("NY-P01", "爆发处置期", "S"), ("NY-P01", "恢复14天", "S"),
        ("SEA-P01", "基线期", "S"), ("SEA-P01", "爆发处置期", "S"), ("SEA-P01", "恢复14天", "S"),
    ]
    t5_rows = []
    t5_map = {}
    for idx, (scope, pname, tcol) in enumerate(t5_defs):
        rr = 6 + idx
        t5_map[(scope, pname)] = rr
        sv = E["store_agg"][scope][pname]
        days = PERIOD_DAYS[pname]
        sc_cond = "" if scope == "ALL" else f',明细_合作门店工单!$B$4:$B${s10_end},A{rr}'
        t5_rows.append([
            scope, pname, days,
            (f'=COUNTIFS(明细_合作门店工单!${tcol}$4:${tcol}${s10_end},B{rr}{sc_cond})', sv["tickets"]),
            (f"=ROUND(D{rr}/C{rr},2)", sv["daily_tickets"]),
            (f'=COUNTIFS(明细_合作门店工单!${tcol}$4:${tcol}${s10_end},B{rr}{sc_cond},明细_合作门店工单!$G$4:$G${s10_end},"是")', sv["buckle_cnt"]),
            (f'=COUNTIFS(明细_合作门店工单!${tcol}$4:${tcol}${s10_end},B{rr}{sc_cond},明细_合作门店工单!$Q$4:$Q${s10_end},"门店挽回保留")', sv["saved_buckle_cnt"]),
            (f'=COUNTIFS(明细_合作门店工单!${tcol}$4:${tcol}${s10_end},B{rr}{sc_cond},明细_合作门店工单!$P$4:$P${s10_end},"是")', sv["closed_48h_cnt"]),
            (f"=IF(D{rr}>0,ROUND(H{rr}/D{rr},4),0)", round(sv["closed_48h_pct"] / 100.0, 4)),
            (f'=COUNTIFS(明细_合作门店工单!${tcol}$4:${tcol}${s10_end},B{rr}{sc_cond},明细_合作门店工单!$O$4:$O${s10_end},"待二次随访")', sv["pending_cnt"]),
            (f'=ROUND(AVERAGEIFS(明细_合作门店工单!$K$4:$K${s10_end},明细_合作门店工单!${tcol}$4:${tcol}${s10_end},B{rr}{sc_cond}),2)', sv["avg_csat"]),
            (f'=SUMIFS(明细_合作门店工单!$L$4:$L${s10_end},明细_合作门店工单!${tcol}$4:${tcol}${s10_end},B{rr}{sc_cond})', sv["cost_usd"]),
            (f"=ROUND(L{rr}*7.1,2)", sv["cost_cny"]),
        ])
    r5a_end = write_table(
        ws5, 5,
        ["门店口径", "期间", "天数", "工单数", "日均工单", "卡扣误报单", "误报现场挽回",
         "48h内闭环数", "48h闭环率", "待随访数", "CSAT均分", "门店直出USD", "门店直出CNY"],
        t5_rows, widths=[11, 13, 7, 9, 10, 11, 12, 12, 11, 10, 10, 13, 13],
        fmts={4: "#,##0", 5: "0.00", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "0.0%", 10: "#,##0", 11: "0.00", 12: "#,##0.00", 13: "#,##0.00"},
        formula_cache=fcache, sheet_name="合作门店客诉复盘",
    )

    r5b_start = r5a_end + 2
    ws5.cell(row=r5b_start, column=1, value="表5B：恢复期14天逐店达标诊断与跨渠道核验分析").font = SECT_FONT
    t5b_rows = []
    for idx, sid in enumerate(["LA-P01", "NY-P01", "SEA-P01"]):
        r_b = t5_map[(sid, "基线期")]
        r_r = t5_map[(sid, "恢复14天")]
        rr = r5b_start + 2 + idx
        sv_r = E["store_agg"][sid]["恢复14天"]
        sv_b = E["store_agg"][sid]["基线期"]
        passed_s = (sv_r["daily_tickets"] <= round(sv_b["daily_tickets"] * 1.30, 2)) and (sv_r["closed_48h_pct"] >= 90.0) and (sv_r["avg_csat"] >= 4.40)
        xchan_f = f'=COUNTIFS(明细_合作门店工单!$B$4:$B${s10_end},A{rr},明细_合作门店工单!$S$4:$S${s10_end},"恢复14天",明细_合作门店工单!$E$4:$E${s10_end},"<>门店购买")'
        t5b_rows.append([
            sid, STORE_MAP[sid]["store_name"], STORE_MAP[sid]["booth_date"], STORE_MAP[sid]["tech_cnt"],
            (f"=E{r_r}", sv_r["daily_tickets"]), (f"=ROUND(E{r_b}*1.3,2)", round(sv_b["daily_tickets"] * 1.30, 2)),
            (f"=I{r_r}", round(sv_r["closed_48h_pct"] / 100.0, 4)),
            (f"=K{r_r}", sv_r["avg_csat"]),
            (xchan_f, sv_r["xchan_cnt"]),
            (f'=IF(AND(E{rr}<=F{rr},G{rr}>=0.9,H{rr}>=4.4),"达标","未达标")', "达标" if passed_s else "未达标"),
            STORE_MAP[sid]["desc"],
        ])
    write_table(
        ws5, r5b_start + 1,
        ["门店代码", "门店名称", "检核台启用日", "技师数", "恢复日均工单", "日均阈值(1.3×)",
         "48h闭环率", "恢复CSAT", "跨渠道到店复检", "单店达标判定", "复盘诊断说明"],
        t5b_rows, widths=[10, 24, 13, 8, 13, 14, 11, 10, 14, 12, 48],
        fmts={5: "0.00", 6: "0.00", 7: "0.0%", 8: "0.00", 9: "#,##0"},
        formula_cache=fcache, sheet_name="合作门店客诉复盘",
    )

    # ------------------------------------------------------------
    # Sheet 6: 分渠道策略与行动清单
    # ------------------------------------------------------------
    write_title(ws6, "分渠道/门店流量与推广解禁策略及下一周期（03-05~03-18）行动清单", 7)
    put_note(ws6, 2, "基于K-01~K-06分化实证，按平台与门店恢复度实施分级管控，避免一刀切停投或盲目全放量。", 7)
    ws6.cell(row=4, column=1, value="表6A：分渠道与门店分级解禁策略矩阵").font = SECT_FONT
    tt_s = E["sent_by_src"]["TikTok Shop US 短视频与评论区"]
    rd_s = E["sent_by_src"]["Reddit 母婴社区"]
    tt_p = E["plat_agg"]["CS-200"]["TikTok Shop US"]
    am_p = E["plat_agg"]["CS-200"]["Amazon US"]
    tt_r = E["ret_agg"]["CS-200"]["TikTok Shop US"]
    am_r = E["ret_agg"]["CS-200"]["Amazon US"]
    la_st = E["store_agg"]["LA-P01"]["恢复14天"]
    ny_st = E["store_agg"]["NY-P01"]["恢复14天"]
    sea_st = E["store_agg"]["SEA-P01"]["恢复14天"]
    km_ = E["k_metrics"]
    STRAT_ROWS = [
        ["TikTok Shop US", "全面达标先行恢复",
         f"恢复14天负面{tt_s['恢复14天']['neg_pct']:.2f}%（D8-D14降至{tt_s['恢复D8-D14']['neg_pct']:.2f}%），新增均分回升至{tt_p['恢复14天']['avg_rating']:.2f}（D8-D14 {tt_p['恢复D8-D14']['avg_rating']:.2f}），CVR达{tt_p['恢复14天']['cvr_pct']:.2f}%（达基线{tt_p['基线期']['cvr_pct']:.2f}%的{tt_p['恢复14天']['cvr_pct']/tt_p['基线期']['cvr_pct']*100:.1f}%，D8-D14持平为{tt_p['恢复D8-D14']['cvr_pct']:.2f}%），退货率D8-D14降至{tt_r['恢复D8-D14']['ret_rate_pct']:.2f}%",
         "立即解除投放限制，恢复日常达人直播与信息流预算，保留3秒解锁视频主页置顶", "内容运营/投放组", "持续保持周度退货率<=6.5%"],
        ["Amazon US", "局部滞后控投观察",
         f"恢复14天均分仅{am_p['恢复14天']['avg_rating']:.2f}、<=2星差评{am_p['恢复14天']['low_star_pct']:.2f}%与有效退货率{am_r['恢复14天']['ret_rate_pct']:.2f}%滞后拉低K-03/K-05；D8-D14均分已回升至{am_p['恢复D8-D14']['avg_rating']:.2f}但仍需巩固",
         "维持常规自然流量与A+解锁引导，暂缓站外高溢价加投；强化签收后第3日使用指引触达拦截退货", "Amazon运营/客服组",
         f"连续7天新增评分>={km_['k3_rate_th']:.2f}且有效退货率<={km_['k5_th']:.2f}%后解禁加投"],
        ["Reddit 与社媒", "长尾二级监测",
         f"D9(02-27)出现单日旧帖追问扰动（当日{E['reddit_d27_vol']}条/负面{E['reddit_d27_neg']}条）后次日即平息，整体声量已回落至基线附近（D8-D14日均{rd_s['恢复D8-D14']['daily_avg']}条）",
         "保留关键词自动预警，保持品牌认证账号每日巡检一次，防止误报旧图二次传播", "品牌公关/舆情岗", "连续14天无单日负面>10条波峰后降为常规周报"],
        ["LA-P01 洛杉矶店", "达标放行",
         f"恢复期48h闭环率{la_st['closed_48h_pct']:.1f}%、CSAT {la_st['avg_csat']:.2f}，现场演示挽回{la_st['saved_buckle_cnt']}单，跨渠道复检{la_st['xchan_cnt']}单承接顺畅",
         "解除危机督导，转为常规陈列+新品推荐话术，保留卡扣体验角作为信任转化卖点", "美西零售经理", "维持48h闭环>=95%"],
        ["NY-P01 纽约店", "达标放行",
         f"恢复期48h闭环率{ny_st['closed_48h_pct']:.1f}%、CSAT {ny_st['avg_csat']:.2f}，达到全部3项门店门槛",
         "解除重点督导，总结高客单买家配件安抚话术纳入北美SOP", "美东零售经理", "维持CSAT>=4.50"],
        ["SEA-P01 西雅图店", "重点整改滞后门店",
         f"仅1名技师且检核台晚3天上线，恢复期48h闭环率仅{sea_st['closed_48h_pct']:.1f}%({sea_st['closed_48h_cnt']}/{sea_st['tickets']})，CSAT {sea_st['avg_csat']:.2f}，存在{sea_st['pending_cnt']}单待随访遗留",
         "48小时内调派1名美西机动资深技师驻点帮扶5天，清零遗留随访并重建单店SLA预警", "海外零售/客服经理", "待随访清零且连续7天48h闭环率>=90%、CSAT>=4.40后解除督导"],
    ]
    r6a_end = write_table(
        ws6, 5,
        ["渠道/门店", "当前评级", "14天恢复期关键实证", "下一阶段执行策略", "责任方", "量化解除/升级门槛"],
        STRAT_ROWS, widths=[18, 17, 46, 46, 18, 36],
    )

    r6b_title = r6a_end + 2
    ws6.cell(row=r6b_title, column=1, value="表6B：未来14天（2026-03-05 ~ 03-18）闭环改善行动清单（ACT-01 ~ ACT-08）").font = SECT_FONT
    ACT_ROWS = [
        ["ACT-01", "P0-立即", "SEA-P01门店清零与驻点帮扶", f"调派LA区域机动技师赴SEA-P01驻点5天，48h内完成{sea_st['pending_cnt']}单待随访回访及配件补寄", "海外零售负责人", "2026-03-07"],
        ["ACT-02", "P0-立即", "Amazon US 签收后3日自动触达", "对Amazon US在途及新妥投CS-200订单自动发送《3秒单手解锁动图卡》，截断滞后误报退货", "Amazon运营+客服经理", "2026-03-06"],
        ["ACT-03", "P1-本周", "Amazon US 退货原因周度复核", f"每周五核对CS-200有效退货率与卡扣误报占比，达<={km_['k5_th']:.2f}%连续7天后恢复站外推广", "舆情与VOC分析师", "2026-03-18"],
        ["ACT-04", "P1-本周", "CS-200 卡扣防误开说明书改版", "优化新版纸质快速指引卡及外箱二维码视频直达链接，在下一批杭州出运货柜全量替换", "供应链商品与包装团队", "2026-03-15"],
        ["ACT-05", "P1-本周", "TikTok Shop US 常态化复投", "恢复TikTok达人矩阵带货及投流预算，重点推广「FMVSS认证+实体门店体验」背书内容", "TikTok运营主管", "2026-03-06"],
        ["ACT-06", "P2-跟进", "Reddit与社媒长尾FAQ沉淀", "将本次误报问答与实验室检测报告归档至独立站FAQ与Reddit官方置顶索引贴", "内容合规与公关专员", "2026-03-12"],
        ["ACT-07", "P2-跟进", "合作门店技师冗余排班机制", "制定合作门店高峰期跨店支援与培训准入检查表，新活动上线前门店须100%同步落位", "客户体验经理", "2026-03-16"],
        ["ACT-08", "P2-复评", "二次复评里程碑会议", "2026-03-19 09:00召开第2个14天窗口复评会，依据K-03/K-05/K-06实测决定全面解除二级监测", "危机管理专员", "2026-03-19"],
    ]
    write_table(
        ws6, r6b_title + 1,
        ["行动编号", "优先级", "行动主题", "具体动作与量化目标", "责任人", "完成时限"],
        ACT_ROWS, widths=[10, 10, 26, 60, 20, 13],
    )

    # ------------------------------------------------------------
    # Sheet 1: 汇总指标与K判定 (全量公式引用 Sheet 2/3/4/5)
    # ------------------------------------------------------------
    write_title(ws1, f"棉朵BloomBaby 2026 Q1 北美安全座椅卡扣误报危机处置效果跟踪汇总（截数{ASOF}）", 7)
    put_note(ws1, 2, f"主核算币种 USD，对照汇率 USD/CNY = 7.10（报告基准 {REPORT_DATE}）。表1A为K-01~K-06公式自动判定；表1B为关键经营与双币损益总览。", 7)
    ws1.cell(row=4, column=1, value="表1A：恢复标准 K-01 ~ K-06 逐项公式判定（引用表2/3/4/5实时单元格）").font = SECT_FONT

    r2_base, r2_out, r2_rec, r2_d2 = t2a_row_map["基线期"], t2a_row_map["爆发处置期"], t2a_row_map["恢复14天"], t2a_row_map["恢复D8-D14"]
    r3_base, r3_out, r3_rec, r3_d2 = (t3a_map[("ALL", k)] for k in ("基线期", "爆发处置期", "恢复14天", "恢复D8-D14"))
    r4_base, r4_rec, r4_d2 = (t4a_map[("CS-200", "ALL", k)] for k in ("基线期", "恢复14天", "恢复D8-D14"))
    r5_base, r5_rec = t5_map[("ALL", "基线期")], t5_map[("ALL", "恢复14天")]

    km = E["k_metrics"]
    kr = {x["kid"]: x for x in E["k_results"]}
    sb, so, sr, sr2 = (E["sent_by_key"][k] for k in ("基线期", "爆发处置期", "恢复14天", "恢复D8-D14"))
    pb, po, pr, pr2 = (E["plat_agg"]["CS-200"]["ALL"][k] for k in ("基线期", "爆发处置期", "恢复14天", "恢复D8-D14"))
    rb, ro_, rr_, rr2 = (E["ret_agg"]["CS-200"]["ALL"][k] for k in ("基线期", "爆发处置期", "恢复14天", "恢复D8-D14"))
    stb, str_ = E["store_agg"]["ALL"]["基线期"], E["store_agg"]["ALL"]["恢复14天"]

    k1_val_drop = round((so["daily_avg"] - sr["daily_avg"]) / so["daily_avg"], 4)
    k4_val_rel = round(pr["cvr_pct"] / pb["cvr_pct"], 4)

    t1a_rows = [
        ["K-01", "声量回落（较爆发期回落率）",
         (f"=ROUND(('舆情声量与情感分析'!E{r2_out}-'舆情声量与情感分析'!E{r2_rec})/'舆情声量与情感分析'!E{r2_out},4)", k1_val_drop),
         0.60, "恢复14天回落>=60.0% 且 D8-D14<=基线×1.50",
         (f"=IF(AND(C6>=D6,'舆情声量与情感分析'!E{r2_d2}<=ROUND('舆情声量与情感分析'!E{r2_base}*1.5,1)),\"达标\",\"未达标\")", "达标"),
         f"D8-D14日均{sr2['daily_avg']} <= 阈值{round(sb['daily_avg']*1.5,1)}；02-27 Reddit单日扰动未形成反弹"],
        ["K-02", "情感修复（恢复14天负面占比）",
         (f"='舆情声量与情感分析'!I{r2_rec}", round(sr["neg_pct"] / 100.0, 4)),
         (f"=ROUND('舆情声量与情感分析'!I{r2_base}+0.06,4)", round(km["k2_neg_th"] / 100.0, 4)),
         "恢复负面<=基线+6pct 且 D8-D14<=+3pct 且 NSR>=基线-10pct",
         (f"=IF(AND(C7<=D7,'舆情声量与情感分析'!I{r2_d2}<='舆情声量与情感分析'!I{r2_base}+0.03,'舆情声量与情感分析'!J{r2_rec}>='舆情声量与情感分析'!J{r2_base}-0.1),\"达标\",\"未达标\")", "达标"),
         f"D8-D14负面{sr2['neg_pct']:.2f}%<=阈值{km['k2_d2_th']:.2f}%；NSR={sr['nsr_pct']:+.2f}% >= {km['k2_nsr_th']:+.2f}%"],
        ["K-03", "CS-200评分修复（恢复14天均分）",
         (f"='评分转化与对照组分析'!M{r3_rec}", pr["avg_rating"]),
         (f"=ROUND('评分转化与对照组分析'!M{r3_base}-0.25,2)", km["k3_rate_th"]),
         "均分>=基线-0.25 且 <=2星占比<=基线+5.0pct",
         (f"=IF(AND(C8>=D8,'评分转化与对照组分析'!N{r3_rec}<='评分转化与对照组分析'!N{r3_base}+0.05),\"达标\",\"未达标\")", "未达标"),
         f"Amazon滞后拉低总均分({pr['avg_rating']:.2f}<{km['k3_rate_th']:.2f})，差评{pr['low_star_pct']:.2f}%>{km['k3_low_th']:.2f}%；D8-D14已回升至{pr2['avg_rating']:.2f}"],
        ["K-04", "CS-200转化率相对恢复度",
         (f"=ROUND('评分转化与对照组分析'!I{r3_rec}/'评分转化与对照组分析'!I{r3_base},4)", k4_val_rel),
         0.90, "恢复14天CVR>=基线×90.0% 且 D8-D14>=基线×95.0%",
         (f"=IF(AND(C9>=D9,'评分转化与对照组分析'!I{r3_d2}>='评分转化与对照组分析'!I{r3_base}*0.95),\"达标\",\"未达标\")", "达标"),
         f"恢复CVR {pr['cvr_pct']:.2f}%（{km['k4_rel_pct']:.1f}%），D8-D14 {pr2['cvr_pct']:.2f}%（{km['k4_d2_rel_pct']:.1f}%>=95%）"],
        ["K-05", "CS-200有效退货率回落",
         (f"='退货归因与损益ROI'!G{r4_rec}", round(rr_["ret_rate_pct"] / 100.0, 4)),
         (f"=ROUND('退货归因与损益ROI'!G{r4_base}+0.03,4)", round(km["k5_th"] / 100.0, 4)),
         "恢复14天有效退货率<=基线+3.0pct（剔除重复与自操保留单）",
         (f"=IF(C10<=D10,\"达标\",\"未达标\")", "未达标"),
         f"14天均值{rr_['ret_rate_pct']:.2f}%>{km['k5_th']:.2f}%（30天延保与前期收货尾量影响），但D8-D14已回落至{rr2['ret_rate_pct']:.2f}%"],
        ["K-06", "合作门店48h闭环与客诉达标",
         (f"='合作门店客诉复盘'!I{r5_rec}", round(str_["closed_48h_pct"] / 100.0, 4)),
         0.90, "3店合并日均<=基线×1.30 且 48h闭环>=90.0% 且 CSAT>=4.40",
         (f"=IF(AND('合作门店客诉复盘'!E{r5_rec}<=ROUND('合作门店客诉复盘'!E{r5_base}*1.3,2),C11>=D11,'合作门店客诉复盘'!K{r5_rec}>=4.4),\"达标\",\"未达标\")", "未达标"),
         f"日均{str_['daily_tickets']:.2f}<={km['k6_daily_th']:.2f}且CSAT {str_['avg_csat']:.2f}>=4.40，但SEA-P01闭环40%拉低整体至{str_['closed_48h_pct']:.1f}%"],
    ]
    r1a_end = write_table(
        ws1, 5,
        ["标准编号", "考核核心项", "恢复期主指标实测", "判定阈值", "完整判定规则", "判定结果", "分化洞察与趋势说明"],
        t1a_rows, widths=[10, 26, 16, 14, 42, 11, 56],
        fmts={3: "0.00%", 4: "0.00%"},
        formula_cache=fcache, sheet_name="汇总指标与K判定",
    )
    # 修正K-03为小数评分格式
    ws1.cell(row=8, column=3).number_format = "0.00"
    ws1.cell(row=8, column=4).number_format = "0.00"
    # 给判定结果上色
    for rr in range(6, 12):
        c_res = ws1.cell(row=rr, column=6)
        c_res.fill = OK_FILL if rr in (6, 7, 9) else FAIL_FILL
        c_res.font = Font(bold=True)

    # 表1B: 综合判定与核心指标摘要
    r1b_title = r1a_end + 2
    ws1.cell(row=r1b_title, column=1, value="表1B：综合判定结论与跨维度核心经营/财务摘要（全部公式引用）").font = SECT_FONT
    t1b_rows = [
        ["K标准达标项数（共6项）", (f'=COUNTIF(F6:F11,"达标")', E["pass_cnt"]), "项", "K-01/K-02/K-04 达标；K-03/K-05/K-06 未达标"],
        ["R-07 综合判定结论", (f'=IF(B{r1b_title+2}=6,"全面恢复-解除监测",IF(B{r1b_title+2}>=3,"部分生效-持续监测","处置失效-升级响应"))', "部分生效-持续监测"),
         "-", "维持二级监测14天；TikTok与LA/NY店恢复常态，Amazon控投、SEA-P01驻点补课"],
        ["CS-200 爆发期→恢复14天日均声量", (f"='舆情声量与情感分析'!E{r2_rec}", sr["daily_avg"]), "条/日",
         f"基线{sb['daily_avg']}→爆发{so['daily_avg']}→恢复{sr['daily_avg']}（D8-D14 {sr2['daily_avg']}条/日，峰值{E['peak_day']}共{E['peak_vol']}条）"],
        ["CS-200 恢复14天加权均分 / 对照组BB-1000均分", (f"='评分转化与对照组分析'!M{r3_rec}", pr["avg_rating"]), "分",
         f"对照组BB-1000恢复均分{E['plat_agg']['BB-1000']['ALL']['恢复14天']['avg_rating']:.2f}、MB-300 {E['plat_agg']['MB-300']['ALL']['恢复14天']['avg_rating']:.2f}，确认大盘稳定"],
        ["危机处置显性总成本（USD）", (f"='退货归因与损益ROI'!B{r_tot_cost}", fin["grand_crisis_cost_usd"]), "USD",
         f"线上赔付${fin['online_cs_loss_usd']:,.2f} + 门店直出${fin['store_loss_usd']:,.2f} + 专项投入${fin['inv_tot_usd']:,.2f}"],
        ["危机处置显性总成本（CNY对照 @7.10）", (f"='退货归因与损益ROI'!C{r_tot_cost}", fin["grand_crisis_cost_cny"]), "CNY",
         "按汇率锚点 USD/CNY=7.10 同步折算"],
        ["线上+门店挽回保留CS-200订单数", (f"='退货归因与损益ROI'!B{r_sav_cnt}", fin["tot_saved_cnt"]), "单",
         f"线上引导自操保留{fin['online_saved_cnt']}单 + 合作门店现场演示/换件保留{fin['store_saved_cnt']}单（另剔除重复撤单{fin['excluded_dup_cs200']}单）"],
        ["挽回保留GMV总额（USD / CNY）", (f"='退货归因与损益ROI'!B{r_sav_gmv}", fin["tot_saved_gmv_usd"]), "USD",
         f"折合CNY ¥{fin['tot_saved_gmv_cny']:,.2f}；避免逆向物流报废损失${fin['tot_avoid_ship_usd']:,.2f}"],
        ["危机干预净挽回价值（USD / CNY）", (f"='退货归因与损益ROI'!B{r_net_salv}", fin["net_salvage_usd"]), "USD",
         f"折合CNY ¥{fin['net_salvage_cny']:,.2f}；挽回GMV费效比 {fin['salvage_spend_ratio']:.2f}x，净ROI {fin['net_roi']:.2f}x"],
    ]
    r1b_end = write_table(
        ws1, r1b_title + 1,
        ["核心总结指标", "实时公式值", "单位", "业务解释与数据勾稽"],
        t1b_rows, widths=[34, 22, 10, 74],
        fmts={2: "#,##0.00"},
        formula_cache=fcache, sheet_name="汇总指标与K判定",
    )
    ws1.cell(row=r1b_title + 2, column=2).number_format = "#,##0"
    ws1.cell(row=r1b_title + 4, column=2).number_format = "0.0"
    ws1.cell(row=r1b_title + 8, column=2).number_format = "#,##0"

    del_path = os.path.join(DEL, "北美安全座椅危机处置效果跟踪报告.xlsx")
    save_workbook_with_cache(wb, del_path, fcache)
    return del_path


del_path = build_deliverable()


# ============ 9. 落盘校验（文件体积 + 公式平衡 + 缓存一致 + 禁止品牌扫描） ============
def verify_from_disk():
    att_files = sorted(os.listdir(ATT))
    assert len(att_files) == 5, f"Expected 5 attachments, got {att_files}"
    for fn in att_files:
        sz = os.path.getsize(os.path.join(ATT, fn))
        assert sz >= 3000, f"Attachment {fn} too small: {sz}B"
    dsz = os.path.getsize(del_path)
    assert dsz >= 3000, f"Deliverable too small: {dsz}B"

    wb_f = openpyxl.load_workbook(del_path, data_only=False)
    wb_v = openpyxl.load_workbook(del_path, data_only=True)
    assert len(wb_f.sheetnames) == 10
    formula_cnt = 0
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for r_idx, (rf, rv) in enumerate(zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)), 1):
            for c_idx, (vf, vv) in enumerate(zip(rf, rv), 1):
                if isinstance(vf, str) and vf.startswith("="):
                    formula_cnt += 1
                    assert vf.count("(") == vf.count(")"), f"Unbalanced parens in {sname}!{get_column_letter(c_idx)}{r_idx}: {vf}"
                    assert vv is not None, f"Missing cache at {sname}!{get_column_letter(c_idx)}{r_idx}: {vf}"
    assert formula_cnt >= 400, f"Expected >= 400 formulas, got {formula_cnt}"

    # 抽检落盘汇总表关键数值与引擎一致
    ws1_v = wb_v["汇总指标与K判定"]
    assert ws1_v["B15"].value == E["pass_cnt"]
    assert ws1_v["B16"].value == "部分生效-持续监测"
    assert abs(float(ws1_v["B19"].value) - E["finance"]["grand_crisis_cost_usd"]) < 0.01
    assert abs(float(ws1_v["B20"].value) - E["finance"]["grand_crisis_cost_cny"]) < 0.01
    assert abs(float(ws1_v["B23"].value) - E["finance"]["net_salvage_usd"]) < 0.01
    return formula_cnt


formula_cnt = verify_from_disk()


# ============ 10. 输出权威 stats.json ============
stats = {
    "scenario": {
        "tid": TID,
        "brand": "棉朵BloomBaby",
        "sku_crisis": "CS-200",
        "sku_controls": ["BB-1000", "MB-300"],
        "platforms": PLATFORMS,
        "stores": ["LA-P01", "NY-P01", "SEA-P01"],
        "asof": ASOF,
        "report_date": REPORT_DATE,
        "fx_usd_cny": float(FX_USD_CNY),
        "periods": {
            "baseline": "2026-02-01~2026-02-10 (10天)",
            "outbreak": "2026-02-11~2026-02-18 (8天)",
            "recovery": "2026-02-19~2026-03-04 (14天)",
            "recovery_d1_d7": "2026-02-19~2026-02-25 (7天)",
            "recovery_d8_d14": "2026-02-26~2026-03-04 (7天)",
        },
        "row_counts": {
            "sentiment_daily": len(E["s_rows"]),
            "timeline_nodes": len(TIMELINE),
            "platform_daily": len(E["p_rows"]),
            "return_ledger": len(E["ret_rows"]),
            "store_daily": len(E["st_daily"]),
            "store_tickets": len(E["st_tickets"]),
            "intervention_items": len(E["inv_rows"]),
            "deliverable_sheets": 10,
            "deliverable_formulas": formula_cnt,
        },
    },
    "sentiment": {
        "by_period": E["sent_by_key"],
        "by_source": E["sent_by_src"],
        "peak_day": E["peak_day"],
        "peak_vol": E["peak_vol"],
        "reddit_d27_vol": E["reddit_d27_vol"],
        "reddit_d27_neg": E["reddit_d27_neg"],
    },
    "platform_perf": E["plat_agg"],
    "returns": E["ret_agg"],
    "stores": E["store_agg"],
    "k_gates": {
        "pass_count": E["pass_cnt"],
        "total_gates": 6,
        "verdict": E["verdict"],
        "metrics": E["k_metrics"],
        "results": E["k_results"],
    },
    "finance": E["finance"],
}

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
    f.write("\n")

print("Attachments:", sorted(os.listdir(ATT)))
print("Deliverables:", sorted(os.listdir(DEL)), f"formulas={formula_cnt}")
print("K-Gates Summary:", f"{E['pass_cnt']}/6 passed -> {E['verdict']}")
for k in E["k_results"]:
    print(f"  {k['kid']} {k['name']}: {'达标' if k['passed'] else '未达标'} | {k['actual']} | 阈值: {k['thresh']}")
print("Finance:", json.dumps(E["finance"], ensure_ascii=False))
