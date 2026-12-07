#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037461355220777 零售数据治理工作流 > 识别数据质量异常（P2，meta_hit=false）
场景：棉朵BloomBaby 商品/供应商主数据专项质检——重复档案合并、关键字段缺失、跨表冲突、规格单位不一致。
产出：attachments/ 5份xlsx + deliverables/ 1份10-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta
from random import Random

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037461355220777"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
SNAPSHOT_DATE = "2026-11-30"
PROJECT = "MDM-DQ-2026-Q4"
rng = Random(7709037461355220777)

# ============================================================
# 一、基础口径与标准
# ============================================================
CATS = [
    dict(l1="婴童纸品", l2="纸尿裤", code="DPR", spec_unit="片", sales_unit="包", case_options=[4, 6],
         sizes=["NB", "S", "M", "L", "XL"], qty={"NB": 82, "S": 68, "M": 56, "L": 48, "XL": 42}, unit_cost=0.72, base_cost=3.8),
    dict(l1="婴童纸品", l2="拉拉裤", code="PLP", spec_unit="片", sales_unit="包", case_options=[4, 6],
         sizes=["M", "L", "XL", "XXL"], qty={"M": 52, "L": 44, "XL": 38, "XXL": 32}, unit_cost=0.82, base_cost=4.2),
    dict(l1="婴童纸品", l2="婴儿湿巾", code="WIP", spec_unit="抽", sales_unit="包", case_options=[12, 24],
         sizes=["80抽", "100抽"], qty={"80抽": 80, "100抽": 100}, unit_cost=0.055, base_cost=1.6),
    dict(l1="婴童洗护", l2="婴儿洗护", code="WASH", spec_unit="ml", sales_unit="瓶", case_options=[6, 12],
         sizes=["200ml", "300ml", "500ml"], qty={"200ml": 200, "300ml": 300, "500ml": 500}, unit_cost=0.035, base_cost=5.8),
    dict(l1="喂养用品", l2="喂养用品", code="FEED", spec_unit="个", sales_unit="个", case_options=[1, 6],
         sizes=["标准口", "宽口"], qty={"标准口": 1, "宽口": 1}, unit_cost=8.0, base_cost=8.5),
    dict(l1="婴童寝居", l2="婴童寝居", code="HOME", spec_unit="件", sales_unit="件", case_options=[1, 4],
         sizes=["66", "73", "80", "90"], qty={"66": 1, "73": 1, "80": 1, "90": 1}, unit_cost=16.0, base_cost=18.0),
    dict(l1="母婴玩具", l2="母婴玩具", code="TOY", spec_unit="个", sales_unit="个", case_options=[1, 6],
         sizes=["标准"], qty={"标准": 1}, unit_cost=11.0, base_cost=12.0),
    dict(l1="孕妈用品", l2="孕妈用品", code="MOM", spec_unit="件", sales_unit="件", case_options=[1, 4],
         sizes=["M", "L", "XL"], qty={"M": 1, "L": 1, "XL": 1}, unit_cost=14.0, base_cost=15.0),
]
CAT_BY_L2 = {c["l2"]: c for c in CATS}
UNIT_ALIAS = {
    "袋": "包", "PCS": "个", "pcs": "个", "EA": "个", "ea": "个", "箱装": "箱",
    "支": "个", "瓶裝": "瓶", "pack": "包", "PACK": "包",
}
SPEC_UNITS = ["片", "抽", "ml", "g", "个", "件"]
SALES_UNITS = ["包", "瓶", "个", "件", "箱"]

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
CNY = '#,##0.00'
NUM = '#,##0'
NUM1 = '#,##0.0'
PCT1 = '0.0%'
PCT2 = '0.00%'


def blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def norm_text(s):
    if blank(s):
        return ""
    x = str(s).lower()
    x = re.sub(r"[\s　\-_/\\|｜,，.。:：;；()（）\[\]【】]", "", x)
    for token in ["渠道补档", "电商专供", "新版", "旧版", "装"]:
        x = x.replace(token, "")
    return x


def norm_company(s):
    if blank(s):
        return ""
    x = norm_text(s)
    for token in ["有限责任公司", "股份有限公司", "有限公司", "公司"]:
        x = x.replace(token, "")
    return x


def ean13(seed):
    base = f"{seed:012d}"[-12:]
    nums = [int(x) for x in base]
    check = (10 - (sum(nums[0::2]) + 3 * sum(nums[1::2])) % 10) % 10
    return base + str(check)


def parse_spec_text(text):
    if blank(text):
        return None
    m = re.search(r"(\d+(?:\.\d+)?)\s*(片|抽|ml|g|个|件)\s*/\s*(包|瓶|个|件)", str(text))
    if not m:
        return None
    qty = float(m.group(1))
    if qty.is_integer():
        qty = int(qty)
    return qty, m.group(2), m.group(3)


def dstr(y, m, d):
    return date(y, m, d).isoformat()


def round2(v):
    return round(float(v) + 1e-9, 2)


# ============================================================
# 二、生成供应商主数据（含受控重复簇）
# ============================================================
cities = ["上海", "苏州", "杭州", "宁波", "广州", "深圳", "南京", "无锡", "合肥", "青岛"]
cores = ["恒润", "云启", "安达", "润泽", "嘉禾", "明澈", "澄源", "维信", "康桥", "朗序",
         "启程", "优联", "沐阳", "齐物", "立诚", "丰盈", "海川", "柏森", "川流", "远瞻"]
supplier_rows = []
canonical_suppliers = []
for i in range(80):
    city = cities[i % len(cities)]
    core = cores[i % len(cores)]
    supplier_type = ["生产型", "贸易型", " OEM 代工".strip(), "物流协同型"][i % 4]
    status = "停用" if 68 <= i <= 75 else ("冻结" if i in (76, 77) else "启用")
    row = dict(
        supplier_id=f"SUP-{i+1:04d}",
        supplier_name=f"{city}{core}{i+1:02d}母婴供应链有限公司",
        credit_code="91" + f"{3100000000000000 + i * 137:016d}",
        legal_rep=["陈立", "周敏", "王宁", "赵岚", "林舟", "何静"][i % 6],
        supplier_type=supplier_type,
        city=city,
        qualification_no=f"SC{310000 + i * 17}-{2024 + i % 3}",
        qualification_expire=dstr(2027 + (i % 3), (i % 12) + 1, (i % 27) + 1),
        contact=["许倩", "郑楠", "沈航", "顾清", "袁珊"][i % 5],
        phone=f"13{800000000 + i * 7717:09d}",
        tax_rate=0.13,
        status=status,
        created_at=dstr(2023 + (i % 3), (i % 12) + 1, min(28, (i % 27) + 1)),
        canonical_seq=i,
    )
    supplier_rows.append(row)
    canonical_suppliers.append(row)

# 14个供应商重复簇：10簇各2行、4簇各3行；供应商主表总行数98。
supplier_dup_plan = {i: 1 for i in range(10)}
supplier_dup_plan.update({i: 2 for i in range(10, 14)})
next_sup_no = 81
supplier_canonical_of_row = {r["supplier_id"]: r["canonical_seq"] for r in supplier_rows}
for canon_idx, ncopy in supplier_dup_plan.items():
    base = canonical_suppliers[canon_idx]
    for j in range(ncopy):
        row = dict(base)
        row["supplier_id"] = f"SUP-{next_sup_no:04d}"
        next_sup_no += 1
        if canon_idx % 2 == 0:
            row["supplier_name"] = base["supplier_name"].replace("有限公司", "有限责任公司")
        else:
            row["supplier_name"] = base["supplier_name"].replace("母婴", "母婴 ")
        # 前8簇保留同一统一社会信用代码，其余簇用近邻名称形成模糊重复。
        if canon_idx >= 8:
            row["credit_code"] = base["credit_code"][:-1] + str((int(base["credit_code"][-1]) + j + 1) % 10)
        row["created_at"] = dstr(2025, ((canon_idx + j) % 12) + 1, min(28, 3 + canon_idx + j))
        row["canonical_seq"] = canon_idx
        supplier_rows.append(row)
        supplier_canonical_of_row[row["supplier_id"]] = canon_idx

supplier_by_id = {r["supplier_id"]: r for r in supplier_rows}
supplier_rows_by_canon = defaultdict(list)
for r in supplier_rows:
    supplier_rows_by_canon[r["canonical_seq"]].append(r["supplier_id"])

# ============================================================
# 三、生成ERP商品主数据（300个物理商品、48个重复簇、360行档案）
# ============================================================
line_names = ["云柔", "轻透", "安睡", "舒眠"]
purchasers = ["周予", "蒋一诺", "韩青", "唐悦", "曹宁", "郭子墨"]
products = []
for i in range(300):
    cat = CATS[i % len(CATS)]
    size = cat["sizes"][(i // len(CATS)) % len(cat["sizes"])]
    qty = cat["qty"][size]
    line = line_names[(i // 32) % len(line_names)]
    series = f"S{i+1:03d}"
    status = "淘汰" if i % 25 == 9 else ("停用" if i % 10 == 7 else "启用")
    case_qty = cat["case_options"][(i // 13) % len(cat["case_options"])]
    cost = round2(qty * cat["unit_cost"] + cat["base_cost"] + (i % 5) * 0.18)
    name_core = f"{ENTITY}{line}{series}{cat['l2']}{size}{qty}{cat['spec_unit']}"
    spec_text = f"{size}｜{qty}{cat['spec_unit']}/{cat['sales_unit']}｜{case_qty}{cat['sales_unit']}/箱"
    products.append(dict(
        product_seq=i,
        model_code=f"MB-{cat['code']}-{i+1:04d}",
        barcode=ean13(695000000000 + i * 29),
        product_name=name_core,
        brand=ENTITY,
        category_l1=cat["l1"],
        category_l2=cat["l2"],
        size_code=size,
        spec_text=spec_text,
        spec_qty=qty,
        spec_unit=cat["spec_unit"],
        sales_unit=cat["sales_unit"],
        case_qty=case_qty,
        tax_rate=0.13,
        status=status,
        supplier_canon=(i * 7 + 3) % 80,
        standard_cost=cost,
        purchaser=purchasers[i % len(purchasers)],
        shelf_life_days=1095 if cat["l1"] == "婴童纸品" else (730 if cat["l1"] == "婴童洗护" else 1460),
        safety_stock=max(20, case_qty * (8 + i % 5)),
        created_at=dstr(2024, (i % 12) + 1, min(28, (i % 27) + 1)),
        updated_at=dstr(2026, 10, (i % 28) + 1),
    ))

erp_rows = []
for p in products:
    sup_canon = p["supplier_canon"]
    row = dict(
        erp_sku_id=f"ERP-P{p['product_seq']+1:04d}",
        barcode=p["barcode"],
        product_name=p["product_name"],
        model_code=p["model_code"],
        brand=p["brand"],
        category_l1=p["category_l1"],
        category_l2=p["category_l2"],
        size_code=p["size_code"],
        spec_text=p["spec_text"],
        spec_qty=p["spec_qty"],
        spec_unit=p["spec_unit"],
        sales_unit=p["sales_unit"],
        case_qty=p["case_qty"],
        tax_rate=p["tax_rate"],
        status=p["status"],
        primary_supplier_id=supplier_rows_by_canon[sup_canon][0],
        standard_cost=p["standard_cost"],
        purchaser=p["purchaser"],
        shelf_life_days=p["shelf_life_days"],
        safety_stock=p["safety_stock"],
        created_at=p["created_at"],
        updated_at=p["updated_at"],
        product_seq=p["product_seq"],
    )
    erp_rows.append(row)

primary_erp_by_product = {p["product_seq"]: f"ERP-P{p['product_seq']+1:04d}" for p in products}
erp_product_of_row = {r["erp_sku_id"]: r["product_seq"] for r in erp_rows}
dup_product_plan = []
for k in range(48):
    pidx = (7 + k * 5) % 300
    dup_product_plan.append((k, pidx, 1 if k < 36 else 2))
dup_product_idxs = {pidx for _, pidx, _ in dup_product_plan}

next_erp_no = 301
product_duplicate_truth = defaultdict(list)
for k, pidx, ncopy in dup_product_plan:
    src = erp_rows[pidx]
    for j in range(ncopy):
        row = dict(src)
        row["erp_sku_id"] = f"ERP-P{next_erp_no:04d}"
        next_erp_no += 1
        suffix = "（渠道补档）" if j == 0 else "（电商专供）"
        row["product_name"] = src["product_name"] + suffix
        row["status"] = "停用" if (k + j) % 3 else "启用"
        row["created_at"] = dstr(2025, ((k + j) % 12) + 1, min(28, 5 + k + j))
        row["updated_at"] = dstr(2026, 11, min(28, 1 + k + j))
        # 28个簇共享同一条码形成精确重复，20个簇以型号+规格形成模糊重复。
        if k >= 28:
            row["barcode"] = "" if j == 0 and k % 2 == 0 else ean13(696000000000 + k * 31 + j)
        erp_rows.append(row)
        erp_product_of_row[row["erp_sku_id"]] = pidx
        product_duplicate_truth[pidx].append(row["erp_sku_id"])

# ============================================================
# 四、生成PIM商品档案（285个可匹配商品+12个PIM-only）
# ============================================================
pim_rows = []
pim_product_of_row = {}
for seq, pidx in enumerate(range(285), 1):
    p = products[pidx]
    erp_id = primary_erp_by_product[pidx]
    er = next(r for r in erp_rows if r["erp_sku_id"] == erp_id)
    online_status = "在售" if p["status"] == "启用" else "下架"
    row = dict(
        pim_spu_id=f"PIM-S{seq:04d}",
        barcode=p["barcode"],
        display_title=p["product_name"] + " 官方优选",
        model_code=p["model_code"],
        brand=p["brand"],
        category_l1=p["category_l1"],
        category_l2=p["category_l2"],
        size_code=p["size_code"],
        spec_qty=p["spec_qty"],
        spec_unit=p["spec_unit"],
        sales_unit=p["sales_unit"],
        tax_rate=p["tax_rate"],
        vendor_code=er["primary_supplier_id"],
        online_status=online_status,
        updated_at=dstr(2026, 11, (pidx % 28) + 1),
    )
    pim_rows.append(row)
    pim_product_of_row[row["pim_spu_id"]] = pidx

for j in range(12):
    cat = CATS[(j + 2) % len(CATS)]
    size = cat["sizes"][j % len(cat["sizes"])]
    qty = cat["qty"][size]
    row = dict(
        pim_spu_id=f"PIM-S{286+j:04d}",
        barcode=ean13(697000000000 + j * 47),
        display_title=f"{ENTITY}新品试销{cat['l2']}{size}{qty}{cat['spec_unit']} 官方优选",
        model_code=f"PIM-ONLY-{j+1:03d}",
        brand=ENTITY,
        category_l1=cat["l1"],
        category_l2=cat["l2"],
        size_code=size,
        spec_qty=qty,
        spec_unit=cat["spec_unit"],
        sales_unit=cat["sales_unit"],
        tax_rate=0.13,
        vendor_code=f"SUP-{(j * 5 + 9) % 80 + 1:04d}",
        online_status="在售",
        updated_at=dstr(2026, 11, 15 + j),
    )
    pim_rows.append(row)

# ============================================================
# 五、生成供货关系（主供货/备选/重复档案碎片/孤儿引用）
# ============================================================
mapping_rows = []
products_with_dupsup = [p["product_seq"] for p in products if p["supplier_canon"] in supplier_dup_plan]
dupsup_use = set(products_with_dupsup[:24])
for pidx, p in enumerate(products):
    sup_canon = p["supplier_canon"]
    sup_ids = supplier_rows_by_canon[sup_canon]
    sup_id = sup_ids[1] if pidx in dupsup_use and len(sup_ids) > 1 else sup_ids[0]
    sup_status = canonical_suppliers[sup_canon]["status"]
    row = dict(
        map_id=f"MAP-{len(mapping_rows)+1:04d}",
        erp_sku_id=primary_erp_by_product[pidx],
        supplier_id=sup_id,
        relation_type="主供货",
        purchase_price=p["standard_cost"],
        moq=p["case_qty"] * 20,
        lead_time_days=7 + (pidx % 4) * 7,
        status="生效" if sup_status == "启用" else "失效",
        effective_from="2026-01-01",
        product_seq=pidx,
    )
    mapping_rows.append(row)

alt_product_idxs = [(i * 3 + 1) % 300 for i in range(80)]
for n, pidx in enumerate(alt_product_idxs):
    p = products[pidx]
    alt_canon = (p["supplier_canon"] + 1 + n % 7) % 80
    sup_id = supplier_rows_by_canon[alt_canon][0]
    sup_status = canonical_suppliers[alt_canon]["status"]
    mapping_rows.append(dict(
        map_id=f"MAP-{len(mapping_rows)+1:04d}",
        erp_sku_id=primary_erp_by_product[pidx],
        supplier_id=sup_id,
        relation_type="备选供货",
        purchase_price=round2(p["standard_cost"] * 1.04),
        moq=p["case_qty"] * 15,
        lead_time_days=10 + (n % 4) * 5,
        status="生效" if sup_status == "启用" else "失效",
        effective_from="2026-01-01",
        product_seq=pidx,
    ))

fragment_erp_ids = []
for pidx in sorted(product_duplicate_truth)[:30]:
    fragment_erp_ids.extend(product_duplicate_truth[pidx][:1])
for n, erp_dup_id in enumerate(fragment_erp_ids):
    pidx = erp_product_of_row[erp_dup_id]
    p = products[pidx]
    sup_id = supplier_rows_by_canon[p["supplier_canon"]][0]
    sup_status = canonical_suppliers[p["supplier_canon"]]["status"]
    mapping_rows.append(dict(
        map_id=f"MAP-{len(mapping_rows)+1:04d}",
        erp_sku_id=erp_dup_id,
        supplier_id=sup_id,
        relation_type="重复档案碎片",
        purchase_price=round2(p["standard_cost"] * 1.02),
        moq=p["case_qty"] * 10,
        lead_time_days=14,
        status="生效" if sup_status == "启用" else "失效",
        effective_from="2026-03-01",
        product_seq=pidx,
    ))

# 6条ERP孤儿引用 + 5条供应商孤儿引用。
for j in range(6):
    mapping_rows.append(dict(
        map_id=f"MAP-{len(mapping_rows)+1:04d}",
        erp_sku_id=f"ERP-P9{j+1:03d}",
        supplier_id=f"SUP-{(j * 3 + 5) + 1:04d}",
        relation_type="主供货",
        purchase_price=25.0 + j,
        moq=100,
        lead_time_days=14,
        status="生效",
        effective_from="2026-05-01",
        product_seq=None,
    ))
for j in range(5):
    pidx = 20 + j * 11
    mapping_rows.append(dict(
        map_id=f"MAP-{len(mapping_rows)+1:04d}",
        erp_sku_id=primary_erp_by_product[pidx],
        supplier_id=f"SUP-9{j+1:03d}",
        relation_type="主供货",
        purchase_price=products[pidx]["standard_cost"],
        moq=products[pidx]["case_qty"] * 20,
        lead_time_days=14,
        status="生效",
        effective_from="2026-05-01",
        product_seq=pidx,
    ))

valid_primary_idx = [i for i, r in enumerate(mapping_rows)
                     if r["relation_type"] == "主供货" and r["erp_sku_id"] in erp_product_of_row and r["supplier_id"] in supplier_by_id]
# 12条主供货供应商跨表不一致；14条采购价相对ERP标准成本偏离超10%。
for n, mi in enumerate(valid_primary_idx[5:125:10]):
    cur_canon = supplier_canonical_of_row[mapping_rows[mi]["supplier_id"]]
    new_canon = (cur_canon + 13) % 80
    mapping_rows[mi]["supplier_id"] = supplier_rows_by_canon[new_canon][0]
for n, mi in enumerate(valid_primary_idx[130:270:10]):
    factor = 1.18 if n % 2 == 0 else 0.82
    mapping_rows[mi]["purchase_price"] = round2(mapping_rows[mi]["purchase_price"] * factor)
valid_alt_idx = [i for i, r in enumerate(mapping_rows)
                 if r["relation_type"] == "备选供货" and r["supplier_id"] in supplier_by_id]
inactive_canons = [i for i, r in enumerate(canonical_suppliers) if r["status"] in ("停用", "冻结")]
for n, mi in enumerate(valid_alt_idx[:8]):
    bad_canon = inactive_canons[n % len(inactive_canons)]
    mapping_rows[mi]["supplier_id"] = supplier_rows_by_canon[bad_canon][0]
    mapping_rows[mi]["status"] = "生效"

# ============================================================
# 六、注入跨表冲突与规格单位异常，再注入关键字段缺失
# ============================================================
matched_product_pool = list(range(285))
conflict_pool = rng.sample(matched_product_pool, 91)
conflict_product_idxs = set(conflict_pool)
brand_c = conflict_pool[0:8]
cat_c = conflict_pool[8:20]
spec_c = conflict_pool[20:38]
unit_c = conflict_pool[38:48]
tax_c = conflict_pool[48:57]
status_c = conflict_pool[57:69]
vendor_c = conflict_pool[69:81]
reserve_c = conflict_pool[81:]
pim_by_product = {pim_product_of_row[r["pim_spu_id"]]: r for r in pim_rows if r["pim_spu_id"] in pim_product_of_row}
for pidx in brand_c:
    pim_by_product[pidx]["brand"] = ENTITY + "母婴"
for n, pidx in enumerate(cat_c):
    src_cat = pim_by_product[pidx]["category_l2"]
    pim_by_product[pidx]["category_l2"] = CATS[(CATS.index(CAT_BY_L2[src_cat]) + 1 + n % 2) % len(CATS)]["l2"]
for n, pidx in enumerate(spec_c):
    row = pim_by_product[pidx]
    if n % 2 == 0:
        row["spec_qty"] = row["spec_qty"] + (10 if row["spec_unit"] in ("ml", "抽", "片") else 1)
    else:
        row["spec_unit"] = "g" if row["spec_unit"] != "g" else "个"
for n, pidx in enumerate(unit_c):
    pim_by_product[pidx]["sales_unit"] = ["袋", "PCS", "EA", "箱装"][n % 4]
for pidx in tax_c:
    pim_by_product[pidx]["tax_rate"] = 0.09
for pidx in status_c:
    row = pim_by_product[pidx]
    row["online_status"] = "下架" if row["online_status"] == "在售" else "在售"
for n, pidx in enumerate(vendor_c):
    cur = pim_by_product[pidx]["vendor_code"]
    cur_canon = supplier_canonical_of_row.get(cur, 0)
    pim_by_product[pidx]["vendor_code"] = supplier_rows_by_canon[(cur_canon + 19) % 80][0]

# ERP规格单位异常：四类样本互斥，异常本身由检测器回读识别。
primary_erp_indices = [i for i, r in enumerate(erp_rows) if r["erp_sku_id"] in primary_erp_by_product.values()]
unit_sample = rng.sample(primary_erp_indices, 61)
text_bad = unit_sample[:18]
unit_bad = unit_sample[18:32]
sales_bad = unit_sample[32:48]
case_bad = unit_sample[48:61]
for ri in text_bad:
    r = erp_rows[ri]
    wrong_qty = r["spec_qty"] + (10 if r["spec_unit"] in ("片", "抽", "ml") else 1)
    r["spec_text"] = f"{r['size_code']}｜{wrong_qty}{r['spec_unit']}/{r['sales_unit']}｜{r['case_qty']}{r['sales_unit']}/箱"
for n, ri in enumerate(unit_bad):
    r = erp_rows[ri]
    wrong_unit = ["g", "个", "抽", "ml"][n % 4]
    if wrong_unit == r["spec_unit"]:
        wrong_unit = "件"
    r["spec_unit"] = wrong_unit
    r["spec_text"] = f"{r['size_code']}｜{r['spec_qty']}{wrong_unit}/{r['sales_unit']}｜{r['case_qty']}{r['sales_unit']}/箱"
for n, ri in enumerate(sales_bad):
    r = erp_rows[ri]
    bad_unit = ["袋", "PCS", "EA", "箱装"][n % 4]
    r["sales_unit"] = bad_unit
    r["spec_text"] = f"{r['size_code']}｜{r['spec_qty']}{r['spec_unit']}/{bad_unit}｜{r['case_qty']}{bad_unit}/箱"
for n, ri in enumerate(case_bad):
    r = erp_rows[ri]
    for candidate in [5, 8, 9, 30, 2]:
        if candidate not in CAT_BY_L2[r["category_l2"]]["case_options"]:
            r["case_qty"] = candidate
            break
    r["spec_text"] = f"{r['size_code']}｜{r['spec_qty']}{r['spec_unit']}/{r['sales_unit']}｜{r['case_qty']}{r['sales_unit']}/箱"


def inject_missing(rows, field, count, candidates):
    chosen = rng.sample(candidates, min(count, len(candidates)))
    for idx in chosen:
        rows[idx][field] = None
    return chosen

unit_injected_row_ids = {erp_rows[i]["erp_sku_id"] for i in unit_sample}
erp_key_safe = [i for i in primary_erp_indices if erp_rows[i]["product_seq"] not in dup_product_idxs and erp_rows[i]["product_seq"] not in conflict_product_idxs and erp_rows[i]["erp_sku_id"] not in unit_injected_row_ids]
erp_general_safe = [i for i in primary_erp_indices if erp_rows[i]["product_seq"] not in dup_product_idxs and erp_rows[i]["product_seq"] not in conflict_product_idxs and erp_rows[i]["erp_sku_id"] not in unit_injected_row_ids]
erp_missing_plan = [
    ("barcode", 14, erp_key_safe), ("brand", 6, erp_key_safe), ("category_l2", 8, erp_key_safe),
    ("spec_qty", 12, erp_key_safe), ("spec_unit", 9, erp_key_safe), ("sales_unit", 7, erp_key_safe),
    ("case_qty", 10, erp_general_safe), ("tax_rate", 5, erp_general_safe),
    ("primary_supplier_id", 9, erp_general_safe), ("status", 3, erp_general_safe),
]
for field, cnt, cand in erp_missing_plan:
    inject_missing(erp_rows, field, cnt, cand)

pim_matched_safe = [i for i, r in enumerate(pim_rows) if pim_product_of_row.get(r["pim_spu_id"]) not in conflict_product_idxs]
pim_missing_plan = [
    ("barcode", 11), ("display_title", 3), ("brand", 8), ("category_l2", 7),
    ("spec_qty", 10), ("spec_unit", 6), ("sales_unit", 5), ("tax_rate", 4), ("online_status", 2),
]
for field, cnt in pim_missing_plan:
    inject_missing(pim_rows, field, cnt, pim_matched_safe)

supplier_all_idx = list(range(len(supplier_rows)))
supplier_missing_plan = [
    ("credit_code", 9), ("qualification_no", 12), ("qualification_expire", 15),
    ("contact", 8), ("phone", 7), ("supplier_type", 4), ("tax_rate", 5), ("status", 2),
]
for field, cnt in supplier_missing_plan:
    inject_missing(supplier_rows, field, cnt, supplier_all_idx)

mapping_all_idx = list(range(len(mapping_rows)))
for field, cnt in [("purchase_price", 6), ("moq", 8), ("lead_time_days", 10), ("status", 3)]:
    inject_missing(mapping_rows, field, cnt, mapping_all_idx)

# ============================================================
# 七、检测：重复档案、关键字段缺失、跨表冲突、规格单位异常
# ============================================================
class DSU:
    def __init__(self, n):
        self.p = list(range(n))

    def find(self, x):
        while self.p[x] != x:
            self.p[x] = self.p[self.p[x]]
            x = self.p[x]
        return x

    def union(self, a, b):
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.p[rb] = ra


def detect_product_duplicates(rows):
    n = len(rows)
    dsu = DSU(n)
    key_owner = {}
    for i, r in enumerate(rows):
        keys = []
        if not blank(r.get("barcode")):
            keys.append(("barcode", str(r["barcode"])))
        # 型号+类目+尺码是稳定指纹；规格/单位异常不能反向拆掉重复簇。
        spec_part = "|".join(str(r.get(k) or "") for k in ["model_code", "category_l2", "size_code"])
        keys.append(("model_spec", spec_part))
        for key in keys:
            if key in key_owner:
                dsu.union(i, key_owner[key])
            else:
                key_owner[key] = i
    groups = defaultdict(list)
    for i in range(n):
        groups[dsu.find(i)].append(i)
    clusters = []
    critical = ["barcode", "brand", "category_l2", "spec_qty", "spec_unit", "sales_unit", "tax_rate", "status"]
    for members in groups.values():
        if len(members) < 2:
            continue
        mem_rows = [rows[i] for i in members]
        barcode_values = [str(r.get("barcode")) for r in mem_rows if not blank(r.get("barcode"))]
        match_type = "精确条码重复" if len(barcode_values) == len(mem_rows) and len(set(barcode_values)) == 1 else "模糊规格重复"
        def score(r):
            return sum(0 if blank(r.get(f)) else 1 for f in critical)
        ordered = sorted(mem_rows, key=lambda r: (-score(r), r["created_at"], 0 if r.get("status") == "启用" else 1, r["erp_sku_id"]))
        survivor = ordered[0]
        duplicates = [r["erp_sku_id"] for r in ordered[1:]]
        clusters.append(dict(
            entity_type="商品", system="ERP", rows=ordered, survivor=survivor["erp_sku_id"],
            duplicate_ids=duplicates, match_type=match_type,
            confidence=98 if match_type == "精确条码重复" else 91,
        ))
    clusters.sort(key=lambda c: c["survivor"])
    return clusters


def detect_supplier_duplicates(rows):
    groups = defaultdict(list)
    for i, r in enumerate(rows):
        groups[norm_company(r["supplier_name"])].append(i)
    clusters = []
    critical = ["credit_code", "supplier_type", "qualification_no", "qualification_expire", "contact", "phone", "tax_rate", "status"]
    for members in groups.values():
        if len(members) < 2:
            continue
        mem_rows = [rows[i] for i in members]
        credit_values = [str(r.get("credit_code")) for r in mem_rows if not blank(r.get("credit_code"))]
        match_type = "精确信用代码重复" if len(credit_values) == len(mem_rows) and len(set(credit_values)) == 1 else "模糊名称重复"
        def score(r):
            return sum(0 if blank(r.get(f)) else 1 for f in critical)
        ordered = sorted(mem_rows, key=lambda r: (-score(r), r["created_at"], 0 if r.get("status") == "启用" else 1, r["supplier_id"]))
        survivor = ordered[0]
        clusters.append(dict(
            entity_type="供应商", system="SRM", rows=ordered, survivor=survivor["supplier_id"],
            duplicate_ids=[r["supplier_id"] for r in ordered[1:]], match_type=match_type,
            confidence=97 if match_type == "精确信用代码重复" else 90,
        ))
    clusters.sort(key=lambda c: c["survivor"])
    return clusters

product_clusters = detect_product_duplicates(erp_rows)
supplier_clusters = detect_supplier_duplicates(supplier_rows)
for i, c in enumerate(product_clusters, 1):
    c["cluster_id"] = f"PC-{i:03d}"
for i, c in enumerate(supplier_clusters, 1):
    c["cluster_id"] = f"SC-{i:03d}"

# 商品重复簇索引：条码与型号两条通道均可回溯。
cluster_by_barcode = {}
cluster_by_model = {}
survivor_by_cluster = {}
for c in product_clusters:
    survivor_by_cluster[c["cluster_id"]] = c["survivor"]
    for r in c["rows"]:
        if not blank(r.get("barcode")):
            cluster_by_barcode[str(r["barcode"])] = c["cluster_id"]
        cluster_by_model[str(r["model_code"])] = c["cluster_id"]
erp_by_id = {r["erp_sku_id"]: r for r in erp_rows}
primary_erp_id_set = set(primary_erp_by_product.values())
primary_erp_by_model = {r["model_code"]: r for r in erp_rows if r["erp_sku_id"] in primary_erp_id_set}

severity_by_field = {
    "barcode": "高", "category_l2": "高", "spec_qty": "高", "spec_unit": "高", "sales_unit": "高",
    "primary_supplier_id": "高", "vendor_code": "高", "credit_code": "高", "qualification_expire": "高",
    "status": "中", "online_status": "中", "tax_rate": "中", "brand": "中",
}
CRITICAL_FIELDS = {
    "ERP商品": ["barcode", "product_name", "brand", "category_l2", "spec_qty", "spec_unit", "sales_unit", "case_qty", "tax_rate", "primary_supplier_id", "status"],
    "PIM商品": ["barcode", "display_title", "brand", "category_l2", "spec_qty", "spec_unit", "sales_unit", "tax_rate", "vendor_code", "online_status"],
    "供应商": ["supplier_name", "credit_code", "supplier_type", "qualification_no", "qualification_expire", "contact", "phone", "tax_rate", "status"],
    "供货关系": ["erp_sku_id", "supplier_id", "purchase_price", "moq", "lead_time_days", "status"],
}

missing_issues = []
def scan_missing(rows, entity, system, id_field):
    for r in rows:
        for field in CRITICAL_FIELDS[entity]:
            if blank(r.get(field)):
                missing_issues.append(dict(
                    dimension="关键字段缺失", rule_id="MISS-" + {"ERP商品": "P01", "PIM商品": "M01", "供应商": "S01", "供货关系": "R01"}[entity],
                    entity=entity, system=system, row_ref=r[id_field], field=field,
                    severity=severity_by_field.get(field, "中"),
                    issue_desc=f"{entity}{r[id_field]}关键字段{field}为空",
                    evidence=f"{system}.{id_field}={r[id_field]}；{field}=空",
                    action="补齐字段并回写源系统；未补齐前禁止作为合并留存档",
                    owner={"ERP商品": "商品主数据管理员", "PIM商品": "电商运营专员", "供应商": "供应商主数据管理员", "供货关系": "采购运营专员"}[entity],
                ))

scan_missing(erp_rows, "ERP商品", "ERP", "erp_sku_id")
scan_missing(pim_rows, "PIM商品", "PIM", "pim_spu_id")
scan_missing(supplier_rows, "供应商", "SRM", "supplier_id")
scan_missing(mapping_rows, "供货关系", "SRM", "map_id")

# 跨表商品冲突：先按条码、再按型号+规格匹配到商品重复簇的留存档。
erp_status_to_pim = {"启用": "在售", "停用": "下架", "淘汰": "下架"}
conflict_issues = []
matched_pim = []
pim_only = []
matched_product_ids = set()
for pr in pim_rows:
    cid = None
    if not blank(pr.get("barcode")) and str(pr["barcode"]) in cluster_by_barcode:
        cid = cluster_by_barcode[str(pr["barcode"])]
    elif not blank(pr.get("model_code")) and str(pr["model_code"]) in cluster_by_model:
        cid = cluster_by_model[str(pr["model_code"])]
    if cid is not None:
        er = erp_by_id[survivor_by_cluster[cid]]
    elif not blank(pr.get("model_code")) and str(pr["model_code"]) in primary_erp_by_model:
        er = primary_erp_by_model[str(pr["model_code"])]
        cid = "SINGLE-" + str(pr["model_code"])
    else:
        pim_only.append(pr)
        continue
    pidx = erp_product_of_row.get(er["erp_sku_id"])
    if pidx is not None:
        matched_product_ids.add(pidx)
    matched_pim.append((pr, er, cid))
    checks = [
        ("brand", "brand", "CONF-P01", "品牌冲突", "高"),
        ("category_l2", "category_l2", "CONF-P02", "类目冲突", "高"),
        ("spec_qty", "spec_qty", "CONF-P03", "规格数量冲突", "高"),
        ("spec_unit", "spec_unit", "CONF-P04", "规格单位冲突", "高"),
        ("sales_unit", "sales_unit", "CONF-P05", "销售单位冲突", "中"),
        ("tax_rate", "tax_rate", "CONF-P06", "税率冲突", "中"),
    ]
    for ef, pf, rule, label, sev in checks:
        ev, pv = er.get(ef), pr.get(pf)
        if blank(ev) or blank(pv):
            continue
        if ev != pv:
            conflict_issues.append(dict(
                dimension="跨表冲突", rule_id=rule, entity="商品", system="ERP↔PIM",
                row_ref=f"{er['erp_sku_id']}|{pr['pim_spu_id']}", field=pf, severity=sev,
                issue_desc=f"{label}：ERP与PIM不一致",
                evidence=f"ERP.{ef}={ev}；PIM.{pf}={pv}；匹配簇={cid}",
                action="以ERP留存档为暂定权威，电商侧复核后回写；冲突关闭前禁止批量上架",
                owner="商品主数据管理员",
            ))
    ev, pv = er.get("status"), pr.get("online_status")
    if not blank(ev) and not blank(pv) and erp_status_to_pim.get(ev) != pv:
        conflict_issues.append(dict(
            dimension="跨表冲突", rule_id="CONF-P07", entity="商品", system="ERP↔PIM",
            row_ref=f"{er['erp_sku_id']}|{pr['pim_spu_id']}", field="online_status", severity="高",
            issue_desc="生命周期状态冲突：ERP与PIM在售状态不一致",
            evidence=f"ERP.status={ev}；PIM.online_status={pv}；匹配簇={cid}",
            action="按ERP生命周期先下架或恢复；完成状态回写后再复核库存与价格",
            owner="商品主数据管理员",
        ))
    ev, pv = er.get("primary_supplier_id"), pr.get("vendor_code")
    if not blank(ev) and not blank(pv):
        ec = supplier_canonical_of_row.get(str(ev))
        pc = supplier_canonical_of_row.get(str(pv))
        if ec is not None and pc is not None and ec != pc:
            conflict_issues.append(dict(
                dimension="跨表冲突", rule_id="CONF-P08", entity="商品", system="ERP↔PIM",
                row_ref=f"{er['erp_sku_id']}|{pr['pim_spu_id']}", field="vendor_code", severity="高",
                issue_desc="主供应商映射冲突：ERP主供与PIM供应商不一致",
                evidence=f"ERP.primary_supplier_id={ev}(canon={ec})；PIM.vendor_code={pv}(canon={pc})",
                action="采购与电商共同确认主供；若为多供应商场景须改挂备选而非覆盖主供字段",
                owner="采购运营专员",
            ))

erp_only_product_idxs = sorted(set(range(300)) - matched_product_ids)

# 供货关系冲突：孤儿引用、主供不一致、采购价偏离、供应商状态冲突。
for mr in mapping_rows:
    erp_ok = mr["erp_sku_id"] in erp_by_id
    sup_ok = mr["supplier_id"] in supplier_by_id
    if not erp_ok or not sup_ok:
        conflict_issues.append(dict(
            dimension="跨表冲突", rule_id="CONF-R01", entity="供货关系", system="ERP↔SRM",
            row_ref=mr["map_id"], field="erp_sku_id/supplier_id", severity="高",
            issue_desc="供货关系存在孤儿引用",
            evidence=f"erp_sku_id={mr['erp_sku_id']}({'存在' if erp_ok else '不存在'})；supplier_id={mr['supplier_id']}({'存在' if sup_ok else '不存在'})",
            action="作废孤儿关系或补建主档；未关闭前禁止参与补货计算",
            owner="采购运营专员",
        ))
        continue
    er = erp_by_id[mr["erp_sku_id"]]
    sr = supplier_by_id[mr["supplier_id"]]
    if mr["relation_type"] == "主供货" and not blank(er.get("primary_supplier_id")):
        map_canon = supplier_canonical_of_row.get(mr["supplier_id"])
        erp_canon = supplier_canonical_of_row.get(str(er["primary_supplier_id"]))
        if map_canon is not None and erp_canon is not None and map_canon != erp_canon:
            conflict_issues.append(dict(
                dimension="跨表冲突", rule_id="CONF-R02", entity="供货关系", system="ERP↔SRM",
                row_ref=mr["map_id"], field="supplier_id", severity="高",
                issue_desc="主供货关系供应商与ERP主供字段不一致",
                evidence=f"ERP.primary_supplier_id={er['primary_supplier_id']}(canon={erp_canon})；MAP.supplier_id={mr['supplier_id']}(canon={map_canon})",
                action="以采购合同与最新调价单确认主供；同步ERP与SRM，禁止双口径并存",
                owner="采购运营专员",
            ))
    if mr["relation_type"] == "主供货" and not blank(mr.get("purchase_price")) and not blank(er.get("standard_cost")):
        base = float(er["standard_cost"])
        diff = abs(float(mr["purchase_price"]) - base) / base if base else 0
        if diff > 0.10:
            conflict_issues.append(dict(
                dimension="跨表冲突", rule_id="CONF-R03", entity="供货关系", system="ERP↔SRM",
                row_ref=mr["map_id"], field="purchase_price", severity="中",
                issue_desc="采购价与ERP标准成本偏离超过10%",
                evidence=f"ERP.standard_cost={base:.2f}；MAP.purchase_price={float(mr['purchase_price']):.2f}；偏离率={diff:.1%}",
                action="核对最新采购合同与成本卷积时点；无合同依据则回写标准成本或冻结采购价",
                owner="采购运营专员",
            ))
    if mr.get("status") == "生效" and not blank(sr.get("status")) and sr.get("status") in ("停用", "冻结"):
        conflict_issues.append(dict(
            dimension="跨表冲突", rule_id="CONF-R04", entity="供货关系", system="SRM↔SRM",
            row_ref=mr["map_id"], field="status", severity="高",
            issue_desc="供应商已停用/冻结但供货关系仍生效",
            evidence=f"SUPPLIER.status={sr['status']}；MAP.status={mr['status']}",
            action="立即失效关系或恢复供应商启用状态；触发在途订单人工复核",
            owner="供应商主数据管理员",
        ))

# 规格单位异常：仅扫ERP商品主档，判例独立于跨表冲突。
unit_issues = []
for r in erp_rows:
    std = CAT_BY_L2.get(r.get("category_l2"))
    if std is None:
        continue
    parsed = parse_spec_text(r.get("spec_text"))
    if parsed and not blank(r.get("spec_qty")) and not blank(r.get("spec_unit")):
        pq, pu, su = parsed
        if pq != r["spec_qty"] or pu != r["spec_unit"]:
            unit_issues.append(dict(
                dimension="规格单位不一致", rule_id="UNIT-P01", entity="ERP商品", system="ERP",
                row_ref=r["erp_sku_id"], field="spec_text/spec_qty/spec_unit", severity="高",
                issue_desc="规格文本与结构化规格不一致",
                evidence=f"spec_text解析={pq}{pu}/{su}；结构化={r['spec_qty']}{r['spec_unit']}/{r['sales_unit']}",
                action="按 approved 规格库回写结构化字段；规格文本由系统拼接而非手工维护",
                owner="商品主数据管理员",
            ))
    if not blank(r.get("spec_unit")) and r["spec_unit"] != std["spec_unit"]:
        unit_issues.append(dict(
            dimension="规格单位不一致", rule_id="UNIT-P02", entity="ERP商品", system="ERP",
            row_ref=r["erp_sku_id"], field="spec_unit", severity="高",
            issue_desc="类目规格单位不符合标准",
            evidence=f"类目{r['category_l2']}标准规格单位={std['spec_unit']}；实际={r['spec_unit']}",
            action="按类目标准换算或纠正单位；禁止跨量纲直接合并",
            owner="商品主数据管理员",
        ))
    if not blank(r.get("sales_unit")) and r["sales_unit"] != std["sales_unit"]:
        alias_target = UNIT_ALIAS.get(str(r["sales_unit"]), "无映射")
        unit_issues.append(dict(
            dimension="规格单位不一致", rule_id="UNIT-P03", entity="ERP商品", system="ERP",
            row_ref=r["erp_sku_id"], field="sales_unit", severity="中",
            issue_desc="销售单位未按类目标准化",
            evidence=f"类目标准销售单位={std['sales_unit']}；实际={r['sales_unit']}；别名映射={alias_target}",
            action="可按别名映射的批量回写标准单位；无映射的进入人工复核",
            owner="商品主数据管理员",
        ))
    if not blank(r.get("case_qty")) and r["case_qty"] not in std["case_options"]:
        unit_issues.append(dict(
            dimension="规格单位不一致", rule_id="UNIT-P04", entity="ERP商品", system="ERP",
            row_ref=r["erp_sku_id"], field="case_qty", severity="中",
            issue_desc="箱规偏离类目标准",
            evidence=f"类目标准箱规={std['case_options']}；实际case_qty={r['case_qty']}",
            action="复核实物装箱数；确属特殊装量的补类目例外审批，否则回写标准箱规",
            owner="商品主数据管理员",
        ))

# 重复档案问题实例按“非留存档行”计入台账。
duplicate_issues = []
for c in product_clusters:
    for dup_id in c["duplicate_ids"]:
        duplicate_issues.append(dict(
            dimension="重复档案", rule_id="DUP-P01", entity="商品", system="ERP", row_ref=dup_id,
            field="archive_identity", severity="高",
            issue_desc=f"商品重复档案簇{c['cluster_id']}的非留存档",
            evidence=f"survivor={c['survivor']}；duplicate={dup_id}；match_type={c['match_type']}；confidence={c['confidence']}%",
            action="冻结非留存档，迁移供货/库存/在售引用后逻辑停用并保留合并审计轨迹",
            owner="商品主数据管理员",
        ))
for c in supplier_clusters:
    for dup_id in c["duplicate_ids"]:
        duplicate_issues.append(dict(
            dimension="重复档案", rule_id="DUP-S01", entity="供应商", system="SRM", row_ref=dup_id,
            field="archive_identity", severity="高",
            issue_desc=f"供应商重复档案簇{c['cluster_id']}的非留存档",
            evidence=f"survivor={c['survivor']}；duplicate={dup_id}；match_type={c['match_type']}；confidence={c['confidence']}%",
            action="冻结非留存档，迁移供货关系/合同/资质引用后逻辑停用并保留合并审计轨迹",
            owner="供应商主数据管理员",
        ))

# ============================================================
# 八、问题台账与聚合指标
# ============================================================
sla_by_severity = {"高": 3, "中": 5, "低": 10}
all_issues = duplicate_issues + missing_issues + conflict_issues + unit_issues
sort_order = {"高": 0, "中": 1, "低": 2}
all_issues.sort(key=lambda x: (sort_order.get(x["severity"], 9), x["dimension"], x["rule_id"], str(x["row_ref"]), str(x["field"])))
for i, issue in enumerate(all_issues, 1):
    issue["issue_id"] = f"DQ-{i:04d}"
    issue["sla_days"] = sla_by_severity[issue["severity"]]
    issue["status"] = "待处置"

severity_counts = Counter(i["severity"] for i in all_issues)
rule_counts = Counter(i["rule_id"] for i in all_issues)
dimension_counts = Counter(i["dimension"] for i in all_issues)
missing_by_system = Counter(i["system"] for i in missing_issues)
missing_by_entity = Counter(i["entity"] for i in missing_issues)
missing_by_field = Counter((i["system"], i["field"]) for i in missing_issues)
missing_by_entity_field = Counter((i["entity"], i["field"]) for i in missing_issues)
missing_records = len({(i["system"], i["row_ref"]) for i in missing_issues})
conflict_by_rule = Counter(i["rule_id"] for i in conflict_issues)
unit_by_rule = Counter(i["rule_id"] for i in unit_issues)
unit_affected_rows = len({i["row_ref"] for i in unit_issues})

product_dup_excess = sum(len(c["duplicate_ids"]) for c in product_clusters)
supplier_dup_excess = sum(len(c["duplicate_ids"]) for c in supplier_clusters)
product_rows_in_clusters = sum(len(c["rows"]) for c in product_clusters)
supplier_rows_in_clusters = sum(len(c["rows"]) for c in supplier_clusters)
product_exact = sum(1 for c in product_clusters if c["match_type"] == "精确条码重复")
product_fuzzy = len(product_clusters) - product_exact
supplier_exact = sum(1 for c in supplier_clusters if c["match_type"] == "精确信用代码重复")
supplier_fuzzy = len(supplier_clusters) - supplier_exact

total_records = len(erp_rows) + len(pim_rows) + len(supplier_rows) + len(mapping_rows)
severity_weight = {"高": 5, "中": 2, "低": 1}
weighted_points = sum(severity_weight[i["severity"]] for i in all_issues)
quality_score = round(max(0.0, 100 - weighted_points / (total_records * 5) * 100), 1)
match_rate = round(len(matched_pim) / 300 * 100, 1)

# 合并建议行。
product_cluster_rows = []
for c in product_clusters:
    dup_ids = c["duplicate_ids"]
    fragments = sum(1 for mr in mapping_rows if mr["erp_sku_id"] in dup_ids)
    key_fields = sorted({str(r.get("category_l2") or "") for r in c["rows"]})
    product_cluster_rows.append(dict(
        cluster_id=c["cluster_id"], entity_type="商品", system=c["system"], match_type=c["match_type"],
        rows_involved=len(c["rows"]), excess_rows=len(dup_ids), survivor_id=c["survivor"],
        merge_ids="、".join(dup_ids), confidence=c["confidence"] / 100,
        relation_fragments=fragments,
        action="保留%s；冻结并合并%s" % (c["survivor"], "、".join(dup_ids)),
        key_fields="/".join(key_fields),
    ))
supplier_cluster_rows = []
for c in supplier_clusters:
    dup_ids = c["duplicate_ids"]
    fragments = sum(1 for mr in mapping_rows if mr["supplier_id"] in dup_ids)
    supplier_cluster_rows.append(dict(
        cluster_id=c["cluster_id"], entity_type="供应商", system=c["system"], match_type=c["match_type"],
        rows_involved=len(c["rows"]), excess_rows=len(dup_ids), survivor_id=c["survivor"],
        merge_ids="、".join(dup_ids), confidence=c["confidence"] / 100,
        relation_fragments=fragments,
        action="保留%s；冻结并合并%s" % (c["survivor"], "、".join(dup_ids)),
        key_fields="统一社会信用代码+供应商名称",
    ))
cluster_rows = product_cluster_rows + supplier_cluster_rows

# ============================================================
# 九、Excel写入工具
# ============================================================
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
        rr = r + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt, bold=(bold_last and ri == len(rows)))
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    wrap_all(ws, min_row=1)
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
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{R_NS}}}id"]]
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


def rows_from_dicts(rows, columns):
    return [[r.get(c) for c in columns] for r in rows]

# ============================================================
# 十、附件01：质检范围与规则口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "质检范围"
scope_rows = [
    ["ERP商品主数据", "ERP", len(erp_rows), "商品档案行；含重复档案", SNAPSHOT_DATE, "按erp_sku_id逐行扫描"],
    ["PIM商品档案", "PIM", len(pim_rows), "电商商品档案；含PIM-only", SNAPSHOT_DATE, "按条码/型号+规格匹配ERP"],
    ["供应商主数据", "SRM", len(supplier_rows), "供应商档案行；含重复档案", SNAPSHOT_DATE, "按supplier_id逐行扫描"],
    ["供货关系", "SRM", len(mapping_rows), "商品-供应商关系；含备选与碎片关系", SNAPSHOT_DATE, "校验ERP/SRM引用、主供、价格与状态"],
]
table(ws, 1, ["对象", "来源系统", "档案行数", "范围说明", "快照日期", "扫描口径"], scope_rows,
      fmts={3: NUM}, widths=[18, 12, 12, 42, 14, 48],
      title=f"{ENTITY} · 附件01 商品/供应商主数据专项质检范围（{PROJECT}）",
      notes=["边界：本题只扫主数据实体与主数据间关系，不扫订单、库存流水、销售流水或财务凭证；交易四维规则不属于本题口径。"])
ws = wb.create_sheet("关键字段矩阵")
kf_rows = []
for entity, fields in CRITICAL_FIELDS.items():
    for f in fields:
        kf_rows.append([entity, f, severity_by_field.get(f, "中"), "空值即计1个缺失实例", "缺失行先补齐，再参与重复合并/跨表冲突判定"])
table(ws, 1, ["实体", "关键字段", "缺失严重度", "判定口径", "处置约束"], kf_rows,
      widths=[14, 22, 12, 32, 54],
      title=f"{ENTITY} · 关键字段矩阵",
      notes=["同一行多个关键字段为空时按字段实例分别计数；唯一受影响档案数在交付物中单独统计。"])
ws = wb.create_sheet("质检规则库")
rule_rows = [
    ["DUP-P01", "重复档案", "商品ERP档案存在重复簇", "条码精确匹配或型号+类目+尺码+规格模糊匹配", "高", 3],
    ["DUP-S01", "重复档案", "供应商档案存在重复簇", "统一社会信用代码精确匹配或供应商名称标准化后模糊匹配", "高", 3],
    ["MISS-P01", "关键字段缺失", "ERP商品关键字段为空", "关键字段矩阵逐项扫描", "按字段", 3],
    ["MISS-M01", "关键字段缺失", "PIM商品关键字段为空", "关键字段矩阵逐项扫描", "按字段", 3],
    ["MISS-S01", "关键字段缺失", "供应商关键字段为空", "关键字段矩阵逐项扫描", "按字段", 3],
    ["MISS-R01", "关键字段缺失", "供货关系关键字段为空", "关键字段矩阵逐项扫描", "按字段", 5],
    ["CONF-P01", "跨表冲突", "ERP与PIM品牌不一致", "匹配到同一商品簇后逐字段比较", "高", 3],
    ["CONF-P02", "跨表冲突", "ERP与PIM类目不一致", "匹配到同一商品簇后逐字段比较", "高", 3],
    ["CONF-P03", "跨表冲突", "ERP与PIM规格数量不一致", "规格数量精确比较", "高", 3],
    ["CONF-P04", "跨表冲突", "ERP与PIM规格单位不一致", "规格单位精确比较", "高", 3],
    ["CONF-P05", "跨表冲突", "ERP与PIM销售单位不一致", "销售单位精确比较", "中", 5],
    ["CONF-P06", "跨表冲突", "ERP与PIM税率不一致", "税率数值精确比较", "中", 5],
    ["CONF-P07", "跨表冲突", "ERP生命周期与PIM在售状态不一致", "ERP启用↔PIM在售，停用/淘汰↔下架", "高", 3],
    ["CONF-P08", "跨表冲突", "ERP主供与PIM供应商不一致", "供应商先按重复簇归一后比较", "高", 3],
    ["CONF-R01", "跨表冲突", "供货关系孤儿引用", "erp_sku_id或supplier_id在主表不存在", "高", 3],
    ["CONF-R02", "跨表冲突", "主供货供应商与ERP主供不一致", "供应商重复簇归一后比较", "高", 3],
    ["CONF-R03", "跨表冲突", "采购价与ERP标准成本偏离超过10%", "abs(采购价-标准成本)/标准成本>10%", "中", 5],
    ["CONF-R04", "跨表冲突", "供应商停用/冻结但关系仍生效", "供应商状态与关系状态交叉检查", "高", 3],
    ["UNIT-P01", "规格单位不一致", "规格文本与结构化规格不一致", "解析spec_text的数量/单位并比对结构化字段", "高", 3],
    ["UNIT-P02", "规格单位不一致", "类目规格单位不合法", "附件05类目单位标准", "高", 3],
    ["UNIT-P03", "规格单位不一致", "销售单位未标准化", "别名映射后仍须回写标准单位", "中", 5],
    ["UNIT-P04", "规格单位不一致", "箱规偏离类目标准", "case_qty须属于类目标准箱规集合", "中", 5],
]
table(ws, 1, ["规则ID", "维度", "规则名称", "判定逻辑", "默认严重度", "SLA工作日"], rule_rows,
      widths=[12, 16, 34, 62, 12, 12],
      title=f"{ENTITY} · 主数据质检规则库",
      notes=["缺失字段不参与对应冲突判定；缺失本身单独计数，避免同一空值被重复放大。"])
ws = wb.create_sheet("分级处置口径")
sev_rows = [
    ["高", "影响唯一性、主供、上架状态、跨表关键一致性或量纲可比性", "T+3工作日", "冻结写入口→责任owner复核→回写→抽检关闭"],
    ["中", "影响成本、税率、单位标准化、箱规复算但不直接改变实体唯一性", "T+5工作日", "责任owner复核→批量回写→抽检关闭"],
    ["低", "展示或描述性偏差，不影响主数据实体判别", "T+10工作日", "纳入例行治理"],
]
table(ws, 1, ["严重度", "判定边界", "SLA", "关闭路径"], sev_rows,
      widths=[10, 68, 16, 58],
      title=f"{ENTITY} · 主数据问题分级处置口径")
ws = wb.create_sheet("判例边界")
boundary_rows = [
    ["计入", "ERP/PIM商品档案、SRM供应商档案、商品-供应商供货关系"],
    ["不计入", "订单行、支付流水、库存流水、财务凭证、月销量时效性等交易流水四维规则"],
    ["重复合并", "只合并同一物理商品或同一法人主体；相似规格、系列款、替代品不得合并"],
    ["跨表匹配", "先条码精确匹配；无条码再按型号+类目+尺码+规格模糊匹配；匹配不到计ERP-only或PIM-only覆盖缺口"],
    ["冲突判定", "任一侧关键字段缺失时，该字段不判冲突，只计缺失"],
    ["单位标准化", "别名可映射不等于合规；必须回写类目标准单位"],
]
table(ws, 1, ["边界类型", "口径"], boundary_rows, widths=[16, 120],
      title=f"{ENTITY} · 判例边界")
wb.save(os.path.join(ATT, "附件01_主数据质检范围与规则口径.xlsx"))
print("att01 done")

# ============================================================
# 十一、附件02/03/04/05：输入快照与标准
# ============================================================
erp_cols = ["erp_sku_id", "barcode", "product_name", "model_code", "brand", "category_l1", "category_l2", "size_code",
            "spec_text", "spec_qty", "spec_unit", "sales_unit", "case_qty", "tax_rate", "status", "primary_supplier_id",
            "standard_cost", "purchaser", "shelf_life_days", "safety_stock", "created_at", "updated_at"]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "ERP商品主数据"
table(ws, 1, erp_cols, rows_from_dicts([{k: v for k, v in r.items() if k != "product_seq"} for r in erp_rows], erp_cols),
      fmts={14: PCT1, 17: CNY, 19: NUM, 20: NUM},
      widths=[13, 15, 44, 16, 18, 12, 12, 10, 36, 10, 10, 10, 10, 10, 10, 16, 12, 12, 12, 12, 12, 12],
      title=f"{ENTITY} · 附件02 ERP商品主数据快照（{len(erp_rows)}行，{SNAPSHOT_DATE}）",
      notes=["说明：空单元格为抽取时真实空值；created_at/updated_at用于重复档案留存优先级判断。"])
ws = wb.create_sheet("字段字典")
fd_rows = [
    ["erp_sku_id", "ERP商品档案唯一行ID", "不空"],
    ["barcode", "商品条码", "关键字段；精确重复匹配通道"],
    ["product_name", "商品档案名称", "关键字段"],
    ["model_code", "内部型号", "型号+规格模糊重复匹配通道"],
    ["spec_text", "人工维护规格文本", "与结构化规格交叉校验"],
    ["spec_qty/spec_unit", "结构化规格数量/单位", "关键字段；单位标准化"],
    ["sales_unit/case_qty", "销售单位/箱规", "关键字段；箱规标准化"],
    ["primary_supplier_id", "ERP主供应商", "与PIM vendor_code、SRM供货关系交叉校验"],
    ["standard_cost", "ERP标准成本", "与主供货采购价偏离>10%判冲突"],
]
table(ws, 1, ["字段", "含义", "质检用途"], fd_rows, widths=[24, 48, 68], title="ERP字段字典")
wb.save(os.path.join(ATT, "附件02_ERP商品主数据快照.xlsx"))
print("att02 done")

pim_cols = ["pim_spu_id", "barcode", "display_title", "model_code", "brand", "category_l1", "category_l2", "size_code",
            "spec_qty", "spec_unit", "sales_unit", "tax_rate", "vendor_code", "online_status", "updated_at"]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "PIM商品档案"
table(ws, 1, pim_cols, rows_from_dicts(pim_rows, pim_cols),
      fmts={12: PCT1}, widths=[13, 15, 52, 16, 18, 12, 12, 10, 10, 10, 10, 10, 14, 12, 12],
      title=f"{ENTITY} · 附件03 PIM商品档案快照（{len(pim_rows)}行，{SNAPSHOT_DATE}）",
      notes=["说明：PIM-only记录没有ERP对应商品簇；匹配规则见附件01/附件05。"])
ws = wb.create_sheet("字段字典")
fd_rows = [
    ["pim_spu_id", "PIM商品档案唯一行ID", "不空"],
    ["barcode", "商品条码", "ERP精确匹配优先键"],
    ["display_title", "电商展示标题", "关键字段；不参与规格判等"],
    ["model_code", "内部型号", "无条码时与ERP模糊匹配"],
    ["vendor_code", "电商供应商编码", "与ERP主供字段按供应商重复簇归一后比较"],
    ["online_status", "电商在售状态", "ERP启用↔在售、停用/淘汰↔下架"],
]
table(ws, 1, ["字段", "含义", "质检用途"], fd_rows, widths=[24, 48, 68], title="PIM字段字典")
wb.save(os.path.join(ATT, "附件03_PIM商品档案快照.xlsx"))
print("att03 done")

sup_cols = ["supplier_id", "supplier_name", "credit_code", "legal_rep", "supplier_type", "city", "qualification_no",
            "qualification_expire", "contact", "phone", "tax_rate", "status", "created_at"]
map_cols = ["map_id", "erp_sku_id", "supplier_id", "relation_type", "purchase_price", "moq", "lead_time_days", "status", "effective_from"]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "供应商主数据"
table(ws, 1, sup_cols, rows_from_dicts([{k: v for k, v in r.items() if k != "canonical_seq"} for r in supplier_rows], sup_cols),
      fmts={11: PCT1}, widths=[13, 42, 22, 10, 12, 10, 20, 14, 10, 14, 10, 10, 12],
      title=f"{ENTITY} · 附件04 供应商主数据快照（{len(supplier_rows)}行）",
      notes=["说明：供应商名称与统一社会信用代码均为重复识别输入；空值是抽取时真实空值。"])
ws = wb.create_sheet("供货关系")
table(ws, 1, map_cols, rows_from_dicts([{k: v for k, v in r.items() if k != "product_seq"} for r in mapping_rows], map_cols),
      fmts={5: CNY, 6: NUM, 7: NUM}, widths=[12, 13, 13, 14, 12, 10, 12, 10, 12],
      title=f"{ENTITY} · 商品-供应商供货关系（{len(mapping_rows)}行）",
      notes=["relation_type=重复档案碎片表示关系挂在商品重复非留存档上；孤儿引用也被保留用于质检。"])
ws = wb.create_sheet("字段字典")
fd_rows = [
    ["supplier_id", "供应商档案唯一行ID", "重复簇归一前的物理档案ID"],
    ["credit_code", "统一社会信用代码", "供应商精确重复匹配键"],
    ["qualification_no/expire", "生产/经营资质编号与效期", "供应商关键字段"],
    ["map_id", "供货关系唯一行ID", "不空"],
    ["relation_type", "主供货/备选供货/重复档案碎片", "只有主供货参与ERP主供一致性判定"],
    ["purchase_price", "供货采购价", "与ERP standard_cost偏离>10%判冲突"],
]
table(ws, 1, ["字段", "含义", "质检用途"], fd_rows, widths=[28, 48, 68], title="供应商与供货关系字段字典")
wb.save(os.path.join(ATT, "附件04_供应商主数据与供货关系.xlsx"))
print("att04 done")

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目单位标准"
cat_rows = [[c["l1"], c["l2"], c["spec_unit"], c["sales_unit"], "/".join(map(str, c["case_options"])), "/".join(c["sizes"])]
            for c in CATS]
table(ws, 1, ["一级类目", "二级类目", "标准规格单位", "标准销售单位", "标准箱规集合", "尺码/规格组"], cat_rows,
      widths=[14, 14, 14, 14, 16, 34],
      title=f"{ENTITY} · 附件05 类目单位标准",
      notes=["spec_unit跨类目不得直接比较；case_qty不在标准集合即判UNIT-P04，特殊装量须补例外审批。"])
ws = wb.create_sheet("单位别名映射")
alias_rows = [[k, v, "可映射仍须回写标准单位"] for k, v in sorted(UNIT_ALIAS.items())]
table(ws, 1, ["原单位", "标准映射", "处置口径"], alias_rows, widths=[16, 16, 58], title="单位别名映射")
ws = wb.create_sheet("规格解析规则")
parse_rows = [
    ["规格文本格式", "{尺码}｜{数量}{规格单位}/{销售单位}｜{箱规}{销售单位}/箱", "正则提取第一个数量+规格单位+/+销售单位"],
    ["结构化一致性", "spec_text解析数量=spec_qty且解析单位=spec_unit", "不一致判UNIT-P01"],
    ["类目单位一致性", "spec_unit=类目标准规格单位", "不一致判UNIT-P02"],
    ["销售单位一致性", "sales_unit=类目标准销售单位", "不一致判UNIT-P03；别名映射只用于回写路径，不改变判例"],
    ["箱规一致性", "case_qty属于类目标准箱规集合", "不一致判UNIT-P04"],
]
table(ws, 1, ["规则", "标准", "判定"], parse_rows, widths=[22, 70, 62], title="规格解析规则")
ws = wb.create_sheet("匹配与归一规则")
match_rows = [
    ["商品精确重复", "barcode完全一致", "同一簇内至少两行共享条码；结合型号+规格确认同一物理商品"],
    ["商品模糊重复", "model_code+category_l2+size_code+spec_qty+spec_unit一致", "名称只做标准化辅助，不因营销后缀拆簇"],
    ["供应商精确重复", "credit_code完全一致", "结合供应商名称确认同一法人主体"],
    ["供应商模糊重复", "supplier_name去空格/括号/公司后缀后一致", "信用代码缺失或录入差异时启用"],
    ["ERP-PIM匹配", "先barcode精确匹配，再model_code+规格匹配", "匹配不到ERP商品簇的PIM记录计PIM-only覆盖缺口"],
    ["供应商归一", "同一供应商重复簇内supplier_id视为同一法人主体", "跨表供应商比较必须先把重复ID归一"],
]
table(ws, 1, ["匹配类型", "键", "口径"], match_rows, widths=[22, 66, 68], title="匹配与归一规则")
wb.save(os.path.join(ATT, "附件05_规格单位与类目标准.xlsx"))
print("att05 done")

# ============================================================
# 十二、交付物：商品供应商主数据专项质检报告.xlsx
# ============================================================
cluster_headers = ["cluster_id", "entity_type", "system", "match_type", "rows_involved", "excess_rows", "survivor_id",
                   "merge_ids", "confidence", "relation_fragments", "action", "key_fields"]
missing_headers = ["issue_id", "system", "row_ref", "entity", "field", "severity", "issue_desc", "evidence", "action", "owner", "sla_days"]
conflict_headers = ["issue_id", "rule_id", "system", "row_ref", "field", "severity", "issue_desc", "evidence", "action", "owner", "sla_days"]
unit_headers = conflict_headers[:]
ledger_headers = ["issue_id", "dimension", "rule_id", "entity", "system", "row_ref", "field", "severity", "owner", "sla_days", "status", "issue_desc", "evidence", "action"]

cluster_data = rows_from_dicts(cluster_rows, cluster_headers)
missing_data = rows_from_dicts(missing_issues, missing_headers)
conflict_data = rows_from_dicts(conflict_issues, conflict_headers)
unit_data = rows_from_dicts(unit_issues, unit_headers)
ledger_data = rows_from_dicts(all_issues, ledger_headers)

cluster_end = 3 + len(cluster_data)
missing_end = 3 + len(missing_data)
conflict_end = 3 + len(conflict_data)
unit_end = 3 + len(unit_data)
ledger_end = 3 + len(ledger_data)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "质检总览"
# 手工布局，关键指标均为真实公式+缓存值。
summary_rows = [
    ("主数据档案总行数", total_records, "ERP+PIM+供应商+供货关系"),
    ("物理商品数", 300, "ERP商品主数据去重后的实体数"),
    ("ERP商品档案行数", len(erp_rows), "含重复档案"),
    ("PIM商品档案行数", len(pim_rows), f"匹配ERP {len(matched_pim)}行；PIM-only {len(pim_only)}行"),
    ("供应商档案行数", len(supplier_rows), "含重复档案"),
    ("供货关系行数", len(mapping_rows), "含主供货/备选/碎片/孤儿"),
    ("商品重复簇数", len(product_clusters), f"精确{product_exact}簇；模糊{product_fuzzy}簇"),
    ("供应商重复簇数", len(supplier_clusters), f"精确{supplier_exact}簇；模糊{supplier_fuzzy}簇"),
    ("重复非留存档行数", product_dup_excess + supplier_dup_excess, f"商品{product_dup_excess}行；供应商{supplier_dup_excess}行"),
    ("关键字段缺失实例数", len(missing_issues), f"受影响档案{missing_records}行"),
    ("跨表冲突判例数", len(conflict_issues), "ERP↔PIM与ERP↔SRM/SRM状态冲突"),
    ("规格单位异常实例数", len(unit_issues), f"影响ERP商品{unit_affected_rows}行"),
    ("高严重度问题数", severity_counts.get("高", 0), "SLA T+3工作日"),
    ("中严重度问题数", severity_counts.get("中", 0), "SLA T+5工作日"),
    ("问题严重度加权分", weighted_points, "高=5，中=2，低=1"),
    ("主数据健康分", quality_score, "100-加权分/(档案行数×5)×100"),
    ("ERP-PIM商品匹配率", match_rate / 100, f"匹配{len(matched_pim)}/300；ERP-only{len(erp_only_product_idxs)}"),
]
ws.cell(row=1, column=1, value=f"{ENTITY} · 商品/供应商主数据专项质检报告（{PROJECT}，快照{SNAPSHOT_DATE}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for c, h in enumerate(["指标", "数值", "口径/证据", "公式说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for i, (label, val, note) in enumerate(summary_rows, 4):
    put(ws, i, 1, label, bold=True)
    fmt = PCT1 if label == "ERP-PIM商品匹配率" else (NUM1 if label == "主数据健康分" else NUM)
    if label == "重复非留存档行数":
        formula = f"=SUM('重复档案簇'!F4:F{cluster_end})"
        put(ws, i, 2, (formula, val), fmt=fmt)
    elif label == "关键字段缺失实例数":
        formula = f"=COUNTA('关键字段缺失明细'!A4:A{missing_end})"
        put(ws, i, 2, (formula, val), fmt=fmt)
    elif label == "跨表冲突判例数":
        formula = f"=COUNTA('跨表冲突明细'!A4:A{conflict_end})"
        put(ws, i, 2, (formula, val), fmt=fmt)
    elif label == "规格单位异常实例数":
        formula = f"=COUNTA('规格单位异常明细'!A4:A{unit_end})"
        put(ws, i, 2, (formula, val), fmt=fmt)
    elif label == "高严重度问题数":
        formula = f"=COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"高\")"
        put(ws, i, 2, (formula, val), fmt=fmt)
    elif label == "中严重度问题数":
        formula = f"=COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"中\")"
        put(ws, i, 2, (formula, val), fmt=fmt)
    elif label == "问题严重度加权分":
        formula = f"=COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"高\")*5+COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"中\")*2+COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"低\")*1"
        put(ws, i, 2, (formula, val), fmt=fmt)
    elif label == "主数据健康分":
        # B4为档案总行数，B18为加权分（按本表固定行位）。
        formula = "=100-B18/(B4*5)*100"
        put(ws, i, 2, (formula, val), fmt=fmt)
    else:
        put(ws, i, 2, val, fmt=fmt)
    put(ws, i, 3, note)
    put(ws, i, 4, "公式单元格含OOXML缓存值" if label in {"重复非留存档行数", "关键字段缺失实例数", "跨表冲突判例数", "规格单位异常实例数", "高严重度问题数", "中严重度问题数", "问题严重度加权分", "主数据健康分"} else "静态范围口径")
autowidth(ws, [28, 16, 68, 34])
ws.freeze_panes = "A4"

ws = wb.create_sheet("范围与完整性")
scope_detail = [
    ["ERP商品", len(erp_rows), len([i for i in missing_issues if i["system"] == "ERP"]), len(product_clusters), product_dup_excess, "关键字段11项"],
    ["PIM商品", len(pim_rows), len([i for i in missing_issues if i["system"] == "PIM"]), "—", "—", f"匹配ERP {len(matched_pim)}行；PIM-only {len(pim_only)}行"],
    ["供应商", len(supplier_rows), len([i for i in missing_issues if i["system"] == "SRM" and i["entity"] == "供应商"]), len(supplier_clusters), supplier_dup_excess, "关键字段9项"],
    ["供货关系", len(mapping_rows), len([i for i in missing_issues if i["entity"] == "供货关系"]), "—", "—", f"孤儿引用{rule_counts.get('CONF-R01', 0)}条"],
]
table(ws, 1, ["实体", "档案行数", "缺失实例", "重复簇数", "重复非留存行", "补充口径"], scope_detail,
      widths=[16, 12, 12, 12, 14, 58],
      title=f"{ENTITY} · 质检范围与完整性",
      notes=[f"ERP-PIM匹配率={len(matched_pim)}/300={match_rate}%；ERP-only={len(erp_only_product_idxs)}个物理商品，PIM-only={len(pim_only)}条档案。"])

ws = wb.create_sheet("重复档案簇")
table(ws, 1, ["簇ID", "实体", "系统", "匹配类型", "簇内行数", "非留存行数", "留存档", "合并档案", "置信度", "碎片关系数", "合并建议", "键说明"],
      cluster_data,
      fmts={5: NUM, 6: NUM, 9: PCT1, 10: NUM}, widths=[10, 10, 10, 16, 10, 12, 14, 52, 10, 12, 72, 28],
      title=f"{ENTITY} · 重复档案簇清单（商品{len(product_clusters)}簇+供应商{len(supplier_clusters)}簇）",
      notes=["置信度：精确条码/信用代码重复高于模糊名称/规格重复；留存规则=关键字段完整度优先、启用状态优先、创建时间早优先。"])

ws = wb.create_sheet("关键字段缺失明细")
table(ws, 1, ["问题ID", "系统", "档案/关系ID", "实体", "缺失字段", "严重度", "问题描述", "证据", "建议动作", "Owner", "SLA工作日"],
      missing_data,
      widths=[10, 10, 18, 12, 20, 10, 46, 54, 62, 18, 10],
      title=f"{ENTITY} · 关键字段缺失明细（{len(missing_issues)}个字段实例）",
      notes=["同一档案多个字段为空会按字段实例列多行；受影响档案数见质检总览。"])

ws = wb.create_sheet("跨表冲突明细")
table(ws, 1, ["问题ID", "规则ID", "系统", "档案/关系ID", "字段", "严重度", "问题描述", "证据", "建议动作", "Owner", "SLA工作日"],
      conflict_data,
      widths=[10, 12, 14, 28, 20, 10, 46, 74, 68, 18, 10],
      title=f"{ENTITY} · 跨表冲突明细（{len(conflict_issues)}个判例）",
      notes=["缺失字段不参与对应冲突判定；供应商ID比较前先按供应商重复簇归一。"])

ws = wb.create_sheet("规格单位异常明细")
table(ws, 1, ["问题ID", "规则ID", "系统", "档案ID", "字段", "严重度", "问题描述", "证据", "建议动作", "Owner", "SLA工作日"],
      unit_data,
      widths=[10, 12, 10, 18, 24, 10, 46, 72, 68, 18, 10],
      title=f"{ENTITY} · 规格单位异常明细（{len(unit_issues)}个判例）",
      notes=["单位别名可映射不代表合规；必须回写类目标准单位后才能关闭。"])

ws = wb.create_sheet("问题分级处置台账")
table(ws, 1, ["问题ID", "维度", "规则ID", "实体", "系统", "档案/关系ID", "字段", "严重度", "Owner", "SLA工作日", "状态", "问题描述", "证据", "建议动作"],
      ledger_data,
      widths=[10, 16, 12, 12, 14, 28, 22, 10, 18, 10, 10, 50, 76, 72],
      title=f"{ENTITY} · 问题分级处置台账（{len(all_issues)}个问题实例）",
      notes=["高严重度T+3工作日、中严重度T+5工作日；重复档案先冻结非留存档，缺失补齐后再执行合并或冲突关闭。"])

ws = wb.create_sheet("合并建议与主档留存")
merge_rows = []
for r in cluster_rows:
    merge_rows.append([r["cluster_id"], r["entity_type"], r["survivor_id"], r["merge_ids"], r["match_type"], r["confidence"],
                       r["relation_fragments"], "冻结非留存档→迁移引用→逻辑停用→保留审计轨迹", r["action"]])
table(ws, 1, ["簇ID", "实体", "留存档", "合并档", "匹配类型", "置信度", "待迁移碎片关系", "合并顺序", "决议建议"],
      merge_rows,
      fmts={6: PCT1, 7: NUM}, widths=[10, 10, 15, 56, 18, 10, 14, 54, 78],
      title=f"{ENTITY} · 合并建议与主档留存",
      notes=["合并不是物理删除：非留存档必须保留merged_to、合并时间、操作者与原引用迁移日志。"])

ws = wb.create_sheet("规则复算与覆盖率")
rule_order = sorted(rule_counts)
rule_rows_out = []
for n, rule in enumerate(rule_order, 4):
    cnt = rule_counts[rule]
    sample = next(i for i in all_issues if i["rule_id"] == rule)
    formula = f"=COUNTIF('问题分级处置台账'!C4:C{ledger_end},\"{rule}\")"
    rule_rows_out.append([rule, sample["dimension"], (formula, cnt), cnt, ("=C%d-D%d" % (n, n), 0), sample["severity"], sample["owner"], sample["sla_days"]])
rule_rows_out.extend([
    ["COV-PIM", "覆盖率", len(matched_pim), len(matched_pim), 0, "中", "商品主数据管理员", 5],
    ["COV-PIM-ONLY", "覆盖率", len(pim_only), len(pim_only), 0, "中", "电商运营专员", 5],
    ["COV-ERP-ONLY", "覆盖率", len(erp_only_product_idxs), len(erp_only_product_idxs), 0, "中", "商品主数据管理员", 5],
])
table(ws, 1, ["规则/覆盖项", "维度", "公式复算数", "独立实算数", "差异", "严重度", "Owner", "SLA工作日"],
      rule_rows_out,
      fmts={3: NUM, 4: NUM, 5: NUM, 8: NUM}, widths=[14, 16, 14, 14, 10, 10, 18, 12],
      title=f"{ENTITY} · 规则复算与覆盖率",
      notes=["前段规则用COUNTIF从问题台账真实复算；差异列必须全为0。覆盖率三项为范围指标，不属于问题实例。"])

ws = wb.create_sheet("口径说明")
notes_rows = [
    ["实体边界", "本题只覆盖商品/供应商主数据及商品-供应商关系；不覆盖订单交易流水、库存流水、财务凭证。"],
    ["重复合并", "同一物理商品或同一法人主体才可合并；相似规格、系列款、替代品不得合并。"],
    ["缺失计数", "字段级实例计数；一行缺3个关键字段计3个实例，同时只计1个受影响档案。"],
    ["冲突计数", "匹配成功后逐字段计数；任一侧字段缺失则不判该字段冲突。"],
    ["单位标准化", "别名映射用于回写路径，不抵消销售单位未标准化判例。"],
    ["健康分", "健康分=100-高×5-中×2-低×1的加权扣分占理论满权重比例；满分权重=档案行数×5。"],
    ["供应商归一", "跨表供应商比较前必须先把重复supplier_id归一到同一法人主体，否则会把重复ID误报为主供冲突。"],
    ["匹配率", f"ERP-PIM匹配率={len(matched_pim)}/300={match_rate}%；ERP-only={len(erp_only_product_idxs)}，PIM-only={len(pim_only)}。"],
]
table(ws, 1, ["口径", "说明"], notes_rows, widths=[22, 130], title=f"{ENTITY} · 口径说明")

deliverable_name = "商品供应商主数据专项质检报告.xlsx"
save_with_cache(wb, os.path.join(DEL, deliverable_name))
print("deliverable done")

# ============================================================
# 十三、stats.json：全部关键数字自下而上实算
# ============================================================
def counter_obj(counter, sep=None):
    out = {}
    for k, v in sorted(counter.items(), key=lambda x: str(x[0])):
        if isinstance(k, tuple):
            out[sep.join(map(str, k)) if sep else str(k)] = v
        else:
            out[str(k)] = v
    return out

stats = dict(
    tid=TID,
    scenario="棉朵BloomBaby商品/供应商主数据专项质检：重复档案合并+关键字段缺失+跨表冲突+规格单位不一致",
    project=PROJECT,
    snapshot_date=SNAPSHOT_DATE,
    meta=dict(meta_hit=False, skill_desc="", roles="", ability_options="", ability_pick=[]),
    scope=dict(
        physical_products=300,
        erp_rows=len(erp_rows),
        pim_rows=len(pim_rows),
        supplier_canonical=80,
        supplier_rows=len(supplier_rows),
        mapping_rows=len(mapping_rows),
        total_records=total_records,
        matched_pim=len(matched_pim),
        pim_only=len(pim_only),
        erp_only=len(erp_only_product_idxs),
        match_rate_pct=match_rate,
    ),
    duplicates=dict(
        product_clusters=len(product_clusters),
        product_exact_clusters=product_exact,
        product_fuzzy_clusters=product_fuzzy,
        product_rows_in_clusters=product_rows_in_clusters,
        product_duplicate_excess=product_dup_excess,
        supplier_clusters=len(supplier_clusters),
        supplier_exact_clusters=supplier_exact,
        supplier_fuzzy_clusters=supplier_fuzzy,
        supplier_rows_in_clusters=supplier_rows_in_clusters,
        supplier_duplicate_excess=supplier_dup_excess,
        total_duplicate_excess=product_dup_excess + supplier_dup_excess,
        product_cluster_details=[dict(cluster_id=c["cluster_id"], survivor=c["survivor"], duplicates=c["duplicate_ids"], match_type=c["match_type"], confidence=c["confidence"]) for c in product_clusters],
        supplier_cluster_details=[dict(cluster_id=c["cluster_id"], survivor=c["survivor"], duplicates=c["duplicate_ids"], match_type=c["match_type"], confidence=c["confidence"]) for c in supplier_clusters],
    ),
    missing=dict(
        total_instances=len(missing_issues),
        affected_records=missing_records,
        by_system=counter_obj(missing_by_system),
        by_entity=counter_obj(missing_by_entity),
        by_system_field=counter_obj(missing_by_field, sep="|"),
        by_entity_field=counter_obj(missing_by_entity_field, sep="|"),
    ),
    conflicts=dict(
        total=len(conflict_issues),
        by_rule=counter_obj(conflict_by_rule),
        product_conflict_count=len([i for i in conflict_issues if i["entity"] == "商品"]),
        relation_conflict_count=len([i for i in conflict_issues if i["entity"] == "供货关系"]),
        orphan_reference_count=rule_counts.get("CONF-R01", 0),
    ),
    unit_standardization=dict(
        total=len(unit_issues),
        affected_erp_rows=unit_affected_rows,
        by_rule=counter_obj(unit_by_rule),
    ),
    issues=dict(
        total=len(all_issues),
        by_dimension=counter_obj(dimension_counts),
        by_severity=counter_obj(severity_counts),
        by_rule=counter_obj(rule_counts),
        weighted_points=weighted_points,
        quality_score=quality_score,
        sla={"高": 3, "中": 5, "低": 10},
    ),
    sheets=dict(
        deliverable=deliverable_name,
        names=["质检总览", "范围与完整性", "重复档案簇", "关键字段缺失明细", "跨表冲突明细", "规格单位异常明细", "问题分级处置台账", "合并建议与主档留存", "规则复算与覆盖率", "口径说明"],
        rows=dict(cluster=len(cluster_data), missing=len(missing_data), conflict=len(conflict_data), unit=len(unit_data), ledger=len(ledger_data)),
    ),
    formulas=dict(
        duplicate_excess=f"=SUM('重复档案簇'!F4:F{cluster_end})",
        missing_count=f"=COUNTA('关键字段缺失明细'!A4:A{missing_end})",
        conflict_count=f"=COUNTA('跨表冲突明细'!A4:A{conflict_end})",
        unit_count=f"=COUNTA('规格单位异常明细'!A4:A{unit_end})",
        weighted_points=f"=COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"高\")*5+COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"中\")*2+COUNTIF('问题分级处置台账'!H4:H{ledger_end},\"低\")*1",
        quality_score="=100-B18/(B4*5)*100",
    ),
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print(json.dumps(dict(scope=stats["scope"], duplicates={k: v for k, v in stats["duplicates"].items() if not k.endswith("details")}, missing=stats["missing"], conflicts=stats["conflicts"], unit=stats["unit_standardization"], issues=stats["issues"]), ensure_ascii=False, indent=2))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
