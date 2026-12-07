#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037523145936676 商业合同与争议工作流 > 识别商业合同风险（P1，meta_hit=true）
场景：2026 棉朵BloomBaby 国内直营旗舰店（SH-S01 上海静安、CD-S01 成都春熙）
      商场物业租赁、门店装修工程及 SaaS/ERP 会员数据服务 10 份待审商业合同风险识别（纯 CNY 口径）。
      聚焦抽成与保底租金、提前退租违约与免租期追回、消防验收阻滞、装修增项环保质保、
      PIPL 个人信息与会员数据泄露连带、SaaS 自动续约锁死与数据迁移锁库等核心风险。
与姊妹题区隔：
- T1 (7709037410339802899): 国内渠道联营、MCN 达人坑位与 IP 联名授权（CNY）
- T6 (7709037514232991529): 跨境 3PL 海外仓托管、头程货代与北美合作店经销（USD/EUR）
- T7 (本题): 国内直营旗舰店物业租赁、门店装修工程与 SaaS/ERP 会员数据服务（CNY）
产出：attachments/ 5份xlsx + deliverables/ 1份6-Sheet公式驱动xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, write_title

TID = "7709037523145936676"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-01"
ASOF_DATE = date(2026, 3, 1)

# ============ 样式与精度工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="EAF1FB")
HIGH_FILL = PatternFill("solid", fgColor="FCE4D6")
MED_FILL = PatternFill("solid", fgColor="FFF2CC")
LOW_FILL = PatternFill("solid", fgColor="E2EFDA")
PASS_FILL = PatternFill("solid", fgColor="F2F2F2")

HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="595959", italic=True)
THIN_BORDER = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def put_note(ws, row, text, ncol=10):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP_TOP
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    ws.row_dimensions[row].height = 24
    return row + 1


def write_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                formula_cache=None, sheet_name=None, severity_cols=None):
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
                disp_val = c_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
                disp_val = val
            cell.border = THIN_BORDER
            if is_last:
                cell.font = Font(bold=True, size=10, color="1F4E78")
                cell.fill = TOTAL_FILL
            elif severity_cols and c_idx in severity_cols:
                sv = str(disp_val)
                if sv in ("高", "高风险", "退回修订后复审"):
                    cell.fill = HIGH_FILL
                elif sv in ("中", "中风险", "有条件签署"):
                    cell.fill = MED_FILL
                elif sv in ("低", "低风险", "可签署"):
                    cell.fill = LOW_FILL
                elif sv == "不适用免检":
                    cell.fill = PASS_FILL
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
        if cval is not None:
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


# ============ 1. 原始主数据定义（用于生成附件01~05） ============

# --- 附件03：合作方资信与直营旗舰店参数 ---
COUNTERPARTIES = [
    ("CP-01", "上海静安睿鼎商业物业管理有限公司", "商业地产物业方", "上海", 50000, "AA", 0, 0, "不适用", "商业物业甲级运营", 2,
     "上海核心商圈成熟运营商，主铺位与仓库配套已按集团统一标准模板起草，前期沟通配合度较高但标准租约对免租追回与管辖要求较强硬。"),
    ("CP-02", "成都熙悦商业置业有限公司", "商业地产物业方", "成都", 28000, "A", 1, 0, "不适用", "区域商业综合体开发", 0,
     "2025年曾有1起租户就消防联动延时与单方调铺权起诉记录；本次主铺位合同存在多重霸王条款，需重点防堵。"),
    ("CP-03", "上海沪筑空间装饰工程有限公司", "建筑装修工程承包方", "上海", 3000, "B", 1, 1, "不适用", "建筑装修装饰工程专业承包二级", 0,
     "2025年曾因未按期配合商场二次消防报审被城建部门通报1次，目前仍有1起工期延误未决诉讼；要求45%高额预付且试图推卸消防验收责任。"),
    ("CP-04", "四川蜀匠建筑装饰工程有限公司", "建筑装修工程承包方", "成都", 5000, "A", 0, 0, "不适用", "建筑装修装饰工程专业承包一级", 1,
     "资质优良且无行政处罚，2024年承接过公司西南展厅施工，但本次草案报价单留有变更增项敞口且未写明母婴级环保标准。"),
    ("CP-05", "浙江华安消防环保技术有限公司", "消防检测与环保治理方", "杭州", 2000, "AA", 0, 0, "不适用", "消防设施维保检测一级/CMA环保资质", 3,
     "棉朵总部长期合作服务商，过往3次门店验收均一次通过，条款高度契合棉朵标准模板。"),
    ("CP-06", "深圳云数智联软件有限公司", "零售SaaS/ERP服务商", "深圳", 4500, "A", 0, 0, "否", "CMMI3（无等保三级独立备案）", 0,
     "目前未完成最新年度信息系统安全等保三级独立测评备案（仅口头承诺年内补办），历史有1次大促接口响应超时争议；合同模板锁死条款极强。"),
    ("CP-07", "上海星脉数科信息科技有限公司", "私域SCRM SaaS服务商", "上海", 6000, "A", 0, 1, "是", "等保三级 + ISO27001", 1,
     "具备等保三级与ISO27001认证，但2025年曾因下游客户脱敏标签外包商业化引发监管合规提示1次，本次条款仍夹带标签模型训练与转授权表述。"),
    ("CP-08", "杭州智瞳物联科技有限公司", "门店AI客流硬件SaaS方", "杭州", 1500, "AA", 0, 0, "是", "等保三级 + 边缘脱敏专利", 2,
     "杭州本地合作科技企业，无处罚纠纷，配合度高，但硬件租赁押金略高于30%上限且需补全防人脸留存细则。"),
]
CP_MAP = {c[0]: {
    "cp_id": c[0], "cp_name": c[1], "cp_type": c[2], "city": c[3],
    "reg_cap_w": c[4], "credit": c[5], "lawsuit_cnt": c[6], "penalty_cnt": c[7],
    "sec_cert": c[8], "qual_level": c[9], "coop_cnt": c[10], "notes": c[11]
} for c in COUNTERPARTIES}

STORES = [
    ("SH-S01", "上海静安直营旗舰店", "上海静安区核心商圈", "棉朵（上海）母婴科技有限公司", 420, "2026-06-18", 1800000.00, 45000, 75,
     "华东品牌形象与全渠道体验中心，重点承载BB-1000婴儿车/CS-200安全座椅/高端洗护体验及门店扫码入会。"),
    ("CD-S01", "成都春熙直营旗舰店", "成都锦江区春熙路商圈", "棉朵（上海）母婴科技有限公司", 360, "2026-06-28", 1300000.00, 32000, 60,
     "西南首家直营旗舰店，叠加母婴亲子互动区与社群体验课，对二次消防及室内空气甲醛限量要求极高。"),
]
STORE_MAP = {s[0]: {
    "store_id": s[0], "store_name": s[1], "district": s[2], "entity": s[3],
    "area_sqm": s[4], "open_date": s[5], "est_rev_m": s[6], "target_members": s[7],
    "reno_limit_days": s[8], "desc": s[9]
} for s in STORES}

# --- 附件01：10 份待审商业合同主数据 ---
# 注意：合同总金额与计费月数严格自洽；所有规则所需判断列均为显式字段
CONTRACTS_RAW = [
    {
        "cid": "CT-D01", "cname": "SH-S01上海静安旗舰店主铺位商业租赁合同", "cat": "商场物业租赁",
        "store_scope": "SH-S01", "rev_store": "SH-S01", "our_entity": "棉朵（上海）母婴科技有限公司",
        "cp_id": "CP-01", "urgency": "高-开业前置", "sign_ddl": "2026-03-18",
        "start_date": "2026-05-01", "end_date": "2031-04-30", "term_months": 60, "free_months": 3,
        "monthly_base": 240000.00,
        "rent_mode": "保底与抽成取高", "comm_rate": 0.12,
        "early_rem_ratio": 0.50, "early_fix_months": 0, "free_clawback": "是",
        "fire_involved": "是", "fire_tier": "仅原则配合无延误顺延免责",
        "cap_change_status": "不适用", "cap_change_rate": 0.0, "baby_env_clause": "不适用", "warranty_months": 0, "warranty_rate": 0.0,
        "data_involved": "否", "sensitive_baby_data": "否", "dpa_signed": "不适用", "leak_exempt": "不适用", "unauth_ai_share": "不适用", "deid_detail": "不适用",
        "auto_renew": "否", "renew_notice_days": 0, "renew_term_months": 0, "renew_hike": 0.0,
        "data_owner_us": "不适用", "export_fee": 0.0, "migrate_days": 0,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0010, "cp_penalty_day": 0.0010,
        "cap_type": "比例上限", "cp_cap_ratio": 1.00, "our_unlimited": "否",
        "term_right": "双方均未约定退出机制",
        "dep_months": 3.0, "prepay_ratio": 0.0, "dep_prepay_amt": 720000.00, "dep_refund_days": 60,
        "forum_text": "上海市静安区人民法院", "forum_type": "对方所在地法院", "excl_protect": "未约定同楼层竞品限制",
    },
    {
        "cid": "CT-D02", "cname": "CD-S01成都春熙旗舰店临街主铺位商业租赁合同", "cat": "商场物业租赁",
        "store_scope": "CD-S01", "rev_store": "CD-S01", "our_entity": "棉朵（上海）母婴科技有限公司",
        "cp_id": "CP-02", "urgency": "高-开业前置", "sign_ddl": "2026-03-15",
        "start_date": "2026-05-15", "end_date": "2030-05-14", "term_months": 48, "free_months": 2,
        "monthly_base": 160000.00,
        "rent_mode": "保底加抽成叠加", "comm_rate": 0.06,
        "early_rem_ratio": 1.00, "early_fix_months": 0, "free_clawback": "是",
        "fire_involved": "是", "fire_tier": "消防阻滞责任倒挂且不顺延免租",
        "cap_change_status": "不适用", "cap_change_rate": 0.0, "baby_env_clause": "不适用", "warranty_months": 0, "warranty_rate": 0.0,
        "data_involved": "否", "sensitive_baby_data": "否", "dpa_signed": "不适用", "leak_exempt": "不适用", "unauth_ai_share": "不适用", "deid_detail": "不适用",
        "auto_renew": "否", "renew_notice_days": 0, "renew_term_months": 0, "renew_hike": 0.0,
        "data_owner_us": "不适用", "export_fee": 0.0, "migrate_days": 0,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0050, "cp_penalty_day": 0.0005,
        "cap_type": "比例上限", "cp_cap_ratio": 1.00, "our_unlimited": "否",
        "term_right": "仅对方享有单方解约调铺或停服权",
        "dep_months": 4.0, "prepay_ratio": 0.0, "dep_prepay_amt": 640000.00, "dep_refund_days": 90,
        "forum_text": "成都市锦江区人民法院", "forum_type": "对方所在地法院", "excl_protect": "已约定同楼层竞品保护",
    },
    {
        "cid": "CT-D03", "cname": "SH-S01静安配套仓储与中庭快闪展位增租协议", "cat": "商场物业租赁",
        "store_scope": "SH-S01", "rev_store": "SH-S01", "our_entity": "棉朵（上海）母婴科技有限公司",
        "cp_id": "CP-01", "urgency": "常规", "sign_ddl": "2026-04-10",
        "start_date": "2026-05-01", "end_date": "2028-04-30", "term_months": 24, "free_months": 0,
        "monthly_base": 40000.00,
        "rent_mode": "纯固定租金", "comm_rate": 0.00,
        "early_rem_ratio": 0.00, "early_fix_months": 2, "free_clawback": "否",
        "fire_involved": "否", "fire_tier": "不适用",
        "cap_change_status": "不适用", "cap_change_rate": 0.0, "baby_env_clause": "不适用", "warranty_months": 0, "warranty_rate": 0.0,
        "data_involved": "否", "sensitive_baby_data": "否", "dpa_signed": "不适用", "leak_exempt": "不适用", "unauth_ai_share": "不适用", "deid_detail": "不适用",
        "auto_renew": "是", "renew_notice_days": 30, "renew_term_months": 12, "renew_hike": 0.0,
        "data_owner_us": "不适用", "export_fee": 0.0, "migrate_days": 0,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0005, "cp_penalty_day": 0.0005,
        "cap_type": "比例上限", "cp_cap_ratio": 1.00, "our_unlimited": "否",
        "term_right": "双方对等协商退出",
        "dep_months": 3.0, "prepay_ratio": 0.0, "dep_prepay_amt": 120000.00, "dep_refund_days": 45,
        "forum_text": "上海市静安区人民法院", "forum_type": "对方所在地法院", "excl_protect": "不适用",
    },
    {
        "cid": "CT-D04", "cname": "CD-S01成都春熙外立面灯箱与扫码集客联合推广协议", "cat": "商场物业租赁",
        "store_scope": "CD-S01", "rev_store": "CD-S01", "our_entity": "棉朵（上海）母婴科技有限公司",
        "cp_id": "CP-02", "urgency": "常规", "sign_ddl": "2026-04-15",
        "start_date": "2026-05-15", "end_date": "2027-05-14", "term_months": 12, "free_months": 0,
        "monthly_base": 35000.00,
        "rent_mode": "纯固定租金", "comm_rate": 0.00,
        "early_rem_ratio": 0.00, "early_fix_months": 3, "free_clawback": "否",
        "fire_involved": "否", "fire_tier": "不适用",
        "cap_change_status": "不适用", "cap_change_rate": 0.0, "baby_env_clause": "不适用", "warranty_months": 0, "warranty_rate": 0.0,
        "data_involved": "是", "sensitive_baby_data": "否", "dpa_signed": "是", "leak_exempt": "否", "unauth_ai_share": "否", "deid_detail": "不完整",
        "auto_renew": "是", "renew_notice_days": 30, "renew_term_months": 12, "renew_hike": 0.0,
        "data_owner_us": "不适用", "export_fee": 0.0, "migrate_days": 0,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0005, "cp_penalty_day": 0.0005,
        "cap_type": "未约定", "cp_cap_ratio": -1.0, "our_unlimited": "否",
        "term_right": "双方对等协商退出",
        "dep_months": 2.0, "prepay_ratio": 0.0, "dep_prepay_amt": 70000.00, "dep_refund_days": 30,
        "forum_text": "成都市锦江区人民法院", "forum_type": "对方所在地法院", "excl_protect": "不适用",
    },
    {
        "cid": "CT-D05", "cname": "SH-S01上海静安旗舰店装修设计与消防二次改造总承包合同", "cat": "门店装修工程",
        "store_scope": "SH-S01", "rev_store": "SH-S01", "our_entity": "棉朵（上海）母婴科技有限公司",
        "cp_id": "CP-03", "urgency": "高-开业前置", "sign_ddl": "2026-03-20",
        "start_date": "2026-04-01", "end_date": "2026-06-30", "term_months": 3, "free_months": 0,
        "monthly_base": 650000.00,
        "rent_mode": "不适用", "comm_rate": 0.0,
        "early_rem_ratio": 0.0, "early_fix_months": 0, "free_clawback": "不适用",
        "fire_involved": "是", "fire_tier": "消防未过仍强行结算且我方自负审批",
        "cap_change_status": "未封顶", "cap_change_rate": -1.0, "baby_env_clause": "否", "warranty_months": 12, "warranty_rate": 0.01,
        "data_involved": "否", "sensitive_baby_data": "否", "dpa_signed": "不适用", "leak_exempt": "不适用", "unauth_ai_share": "不适用", "deid_detail": "不适用",
        "auto_renew": "否", "renew_notice_days": 0, "renew_term_months": 0, "renew_hike": 0.0,
        "data_owner_us": "不适用", "export_fee": 0.0, "migrate_days": 0,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0020, "cp_penalty_day": 0.0005,
        "cap_type": "未约定", "cp_cap_ratio": -1.0, "our_unlimited": "否",
        "term_right": "双方对等协商退出",
        "dep_months": 0.0, "prepay_ratio": 0.45, "dep_prepay_amt": 877500.00, "dep_refund_days": 0,
        "forum_text": "上海市静安区人民法院", "forum_type": "对方所在地法院", "excl_protect": "不适用",
    },
    {
        "cid": "CT-D06", "cname": "CD-S01成都春熙旗舰店机电暖通及精装修工程施工合同", "cat": "门店装修工程",
        "store_scope": "CD-S01", "rev_store": "CD-S01", "our_entity": "棉朵（上海）母婴科技有限公司",
        "cp_id": "CP-04", "urgency": "高-开业前置", "sign_ddl": "2026-03-22",
        "start_date": "2026-04-15", "end_date": "2026-06-14", "term_months": 2, "free_months": 0,
        "monthly_base": 740000.00,
        "rent_mode": "不适用", "comm_rate": 0.0,
        "early_rem_ratio": 0.0, "early_fix_months": 0, "free_clawback": "不适用",
        "fire_involved": "是", "fire_tier": "仅原则配合无延误扣罚节点",
        "cap_change_status": "未封顶", "cap_change_rate": -1.0, "baby_env_clause": "否", "warranty_months": 12, "warranty_rate": 0.03,
        "data_involved": "否", "sensitive_baby_data": "否", "dpa_signed": "不适用", "leak_exempt": "不适用", "unauth_ai_share": "不适用", "deid_detail": "不适用",
        "auto_renew": "否", "renew_notice_days": 0, "renew_term_months": 0, "renew_hike": 0.0,
        "data_owner_us": "不适用", "export_fee": 0.0, "migrate_days": 0,
        "penalty_defined": "双方均未约定", "our_penalty_day": 0.0, "cp_penalty_day": 0.0,
        "cap_type": "比例上限", "cp_cap_ratio": 0.20, "our_unlimited": "否",
        "term_right": "双方对等协商退出",
        "dep_months": 0.0, "prepay_ratio": 0.35, "dep_prepay_amt": 518000.00, "dep_refund_days": 0,
        "forum_text": "杭州仲裁委员会", "forum_type": "中立仲裁或我方所在地", "excl_protect": "不适用",
    },
    {
        "cid": "CT-D07", "cname": "双旗舰店开业前消防设施检测与母婴级空气治理专项合同", "cat": "门店装修工程",
        "store_scope": "SH-S01&CD-S01", "rev_store": "SH-S01&CD-S01", "our_entity": "棉朵科技有限公司",
        "cp_id": "CP-05", "urgency": "常规", "sign_ddl": "2026-04-20",
        "start_date": "2026-05-01", "end_date": "2027-04-30", "term_months": 12, "free_months": 0,
        "monthly_base": 21666.67, "fixed_total": 260000.00,
        "rent_mode": "不适用", "comm_rate": 0.0,
        "early_rem_ratio": 0.0, "early_fix_months": 0, "free_clawback": "不适用",
        "fire_involved": "是", "fire_tier": "消防不合格免费返工且未过不结算",
        "cap_change_status": "封顶0%(一口价)", "cap_change_rate": 0.0, "baby_env_clause": "是", "warranty_months": 24, "warranty_rate": 0.03,
        "data_involved": "否", "sensitive_baby_data": "否", "dpa_signed": "不适用", "leak_exempt": "不适用", "unauth_ai_share": "不适用", "deid_detail": "不适用",
        "auto_renew": "是", "renew_notice_days": 30, "renew_term_months": 12, "renew_hike": 0.0,
        "data_owner_us": "不适用", "export_fee": 0.0, "migrate_days": 0,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0005, "cp_penalty_day": 0.0005,
        "cap_type": "比例上限", "cp_cap_ratio": 1.00, "our_unlimited": "否",
        "term_right": "双方对等协商退出",
        "dep_months": 0.0, "prepay_ratio": 0.20, "dep_prepay_amt": 52000.00, "dep_refund_days": 15,
        "forum_text": "杭州仲裁委员会", "forum_type": "中立仲裁或我方所在地", "excl_protect": "不适用",
    },
    {
        "cid": "CT-D08", "cname": "全渠道零售ERP与门店POS中台SaaS订阅及实施服务合同", "cat": "SaaS/ERP数据服务",
        "store_scope": "SH-S01&CD-S01", "rev_store": "SH-S01&CD-S01", "our_entity": "棉朵科技有限公司",
        "cp_id": "CP-06", "urgency": "中-系统替换", "sign_ddl": "2026-03-25",
        "start_date": "2026-04-01", "end_date": "2029-03-31", "term_months": 36, "free_months": 0,
        "monthly_base": 24000.00,
        "rent_mode": "不适用", "comm_rate": 0.0,
        "early_rem_ratio": 0.0, "early_fix_months": 0, "free_clawback": "不适用",
        "fire_involved": "否", "fire_tier": "不适用",
        "cap_change_status": "不适用", "cap_change_rate": 0.0, "baby_env_clause": "不适用", "warranty_months": 0, "warranty_rate": 0.0,
        "data_involved": "是", "sensitive_baby_data": "是", "dpa_signed": "否", "leak_exempt": "是", "unauth_ai_share": "否", "deid_detail": "不完整",
        "auto_renew": "是", "renew_notice_days": 60, "renew_term_months": 24, "renew_hike": 0.15,
        "data_owner_us": "未约定", "export_fee": 80000.00, "migrate_days": 15,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0020, "cp_penalty_day": 0.0000,
        "cap_type": "比例上限", "cp_cap_ratio": 0.10, "our_unlimited": "是",
        "term_right": "仅对方享有单方解约调铺或停服权",
        "dep_months": 0.0, "prepay_ratio": 0.25, "dep_prepay_amt": 216000.00, "dep_refund_days": 0,
        "forum_text": "深圳市南山区人民法院", "forum_type": "对方所在地法院", "excl_protect": "不适用",
    },
    {
        "cid": "CT-D09", "cname": "星脉微客SCRM会员私域运营与孕产标签数据平台协议", "cat": "SaaS/ERP数据服务",
        "store_scope": "SH-S01&CD-S01", "rev_store": "SH-S01&CD-S01", "our_entity": "棉朵科技有限公司",
        "cp_id": "CP-07", "urgency": "中-系统替换", "sign_ddl": "2026-03-28",
        "start_date": "2026-04-15", "end_date": "2028-04-14", "term_months": 24, "free_months": 0,
        "monthly_base": 22000.00,
        "rent_mode": "不适用", "comm_rate": 0.0,
        "early_rem_ratio": 0.0, "early_fix_months": 0, "free_clawback": "不适用",
        "fire_involved": "否", "fire_tier": "不适用",
        "cap_change_status": "不适用", "cap_change_rate": 0.0, "baby_env_clause": "不适用", "warranty_months": 0, "warranty_rate": 0.0,
        "data_involved": "是", "sensitive_baby_data": "是", "dpa_signed": "是", "leak_exempt": "否", "unauth_ai_share": "是", "deid_detail": "完整",
        "auto_renew": "是", "renew_notice_days": 30, "renew_term_months": 12, "renew_hike": 0.08,
        "data_owner_us": "是", "export_fee": 0.00, "migrate_days": 10,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0015, "cp_penalty_day": 0.0008,
        "cap_type": "比例上限", "cp_cap_ratio": 0.50, "our_unlimited": "否",
        "term_right": "双方对等协商退出",
        "dep_months": 0.0, "prepay_ratio": 0.25, "dep_prepay_amt": 132000.00, "dep_refund_days": 0,
        "forum_text": "上海国际经济贸易仲裁委员会", "forum_type": "中立仲裁或我方所在地", "excl_protect": "不适用",
    },
    {
        "cid": "CT-D10", "cname": "智瞳门店客流热力统计硬件租赁与AI巡店SaaS协议", "cat": "SaaS/ERP数据服务",
        "store_scope": "SH-S01&CD-S01", "rev_store": "SH-S01&CD-S01", "our_entity": "棉朵科技有限公司",
        "cp_id": "CP-08", "urgency": "常规", "sign_ddl": "2026-04-18",
        "start_date": "2026-05-01", "end_date": "2027-04-30", "term_months": 12, "free_months": 0,
        "monthly_base": 15000.00,
        "rent_mode": "不适用", "comm_rate": 0.0,
        "early_rem_ratio": 0.0, "early_fix_months": 0, "free_clawback": "不适用",
        "fire_involved": "否", "fire_tier": "不适用",
        "cap_change_status": "不适用", "cap_change_rate": 0.0, "baby_env_clause": "不适用", "warranty_months": 0, "warranty_rate": 0.0,
        "data_involved": "是", "sensitive_baby_data": "否", "dpa_signed": "是", "leak_exempt": "否", "unauth_ai_share": "否", "deid_detail": "不完整",
        "auto_renew": "是", "renew_notice_days": 30, "renew_term_months": 12, "renew_hike": 0.0,
        "data_owner_us": "是", "export_fee": 0.00, "migrate_days": 30,
        "penalty_defined": "双方均约定", "our_penalty_day": 0.0005, "cp_penalty_day": 0.0005,
        "cap_type": "比例上限", "cp_cap_ratio": 1.00, "our_unlimited": "否",
        "term_right": "双方对等协商退出",
        "dep_months": 0.0, "prepay_ratio": 0.35, "dep_prepay_amt": 63000.00, "dep_refund_days": 30,
        "forum_text": "杭州仲裁委员会", "forum_type": "中立仲裁或我方所在地", "excl_protect": "不适用",
    },
]

# 补算基础衍生字段（仅从主数据按规则计算）
for c in CONTRACTS_RAW:
    c["bill_months"] = c["term_months"] - c["free_months"]
    c["total_cny"] = f2(c["fixed_total"]) if "fixed_total" in c else f2(c["monthly_base"] * c["bill_months"])
    c["monthly_equiv"] = f2(c["total_cny"] / c["bill_months"])
    c["cp_name"] = CP_MAP[c["cp_id"]]["cp_name"]
    c["cp_credit"] = CP_MAP[c["cp_id"]]["credit"]
    c["sec_cert"] = CP_MAP[c["cp_id"]]["sec_cert"]
    c["est_rev_m"] = STORE_MAP[c["rev_store"]]["est_rev_m"] if c["rev_store"] in STORE_MAP else 0.0

# --- 附件01 Sheet 2：关键条款原文摘录 ---
CLAUSE_EXCERPTS = [
    ("CT-D01", "第4.1条 租金计收", "RD-01", "承租方按月保底租金¥240,000或当月实际营业额12%二者取高支付（取高不叠加）。"),
    ("CT-D01", "第9.3条 提前解约与免租追回", "RD-02", "非因出租方过错提前退租的，承租方须一次性赔付剩余租期保底租金总额的50%，并全额退还已享受的3个月免租期租金¥720,000。"),
    ("CT-D01", "第6.2条 消防报审配合", "RD-03", "出租方仅就二次消防报审提供原则性基础图纸配合；若审批部门要求整改导致开业顺延，租期与免租期均不顺延。"),
    ("CT-D01", "第8.1条 履约保证金", "RD-11", "承租方于签约后5日内缴纳相当于3个月保底租金的履约保证金¥720,000；租期届满结清后60日内无息退还。"),
    ("CT-D01", "第16.2条 争议解决", "RD-12", "双方协商不成的，提交房屋所在地上海市静安区人民法院诉讼解决；本协议未约定同楼层母婴品牌竞品入驻限制。"),
    ("CT-D02", "第5.2条 保底加抽成叠加计租", "RD-01", "承租方每月除按期足额支付固定保底租金¥160,000外，另须按门店月不含税营业额的6%额外累加支付营业抽成。"),
    ("CT-D02", "第10.1条 提前退租全额赔付", "RD-02", "承租方提前退租须赔付剩余全部计租期固定保底租金的100%，并全额追回已享2个月免租期租金¥320,000。"),
    ("CT-D02", "第6.5条 消防验收阻滞免责", "RD-03", "商场主体消防联动验收或历史遗留问题引致的二次消防阻滞，出租方不承担逾期交铺责任，免租期满即正常起算租金。"),
    ("CT-D02", "第11.2条 违约滞纳金", "RD-08", "承租方逾期付租每日按应付未付款0.5%计收滞纳金；出租方逾期交铺每日按日租金0.05%支付违约金。"),
    ("CT-D02", "第12.4条 单方调铺与收铺权", "RD-10", "出租方因商场业态调整需要，可提前90日书面通知单方调整承租铺位或解除合同收回铺位，无需支付装修残值或搬迁补偿。"),
    ("CT-D02", "第7.1条 保证金及退还", "RD-11", "承租方须缴纳4个月保底租金¥640,000作为履约保证金，退场清算后90日内无息退还。"),
    ("CT-D03", "第13.1条 续约通知", "RD-06", "本协议期满前30天内任一方未书面提出终止的，自动按原固定租金¥40,000/月顺延12个月。"),
    ("CT-D03", "第7.2条 配套保证金", "RD-11", "履约保证金¥120,000（3个月租金），终止交接后45日内无息退还。"),
    ("CT-D04", "第8.3条 扫码联合集客", "RD-05", "双方中庭联动扫码打卡领券活动中，消费者手机号与偏好标签同步回流物业CRM与品牌侧，各自遵守PIPL但未附独立DPA及泄密责任切分表。"),
    ("CT-D04", "第11.1条 责任条款空白", "RD-09", "本协议未设定双方违约赔偿责任总额上限。"),
    ("CT-D05", "第7.4条 竣工结算与消防免责", "RD-03", "装饰工程施工完毕经初验即可办理结算并付至总价95%，消防二次验收不通过或行政审批延误由发包方自行负责并承担费用。"),
    ("CT-D05", "第5.1/9.1条 增项与环保质保", "RD-04", "工程量变更按现场签证据实结算不设上浮封顶；未写入母婴营业场所甲醛/TVOC限量验收标准；质保期12个月、质保金仅为结算价1%。"),
    ("CT-D05", "第10.2条 双方逾期违约金", "RD-08", "发包方逾期付款每日按欠付金额0.2%支付违约金；承包方逾期竣工每日按合同总价0.05%支付违约金。"),
    ("CT-D05", "第4.1条 预付款比例", "RD-11", "合同签订后3个工作日内发包方支付工程总价45%（¥877,500）作为进场预付款，承包方无需提供银行履约保函。"),
    ("CT-D06", "第6.1条 消防资料协同", "RD-03", "承包方原则配合提供机电暖通竣工图及材料检测报告，未设超时扣罚节点。"),
    ("CT-D06", "第5.3/9.2条 敞口变更与质保", "RD-04", "主材价格波动或隐蔽工程增项按实追加无封顶上限；室内空气质量仅满足普通商业写字楼国标；质保期12个月、质保金3%。"),
    ("CT-D06", "第10.1条 违约责任缺失", "RD-08", "双方违约按实际直接损失协商赔偿，未约定具体日违约金计算比例。"),
    ("CT-D06", "第11.3条 赔付上限限制", "RD-09", "承包方就工程质量或工期延误承担的累计违约赔偿总额以合同总价20%（¥296,000）为限。"),
    ("CT-D06", "第4.1条 工程预付款", "RD-11", "签约后支付工程总价35%（¥518,000）工程预付款。"),
    ("CT-D07", "第4.2/5.1条 消防检测与质保兜底", "RD-03/04", "一口价¥260,000包干绝无增项；消防检测及CMA母婴级室内空气达标后方支付尾款，不达标免费返工直至通过；质保24个月且留存3%质保金。"),
    ("CT-D07", "第11.2条 维保自动续期提示", "RD-06", "首年检测及季度维保到期前30天未书面异议，按原价¥260,000自动续期12个月。"),
    ("CT-D08", "第8.1条 会员数据处理免责", "RD-05", "系统承载客户手机号、孕产期及0-6岁儿童生日等敏感信息，未另行签署DPA；因基础云故障或黑客攻击导致的数据泄露，乙方不承担连带赔偿责任。"),
    ("CT-D08", "第3.3条 自动续约与涨价锁死", "RD-06", "36个月订阅期届满前至少60日未收到甲方盖章纸质不续约函的，合同自动续约24个月且年服务费自动上浮15%。"),
    ("CT-D08", "第9.2条 数据权属与高额导出费", "RD-07", "系统运行产生的结构化会员标签及模型指标权属未做排他归属约定；终止后15日内导出历史业务数据须另行支付数据迁移导出费¥80,000，逾期即销毁锁库。"),
    ("CT-D08", "第10.1条 单边滞纳金", "RD-08", "甲方逾期支付服务费按每日0.2%计收滞纳金；乙方未设SLA未达标日违约扣罚比例。"),
    ("CT-D08", "第11.1条 极低赔付上限与我方连带", "RD-09", "乙方在任何情况下累计赔偿上限不超过合同总额10%（¥86,400）；若因甲方门店终端原因引发监管处罚，甲方承担无限连带赔偿。"),
    ("CT-D08", "第12.1条 单方停服与涨价权", "RD-10", "乙方有权因系统架构调整或费用争议提前7日通知单方暂停门店POS接口服务，并保留每年单方调价权。"),
    ("CT-D09", "第7.2条 脱敏数据商业化训练", "RD-05", "虽已签署DPA，但授权乙方将脱敏后的棉朵母婴消费标签数据纳入跨行业AI营销模型训练并向关联商业方提供洞察输出。"),
    ("CT-D09", "第3.2条 续约涨价条款", "RD-06", "24个月到期前30天未书面终止则自动续期12个月，续期年费上浮8%。"),
    ("CT-D09", "第8.4条 迁移配合周期", "RD-07", "数据权属归甲方且免费导出，但退出迁移协助窗口期仅限合同终止后10个工作日。"),
    ("CT-D09", "第10.3条 不对等违约金", "RD-08", "甲方逾期付款日违约金0.15%，乙方未达99.9%可用性日违约扣款0.08%。"),
    ("CT-D09", "第11.2条 半额赔付上限", "RD-09", "乙方对违约或系统事故的累计赔偿责任上限为合同总金额的50%（¥264,000）。"),
    ("CT-D10", "第6.1条 门店客流视频与边缘脱敏", "RD-05", "协议签署了DPA，但未明确约定关闭进店顾客人脸特征提取功能及原始视频缓存7日自动销毁的强制细则。"),
    ("CT-D10", "第4.1条 硬件押金比例", "RD-11", "客流传感器硬件押金为合同总额的35%（¥63,000），期满设备完好归还后30日内无息退还。"),
]

# --- 附件05 & 附件02：12 条规则标准定义 ---
RULES_DEF = [
    {
        "rid": "RD-01", "rname": "抽成与保底租金机制", "domain": "租赁商务条款",
        "scope": "仅适用【商场物业租赁】；非租赁合同判定「不适用免检」",
        "high_rule": "租金计算模式 =「保底加抽成叠加」（双重计租红线）",
        "med_rule": "「保底与抽成取高」且抽成比例 > 15%（超出母婴直营毛利安全线）",
        "low_rule": "无（纯固定租金或取高<=15%直接通过）",
        "pass_rule": "「纯固定租金」或「保底与抽成取高」且抽成比例 <= 15%",
        "exp_formula": "高：round(门店预估月营业额 × 抽成比例 × 计租月数, 2)；中：round(max(0, 门店预估月营业额 × (抽成比例 - 0.15)) × 计租月数, 2)；其余=0",
        "std_req": "母婴直营旗舰店须采用纯固定租金或「保底与抽成取高」，且抽成比例<=15%，严禁保底+抽成双重叠加",
        "law_ref": "《民法典》第703条（租赁合同租金等价约定）及棉朵零售拓展指引",
        "neg_tpl": "删去「保底加抽成叠加」，改为「月保底租金与营业额抽成二者取高」，并将抽成封顶<=12%-15%。",
    },
    {
        "rid": "RD-02", "rname": "提前退租违约与免租期追回", "domain": "租赁退出条款",
        "scope": "仅适用【商场物业租赁】；非租赁合同判定「不适用免检」",
        "high_rule": "提前退租剩余赔付比例 > 0 或 提前退租固定违约月数 > 6",
        "med_rule": "未触及高，但提前退租固定违约月数 > 3 或 免租期是否全额追回 =「是」",
        "low_rule": "无",
        "pass_rule": "固定违约月数 <= 3 且 剩余赔付比例 = 0 且 免租期全额追回 =「否」",
        "exp_formula": "高：round(合同总金额 × 0.50 × 剩余赔付比例 + 月固定金额 × 固定违约月数 + (月固定金额 × 免租期月数 if 追回==是 else 0), 2)；中：round(月固定金额 × max(0, 固定违约月数-3) + 免租追回额, 2)",
        "std_req": "提前退租违约金封顶<=3个月固定租金（不挂钩剩余全部租期），免租期原则不追回或仅按未履约占比分摊",
        "law_ref": "《民法典》第585条（违约金过高调减原则）及门店闭店止损红线",
        "neg_tpl": "将「剩余租期50%/100%赔付」修订为「最高不超过3个月固定租金」；免租期改按实际已履约租期比例折算豁免。",
    },
    {
        "rid": "RD-03", "rname": "消防验收阻滞与开业前置责任", "domain": "开业前置合规",
        "scope": "仅适用【涉及消防验收 = 是】的合同（主体铺位租赁及装修/消防工程）；其余「不适用免检」",
        "high_rule": "档位为「消防阻滞责任倒挂且不顺延免租」或「消防未过仍强行结算且我方自负审批」",
        "med_rule": "档位为「仅原则配合无延误顺延免责」或「仅原则配合无延误扣罚节点」",
        "low_rule": "无",
        "pass_rule": "档位为「消防不合格免费返工且未过不结算」或「双方约定物业阻滞免租顺延」",
        "exp_formula": "高：租赁类=round(月固定金额×1.5, 2)，工程类=round(合同总金额×0.20, 2)；中：租赁类=round(月固定金额×0.5, 2)，工程类=round(合同总金额×0.05, 2)",
        "std_req": "物业主体消防合格为交铺前提、非我方原因阻滞免租期自动顺延；装修方须兜底二次消防报审验收通过才可付尾款",
        "law_ref": "《消防法》第15条（公众聚集场所开业前消防安全检查）与住建部验收规范",
        "neg_tpl": "增加前置条款：因物业主体消防原因延迟交铺免租期等额顺延；工程款须取得消防备案凭证后方付至95%。",
    },
    {
        "rid": "RD-04", "rname": "装修增项封顶、母婴环保标准与质保", "domain": "门店工程条款",
        "scope": "仅适用【门店装修工程】；租赁与SaaS合同判定「不适用免检」",
        "high_rule": "增项上浮封顶状态 =「未封顶」或 偏离项数(增项>5%/环保未入约/质保<24月或质保金<3%) >= 2",
        "med_rule": "未触及高，但偏离项数 = 1（如仅质保期12个月或仅增项封顶8%）",
        "low_rule": "无",
        "pass_rule": "增项封顶<=5%(含一口价0%) 且 母婴环保入约=「是」且 质保期>=24月 且 质保金>=3%",
        "exp_formula": "合同总金额 × [(0.15 if 未封顶 else 0.05 if 封顶>5% else 0) + (0.05 if 环保!=是 else 0) + max(0, 0.03-质保金比例) + (0.02 if 质保月数<24 else 0)]",
        "std_req": "工程变更增项封顶<=5%（或一口价）、写入GB/T母婴室内甲醛/TVOC限量达标、质保期>=24个月且质保金>=3%",
        "law_ref": "《建设工程质量管理条例》第40条（装修工程最低保修期2年）及GB/T 18883室内空气标准",
        "neg_tpl": "增项超过5%部分由承包方自行承担；写入CMA母婴级空气检测合格为竣工验收必要条件；质保延至24月、质保金提至3%-5%。",
    },
    {
        "rid": "RD-05", "rname": "PIPL个人信息与会员数据合规/泄露连带", "domain": "数据与隐私合规",
        "scope": "仅适用【涉数据采集 = 是】的合同（含SaaS与联合扫码集客协议）；其余「不适用免检」",
        "high_rule": "DPA协议签署=「否」或 数据泄露连带免责或转嫁=「是」或 越权转授权或模型训练=「是」",
        "med_rule": "未触及高，但前端采集去标识化细则=「不完整」或（SaaS类且合作方缺等保三级/ISO27001认证）",
        "low_rule": "无",
        "pass_rule": "已签DPA 且 无免责/转嫁/越权训练 且 去标识化细则完整 且 SaaS方具备等保三级/ISO27001",
        "exp_formula": "高：round(合同总金额 × 0.50 + (200000 if 含敏感孕产婴幼儿数据==是 else 50000), 2)；中：round(合同总金额 × 0.25, 2)",
        "std_req": "必签独立《个人信息处理委托协议(DPA)》、禁止转授权/模型训练、等保三级认证齐全、严禁泄露连带免责",
        "law_ref": "《个人信息保护法(PIPL)》第21条（委托处理）、第28条（敏感个人信息/不满14周岁未成年人）、第51/66条",
        "neg_tpl": "补签独立DPA附表并承诺等保三级；删去数据泄露免责及商业化模型训练条款；写入人脸关闭及7日删除承诺。",
    },
    {
        "rid": "RD-06", "rname": "自动续约锁死与续期涨价陷阱", "domain": "履约锁死条款",
        "scope": "全类别适用（全部10份合同）",
        "high_rule": "自动续约=「是」且（续约期限>12月 或 续约涨价>=10% 或 续约通知期<15天 或 续约通知期>45天）",
        "med_rule": "自动续约=「是」，未触及高但（0 < 续约涨价 < 10% 或 续约通知期 != 30天）",
        "low_rule": "自动续约=「是」且 续约期限<=12月 且 涨价=0% 且 续约通知期=30天（合规续约提醒）",
        "pass_rule": "是否自动续约 =「否」（期满协商书面续签）",
        "exp_formula": "高：round(月基准折算额 × 自动续约期限_月 × (1 + 续约涨价幅度), 2)；中：round(月基准折算额 × 自动续约期限_月 × 续约涨价幅度 if 续约涨价>0 else 月基准折算额, 2)；低/通过=0",
        "std_req": "首选取消自动续约改为双方书面确认续签；若保留须为通知期=30天、续期<=12月且涨价=0%",
        "law_ref": "《民法典》第496条（格式条款提示说明义务）及SaaS采购防锁死标准",
        "neg_tpl": "删去自动续约24个月及15%/8%自动涨价条款，改为到期前30天书面确认后原价续签12个月或自动终止。",
    },
    {
        "rid": "RD-07", "rname": "SaaS数据归属权与退出迁移锁库", "domain": "数据资产条款",
        "scope": "仅适用【SaaS/ERP数据服务】；物业租赁与门店装修合同判定「不适用免检」",
        "high_rule": "数据权属归我方 !=「是」或 退出数据导出费_CNY > 0",
        "med_rule": "权属归我方=「是」且 导出费=0，但 退出迁移窗口_天 < 30",
        "low_rule": "无",
        "pass_rule": "数据权属归我方=「是」且 退出数据导出费=0 且 退出迁移窗口 >= 30天",
        "exp_formula": "高：round(退出数据导出费_CNY + (月基准折算额 × 3 if 数据权属归我方!=是 else 0), 2)；中：round(月基准折算额 × 1, 2)",
        "std_req": "业务与会员数据100%排他归属棉朵、提供>=30天免费结构化API/CSV完整导出与迁移协助，严禁锁库收费",
        "law_ref": "《数据安全法》第7条及公司信息资产防供应商锁定准则",
        "neg_tpl": "明确全部会员/交易/衍生标签资产归我方所有；取消¥80,000导出费，约定终止后30-60天免费导出协助期。",
    },
    {
        "rid": "RD-08", "rname": "违约金比例对等性与滞纳金封顶", "domain": "违约责任条款",
        "scope": "全类别适用（全部10份合同）",
        "high_rule": "双方均约定且（对方日比例=0且我方>0 或 我方/对方>=2.0倍 或 我方日比例>0.003）",
        "med_rule": "双方均未约定违约金比例，或 1.2 <= 我方/对方 < 2.0倍",
        "low_rule": "无",
        "pass_rule": "双方均约定且 我方/对方 < 1.2倍 且 我方日比例 <= 0.003",
        "exp_formula": "高(单边0)：round(总金额×我方日比例×30, 2)；高/中(比例差)：round(总金额×(我方日比例-对方日比例)×30, 2)；双方均未约定：round(总金额×0.03, 2)",
        "std_req": "双方逾期/违约日比例严格对等（比值<1.2倍，推荐双方均为0.05%-0.1%/日），且设定违约金封顶",
        "law_ref": "《民法典》第585条（公平对等原则及过高违约金调减基准）",
        "neg_tpl": "将双方日违约金拉齐至对等0.05%/日（或0.1%/日），删去单方0.5%/日高额惩罚性滞纳金。",
    },
    {
        "rid": "RD-09", "rname": "赔偿责任上限与免责失衡", "domain": "责任限制条款",
        "scope": "全类别适用（全部10份合同）",
        "high_rule": "我方承担无限连带=「是」且 对方赔付上限比例 < 0.50",
        "med_rule": "未触及高，但 赔偿上限类型=「未约定」或 对方赔付上限比例 < 1.00",
        "low_rule": "无",
        "pass_rule": "双方均无单方无限连带 且 对方赔付上限比例 >= 1.00（合同总额100%）",
        "exp_formula": "对方有低比例上限：round(合同总金额 × (1.00 - 对方赔付上限比例), 2)；未约定上限：round(合同总金额 × 0.20, 2)",
        "std_req": "双方累计赔偿责任上限至少不低于合同总额100%，且涉及PIPL违法、人身安全与知识产权侵权须豁免上限封顶",
        "law_ref": "《民法典》第506条（格式条款免责无效情形）及公司风险承担基准",
        "neg_tpl": "将对方赔付上限从10%/20%/50%提升至合同总额100%（未约定的补足对等100%上限），删去我方单方无限连带。",
    },
    {
        "rid": "RD-10", "rname": "单方解约权、调铺与停服权限", "domain": "合同变更与终止",
        "scope": "全类别适用（全部10份合同）",
        "high_rule": "单方解约与变更权归属 =「仅对方享有单方解约调铺或停服权」",
        "med_rule": "单方解约与变更权归属 =「双方均未约定退出机制」",
        "low_rule": "无",
        "pass_rule": "单方解约与变更权归属 =「双方对等协商退出」",
        "exp_formula": "高：round(合同总金额 × 0.25, 2)；中：round(合同总金额 × 0.05, 2)",
        "std_req": "严禁对方无因单方解约、擅自调换商铺或争议期间停服断接口；变更/调铺须双方书面协商一致并含合理赔付",
        "law_ref": "《民法典》第543/562条（合同变更与协议解除平等原则）",
        "neg_tpl": "删去对方单方调铺/收回/停服及涨价条款，补充极端客流下滑或不可抗力双方协商退出路径。",
    },
    {
        "rid": "RD-11", "rname": "保证金/预付款比例与退还周期", "domain": "资金安全条款",
        "scope": "全类别适用（全部10份合同）",
        "high_rule": "保证金等效月数 > 4 或 预付比例 > 0.40 或 押金退还时限_天 > 90",
        "med_rule": "未触及高，但（保证金等效月数 > 2 或 预付比例 > 0.30 或 押金退还时限_天 > 30）",
        "low_rule": "无",
        "pass_rule": "租赁保证金<=2月且退还<=30天；工程/SaaS预付<=30%且押金退还<=30天",
        "exp_formula": "高：round(保证金或预付金额_CNY × 0.50, 2)；中：round(保证金或预付金额_CNY × 0.15, 2)",
        "std_req": "租赁保证金<=2个月固定租金、退还期<=30天；工程/SaaS首笔预付款<=30%（超30%须等额银行履约保函）",
        "law_ref": "棉朵资金风控内控规范（大额预付及租押资金占用红线）",
        "neg_tpl": "将保证金压至2个月内、退还期缩短至30天；工程/硬件预付压至<=30%或要求提交等额履约保函。",
    },
    {
        "rid": "RD-12", "rname": "争议管辖地与商圈排他保护", "domain": "争议解决与排他",
        "scope": "全类别适用（全部10份合同）",
        "high_rule": "无（列为中/低风险商务博弈项）",
        "med_rule": "争议管辖地属性 =「对方所在地法院」",
        "low_rule": "争议管辖地属性 =「中立仲裁或我方所在地」且 商圈排他保护=「未约定同楼层竞品限制」",
        "pass_rule": "中立仲裁（杭州/上海仲裁委等）或我方所在地法院，且核心主力租约已约定商圈排他保护",
        "exp_formula": "中：round(min(合同总金额 × 0.02, 150000.00), 2)；低/通过=0",
        "std_req": "优先争取杭州仲裁委/原告所在地管辖，主力旗舰店租赁须补充同楼层直营母婴竞品入驻保护",
        "law_ref": "《民事诉讼法》第35条（协议管辖）及旗舰店商圈排他政策",
        "neg_tpl": "争取改为中立仲裁委或原告方所在地法院；主力旗舰店须附加同楼层竞品母婴品牌排他条款（至少写入补充备忘录）。",
    },
]
RULE_MAP = {r["rid"]: r for r in RULES_DEF}

# --- 附件04：历史门店与系统合规风险事件台账 ---
HIST_EVENTS = [
    ("EV-2024-01", "2024-05-12", "商场物业租赁", "RD-02", "杭州早期体验店移位闭店被追回免租期与押金损失", 680000.00,
     "原租约未限制免租期追回，闭店时物业强行扣除3个月免租期及全额保证金，最终协商净损失68万元。", "直接印证CT-D01/CT-D02必须修订RD-02"),
    ("EV-2024-02", "2024-09-18", "门店装修工程", "RD-04", "某展厅装修增项敞口超支26%及甲醛超标返工", 310000.00,
     "施工方利用未封顶变更条款不断追加隐蔽工程费用，且未写入母婴环保指标导致开业延迟并二次除醛。", "印证CT-D05/CT-D06须锁定5%增项封顶与母婴环保标准"),
    ("EV-2025-01", "2025-01-20", "门店装修工程", "RD-03", "二次消防联动验收延误致开业推迟22天损失", 420000.00,
     "装修方以初验完工索要尾款后消极配合消防备案，同时物业照常起算租金，产生租金空转与营收损失。", "印证CT-D02/CT-D05必须落实消防未过不结算与免租顺延"),
    ("EV-2025-02", "2025-04-08", "SaaS/ERP数据服务", "RD-06", "营销短信SaaS提前60天未书面解约触发自动涨价续约", 195000.00,
     "运营团队在到期前40天发邮件解约，被对方以「未提前60天盖章邮寄纸质函」为由强行锁死续期并涨价12%。", "与CT-D08自动续约60天+24月+15%涨价高度同构"),
    ("EV-2025-03", "2025-06-25", "SaaS/ERP数据服务", "RD-05", "第三方插件未签DPA引发母婴手机号外泄合规整改", 240000.00,
     "合作工具缺乏等保三级且未签DPA，测试库外泄1.8万条用户信息触发监管约谈与应急公关成本。", "直接印证CT-D08未签DPA/无等保三级为不可妥协红线"),
    ("EV-2025-04", "2025-08-14", "SaaS/ERP数据服务", "RD-07", "旧版POS系统切换导出历史交易账单被索取解锁费", 75000.00,
     "原合同未约定免费API导出与数据权属，切换时对方卡住数据接口索要高额导出服务费并延误对账。", "印证CT-D08 ¥80,000数据导出费必须全额剔除"),
    ("EV-2025-05", "2025-10-03", "商场物业租赁", "RD-01", "合作联营专柜保底叠加抽成模式侵蚀旺季毛利", 285000.00,
     "大促月销售放量后因叠加抽成导致综合租金占比升至21%，大幅吞噬棉朵主推大件毛利。", "印证CT-D02保底加抽成叠加必须改为二者取高"),
    ("EV-2025-06", "2025-12-11", "SaaS/ERP数据服务", "RD-05", "AI标签工具越权复用脱敏会员消费记录遭客户投诉", 110000.00,
     "服务商将母婴消费周期标签用于外部联合投放引发敏感客诉，倒逼法务紧急终止合作并赔付。", "印证CT-D09越权模型训练与转授权须强制删去"),
]


# ============ 2. 确定性规则判定与敞口测算引擎 ============

def evaluate_rule(c, rid):
    """严格依据附件05规则表(RD-01~RD-12)逐条判定，返回结构化判定结果。"""
    cat = c["cat"]
    tot = Decimal(str(c["total_cny"]))
    m_base = Decimal(str(c["monthly_base"]))
    m_eq = Decimal(str(c["monthly_equiv"]))
    bill_m = Decimal(str(c["bill_months"]))
    est_rev = Decimal(str(c["est_rev_m"]))

    if rid == "RD-01":
        if cat != "商场物业租赁":
            return ("不适用免检", 0.0, f"合同类别={cat}（非物业租赁）", "仅适用商场物业租赁", "规则豁免不计命中")
        mode = c["rent_mode"]
        rate = Decimal(str(c["comm_rate"]))
        decl = f"{mode}（抽成{float(rate)*100:.0f}%，门店预估月销¥{c['est_rev_m']:,.0f}）"
        std = "纯固定租金或取高<=15%"
        if mode == "保底加抽成叠加":
            exp = float((est_rev * rate * bill_m).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, f"保底¥{c['monthly_base']:,.0f}/月外另叠{float(rate)*100:.0f}%抽成×{c['bill_months']}月=额外¥{exp:,.2f}")
        if mode == "保底与抽成取高" and rate > Decimal("0.15"):
            exp = float((max(Decimal("0"), est_rev * (rate - Decimal("0.15"))) * bill_m).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, f"取高抽成{float(rate)*100:.0f}%超15%安全线")
        return ("通过", 0.0, decl, std, "符合租金模式标准")

    if rid == "RD-02":
        if cat != "商场物业租赁":
            return ("不适用免检", 0.0, f"合同类别={cat}（非物业租赁）", "仅适用商场物业租赁", "规则豁免不计命中")
        rem_r = Decimal(str(c["early_rem_ratio"]))
        fix_m = Decimal(str(c["early_fix_months"]))
        claw = Decimal(str(c["free_months"])) * m_base if c["free_clawback"] == "是" else Decimal("0")
        decl = f"剩余赔付{float(rem_r)*100:.0f}%/固定{c['early_fix_months']}月，免租追回={c['free_clawback']}({c['free_months']}月)"
        std = "固定<=3月且不追回免租"
        if rem_r > 0 or fix_m > 6:
            exp = float((tot * Decimal("0.50") * rem_r + m_base * fix_m + claw).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, f"按中段50%剩余租期赔付+免租追回¥{float(claw):,.2f}")
        if fix_m > 3 or c["free_clawback"] == "是":
            exp = float((m_base * max(Decimal("0"), fix_m - Decimal("3")) + claw).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, "违约月数>3或触发免租期全额追回")
        return ("通过", 0.0, decl, std, "符合提前退租保护标准")

    if rid == "RD-03":
        if c["fire_involved"] != "是":
            return ("不适用免检", 0.0, "涉及消防验收=否", "仅适用涉消防合同", "规则豁免不计命中")
        tier = c["fire_tier"]
        std = "阻滞顺延免租或消防合格再付尾款"
        if tier in ("消防阻滞责任倒挂且不顺延免租", "消防未过仍强行结算且我方自负审批"):
            if cat == "商场物业租赁":
                exp = float((m_base * Decimal("1.5")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            else:
                exp = float((tot * Decimal("0.20")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, tier, std, "消防验收阻滞责任倒挂导致空转或尾款锁死风险")
        if tier in ("仅原则配合无延误顺延免责", "仅原则配合无延误扣罚节点"):
            if cat == "商场物业租赁":
                exp = float((m_base * Decimal("0.5")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            else:
                exp = float((tot * Decimal("0.05")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, tier, std, "消防协同缺少延误顺延或扣罚硬约束")
        return ("通过", 0.0, tier, std, "消防验收兜底条款完整")

    if rid == "RD-04":
        if cat != "门店装修工程":
            return ("不适用免检", 0.0, f"合同类别={cat}（非装修工程）", "仅适用门店装修工程", "规则豁免不计命中")
        st = c["cap_change_status"]
        env = c["baby_env_clause"]
        wm = c["warranty_months"]
        wr = Decimal(str(c["warranty_rate"]))
        devs = 0
        if st == "未封顶" or (c["cap_change_rate"] > 0.05):
            devs += 1
        if env != "是":
            devs += 1
        if wm < 24 or wr < Decimal("0.03"):
            devs += 1
        decl = f"增项={st}，母婴环保={env}，质保={wm}月/质保金{float(wr)*100:.0f}%"
        std = "增项封顶<=5%+母婴环保=是+质保>=24月&>=3%"
        if st == "未封顶" or devs >= 2:
            r_chg = Decimal("0.15") if st == "未封顶" else (Decimal("0.05") if c["cap_change_rate"] > 0.05 else Decimal("0"))
            r_env = Decimal("0.05") if env != "是" else Decimal("0")
            r_wr = max(Decimal("0"), Decimal("0.03") - wr)
            r_wm = Decimal("0.02") if wm < 24 else Decimal("0")
            exp = float((tot * (r_chg + r_env + r_wr + r_wm)).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, f"存在{devs}项核心偏离（增项/环保/质保）")
        if devs == 1:
            r_chg = Decimal("0.05") if c["cap_change_rate"] > 0.05 else Decimal("0")
            r_env = Decimal("0.05") if env != "是" else Decimal("0")
            r_wr = max(Decimal("0"), Decimal("0.03") - wr)
            r_wm = Decimal("0.02") if wm < 24 else Decimal("0")
            exp = float((tot * (r_chg + r_env + r_wr + r_wm)).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, "存在1项装修工程标准偏离")
        return ("通过", 0.0, decl, std, "符合装修增项封顶与母婴环保质保标准")

    if rid == "RD-05":
        if c["data_involved"] != "是":
            return ("不适用免检", 0.0, "涉数据采集=否", "仅适用涉数据采集协议", "规则豁免不计命中")
        decl = f"DPA={c['dpa_signed']}，泄露免责={c['leak_exempt']}，越权训练={c['unauth_ai_share']}，去标识化={c['deid_detail']}，等保/ISO={c['sec_cert']}"
        std = "已签DPA+无免责无越权+去标识化完整+等保三级"
        if c["dpa_signed"] != "是" or c["leak_exempt"] == "是" or c["unauth_ai_share"] == "是":
            addon = Decimal("200000") if c["sensitive_baby_data"] == "是" else Decimal("50000")
            exp = float((tot * Decimal("0.50") + addon).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, "触发PIPL红线（缺DPA/泄露免责或越权商业模型训练）")
        if c["deid_detail"] != "完整" or (cat == "SaaS/ERP数据服务" and c["sec_cert"] != "是"):
            exp = float((tot * Decimal("0.25")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, "去标识化/人脸清理细则不完整或等保缺失")
        return ("通过", 0.0, decl, std, "PIPL与会员数据合规条款达标")

    if rid == "RD-06":
        std = "不自动续约或30天通知/<=12月/涨价0%"
        if c["auto_renew"] != "是":
            return ("通过", 0.0, "不自动续约", std, "到期双方书面确认无自动续约锁死风险")
        nd = c["renew_notice_days"]
        rm = Decimal(str(c["renew_term_months"]))
        hk = Decimal(str(c["renew_hike"]))
        decl = f"自动续约{c['renew_term_months']}月，提前{nd}天书面通知，涨价{float(hk)*100:.0f}%"
        if rm > 12 or hk >= Decimal("0.10") or nd < 15 or nd > 45:
            exp = float((m_eq * rm * (Decimal("1") + hk)).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, "SaaS/长周期自动续约锁死及涨价陷阱")
        if hk > 0 or nd != 30:
            exp = float((m_eq * rm * hk if hk > 0 else m_eq).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, "自动续约含涨价或通知期偏离30天标准")
        return ("低", 0.0, decl, std, "合规自动续约提醒，须纳入到期台账监控")

    if rid == "RD-07":
        if cat != "SaaS/ERP数据服务":
            return ("不适用免检", 0.0, f"合同类别={cat}（非SaaS/ERP）", "仅适用SaaS/ERP数据服务", "规则豁免不计命中")
        decl = f"权属归我方={c['data_owner_us']}，导出费¥{c['export_fee']:,.0f}，迁移期{c['migrate_days']}天"
        std = "数据归我方+免费导出+迁移期>=30天"
        if c["data_owner_us"] != "是" or c["export_fee"] > 0:
            own_pen = m_eq * Decimal("3") if c["data_owner_us"] != "是" else Decimal("0")
            exp = float((Decimal(str(c["export_fee"])) + own_pen).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, "存在数据资产权属模糊或高额数据导出锁库费")
        if c["migrate_days"] < 30:
            exp = float(m_eq.quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, f"迁移期仅{c['migrate_days']}天低于30天标准")
        return ("通过", 0.0, decl, std, "数据权属及免费退出迁移标准完备")

    if rid == "RD-08":
        std = "双方对等约定且比值<1.2倍、日比例<=0.3%"
        if c["penalty_defined"] == "双方均未约定":
            exp = float((tot * Decimal("0.03")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, "双方均未约定违约金比例", std, "缺乏量化违约威慑与履约约束")
        op = Decimal(str(c["our_penalty_day"]))
        cp = Decimal(str(c["cp_penalty_day"]))
        decl = f"我方日{float(op)*100:.2f}% vs 对方日{float(cp)*100:.2f}%"
        if cp == 0 and op > 0:
            exp = float((tot * op * Decimal("30")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, "单边仅对我方设违约金而对方零违约成本")
        ratio = op / cp if cp > 0 else Decimal("999")
        if ratio >= Decimal("2.0") or op > Decimal("0.003"):
            exp = float((tot * max(Decimal("0"), op - cp) * Decimal("30")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, f"{decl}（{float(ratio):.2f}倍）", std, "违约金严重不对等（>=2倍或超0.3%/日）")
        if ratio >= Decimal("1.2"):
            exp = float((tot * (op - cp) * Decimal("30")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, f"{decl}（{float(ratio):.2f}倍）", std, "违约金轻微不对等（1.2~2.0倍）")
        return ("通过", 0.0, decl, std, "违约金比例对等合理")

    if rid == "RD-09":
        std = "双方无无限连带且对方赔付上限>=100%"
        ct = c["cap_type"]
        cr = Decimal(str(c["cp_cap_ratio"]))
        ul = c["our_unlimited"]
        decl = f"上限类型={ct}，对方赔付上限={('未约定' if cr < 0 else f'{float(cr)*100:.0f}%')}，我方无限连带={ul}"
        if ul == "是" and cr >= 0 and cr < Decimal("0.50"):
            exp = float((tot * (Decimal("1") - cr)).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, "对方极低赔付封顶且倒挂要求我方无限连带")
        if ct == "未约定" or (cr >= 0 and cr < Decimal("1.00")):
            exp = float((tot * Decimal("0.20") if ct == "未约定" else tot * (Decimal("1") - cr)).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, "赔偿责任上限未约定或对方赔付上限低于100%")
        return ("通过", 0.0, decl, std, "赔偿责任上限对等且不低于合同总额100%")

    if rid == "RD-10":
        tr = c["term_right"]
        std = "双方对等协商退出"
        if tr == "仅对方享有单方解约调铺或停服权":
            exp = float((tot * Decimal("0.25")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, tr, std, "对方单边拥有无因解约/调铺或断接口停服霸王权")
        if tr == "双方均未约定退出机制":
            exp = float((tot * Decimal("0.05")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, tr, std, "长租约缺失不可抗力/重大商圈下滑协商退出通道")
        return ("通过", 0.0, tr, std, "解约与变更权对等")

    if rid == "RD-11":
        dm = c["dep_months"]
        pr = c["prepay_ratio"]
        dd = c["dep_refund_days"]
        amt = Decimal(str(c["dep_prepay_amt"]))
        std = "租赁押金<=2月且<=30天退还；工程/SaaS预付<=30%"
        decl = f"押金{dm:.0f}月/预付{pr*100:.0f}%（¥{c['dep_prepay_amt']:,.0f}），退还期{dd}天"
        if dm > 4.0 or pr > 0.40 or dd > 90:
            exp = float((amt * Decimal("0.50")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("高", exp, decl, std, "大额预付/押金超红线（>40%预付或>4月押金）且无保函")
        if dm > 2.0 or pr > 0.30 or dd > 30:
            exp = float((amt * Decimal("0.15")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, "保证金/预付比例或退还周期超出公司资金标准")
        return ("通过", 0.0, decl, std, "保证金及预付款资金风险可控")

    if rid == "RD-12":
        ft = c["forum_type"]
        ex = c["excl_protect"]
        std = "中立仲裁或我方所在地，且主力店具备竞品排他保护"
        decl = f"{c['forum_text']}（{ft}）；排他={ex}"
        if ft == "对方所在地法院":
            exp = float(min(tot * Decimal("0.02"), Decimal("150000")).quantize(Decimal("0.01"), ROUND_HALF_UP))
            return ("中", exp, decl, std, "异地对方所在地法院管辖增加应诉成本" + ("（且缺同楼层竞品排他保护）" if ex == "未约定同楼层竞品限制" else ""))
        if ex == "未约定同楼层竞品限制":
            return ("低", 0.0, decl, std, "建议补充同楼层母婴竞品排他保护条款")
        return ("通过", 0.0, decl, std, "管辖权及商业保护设置合理")

    raise ValueError(f"Unknown rule {rid}")


# 全量计算 10 × 12 = 120 个核验单元
MATRIX_RES = {}  # (cid, rid) -> dict
HIT_ROWS = []
SEVERITY_ORDER = {"高": 0, "中": 1, "低": 2}
HIST_BY_RULE = defaultdict(list)
for ev in HIST_EVENTS:
    HIST_BY_RULE[ev[3]].append(f"{ev[0]}({ev[4]}，历史损¥{ev[5]:,.0f})")

rk_seq = 0
for c in CONTRACTS_RAW:
    cid = c["cid"]
    c_hits = []
    exempt_cnt = 0
    pass_cnt = 0
    for r in RULES_DEF:
        rid = r["rid"]
        sev, exp_val, decl, std, reason = evaluate_rule(c, rid)
        MATRIX_RES[(cid, rid)] = {
            "cid": cid, "rid": rid, "sev": sev, "exp": exp_val,
            "decl": decl, "std": std, "reason": reason,
        }
        if sev == "不适用免检":
            exempt_cnt += 1
        elif sev == "通过":
            pass_cnt += 1
        else:
            rk_seq += 1
            hist_ref = "；".join(HIST_BY_RULE.get(rid, [])) or "无直接历史同案，按公司标准底线管控"
            HIT_ROWS.append({
                "rk_id": f"RK-{rk_seq:02d}",
                "cid": cid,
                "cname": c["cname"],
                "cat": c["cat"],
                "store_scope": c["store_scope"],
                "rid": rid,
                "rname": r["rname"],
                "sev": sev,
                "exp": exp_val,
                "decl": decl,
                "std": std,
                "reason": reason,
                "hist_ref": hist_ref,
                "neg_advice": r["neg_tpl"],
            })
            c_hits.append((sev, rid, exp_val))

    c["exempt_cnt"] = exempt_cnt
    c["pass_cnt"] = pass_cnt
    c["app_cnt"] = 12 - exempt_cnt
    c["high_cnt"] = sum(1 for x in c_hits if x[0] == "高")
    c["med_cnt"] = sum(1 for x in c_hits if x[0] == "中")
    c["low_cnt"] = sum(1 for x in c_hits if x[0] == "低")
    c["hit_cnt"] = len(c_hits)
    c["exp_total"] = sum2(x[2] for x in c_hits)
    c["exp_ratio"] = round(c["exp_total"] / c["total_cny"] * 100, 1)

    if c["high_cnt"] > 0:
        c["risk_level"] = "高"
        c["sign_decision"] = "退回修订后复审"
        if c["total_cny"] >= 1000000.0 or c["high_cnt"] >= 3:
            c["approval_level"] = "法务总监+分管VP双签复审"
        else:
            c["approval_level"] = "法务总监复审"
    elif c["med_cnt"] > 0:
        c["risk_level"] = "中"
        c["sign_decision"] = "有条件签署"
        c["approval_level"] = "法务经理审批"
    else:
        c["risk_level"] = "低"
        c["sign_decision"] = "可签署"
        c["approval_level"] = "法务专员复核放行"

    c["days_to_ddl"] = (date.fromisoformat(c["sign_ddl"]) - ASOF_DATE).days
    cp_info = CP_MAP[c["cp_id"]]
    c["cp_note_short"] = f"资信{c['cp_credit']}｜诉讼{cp_info['lawsuit_cnt']}｜处罚{cp_info['penalty_cnt']}｜等保:{c['sec_cert']}"

# 核心全局汇总统计
TOT_CONTRACTS = len(CONTRACTS_RAW)
TOT_AMT_CNY = sum2(c["total_cny"] for c in CONTRACTS_RAW)
TOT_EXP_CNY = sum2(c["exp_total"] for c in CONTRACTS_RAW)

HIGH_CONTRACTS = [c for c in CONTRACTS_RAW if c["risk_level"] == "高"]
MED_CONTRACTS = [c for c in CONTRACTS_RAW if c["risk_level"] == "中"]
LOW_CONTRACTS = [c for c in CONTRACTS_RAW if c["risk_level"] == "低"]

HIGH_AMT_CNY = sum2(c["total_cny"] for c in HIGH_CONTRACTS)
MED_AMT_CNY = sum2(c["total_cny"] for c in MED_CONTRACTS)
LOW_AMT_CNY = sum2(c["total_cny"] for c in LOW_CONTRACTS)

HIGH_AMT_PCT = round(HIGH_AMT_CNY / TOT_AMT_CNY * 100, 1)
MED_AMT_PCT = round(MED_AMT_CNY / TOT_AMT_CNY * 100, 1)
LOW_AMT_PCT = round(LOW_AMT_CNY / TOT_AMT_CNY * 100, 1)

HIT_TOTAL = len(HIT_ROWS)
HIT_HIGH = sum(1 for h in HIT_ROWS if h["sev"] == "高")
HIT_MED = sum(1 for h in HIT_ROWS if h["sev"] == "中")
HIT_LOW = sum(1 for h in HIT_ROWS if h["sev"] == "低")
EXP_HIGH = sum2(h["exp"] for h in HIT_ROWS if h["sev"] == "高")
EXP_MED = sum2(h["exp"] for h in HIT_ROWS if h["sev"] == "中")
EXP_LOW = sum2(h["exp"] for h in HIT_ROWS if h["sev"] == "低")

EXEMPT_TOTAL = sum(c["exempt_cnt"] for c in CONTRACTS_RAW)
PASS_TOTAL = sum(c["pass_cnt"] for c in CONTRACTS_RAW)

# 规则维度聚合
RULE_AGG = {}
for r in RULES_DEF:
    rid = r["rid"]
    cells = [MATRIX_RES[(c["cid"], rid)] for c in CONTRACTS_RAW]
    ex_n = sum(1 for x in cells if x["sev"] == "不适用免检")
    ps_n = sum(1 for x in cells if x["sev"] == "通过")
    hi_n = sum(1 for x in cells if x["sev"] == "高")
    md_n = sum(1 for x in cells if x["sev"] == "中")
    lw_n = sum(1 for x in cells if x["sev"] == "低")
    RULE_AGG[rid] = {
        "rid": rid, "rname": r["rname"], "domain": r["domain"],
        "app_n": 10 - ex_n, "exempt_n": ex_n, "pass_n": ps_n,
        "high_n": hi_n, "med_n": md_n, "low_n": lw_n,
        "hit_n": hi_n + md_n + lw_n,
        "exp_cny": sum2(x["exp"] for x in cells),
    }

# 类别维度聚合
CATS = ["商场物业租赁", "门店装修工程", "SaaS/ERP数据服务"]
CAT_AGG = {}
for cat in CATS:
    cs = [c for c in CONTRACTS_RAW if c["cat"] == cat]
    CAT_AGG[cat] = {
        "cat": cat, "n": len(cs), "amt_cny": sum2(c["total_cny"] for c in cs),
        "high_c": sum(1 for c in cs if c["risk_level"] == "高"),
        "med_c": sum(1 for c in cs if c["risk_level"] == "中"),
        "low_c": sum(1 for c in cs if c["risk_level"] == "低"),
        "hit_n": sum(c["hit_cnt"] for c in cs),
        "high_hit": sum(c["high_cnt"] for c in cs),
        "med_hit": sum(c["med_cnt"] for c in cs),
        "low_hit": sum(c["low_cnt"] for c in cs),
        "exp_cny": sum2(c["exp_total"] for c in cs),
    }

# 门店范围聚合
SCOPES = ["SH-S01", "CD-S01", "SH-S01&CD-S01"]
SCOPE_AGG = {}
for sc in SCOPES:
    cs = [c for c in CONTRACTS_RAW if c["store_scope"] == sc]
    SCOPE_AGG[sc] = {
        "scope": sc, "n": len(cs), "amt_cny": sum2(c["total_cny"] for c in cs),
        "high_c": sum(1 for c in cs if c["risk_level"] == "高"),
        "med_c": sum(1 for c in cs if c["risk_level"] == "中"),
        "low_c": sum(1 for c in cs if c["risk_level"] == "低"),
        "hit_n": sum(c["hit_cnt"] for c in cs),
        "exp_cny": sum2(c["exp_total"] for c in cs),
    }

# 审批层级汇总
APP_LEVELS = ["法务总监+分管VP双签复审", "法务总监复审", "法务经理审批", "法务专员复核放行"]
APP_AGG = {
    lv: {
        "level": lv,
        "n": sum(1 for c in CONTRACTS_RAW if c["approval_level"] == lv),
        "amt_cny": sum2(c["total_cny"] for c in CONTRACTS_RAW if c["approval_level"] == lv),
        "exp_cny": sum2(c["exp_total"] for c in CONTRACTS_RAW if c["approval_level"] == lv),
        "cids": [c["cid"] for c in CONTRACTS_RAW if c["approval_level"] == lv],
    }
    for lv in APP_LEVELS
}

# 整改优先级排序（风险等级 高>中>低，同级按累计敞口降序，再按合同编号升序）
PRIORITY_CONTRACTS = sorted(
    CONTRACTS_RAW,
    key=lambda x: (SEVERITY_ORDER[x["risk_level"]], -x["exp_total"], x["cid"]),
)


# ============ 3. 生成 5 份输入附件 ============

def build_attachments():
    # --- 附件01_待审商业合同条款清单.xlsx ---
    wb1 = openpyxl.Workbook()
    ws1a = wb1.active
    ws1a.title = "待审合同主表"
    write_title(ws1a, f"棉朵BloomBaby 2026直营旗舰店及数字化系统待审商业合同条款清单（基准日 {ASOF} · 币种 CNY）", 16)
    put_note(ws1a, 2, "口径说明：1) 所有金额均为含税人民币CNY；2) 租赁合同总金额 = 月固定金额 × (租期月数 - 免租期月数)；3) 全部数值与状态枚举均作为RD-01~RD-12规则判定的唯一权威输入。", 16)
    h1a = [
        "合同编号", "合同名称", "合同类别", "归属门店或范围", "我方签约主体", "对方合作方ID", "对方合作方名称",
        "签署紧急度", "计划最晚签署日", "起始日期", "到期日期", "租期或服务期_月", "免租期_月", "计租或计费月数",
        "月固定金额_CNY", "月基准折算额_CNY", "合同总金额_CNY",
        "租金计算模式", "抽成比例", "提前退租剩余赔付比例", "提前退租固定违约月数", "免租期是否全额追回",
        "涉及消防验收", "消防验收条款档位",
        "增项上浮封顶状态", "母婴环保入约", "质保月数", "质保金比例",
        "涉数据采集", "含敏感孕产婴幼儿数据", "DPA协议签署", "数据泄露连带免责或转嫁", "越权转授权或模型训练", "前端采集去标识化细则",
        "是否自动续约", "续约通知期_天", "自动续约期限_月", "续约涨价幅度",
        "数据权属归我方", "退出数据导出费_CNY", "退出迁移窗口_天",
        "双方违约金是否约定", "我方违约金日比例", "对方违约金日比例",
        "赔偿上限类型", "对方赔付上限比例", "我方是否承担无限连带",
        "单方解约与变更权归属",
        "保证金等效月数", "预付比例", "保证金或预付金额_CNY", "押金退还时限_天",
        "争议管辖地条款", "争议管辖地属性", "商圈排他保护",
    ]
    r1a = []
    for c in CONTRACTS_RAW:
        r1a.append([
            c["cid"], c["cname"], c["cat"], c["store_scope"], c["our_entity"], c["cp_id"], c["cp_name"],
            c["urgency"], c["sign_ddl"], c["start_date"], c["end_date"], c["term_months"], c["free_months"], c["bill_months"],
            c["monthly_base"], c["monthly_equiv"], c["total_cny"],
            c["rent_mode"], c["comm_rate"], c["early_rem_ratio"], c["early_fix_months"], c["free_clawback"],
            c["fire_involved"], c["fire_tier"],
            c["cap_change_status"], c["baby_env_clause"], c["warranty_months"], c["warranty_rate"],
            c["data_involved"], c["sensitive_baby_data"], c["dpa_signed"], c["leak_exempt"], c["unauth_ai_share"], c["deid_detail"],
            c["auto_renew"], c["renew_notice_days"], c["renew_term_months"], c["renew_hike"],
            c["data_owner_us"], c["export_fee"], c["migrate_days"],
            c["penalty_defined"], c["our_penalty_day"], c["cp_penalty_day"],
            c["cap_type"], c["cp_cap_ratio"], c["our_unlimited"],
            c["term_right"],
            c["dep_months"], c["prepay_ratio"], c["dep_prepay_amt"], c["dep_refund_days"],
            c["forum_text"], c["forum_type"], c["excl_protect"],
        ])
    write_table(ws1a, 3, h1a, r1a,
                fmts={15: "#,##0.00", 16: "#,##0.00", 17: "#,##0.00", 19: "0.0%", 20: "0.0%",
                      28: "0.0%", 38: "0.0%", 40: "#,##0.00", 43: "0.0000", 44: "0.0000",
                      46: "0.00", 50: "0.0%", 51: "#,##0.00"},
                widths=[10, 38, 16, 16, 26, 10, 30, 14, 13, 12, 12, 12, 10, 12, 15, 15, 16] + [15] * 38)

    ws1b = wb1.create_sheet("关键条款原文摘录")
    write_title(ws1b, "待审合同重点及争议条款原文摘录（供法务条款逐条复核对照）", 4)
    write_table(ws1b, 3, ["合同编号", "条款位置", "对应规则", "合同条款原文摘录"],
                [list(x) for x in CLAUSE_EXCERPTS], widths=[11, 24, 12, 82])
    wb1.save(os.path.join(ATT, "附件01_待审商业合同条款清单.xlsx"))

    # --- 附件02_合同标准条款比对基准.xlsx ---
    wb2 = openpyxl.Workbook()
    ws2a = wb2.active
    ws2a.title = "公司标准条款基准"
    write_title(ws2a, "棉朵BloomBaby 法务部商业合同标准条款比对基准（国内零售物业/门店工程/SaaS数据）", 6)
    write_table(ws2a, 3,
                ["规则编号", "审查维度", "适用范围", "公司标准条款要求", "法规及内控依据", "标准修订谈判方向"],
                [[r["rid"], r["rname"], r["scope"], r["std_req"], r["law_ref"], r["neg_tpl"]] for r in RULES_DEF],
                widths=[10, 26, 30, 44, 38, 46])

    ws2b = wb2.create_sheet("合同金额与敞口量化口径")
    write_title(ws2b, "商业合同金额折算与潜在风险敞口（CNY）测算口径说明", 4)
    quant_rows = [
        ["基准货币口径", "人民币 CNY", "1.00", "全部10份合同均为中国大陆境内签约履约，纯CNY核算，不涉及外币汇率折算。"],
        ["租赁合同总金额", "月固定租金 × (租期月数 - 免租期月数)", "实付固租", "如CT-D01 = 240,000 × (60-3) = ¥13,680,000.00；CT-D02 = 160,000 × (48-2) = ¥7,360,000.00。"],
        ["月基准折算额", "合同总金额 ÷ 计租或计费月数", "月度基准", "用于测算自动续约锁死成本与SaaS迁移缓冲成本。"],
        ["高风险合同金额占比", "高风险合同总金额 ÷ 全部10份合同总金额", "分母=全批10份", "所有百分比分母均须显式声明，保留1位小数（ROUND_HALF_UP）。"],
        ["单条规则风险敞口", "按附件05 RD-01~RD-12确定性公式计算", "精确到分", "采用ROUND_HALF_UP保留2位小数，用于量化单条款偏离或锁死对现金流的潜在冲击。"],
        ["合同累计风险敞口", "该合同全部命中规则敞口之和", "叠加风险估值", "不做跨条款截断封顶，用以直观比较合同叠加风险密度；与高风险合同金额占比双口径并列展示。"],
    ]
    write_table(ws2b, 3, ["口径项目", "计算表达式", "单位/性质", "口径详细说明"], quant_rows,
                widths=[22, 42, 16, 62])
    wb2.save(os.path.join(ATT, "附件02_合同标准条款比对基准.xlsx"))

    # --- 附件03_合作方资信与门店背景台账.xlsx ---
    wb3 = openpyxl.Workbook()
    ws3a = wb3.active
    ws3a.title = "合作方资信与履约记录"
    write_title(ws3a, f"合作方工商资信、历史涉诉处罚及安全/工程资质台账（基准日 {ASOF}）", 12)
    write_table(ws3a, 3,
                ["合作方ID", "合作方名称", "合作方类型", "所在城市", "注册资本_万元", "信用评级",
                 "涉诉或失信记录数", "行政消防网信处罚数", "等保三级或ISO27001认证", "专业资质等级", "历史合作次数", "资信与履约说明"],
                [list(x) for x in COUNTERPARTIES],
                fmts={5: "#,##0", 7: "0", 8: "0", 11: "0"},
                widths=[10, 32, 18, 10, 14, 10, 16, 16, 20, 26, 12, 54])

    ws3b = wb3.create_sheet("直营旗舰店经营与筹建参数")
    write_title(ws3b, "2026 国内直营旗舰店（SH-S01 / CD-S01）经营与筹建基准参数", 10)
    write_table(ws3b, 3,
                ["门店编号", "门店名称", "所在商圈", "签约法人主体", "面积_平米", "计划开业日",
                 "门店预估月营业额_CNY", "年度计划新增会员数", "装修施工红线_天", "门店战略定位说明"],
                [list(x) for x in STORES],
                fmts={5: "#,##0", 7: "#,##0.00", 8: "#,##0", 9: "0"},
                widths=[10, 22, 22, 26, 11, 13, 20, 18, 15, 50])
    wb3.save(os.path.join(ATT, "附件03_合作方资信与门店背景台账.xlsx"))

    # --- 附件04_历史门店与系统合规风险事件库.xlsx ---
    wb4 = openpyxl.Workbook()
    ws4a = wb4.active
    ws4a.title = "历史风险事件台账"
    write_title(ws4a, "棉朵BloomBaby 2024–2025 国内门店及系统合规历史风险事件库（佐证参考）", 8)
    put_note(ws4a, 2, "口径声明：历史风险事件台账及发案统计仅作为谈判优先级与处置建议的佐证输入，不替代或修改附件05中RD-01~RD-12的确定性判定。", 8)
    write_table(ws4a, 3,
                ["事件编号", "发生日期", "合同类别", "对应规则编号", "风险事件标题", "历史直接损失_CNY", "事件经过与教训", "本次审查映射提示"],
                [list(x) for x in HIST_EVENTS],
                fmts={6: "#,##0.00"},
                widths=[12, 12, 18, 13, 36, 18, 52, 42])

    ws4b = wb4.create_sheet("历史规则发案统计")
    write_title(ws4b, "历史风险事件按规则分布参考", 5)
    hist_sum_rows = []
    for r in RULES_DEF:
        evs = [e for e in HIST_EVENTS if e[3] == r["rid"]]
        cnt = len(evs)
        loss = sum2(e[5] for e in evs)
        avg = round(loss / cnt, 2) if cnt else 0.0
        hist_sum_rows.append([r["rid"], r["rname"], cnt, loss, avg])
    write_table(ws4b, 3, ["规则编号", "规则名称", "历史事件数", "历史累计损失_CNY", "单次平均损失_CNY"],
                hist_sum_rows, fmts={3: "0", 4: "#,##0.00", 5: "#,##0.00"}, widths=[11, 32, 13, 20, 20])
    wb4.save(os.path.join(ATT, "附件04_历史门店与系统合规风险事件库.xlsx"))

    # --- 附件05_风险识别规则与审查标准.xlsx ---
    wb5 = openpyxl.Workbook()
    ws5a = wb5.active
    ws5a.title = "风险识别规则表(RD-01~RD-12)"
    write_title(ws5a, f"商业合同风险识别规则权威标准 RD-01~RD-12（基准日 {ASOF} · 唯一判定准绳）", 9)
    put_note(ws5a, 2, "核心原则：1) 先核验「适用前置条件」，不适用合同统一标记「不适用免检」且敞口记0；2) 同一合同可命中多条规则；3) 全部数值阈值及敞口公式均以此表为唯一标准。", 9)
    write_table(ws5a, 3,
                ["规则编号", "规则名称", "规则域", "适用前置条件与免检边界", "高风险判定阈值", "中风险判定阈值",
                 "低风险判定阈值", "通过标准", "潜在风险敞口公式_CNY"],
                [[r["rid"], r["rname"], r["domain"], r["scope"], r["high_rule"], r["med_rule"],
                  r["low_rule"], r["pass_rule"], r["exp_formula"]] for r in RULES_DEF],
                widths=[10, 26, 14, 34, 38, 36, 30, 34, 52])

    ws5b = wb5.create_sheet("签署结论与审批分级标准")
    write_title(ws5b, "合同风险分级、签署结论三档映射与法务审批层级标准", 4)
    map_rows = [
        ["合同风险等级判定", "高 / 中 / 低 / 无风险", "取该合同命中全部适用规则的最高风险等级（高 > 中 > 低）", "含>=1条高风险即定为高风险合同；不适用免检与通过均不计命中。"],
        ["签署结论：退回修订后复审", "对应【高风险】合同", "高风险命中数 >= 1", "严禁直接用印签署，须由法务与业务按红线条款书面修订对方草案并退回重审。"],
        ["签署结论：有条件签署", "对应【中风险】合同", "高风险命中数 = 0 且 中风险命中数 >= 1", "须就中风险条目签署书面补充备忘录/附表或落实风控补救后方可放行签署。"],
        ["签署结论：可签署", "对应【低风险/无风险】合同", "高风险命中数 = 0 且 中风险命中数 = 0", "按常规用印流程直接放行，低风险提醒项由合同管理员录入到期台账追踪。"],
        ["审批 Tier 1", "法务总监+分管VP双签复审", "退回修订后复审 且 (合同总金额 >= ¥1,000,000 或 高风险命中 >= 3)", "重大金额或多重红线失控合同须跨部门VP协同商务博弈督办。"],
        ["审批 Tier 2", "法务总监复审", "其他 退回修订后复审（金额 < ¥1,000,000 且 高风险命中 1~2 项）", "法务总监终审修订文本确认红线闭环后放行。"],
        ["审批 Tier 3", "法务经理审批", "所有 有条件签署 合同", "法务经理核验书面补充条件落地情况并签批。"],
        ["审批 Tier 4", "法务专员复核放行", "所有 可签署 合同", "法务专员复核用印件与审定稿一致性后放行。"],
        ["汇总统计分母口径", "百分比分母显式声明", "高风险合同金额占比 = 高风险合同金额 ÷ 全部10份合同总金额", "命中占比分母=总命中数；敞口占比分母=全批累计风险敞口合计；所有金额ROUND_HALF_UP至分。"],
    ]
    write_table(ws5b, 3, ["标准项", "档位/映射结果", "确定性触发条件", "执行与口径说明"], map_rows,
                widths=[22, 26, 44, 56])

    ws5c = wb5.create_sheet("交付物验收标准(AC-01~AC-08)")
    write_title(ws5c, "交付物《直营旗舰店与数字化商业合同风险识别报告.xlsx》验收标准", 4)
    ac_rows = [
        ["AC-01", "120单元全量覆盖", "10份合同 × 12条规则 = 120个核验单元逐一判定，准确区分命中（高/中/低）、通过与不适用免检。", "交付物 Sheet3"],
        ["AC-02", "免检与门店参数联动", "准确执行RD-01/02仅租赁、RD-03仅涉消防、RD-04仅工程、RD-05仅涉数据、RD-07仅SaaS的免检边界，并与附件03门店月销/等保认证联动。", "交付物 Sheet3/4"],
        ["AC-03", "风险明细可复核对照", "每条风险命中均逐行展示合同申报值 vs 公司标准要求、规则依据、敞口金额及对应修订建议。", "交付物 Sheet4"],
        ["AC-04", "敞口量化公式零误差", "单条敞口、合同累计敞口、全批总敞口严格按附件05公式测算，精确到分并与Excel SUMIFS/SUM公式勾稽。", "交付物 Sheet2/4/5"],
        ["AC-05", "合同等级与占比分母准确", "合同风险等级=最高命中等级；高/中/低合同金额占比须明确以全部10份合同总金额为分母。", "交付物 Sheet1/2"],
        ["AC-06", "签署结论与审批四级映射", "退回修订后复审/有条件签署/可签署三档与四级审批层级（双签/总监/经理/专员）100%对应无矛盾。", "交付物 Sheet2/6"],
        ["AC-07", "合作方资信与历史事件佐证", "对高风险合作方（如CP-02涉诉、CP-03处罚未决诉讼、CP-06缺等保、CP-07整改）须结合附件03/04给出针对性谈判策略。", "交付物 Sheet4/6"],
        ["AC-08", "多Sheet真实Excel公式联动", "交付物包含6个互相关联的工作表，汇总表与分类表采用SUM/SUMIFS/COUNTIFS/AVERAGE/IF等真实Excel公式。", "交付物全工作簿"],
    ]
    write_table(ws5c, 3, ["验收编码", "验收维度", "达标判据", "核验位置"], ac_rows, widths=[10, 26, 66, 18])
    wb5.save(os.path.join(ATT, "附件05_风险识别规则与审查标准.xlsx"))


build_attachments()


# ============ 4. 生成多 Sheet 公式驱动交付物 ============

def build_deliverable():
    wb = openpyxl.Workbook()
    fcache = {}

    s1 = "汇总指标"
    s2 = "合同风险识别总表"
    s3 = "全量核验矩阵(120单元)"
    s4 = "风险规则命中明细"
    s5 = "风险分级与类别汇总"
    s6 = "签署结论与整改优先清单"

    ws1 = wb.active
    ws1.title = s1
    ws2 = wb.create_sheet(s2)
    ws3 = wb.create_sheet(s3)
    ws4 = wb.create_sheet(s4)
    ws5 = wb.create_sheet(s5)
    ws6 = wb.create_sheet(s6)

    # --- Sheet 4: 风险规则命中明细 (46行数据: 第4..49行, 第50行合计) ---
    write_title(ws4, f"商业合同风险规则命中明细（共 {HIT_TOTAL} 项命中 · 按合同与规则编号排序 · CNY）", 15)
    put_note(ws4, 2, "说明：仅列示判定结果为「高/中/低」的风险命中项；「通过」及「不适用免检」见 Sheet3 全量核验矩阵。潜在风险敞口严格按附件05公式测算。", 15)
    h4 = [
        "风险流水号", "合同编号", "合同名称", "合同类别", "归属门店", "规则编号", "规则名称",
        "风险等级", "潜在风险敞口_CNY", "合同申报值", "公司标准要求", "判定依据说明",
        "历史事件佐证(附件04)", "合作方资信提示(附件03)", "修改与谈判处置建议",
    ]
    s4_start = 4
    s4_end = s4_start + len(HIT_ROWS) - 1
    r4 = []
    for idx, h in enumerate(HIT_ROWS):
        c_info = next(x for x in CONTRACTS_RAW if x["cid"] == h["cid"])
        r4.append([
            h["rk_id"], h["cid"], h["cname"], h["cat"], h["store_scope"], h["rid"], h["rname"],
            h["sev"], h["exp"], h["decl"], h["std"], h["reason"],
            h["hist_ref"], c_info["cp_note_short"], h["neg_advice"],
        ])
    r4.append([
        "合计", "-", f"{HIT_TOTAL}项命中", "-", "-", "-", "-",
        "全命中汇总", (f"=SUM(I{s4_start}:I{s4_end})", TOT_EXP_CNY), "-", "-", "-", "-", "-", "-",
    ])
    write_table(ws4, 3, h4, r4,
                fmts={9: "#,##0.00"},
                widths=[11, 10, 34, 15, 14, 10, 24, 10, 17, 34, 28, 30, 32, 26, 40],
                bold_last=True, formula_cache=fcache, sheet_name=s4, severity_cols={8})

    # --- Sheet 3: 全量核验矩阵(120单元) (第4..13行合同, 第14..17行按规则统计) ---
    write_title(ws3, "10份商业合同 × 12条风险规则全量核验矩阵（120单元 = 命中+通过+不适用免检）", 18)
    put_note(ws3, 2, "说明：每格反映对应合同在对应规则下的唯一确定性判定状态（高 / 中 / 低 / 通过 / 不适用免检），右侧统计列与底部统计行均由 COUNTIF 公式实时计算。", 18)
    rids = [r["rid"] for r in RULES_DEF]
    h3 = ["合同编号", "合同类别"] + rids + ["命中合计", "高风险数", "通过数", "不适用免检数"]
    r3 = []
    for idx, c in enumerate(CONTRACTS_RAW):
        rr = 4 + idx
        cells = [MATRIX_RES[(c["cid"], rid)]["sev"] for rid in rids]
        row_arr = [c["cid"], c["cat"]] + cells + [
            (f'=COUNTIF(C{rr}:N{rr},"高")+COUNTIF(C{rr}:N{rr},"中")+COUNTIF(C{rr}:N{rr},"低")', c["hit_cnt"]),
            (f'=COUNTIF(C{rr}:N{rr},"高")', c["high_cnt"]),
            (f'=COUNTIF(C{rr}:N{rr},"通过")', c["pass_cnt"]),
            (f'=COUNTIF(C{rr}:N{rr},"不适用免检")', c["exempt_cnt"]),
        ]
        r3.append(row_arr)
    # 底部统计行
    stat_labels = [
        ("高风险命中数", "高", [RULE_AGG[rid]["high_n"] for rid in rids], HIT_HIGH),
        ("中风险命中数", "中", [RULE_AGG[rid]["med_n"] for rid in rids], HIT_MED),
        ("低风险命中数", "低", [RULE_AGG[rid]["low_n"] for rid in rids], HIT_LOW),
        ("通过数", "通过", [RULE_AGG[rid]["pass_n"] for rid in rids], PASS_TOTAL),
        ("不适用免检数", "不适用免检", [RULE_AGG[rid]["exempt_n"] for rid in rids], EXEMPT_TOTAL),
    ]
    for lbl, kw, rule_vals, tot_v in stat_labels:
        row_s = [lbl, "全部10份合同"]
        for c_off, val in enumerate(rule_vals):
            col_l = get_column_letter(3 + c_off)
            row_s.append((f'=COUNTIF({col_l}4:{col_l}13,"{kw}")', val))
        row_s += [tot_v if kw in ("高", "中", "低") else "-", "-", "-", "-"]
        r3.append(row_s)
    write_table(ws3, 3, h3, r3,
                widths=[14, 16] + [12] * 12 + [10, 10, 10, 12],
                formula_cache=fcache, sheet_name=s3, severity_cols=set(range(3, 15)))

    # --- Sheet 2: 合同风险识别总表 (第4..13行合同, 第14行合计/均值) ---
    write_title(ws2, f"棉朵BloomBaby 10份待审商业合同风险识别总表（基准日 {ASOF} · 币种 CNY）", 19)
    put_note(ws2, 2, "公式口径：高/中/低命中数与累计敞口均通过 COUNTIFS/SUMIFS 从 Sheet4《风险规则命中明细》实时聚合，合同等级与签署结论通过 IF 公式映射。", 19)
    h2 = [
        "合同编号", "合同名称", "合同类别", "归属门店", "合作方名称", "合作方资信",
        "合同总金额_CNY", "月基准折算额_CNY", "适用规则数", "不适用免检数",
        "高风险命中数", "中风险命中数", "低风险命中数", "命中风险总数",
        "累计风险敞口_CNY", "敞口占合同额比", "合同风险等级", "签署结论分级", "法务审批层级",
    ]
    r2 = []
    for idx, c in enumerate(CONTRACTS_RAW):
        rr = 4 + idx
        r2.append([
            c["cid"], c["cname"], c["cat"], c["store_scope"], c["cp_name"], c["cp_credit"],
            c["total_cny"], c["monthly_equiv"],
            (f"=12-J{rr}", c["app_cnt"]),
            (f"='{s3}'!R{rr}", c["exempt_cnt"]),
            (f"=COUNTIFS('{s4}'!$B$4:$B${s4_end},A{rr},'{s4}'!$H$4:$H${s4_end},\"高\")", c["high_cnt"]),
            (f"=COUNTIFS('{s4}'!$B$4:$B${s4_end},A{rr},'{s4}'!$H$4:$H${s4_end},\"中\")", c["med_cnt"]),
            (f"=COUNTIFS('{s4}'!$B$4:$B${s4_end},A{rr},'{s4}'!$H$4:$H${s4_end},\"低\")", c["low_cnt"]),
            (f"=SUM(K{rr}:M{rr})", c["hit_cnt"]),
            (f"=SUMIFS('{s4}'!$I$4:$I${s4_end},'{s4}'!$B$4:$B${s4_end},A{rr})", c["exp_total"]),
            (f"=O{rr}/G{rr}", round(c["exp_total"] / c["total_cny"], 4)),
            (f'=IF(K{rr}>0,"高",IF(L{rr}>0,"中","低"))', c["risk_level"]),
            (f'=IF(Q{rr}="高","退回修订后复审",IF(Q{rr}="中","有条件签署","可签署"))', c["sign_decision"]),
            (f'=IF(R{rr}="退回修订后复审",IF(OR(G{rr}>=1000000,K{rr}>=3),"法务总监+分管VP双签复审","法务总监复审"),IF(R{rr}="有条件签署","法务经理审批","法务专员复核放行"))', c["approval_level"]),
        ])
    r2.append([
        "合计/均值", "全部10份商业合同", "3大类", "双旗舰店", "8家合作方", "-",
        ("=SUM(G4:G13)", TOT_AMT_CNY), ("=AVERAGE(H4:H13)", round(sum2(c["monthly_equiv"] for c in CONTRACTS_RAW) / 10, 2)),
        ("=SUM(I4:I13)", 120 - EXEMPT_TOTAL), ("=SUM(J4:J13)", EXEMPT_TOTAL),
        ("=SUM(K4:K13)", HIT_HIGH), ("=SUM(L4:L13)", HIT_MED), ("=SUM(M4:M13)", HIT_LOW), ("=SUM(N4:N13)", HIT_TOTAL),
        ("=SUM(O4:O13)", TOT_EXP_CNY), ("=O14/G14", round(TOT_EXP_CNY / TOT_AMT_CNY, 4)),
        "高6 / 中3 / 低1", "退回6 / 有条件3 / 可签1", "双签5/总监1/经理3/专员1",
    ])
    write_table(ws2, 3, h2, r2,
                fmts={7: "#,##0.00", 8: "#,##0.00", 15: "#,##0.00", 16: "0.0%"},
                widths=[10, 36, 16, 15, 28, 11, 17, 16, 11, 12, 11, 11, 11, 11, 17, 14, 13, 18, 24],
                bold_last=True, formula_cache=fcache, sheet_name=s2, severity_cols={17, 18})

    # --- Sheet 5: 风险分级与类别汇总 (4张联动表) ---
    write_title(ws5, "多维度风险分级汇总：等级分布、规则RD-01~RD-12分布、合同类别与门店分布", 11)
    # 表A：按风险等级汇总 (rows 5..8)
    ws5.cell(row=3, column=1, value=f"一、按风险命中等级汇总（分母：命中总数={HIT_TOTAL}项；总敞口=¥{TOT_EXP_CNY:,.2f}）").font = SECT_FONT
    r5a = []
    for lv, h_cnt, e_val in [("高", HIT_HIGH, EXP_HIGH), ("中", HIT_MED, EXP_MED), ("低", HIT_LOW, EXP_LOW)]:
        rr = 5 + len(r5a)
        r5a.append([
            lv,
            (f'=COUNTIF(\'{s4}\'!$H$4:$H${s4_end},A{rr})', h_cnt),
            (f"=B{rr}/$B$8", round(h_cnt / HIT_TOTAL, 4)),
            (f'=SUMIF(\'{s4}\'!$H$4:$H${s4_end},A{rr},\'{s4}\'!$I$4:$I${s4_end})', e_val),
            (f"=D{rr}/$D$8", round(e_val / TOT_EXP_CNY, 4)),
            "对应等级合同数：" + str({"高": len(HIGH_CONTRACTS), "中": len(MED_CONTRACTS), "低": len(LOW_CONTRACTS)}[lv]) + "份",
        ])
    r5a.append(["合计", ("=SUM(B5:B7)", HIT_TOTAL), ("=SUM(C5:C7)", 1.0), ("=SUM(D5:D7)", TOT_EXP_CNY), ("=SUM(E5:E7)", 1.0), "10份合同全口径"])
    r_next = write_table(ws5, 4, ["风险等级", "命中项数", "占命中总数比", "对应风险敞口_CNY", "占总敞口比", "合同层面分布备注"],
                         r5a, fmts={3: "0.0%", 4: "#,##0.00", 5: "0.0%"}, bold_last=True,
                         formula_cache=fcache, sheet_name=s5, severity_cols={1})

    # 表B：按合同风险等级汇总合同金额占比 (rows 11..14)
    r_b_hdr = r_next + 2
    ws5.cell(row=r_b_hdr - 1, column=1, value="二、按合同风险等级与签署结论汇总（分母：全部10份合同总金额）").font = SECT_FONT
    r5b = []
    for lv, sign_lbl, c_cnt, c_amt, c_exp in [
        ("高", "退回修订后复审", len(HIGH_CONTRACTS), HIGH_AMT_CNY, sum2(c["exp_total"] for c in HIGH_CONTRACTS)),
        ("中", "有条件签署", len(MED_CONTRACTS), MED_AMT_CNY, sum2(c["exp_total"] for c in MED_CONTRACTS)),
        ("低", "可签署", len(LOW_CONTRACTS), LOW_AMT_CNY, sum2(c["exp_total"] for c in LOW_CONTRACTS)),
    ]:
        rr = r_b_hdr + 1 + len(r5b)
        tot_row_b = r_b_hdr + 4
        r5b.append([
            lv, sign_lbl,
            (f"=COUNTIF('{s2}'!$Q$4:$Q$13,A{rr})", c_cnt),
            (f"=C{rr}/$C${tot_row_b}", round(c_cnt / TOT_CONTRACTS, 4)),
            (f"=SUMIF('{s2}'!$Q$4:$Q$13,A{rr},'{s2}'!$G$4:$G$13)", c_amt),
            (f"=E{rr}/$E${tot_row_b}", round(c_amt / TOT_AMT_CNY, 4)),
            (f"=SUMIF('{s2}'!$Q$4:$Q$13,A{rr},'{s2}'!$O$4:$O$13)", c_exp),
        ])
    tot_row_b = r_b_hdr + 4
    r5b.append([
        "合计", "全批3档",
        (f"=SUM(C{r_b_hdr+1}:C{r_b_hdr+3})", TOT_CONTRACTS), ("=SUM(D12:D14)", 1.0),
        (f"=SUM(E{r_b_hdr+1}:E{r_b_hdr+3})", TOT_AMT_CNY), ("=SUM(F12:F14)", 1.0),
        (f"=SUM(G{r_b_hdr+1}:G{r_b_hdr+3})", TOT_EXP_CNY),
    ])
    # fix dynamic row refs for D/F sum
    r5b[-1][3] = (f"=SUM(D{r_b_hdr+1}:D{r_b_hdr+3})", 1.0)
    r5b[-1][5] = (f"=SUM(F{r_b_hdr+1}:F{r_b_hdr+3})", 1.0)
    r_next = write_table(ws5, r_b_hdr,
                         ["合同风险等级", "签署结论分级", "合同份数", "占总份数比", "合同总金额_CNY", "占全批合同金额比(分母=全部10份)", "累计风险敞口_CNY"],
                         r5b, fmts={4: "0.0%", 5: "#,##0.00", 6: "0.0%", 7: "#,##0.00"}, bold_last=True,
                         formula_cache=fcache, sheet_name=s5, severity_cols={1, 2})

    # 表C：按规则 RD-01~RD-12 汇总
    r_c_hdr = r_next + 2
    ws5.cell(row=r_c_hdr - 1, column=1, value="三、按风险规则 RD-01~RD-12 命中与敞口分布").font = SECT_FONT
    r5c = []
    for idx, r in enumerate(RULES_DEF):
        rid = r["rid"]
        ra = RULE_AGG[rid]
        rr = r_c_hdr + 1 + idx
        col_m = get_column_letter(3 + idx)
        r5c.append([
            rid, r["rname"], r["domain"],
            (f"=10-F{rr}", ra["app_n"]),
            (f"=COUNTIF('{s3}'!{col_m}4:{col_m}13,\"通过\")", ra["pass_n"]),
            (f"=COUNTIF('{s3}'!{col_m}4:{col_m}13,\"不适用免检\")", ra["exempt_n"]),
            (f"=COUNTIFS('{s4}'!$F$4:$F${s4_end},A{rr},'{s4}'!$H$4:$H${s4_end},\"高\")", ra["high_n"]),
            (f"=COUNTIFS('{s4}'!$F$4:$F${s4_end},A{rr},'{s4}'!$H$4:$H${s4_end},\"中\")", ra["med_n"]),
            (f"=COUNTIFS('{s4}'!$F$4:$F${s4_end},A{rr},'{s4}'!$H$4:$H${s4_end},\"低\")", ra["low_n"]),
            (f"=SUM(G{rr}:I{rr})", ra["hit_n"]),
            (f"=SUMIF('{s4}'!$F$4:$F${s4_end},A{rr},'{s4}'!$I$4:$I${s4_end})", ra["exp_cny"]),
        ])
    c_start, c_end = r_c_hdr + 1, r_c_hdr + 12
    r5c.append([
        "合计", "RD-01~RD-12全量", "全规则",
        (f"=SUM(D{c_start}:D{c_end})", 120 - EXEMPT_TOTAL),
        (f"=SUM(E{c_start}:E{c_end})", PASS_TOTAL),
        (f"=SUM(F{c_start}:F{c_end})", EXEMPT_TOTAL),
        (f"=SUM(G{c_start}:G{c_end})", HIT_HIGH),
        (f"=SUM(H{c_start}:H{c_end})", HIT_MED),
        (f"=SUM(I{c_start}:I{c_end})", HIT_LOW),
        (f"=SUM(J{c_start}:J{c_end})", HIT_TOTAL),
        (f"=SUM(K{c_start}:K{c_end})", TOT_EXP_CNY),
    ])
    r_next = write_table(ws5, r_c_hdr,
                         ["规则编号", "规则名称", "规则域", "适用合同数", "通过数", "免检数", "高命中", "中命中", "低命中", "命中合计", "累计风险敞口_CNY"],
                         r5c, fmts={11: "#,##0.00"}, bold_last=True, formula_cache=fcache, sheet_name=s5)

    # 表D：按合同类别与归属门店汇总
    r_d_hdr = r_next + 2
    ws5.cell(row=r_d_hdr - 1, column=1, value="四、按合同类别汇总（租赁 vs 装修工程 vs SaaS/ERP数据服务）").font = SECT_FONT
    r5d = []
    for idx, cat in enumerate(CATS):
        ca = CAT_AGG[cat]
        rr = r_d_hdr + 1 + idx
        r5d.append([
            cat,
            (f"=COUNTIF('{s2}'!$C$4:$C$13,A{rr})", ca["n"]),
            (f"=SUMIF('{s2}'!$C$4:$C$13,A{rr},'{s2}'!$G$4:$G$13)", ca["amt_cny"]),
            (f"=COUNTIFS('{s2}'!$C$4:$C$13,A{rr},'{s2}'!$Q$4:$Q$13,\"高\")", ca["high_c"]),
            (f"=COUNTIFS('{s2}'!$C$4:$C$13,A{rr},'{s2}'!$Q$4:$Q$13,\"中\")", ca["med_c"]),
            (f"=COUNTIFS('{s2}'!$C$4:$C$13,A{rr},'{s2}'!$Q$4:$Q$13,\"低\")", ca["low_c"]),
            (f"=SUMIF('{s2}'!$C$4:$C$13,A{rr},'{s2}'!$N$4:$N$13)", ca["hit_n"]),
            (f"=SUMIF('{s2}'!$C$4:$C$13,A{rr},'{s2}'!$O$4:$O$13)", ca["exp_cny"]),
        ])
    d_start, d_end = r_d_hdr + 1, r_d_hdr + 3
    r5d.append([
        "合计", (f"=SUM(B{d_start}:B{d_end})", TOT_CONTRACTS), (f"=SUM(C{d_start}:C{d_end})", TOT_AMT_CNY),
        (f"=SUM(D{d_start}:D{d_end})", len(HIGH_CONTRACTS)), (f"=SUM(E{d_start}:E{d_end})", len(MED_CONTRACTS)),
        (f"=SUM(F{d_start}:F{d_end})", len(LOW_CONTRACTS)), (f"=SUM(G{d_start}:G{d_end})", HIT_TOTAL),
        (f"=SUM(H{d_start}:H{d_end})", TOT_EXP_CNY),
    ])
    write_table(ws5, r_d_hdr,
                ["合同类别", "合同份数", "合同总金额_CNY", "高风险合同", "中风险合同", "低风险合同", "命中风险项数", "累计风险敞口_CNY"],
                r5d, fmts={3: "#,##0.00", 8: "#,##0.00"},
                widths=[20, 14, 18, 12, 12, 12, 14, 18, 12, 12, 18],
                bold_last=True, formula_cache=fcache, sheet_name=s5)

    # --- Sheet 6: 签署结论与整改优先清单 ---
    write_title(ws6, f"签署结论分级、四级法务审批与整改谈判优先级清单（基准日 {ASOF}）", 12)
    put_note(ws6, 2, "排序口径：按合同风险等级（高>中>低）→ 累计风险敞口（CNY降序）→ 合同编号排序；同时列示距离最晚签署日剩余天数及核心必改红线条款。", 12)
    h6 = [
        "优先级序号", "合同编号", "合同名称", "合同类别", "风险等级", "签署结论分级", "法务审批层级",
        "合同总金额_CNY", "累计风险敞口_CNY", "最晚签署日", "距基准日余天", "关键风险定位与核心谈判修订要求",
    ]
    r6 = []
    for p_idx, c in enumerate(PRIORITY_CONTRACTS, 1):
        cid = c["cid"]
        top_hits = [h for h in HIT_ROWS if h["cid"] == cid]
        top_hits_sorted = sorted(top_hits, key=lambda x: (SEVERITY_ORDER[x["sev"]], -x["exp"], x["rid"]))
        key_summary = "；".join(f"[{h['rid']}{h['sev']} ¥{h['exp']:,.0f}]{h['neg_advice']}" for h in top_hits_sorted[:3])
        if c["cp_id"] in ("CP-02", "CP-03", "CP-06", "CP-07"):
            key_summary += f"｜【资信提示】{CP_MAP[c['cp_id']]['notes'][:48]}"
        r6.append([
            f"PR-{p_idx:02d}", cid, c["cname"], c["cat"], c["risk_level"], c["sign_decision"], c["approval_level"],
            c["total_cny"], c["exp_total"], c["sign_ddl"], c["days_to_ddl"], key_summary,
        ])
    write_table(ws6, 3, h6, r6,
                fmts={8: "#,##0.00", 9: "#,##0.00", 11: "0"},
                widths=[10, 10, 34, 16, 10, 17, 23, 16, 17, 12, 12, 62],
                severity_cols={5, 6})

    # --- Sheet 1: 汇总指标 (Executive KPI Dashboard, 全部公式引用各表) ---
    write_title(ws1, f"棉朵BloomBaby 2026直营旗舰店及数字化商业合同风险识别汇总（基准日 {ASOF} · CNY）", 4)
    put_note(ws1, 2, "全部指标均通过Excel公式实时联动 Sheet2《合同风险识别总表》、Sheet3《全量核验矩阵》、Sheet4《风险规则命中明细》与 Sheet5《风险分级与类别汇总》。", 4)
    kpis = [
        ["待审商业合同总份数", ("=COUNTA('合同风险识别总表'!A4:A13)", TOT_CONTRACTS), "份", "租赁4份 + 门店装修工程3份 + SaaS/ERP数据服务3份"],
        ["待审合同申报总金额（CNY）", ("='合同风险识别总表'!G14", TOT_AMT_CNY), "元人民币", f"纯CNY口径；其中高风险合同金额占{HIGH_AMT_PCT:.1f}%"],
        ["核验矩阵总单元数（10×12）", ("='合同风险识别总表'!I14+'合同风险识别总表'!J14", 120), "个单元", f"适用核验单元{120-EXEMPT_TOTAL}个 + 不适用免检{EXEMPT_TOTAL}个（严格按前置规则豁免）"],
        ["命中风险规则总项数", ("='合同风险识别总表'!N14", HIT_TOTAL), "项", f"高风险{HIT_HIGH}项 / 中风险{HIT_MED}项 / 低风险{HIT_LOW}项（另有通过{PASS_TOTAL}项）"],
        ["高风险命中项数（红线必改）", ("='合同风险识别总表'!K14", HIT_HIGH), "项", f"对应高风险敞口¥{EXP_HIGH:,.2f}，占全批总敞口{round(EXP_HIGH/TOT_EXP_CNY*100,1):.1f}%"],
        ["中风险命中项数（协商补充）", ("='合同风险识别总表'!L14", HIT_MED), "项", f"对应中风险敞口¥{EXP_MED:,.2f}，占全批总敞口{round(EXP_MED/TOT_EXP_CNY*100,1):.1f}%"],
        ["低风险命中项数（台账提醒）", ("='合同风险识别总表'!M14", HIT_LOW), "项", "均为标准30天/12月/0涨价合规自动续约提醒（敞口¥0.00）"],
        ["高风险合同份数（退回修订后复审）", ("=COUNTIF('合同风险识别总表'!Q4:Q13,\"高\")", len(HIGH_CONTRACTS)), "份", "、".join(c["cid"] for c in HIGH_CONTRACTS)],
        ["高风险合同金额（CNY）", ("=SUMIF('合同风险识别总表'!Q4:Q13,\"高\",'合同风险识别总表'!G4:G13)", HIGH_AMT_CNY), "元人民币", f"占全批合同总金额比例={HIGH_AMT_PCT:.1f}%（分母=全部10份合同总金额¥{TOT_AMT_CNY:,.2f}）"],
        ["高风险合同金额占比", ("=B12/B5", round(HIGH_AMT_CNY / TOT_AMT_CNY, 4)), "百分比", "分母=全部10份合同总金额（含大型旗舰店长租约拉动占比）"],
        ["中风险合同份数（有条件签署）", ("=COUNTIF('合同风险识别总表'!Q4:Q13,\"中\")", len(MED_CONTRACTS)), "份", f"{'、'.join(c['cid'] for c in MED_CONTRACTS)}；合同金额¥{MED_AMT_CNY:,.2f}（占比{MED_AMT_PCT:.1f}%）"],
        ["低风险合同份数（可签署）", ("=COUNTIF('合同风险识别总表'!Q4:Q13,\"低\")", len(LOW_CONTRACTS)), "份", f"仅{'、'.join(c['cid'] for c in LOW_CONTRACTS)}（双店消防检测与空气治理）；金额¥{LOW_AMT_CNY:,.2f}（占比{LOW_AMT_PCT:.1f}%）"],
        ["全批合同累计潜在风险敞口（CNY）", ("='合同风险识别总表'!O14", TOT_EXP_CNY), "元人民币", f"按附件05公式逐条累加估值（Top3：{PRIORITY_CONTRACTS[0]['cid']} ¥{PRIORITY_CONTRACTS[0]['exp_total']:,.2f}、{PRIORITY_CONTRACTS[1]['cid']} ¥{PRIORITY_CONTRACTS[1]['exp_total']:,.2f}、{PRIORITY_CONTRACTS[2]['cid']} ¥{PRIORITY_CONTRACTS[2]['exp_total']:,.2f}）"],
        ["需VP+总监双签复审合同数", ("=COUNTIF('合同风险识别总表'!S4:S13,\"法务总监+分管VP双签复审\")", APP_AGG["法务总监+分管VP双签复审"]["n"]), "份", f"{'、'.join(APP_AGG['法务总监+分管VP双签复审']['cids'])}（另有{'、'.join(APP_AGG['法务总监复审']['cids'])}走法务总监复审）"],
    ]
    write_table(ws1, 3, ["核心指标", "实时计算值", "单位", "业务口径与关键发现说明"],
                kpis, widths=[34, 22, 16, 68], formula_cache=fcache, sheet_name=s1)
    # 精细设定 Sheet1 每行格式
    for r_i, row_d in enumerate(kpis, 4):
        cell = ws1.cell(row=r_i, column=2)
        u = row_d[2]
        if u == "元人民币":
            cell.number_format = "#,##0.00"
        elif u == "百分比":
            cell.number_format = "0.0%"
        else:
            cell.number_format = "#,##0"

    del_path = os.path.join(DEL, "直营旗舰店与数字化商业合同风险识别报告.xlsx")
    save_workbook_with_cache(wb, del_path, fcache)
    return del_path


del_path = build_deliverable()


# ============ 5. 落盘复算验证 ============

def verify_from_disk():
    for fn in sorted(os.listdir(ATT)):
        sz = os.path.getsize(os.path.join(ATT, fn))
        assert sz >= 3000, f"Attachment {fn} too small: {sz}B"
    dsz = os.path.getsize(del_path)
    assert dsz >= 3000, f"Deliverable too small: {dsz}B"

    wb_f = openpyxl.load_workbook(del_path, data_only=False)
    wb_v = openpyxl.load_workbook(del_path, data_only=True)
    assert len(wb_f.sheetnames) == 6
    fcnt = 0
    for sn in wb_f.sheetnames:
        ws_f, ws_v = wb_f[sn], wb_v[sn]
        for r_i, (rf, rv) in enumerate(zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)), 1):
            for c_i, (vf, vv) in enumerate(zip(rf, rv), 1):
                if isinstance(vf, str) and vf.startswith("="):
                    fcnt += 1
                    assert vv is not None, f"Missing cached value at {sn}!{get_column_letter(c_i)}{r_i}: {vf}"
    assert fcnt >= 150, f"Expected >= 150 Excel formulas, got {fcnt}"

    # 回读附件01并验证合同总金额及交付物总表一致
    w1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_待审商业合同条款清单.xlsx"), data_only=True)
    att1_rows = list(w1["待审合同主表"].iter_rows(min_row=4, max_row=13, values_only=True))
    assert len(att1_rows) == 10
    assert sum2(r[16] for r in att1_rows) == TOT_AMT_CNY

    ws2_v = wb_v["合同风险识别总表"]
    tot_r = list(ws2_v.iter_rows(min_row=14, max_row=14, values_only=True))[0]
    assert abs(tot_r[6] - TOT_AMT_CNY) < 0.01
    assert tot_r[13] == HIT_TOTAL
    assert abs(tot_r[14] - TOT_EXP_CNY) < 0.01

    ws4_v = wb_v["风险规则命中明细"]
    hit_disk = list(ws4_v.iter_rows(min_row=4, max_row=4 + HIT_TOTAL - 1, values_only=True))
    assert len(hit_disk) == HIT_TOTAL
    assert sum2(r[8] for r in hit_disk) == TOT_EXP_CNY

    ws1_v = wb_v["汇总指标"]
    assert ws1_v["B4"].value == 10
    assert abs(ws1_v["B5"].value - TOT_AMT_CNY) < 0.01
    assert ws1_v["B7"].value == HIT_TOTAL
    assert abs(ws1_v["B16"].value - TOT_EXP_CNY) < 0.01
    return fcnt


formula_cnt = verify_from_disk()


# ============ 6. 写入 stats.json ============

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "entity": "棉朵（上海）母婴科技有限公司 / 棉朵科技有限公司",
        "asof": ASOF,
        "currency": "CNY",
        "stores": ["SH-S01（上海静安直营旗舰店）", "CD-S01（成都春熙直营旗舰店）"],
        "contracts_total": TOT_CONTRACTS,
        "rules_total": len(RULES_DEF),
        "matrix_units_total": 120,
        "applicable_units": 120 - EXEMPT_TOTAL,
        "exempt_units": EXEMPT_TOTAL,
        "pass_units": PASS_TOTAL,
        "hit_total": HIT_TOTAL,
        "hit_high": HIT_HIGH,
        "hit_med": HIT_MED,
        "hit_low": HIT_LOW,
        "total_contract_amt_cny": TOT_AMT_CNY,
        "total_risk_exposure_cny": TOT_EXP_CNY,
        "formula_count_in_deliverable": formula_cnt,
    },
    "contract_tiers": {
        "high_count": len(HIGH_CONTRACTS),
        "high_cids": [c["cid"] for c in HIGH_CONTRACTS],
        "high_amt_cny": HIGH_AMT_CNY,
        "high_amt_pct": HIGH_AMT_PCT,
        "high_exp_cny": sum2(c["exp_total"] for c in HIGH_CONTRACTS),
        "med_count": len(MED_CONTRACTS),
        "med_cids": [c["cid"] for c in MED_CONTRACTS],
        "med_amt_cny": MED_AMT_CNY,
        "med_amt_pct": MED_AMT_PCT,
        "med_exp_cny": sum2(c["exp_total"] for c in MED_CONTRACTS),
        "low_count": len(LOW_CONTRACTS),
        "low_cids": [c["cid"] for c in LOW_CONTRACTS],
        "low_amt_cny": LOW_AMT_CNY,
        "low_amt_pct": LOW_AMT_PCT,
        "low_exp_cny": sum2(c["exp_total"] for c in LOW_CONTRACTS),
    },
    "hit_severity_breakdown": {
        "high": {"count": HIT_HIGH, "pct": round(HIT_HIGH / HIT_TOTAL * 100, 1), "exp_cny": EXP_HIGH, "exp_pct": round(EXP_HIGH / TOT_EXP_CNY * 100, 1)},
        "med": {"count": HIT_MED, "pct": round(HIT_MED / HIT_TOTAL * 100, 1), "exp_cny": EXP_MED, "exp_pct": round(EXP_MED / TOT_EXP_CNY * 100, 1)},
        "low": {"count": HIT_LOW, "pct": round(HIT_LOW / HIT_TOTAL * 100, 1), "exp_cny": EXP_LOW, "exp_pct": round(EXP_LOW / TOT_EXP_CNY * 100, 1)},
    },
    "approval_breakdown": APP_AGG,
    "category_breakdown": CAT_AGG,
    "scope_breakdown": SCOPE_AGG,
    "rule_breakdown": RULE_AGG,
    "contracts": [
        {
            "cid": c["cid"], "cname": c["cname"], "cat": c["cat"], "store_scope": c["store_scope"],
            "cp_id": c["cp_id"], "cp_name": c["cp_name"], "cp_credit": c["cp_credit"],
            "total_cny": c["total_cny"], "monthly_equiv": c["monthly_equiv"],
            "app_cnt": c["app_cnt"], "exempt_cnt": c["exempt_cnt"], "pass_cnt": c["pass_cnt"],
            "high_cnt": c["high_cnt"], "med_cnt": c["med_cnt"], "low_cnt": c["low_cnt"], "hit_cnt": c["hit_cnt"],
            "exp_total": c["exp_total"], "exp_ratio": c["exp_ratio"],
            "risk_level": c["risk_level"], "sign_decision": c["sign_decision"], "approval_level": c["approval_level"],
            "sign_ddl": c["sign_ddl"], "days_to_ddl": c["days_to_ddl"],
            "hits": [
                {"rk_id": h["rk_id"], "rid": h["rid"], "rname": h["rname"], "sev": h["sev"], "exp": h["exp"], "decl": h["decl"]}
                for h in HIT_ROWS if h["cid"] == c["cid"]
            ],
        }
        for c in CONTRACTS_RAW
    ],
    "priority_order": [
        {"rank": i + 1, "cid": c["cid"], "risk_level": c["risk_level"], "exp_total": c["exp_total"], "sign_decision": c["sign_decision"], "approval_level": c["approval_level"]}
        for i, c in enumerate(PRIORITY_CONTRACTS)
    ],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:")
for fn in sorted(os.listdir(ATT)):
    print(f"  {fn}: {os.path.getsize(os.path.join(ATT, fn))}B")
print("Generated deliverables:")
for fn in sorted(os.listdir(DEL)):
    print(f"  {fn}: {os.path.getsize(os.path.join(DEL, fn))}B")
print(f"Formulas in deliverable: {formula_cnt}")
print(f"Total contracts={TOT_CONTRACTS}, total_cny=¥{TOT_AMT_CNY:,.2f}, high_amt=¥{HIGH_AMT_CNY:,.2f} ({HIGH_AMT_PCT}%)")
print(f"Matrix: 120 = {HIT_TOTAL} hits ({HIT_HIGH}H/{HIT_MED}M/{HIT_LOW}L) + {PASS_TOTAL} pass + {EXEMPT_TOTAL} exempt")
print(f"Total exposure=¥{TOT_EXP_CNY:,.2f}")
