#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491400494902 采购谈判与合同工作流 > 核验采购合同条款（P1，meta_hit=true）
场景：2026 国内有机棉睡袋与敏肌洗护 OEM/ODM 8 家代工厂年度框架采购合同条款核验
      （CNY 人民币含 13% 增值税专票到仓口径；聚焦 GB 31701 A 类婴幼儿纺织 / 儿童化妆品小金盾备案、
       效期退换、账期与延迟交付违约金偏离分级与整改清单，与 T4 跨境 FOB/DDP 国际合同形成实质区隔）。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037491400494902"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-06"
ANNUAL_RATE = Decimal("0.048")  # 年化供应链资金成本 4.80%
VAT_STD = Decimal("0.13")
STD_CREDIT_DAYS = 60

THIN_SIDE = Side(style="thin", color="BFBFBF")
THIN_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="F2F4F8")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
HDR_FONT = Font(bold=True, size=10)
NOTE_FONT = Font(italic=True, size=9, color="595959")


def d2(val):
    return Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(val):
    return float(d2(val))


def sum2(vals):
    return float(sum((Decimal(str(x)) for x in vals), Decimal("0.00")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def put_note(ws, row, text, ncol=8):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_sheet_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                      formula_cache=None, sheet_name=None):
    ncol = len(headers)
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = THIN_BORDER
    ws.row_dimensions[start_row].height = 28

    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and (r_off == len(rows))
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
                formula_str, cached_val = val
                cell = ws.cell(row=r, column=c_idx, value=formula_str)
                if formula_cache is not None and sheet_name is not None:
                    coord = f"{get_column_letter(c_idx)}{r}"
                    formula_cache[(sheet_name, coord)] = cached_val
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
            cell.border = THIN_BORDER
            if is_last:
                cell.font = HDR_FONT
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
    return start_row + len(rows)


def save_workbook_with_cache(wb, path, formula_cache):
    """保存工作簿并写入公式缓存<v>节点，确保 openpyxl data_only=True/False 双通"""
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
        xml_path = sheet_to_xml[sname]
        by_xml[xml_path][coord] = cval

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


# ============ 1. 18 条棉朵国内 OEM/ODM 标准合同模板库（附件03 源数据） ============
# (st_id, cl_id, 维度, 条款名称, 适用范围, 标准基准条款文本, 量化基准要求, 偏离判定与风险映射口径)
STD_CLAUSES = [
    ("ST-01", "CL-01", "商务财税", "计价币种与税票合规口径", "全品类通用",
     "本框架协议全部单价及年度采购总金额均以人民币（CNY）计价，并明确为含13%增值税专用发票之含税价格。卖方不得以不含税价、3%普通发票或变相税费附加取代。",
     "CNY含13%增值税专票（税负还原损失=0）",
     "含13%专票=一致；承诺滞开扣款加倍/先票后款加严=加严-低；不含税或3%普票=弱化（年税负差>=5万元高风险，<5万元中风险）；总价写含税而细则写开普票=冲突-高"),
    ("ST-02", "CL-02", "商务财税", "月度对账与发票开具节点", "全品类通用",
     "每月5日前双方核对上月已验收合格入库数量并签署对账单；卖方须在确认后10个工作日内开具足额合规13%增值税专票，坚持「先票后款」原则，未收合规发票前买方付款顺延不计违约。",
     "每月5日前对账+10工作日内开票+先票后款",
     "达标=一致；5工作日内极速开票且附滞开罚则=加严-低；仅放宽对账时限至15日=弱化-低；取消先票后款约束=弱化-中；完全未约定开票节点=缺失-低"),
    ("ST-03", "CL-03", "商务财税", "预付款比例与结算账期", "全品类通用",
     "年度常规补单及首单均执行「0%预付款，货到验收合格且收到13%专票后月结60天（T+60）」结算方式；买方不承担发货前资金预付。",
     "预付比例=0%，尾款账期>=60天",
     "预付0%且账期60天=一致；预付0%且账期>60天=加严-低；预付>0%或账期<60天=超标（其中预付>=30%或账期<=15天判高风险；0%<预付<30%或15天<账期<60天判中风险）"),
    ("ST-04", "CL-04", "商务财税", "年度锁价、调价阈值与返利", "全品类通用",
     "年度协议期内基准单价锁定；主要原料波动幅度在±8%（含）以内不作价格调整；超±8%须提前30天书面协商且单次涨幅封顶±5%。年度采购额达标享阶梯返利2.0%。",
     "锁价缓冲±8%，涨价封顶±5%，返利>=2.0%",
     "达标=一致；全年绝对锁价或返利>=3%=加严-低；波动阈值缩至<5%或取消返利=弱化-中；允许单方提价或涨幅>5%=超标-中；未约定调价返利=缺失-低"),
    ("ST-05", "CL-05", "商务财税", "国内交付方式与运费承担", "全品类通用",
     "卖方负责按DDP（完税交货至棉朵杭州总仓及上海SH-S01/成都CD-S01指定前置仓）方式送货上门，干线物流费、卸货费及运输途中毁损灭失风险均由卖方承担。",
     "DDP买方指定国内仓（含运费与在途风险）",
     "DDP到仓=一致；DDP多仓直发+24h免费应急调拨=加严-低；改为EXW工厂自提由买方自负干线运费=弱化-中；未约定运费与风险转移=缺失-中"),
    ("ST-06", "CL-06", "品控合规", "强制国标与注册备案质量担保", "睡袋A类/洗护小金盾",
     "纺织睡袋线须100%符合GB 31701-2015 A类婴幼儿安全技术规范、GB 18401 A类及GOTS/OCS有机棉认证溯源；敏肌洗护线须持有有效化妆品生产许可证并完成国家药监局儿童化妆品备案/注册及「小金盾」专用标志合规（湿巾须符合GB 15979及皮肤刺激性试验）。",
     "纺织GB 31701 A类+GOTS/OCS；洗护小金盾备案+生产许可",
     "达标=一致；额外附国际加测认证（如OEKO-TEX I级/Dermatest）=加严-低；降级抽检替代全项或推诿备案责任=弱化-高；完全删除强制合规条款=缺失-高"),
    ("ST-07", "CL-07", "品控合规", "入库剩余效期红线与临期退换", "洗护>=75%/纺织新品",
     "敏肌洗护线交付入库时剩余保质期须>=总保质期的75%（24个月效期品剩余>=18个月），距到期不足6个月或滞销临期3个月支持免费等价换新；纺织睡袋线交付距生产日<=3个月且支持5%跨季尾货调换。",
     "洗护剩余效期>=75%且支持临期换新；纺织<=3月生产期",
     "达标=一致；洗护>=80%且支持10%调换=加严-低；洗护60%~<75%或纺织放宽至6个月/取消换新=弱化-中；洗护<60%判弱化-高；完全删除效期条款=缺失-高"),
    ("ST-08", "CL-08", "品控合规", "批检报告（CMA/CNAS）与留样追溯", "全品类通用",
     "每批交货须随附出厂全项自检合格报告，并每季度/每新品批次提供CMA/CNAS第三方权威型式检验报告；卖方留存同批次样品不少于36个月（或效期届满后1年）备查。",
     "逐批自检+季度CMA/CNAS+留样>=36个月",
     "达标=一致；48h极速出CMA报告且费用卖方全担=加严-低；改为年度送检1次或留样缩至<24个月=弱化-中；删除第三方送检或留样义务=缺失-中"),
    ("ST-09", "CL-09", "品控合规", "重大质量事故、监管抽检与召回赔付", "全品类通用",
     "因卖方原料、工艺或标注原因导致国抽/省抽/平台抽检不合格、安全过敏事故或强制召回，卖方须全额赔偿买方全部直接货损、退货运费、行政罚款、平台罚金及下架商誉直接损失（不设上限封顶）。",
     "全额直接与连带损失赔付，无赔偿上限封顶",
     "全额无封顶=一致；附加48h先行赔付垫付=加严-低；封顶<=当批货值30%或免除监管平台罚款=弱化-高；封顶50%~100%货值=弱化-中；完全删除召回条款=缺失-高"),
    ("ST-10", "CL-10", "品控合规", "质量保证金留存与货款抵扣权", "全品类通用",
     "卖方按当期应结算货款或年度履约额度留存5.0%作为质量保证金（或提供银行等额保函）；发生退换货或质量违约赔付时，买方有权直接从任一笔应付货款中抵扣。",
     "质保金>=5.0%，买方享应付货款直接抵扣权",
     "质保金5.0%+抵扣权=一致；质保金>=8.0%=加严-低；质保金1%~<5%或取消质保金但保留抵扣权=弱化-中；无质保金且禁止货款抵扣=弱化-高"),
    ("ST-11", "CL-11", "交付产能", "标准交货周期与旺季产能SLA", "睡袋<=25天/洗护<=20天",
     "常规订单自下单确认起：有机棉睡袋线交货周期<=25个自然日、敏肌洗护线交货周期<=20个自然日；618/双11/年货节大促前30天锁定峰值产能不低于常态月均150%。",
     "睡袋<=25天 / 洗护<=20天，旺季产能锁定>=150%",
     "达标=一致；交期提前>=5天或锁定>=200%产能=加严-低；交期天数>标准上限=超标-中；交期达标但旺季锁仓降至<130%=弱化-中"),
    ("ST-12", "CL-12", "交付产能", "延迟交付违约金日率与封顶", "全品类通用",
     "卖方未按期交货每逾期1日，按逾期批次含税金额的0.30%/日向买方支付违约金，单批违约金上限>=10.0%；逾期超过15个自然日，买方有权单方取消该批次订单并全额追偿。",
     "日违约金率>=0.30%/日，单批封顶>=10.0%",
     "0.30%/日且上限>=10%=一致；>=0.40%/日且上限>=12%=加严-低；日率<0.30%或上限<10%=弱化-中；删除延迟违约金条款=缺失-高"),
    ("ST-13", "CL-13", "交付产能", "最低起订量（MOQ）与翻单柔性", "睡袋<=1000件/洗护<=5000瓶",
     "睡袋纺织单款单色MOQ<=1,000件、洗护单品单批MOQ<=5,000瓶/包；大促返单加急订单卖方须支持按50%基准MOQ起订接单，不得无故拒单。",
     "睡袋MOQ<=1,000件 / 洗护MOQ<=5,000瓶，支持50%快反",
     "达标=一致；MOQ低于标准60%且极速翻单=加严-低；MOQ>标准上限=超标-中；MOQ达标但取消50%快反柔性=弱化-低"),
    ("ST-14", "CL-14", "交付产能", "合同解除权与未交订单衔接", "全品类通用",
     "卖方连续两批交付严重不合格或单批逾期超15天，买方有权书面通知单方解除本框架合同；解约后未交订单由买方决定终止或转产，已入库残次品卖方无条件原价退款拉回。",
     "保留重大违约单方解约权+未交及残次品清晰退赔",
     "达标=一致；限制买方必须协商60天不得单方解约=弱化-中；缺失解除后在途余料及未交订单处置规则=缺失-低"),
    ("ST-15", "CL-15", "法律合规", "IP归属、版型配方所有权与停产清零", "全品类通用",
     "棉朵「BloomBaby」商标、外观版型、印花图稿、ODM共研专属配方/香型及专用模具知识产权100%归买方单独所有；协议终止后卖方即刻停止生产销售（0个月清货期）并销毁剩余吊牌包材。",
     "100%归买方+终止即刻停产(0月过渡)",
     "达标=一致；明确排他竞业限制禁止为竞品代工同类配方版型=加严-低；约定归卖方或期后6~12个月仍可清售/复用=弱化-高；正主条款写归买方而补充附注允许卖方复用第三方=冲突-高"),
    ("ST-16", "CL-16", "法律合规", "商业秘密保密义务与禁止尾货窜货", "全品类通用",
     "卖方对买方采购价、BOM构成、营销排期及研发资料承担>=3年保密义务（协议终止后仍有效）；严禁卖方通过国内批市、直播或电商渠道私自销售尾货/B品/带标次品。",
     "保密期>=3年+严禁尾货窜货",
     "达标=一致；保密期缩至2年或未明确窜货违约罚则=弱化-低；完全删除保密及禁窜货条款=缺失-中"),
    ("ST-17", "CL-17", "法律合规", "合同变更、通知送达与书面原则", "全品类通用",
     "对合同单价、账期、交期及质量规格的任何变更须经双方书面签署正式补充协议并加盖公章或合同专用章方为有效；业务微信、口头承诺不得直接变更核心商务条件。",
     "必须书面盖章补充协议变更",
     "严格书面盖章=一致；允许业务微信/口头确认修改单价交期=弱化-中；保留书面盖章但缺失送达地址邮箱清单=缺失-低"),
    ("ST-18", "CL-18", "法律合规", "适用法律与争议解决管辖", "全品类通用",
     "本协议适用中华人民共和国法律。履行争议协商不成的，任一方可向买方所在地（杭州市滨江区）人民法院提起诉讼，或提交上海国际经济贸易仲裁委员会（SHIAC）唯一仲裁解决（二者选其一锁定）。",
     "买方杭州滨江区法院或SHIAC唯一排他管辖",
     "杭州滨江区法院或SHIAC唯一管辖=一致；单纯改为卖方所在地法院管辖（无矛盾）=弱化-中；主条款与补充条款同时写仲裁与法院或双地法院冲突=冲突-高"),
]
STD_MAP = {s[1]: s for s in STD_CLAUSES}


# ============ 2. 8 家国内 OEM/ODM 合同基本信息（附件01 源数据） ============
# 字段：(合同编号, 供应商ID, 供应商名称, 产地, 品类线, 合作模式, 主供SKU, 年采购数量, 草案金额CNY,
#        草案税票口径, 草案交付口径, 单件标准运费CNY, 草案预付比例, 草案尾款账期天, 草案交期天,
#        草案日违约金率, 草案违约金封顶, 质量保障/效期摘要, 惯性画像标签)
CONTRACTS = [
    ("HT-2026-OEM-01", "SUP-01", "浙江织里棉语婴童织造有限公司", "浙江湖州", "有机棉睡袋线", "OEM",
     "SW-01, CM-Winter", 120000, 5400000.00, "含13%专票", "DDP杭州总仓", 0.00,
     0.30, 15, 35, 0.0005, 0.03, "成衣抽检替代GB31701全批检测", "高预付占款+IP扩张+低违约免责惯性型"),
    ("HT-2026-OEM-02", "SUP-02", "江苏南通柔芽家纺科技有限公司", "江苏南通", "有机棉睡袋线", "ODM",
     "BS-4P, MP-60", 95000, 3800000.00, "不含税报价", "EXW自提", 1.80,
     0.20, 30, 32, 0.0030, 0.10, "GB31701 A类全批达标，另设全年锁价", "不含税报价+EXW自提转移成本惯性型"),
    ("HT-2026-OEM-03", "SUP-03", "浙江绍兴柯桥绿纤纺织有限公司", "浙江绍兴", "有机棉睡袋线", "OEM",
     "SW-01, BS-4P", 110000, 4620000.00, "含13%专票", "DDP杭州总仓", 0.00,
     0.00, 60, 25, 0.0040, 0.12, "GB31701 A类+48h CMA报告+8%质保金", "优质高配合·多维主动锁优稳健型"),
    ("HT-2026-OEM-04", "SUP-04", "广东佛山暖巢婴童服饰有限公司", "广东佛山", "有机棉睡袋线", "ODM",
     "CM-Winter, MP-60", 80000, 2880000.00, "含3%普票", "EXW自提", 2.20,
     0.00, 45, 30, 0.0010, 0.05, "GB31701 A类全批达标，交期与违约金缩水", "3%普票规避+长交期低违约金惯性型"),
    ("HT-2026-OEM-05", "SUP-05", "上海奉贤植萃生物科技有限公司", "上海奉贤", "敏肌洗护线", "ODM",
     "BS-300, CM-50", 260000, 4160000.00, "含13%专票", "DDP杭州/上海仓", 0.00,
     0.40, 0, 25, 0.0000, 0.00, "删除小金盾备案+效期仅50%+召回封顶20%", "高危合规免责+全款预付强占款惯性型"),
    ("HT-2026-OEM-06", "SUP-06", "广州白云净研化妆品制造有限公司", "广东广州", "敏肌洗护线", "OEM",
     "BS-300, FW-80", 320000, 3520000.00, "含13%专票(含普票冲突)", "EXW自提", 0.85,
     0.10, 30, 28, 0.0008, 0.05, "小金盾合规达标，效期65%且召回封顶15%", "配方IP暗渡+召回限责+运费外转惯性型"),
    ("HT-2026-OEM-07", "SUP-07", "浙江平湖安肤日化科技有限公司", "浙江平湖", "敏肌洗护线", "OEM",
     "FW-80, CM-50", 240000, 2640000.00, "含13%专票", "DDP杭州总仓", 0.00,
     0.00, 45, 20, 0.0030, 0.10, "附Dermatest贴斑加测，效期降65%/留样18月", "效期留样缩水+账期压缩试探惯性型"),
    ("HT-2026-OEM-08", "SUP-08", "江苏苏州太湖母婴护理品有限公司", "江苏苏州", "敏肌洗护线", "ODM",
     "BS-300, CM-50", 180000, 3240000.00, "含13%专票", "DDP杭州总仓", 0.00,
     0.00, 75, 18, 0.0050, 0.15, "小金盾+剩余效期80%+月结75天+8%质保金", "战略核心供应·多维主动锁优型"),
]
CONTRACT_MAP = {c[0]: c for c in CONTRACTS}


# ============ 3. 定义 8 家工厂偏离草案明细（其余自动对齐标准模板，生成全量 144 条底稿） ============
# 格式: (cl_id, 草案条款原文摘要, 偏离类型, 风险等级, 结构化参数标签, 具体整改/锁优建议)
# 校验保证：此处仅存储「合同原文与结构化事实」，判定逻辑在后文根据规则 R-02/R-03 独立复算校验！
DEVIATIONS_RAW = {
    "HT-2026-OEM-01": {
        "CL-03": ("下单预付30%定金，货到仓库验收后15个自然日内付清余款70%。", "pre=0.30;pay=15", "pre_pay_high",
                  "改回0%预付+货到开票月结60天，禁止发货前预付定金"),
        "CL-06": ("卖方按每季成衣随机抽检合格交付，不单独就每一批次承诺GB 31701 A类全项达标及GOTS逐批原棉溯源。", "gb31701=spot_only", "mandatory_weak",
                  "必改：恢复全批次100%符合GB 31701 A类及GOTS/OCS逐批原棉溯源，拒绝抽检免责"),
        "CL-08": ("卖方每年提供1次第三方型式检验报告，留样期由36个月缩短为12个月。", "cma=annual;sample=12m", "qc_weak",
                  "恢复每季度/每新品批CMA/CNAS送检及36个月同批留样"),
        "CL-11": ("常规睡袋及连体衣订单标准交货周期为35个自然日，大促按常态150%供货。", "lead=35;peak=1.50", "lead_over",
                  "交期压缩回睡袋线标准<=25个自然日"),
        "CL-12": ("逾期交货按逾期批次含税金额的0.05%/日计违约金，单批违约金上限封顶3.0%。", "pen_rate=0.0005;pen_cap=0.03", "pen_weak",
                  "日违约金上调回0.30%/日且单批上限>=10.0%"),
        "CL-15": ("合作期满或解除后，卖方可将ODM/OEM微调版型在6个月静默期后向第三方客户生产销售。", "ip=post_6m_resell", "ip_weak_high",
                  "必改：明确版型与图稿IP 100%归棉朵，终止后0个月即刻停产销毁剩余辅料"),
        "CL-16": ("双方商业秘密保密期限设定为协议终止后2年，未单独约定尾货窜货罚则。", "sec=2y;anti_dump=none", "sec_low",
                  "补充保密期至>=3年并明确尾货/B品禁窜货违约罚则"),
        "CL-18": ("正文第18.1条写提交SHIAC上海仲裁，但补充条款18.4保留卖方湖州织里所在地法院诉讼管辖。", "disp=shiac_and_seller_court", "conflict_high",
                  "必改：删除卖方所在地法院冲突条款，锁定买方杭州滨江区法院或SHIAC唯一排他管辖"),
    },
    "HT-2026-OEM-02": {
        "CL-01": ("本协议单价及380万元总额均按不含税人民币报价；如需开具13%增值税专票，由买方另行承担13%税点（¥494,000）。", "tax=excl_vat;loss=494000", "tax_high",
                  "必改：改按含13%增值税专票口径重新核价签约，不得转嫁13%增值税进项税负"),
        "CL-02": ("每月对账日放宽至次月15日，对账确认后10个工作日内开票（保留先票后款）。", "recon=15th;pre_inv=1", "recon_low",
                  "建议调整回每月5日前完成上月对账以加快财务结账"),
        "CL-03": ("下单预付20%原料定金，货到开票后月结30天付清尾款。", "pre=0.20;pay=30", "pre_pay_mid",
                  "取消20%预付款并将尾款账期由30天延回月结60天"),
        "CL-04": ("承诺2026全年100%绝对锁价不随棉纱价格调涨，且年度采买达350万元返利3.0%。", "lock=full_year;rebate=0.03", "favorable_strict",
                  "锁优保留：在最终正式稿中固化全年绝对锁价及3.0%阶梯返利"),
        "CL-05": ("交付方式为EXW南通工厂仓自提，干线至杭州仓物流运费（约¥1.80/件）及运输途损由买方承担。", "incoterm=EXW;fr=1.80", "freight_mid",
                  "改为DDP棉朵杭州/前置仓交货，由卖方承担干线运费及在途风险或从单价扣减¥1.80/件"),
        "CL-11": ("常规床品及隔尿垫交付周期为32个自然日（大促150%锁仓）。", "lead=32;peak=1.50", "lead_over",
                  "将标准交期由32天压缩至睡袋家居线标准<=25个自然日"),
        "CL-13": ("单款单色最低起订量MOQ设定为2,500件（高于标准1,000件），支持50%快反。", "moq=2500;flex=0.5", "moq_over",
                  "MOQ下调至<=1,000件/款色以降低季节性库存积压"),
        "CL-17": ("双方采购与生产对接人通过工作微信确认即可生效变更单价、交期与规格。", "change=wechat_ok", "change_mid",
                  "删去微信直接生效条款，恢复书面盖章补充协议变更原则"),
    },
    "HT-2026-OEM-03": {
        "CL-04": ("基准单价按棉纱指数±5%以内锁价（窄于标准±8%），超5%即启动调价协商；返利2.0%。", "lock_band=0.05;rebate=0.02", "price_mid",
                  "将原料波动免调区间放宽回标准±8%"),
        "CL-08": ("卖方承诺每批出厂附自检报告，且48小时内免费提供CMA第三方权威报告，费用全由卖方承担，留样36个月。", "cma=48h_free;sample=36m", "favorable_strict",
                  "锁优保留：将48h免费CMA出证承诺固定写入正式条款"),
        "CL-10": ("卖方自愿提高质量保证金留存比例至货款8.0%（高于标准5.0%），支持不良扣款直接抵扣。", "deposit=0.08;offset=1", "favorable_strict",
                  "锁优保留：固化8.0%高比例质保金及直接抵扣权"),
        "CL-12": ("卖方延迟交付日违约金提高至0.40%/日，单批违约金上限提高至12.0%（优于0.30%/10%）。", "pen_rate=0.0040;pen_cap=0.12", "favorable_strict",
                  "锁优保留：固化0.40%/日及12.0%违约上限"),
        "CL-13": ("常规MOQ为1,000件达标，但未书面载明旺季50%小单加急快反接单保障。", "moq=1000;flex=none", "moq_low",
                  "建议在备忘录中补写支持50%MOQ快反加急接单"),
        "CL-14": ("若交付异常，买方须先给卖方60日协商整改期，不得因连续两次不合格直接单方解约。", "term=60d_consult", "term_mid",
                  "恢复连续两次严重不合格或逾期>15天买方单方解除权"),
    },
    "HT-2026-OEM-04": {
        "CL-01": ("卖方仅提供3%增值税普通发票，不提供13%增值税专用发票，价款不另折让（造成进项税损失¥331,327.43）。", "tax=vat3_plain;loss=331327.43", "tax_high",
                  "必改：要求转开13%增值税专票或按税负差额下调含税单价约11.5%"),
        "CL-03": ("执行0%预付，但货到开票后账期缩短为月结45天（低于标准60天）。", "pre=0.00;pay=45", "pre_pay_mid",
                  "将账期由月结45天延长对齐标准月结60天"),
        "CL-05": ("交付方式为EXW佛山工厂自提，买方自担干线至杭州仓运费（约¥2.20/件）与途损。", "incoterm=EXW;fr=2.20", "freight_mid",
                  "改为DDP杭州总仓交货由卖方承担运费及在途风险"),
        "CL-11": ("常规连体衣与隔尿垫交货周期为30个自然日（高于标准25天）。", "lead=30;peak=1.50", "lead_over",
                  "压缩交期至<=25个自然日"),
        "CL-12": ("延迟交货按0.10%/日计违约金，单批违约金上限封顶5.0%。", "pen_rate=0.0010;pen_cap=0.05", "pen_weak",
                  "提高延迟违约金至0.30%/日且单批上限>=10.0%"),
        "CL-14": ("保留重大违约解除权，但完全缺失解除后在途余料与未完订单交割处理条款。", "term=missing_tail", "term_low",
                  "补充解约后在途原料及残次品原价退回清单条款"),
        "CL-18": ("协议争议协商不成提交卖方所在地广东佛山顺德区人民法院诉讼管辖。", "disp=seller_court", "disp_mid",
                  "协商改回买方杭州滨江区法院或上海SHIAC仲裁管辖"),
    },
    "HT-2026-OEM-05": {
        "CL-02": ("对账后由卖方安排发货并同步开票，但未规定具体对账截止日且删去先票后款条款。", "recon=none;pre_inv=0", "recon_mid",
                  "恢复每月5日前对账、10工作日内开票及先票后款约束"),
        "CL-03": ("下单即预付40%生产款，余款60%须于卖方仓库发货前付清（即款到发货0天账期）。", "pre=0.40;pay=0", "pre_pay_high",
                  "必改：彻底取消40%预付及款到发货，改为0%预付+月结60天"),
        "CL-06": ("合同草案删去儿童化妆品备案凭证、有效生产许可证及「小金盾」专用标识合规保证条款。", "xiaojindun=missing", "mandatory_missing",
                  "必改：补充强制儿童化妆品注册备案、生产许可证及「小金盾」合规承诺及终身追溯"),
        "CL-07": ("约定敏肌洗护品入库剩余保质期仅>=12个月（占24个月总效期50%，<60%底线），且不提供临期换货。", "shelf=0.50;swap=0", "shelf_high",
                  "必改：入库剩余效期拉齐至>=75%（>=18个月）并加回临期换新条款"),
        "CL-08": ("删去第三方CNAS/CMA型式检验要求及36个月同批次留样追溯义务。", "cma=missing;sample=missing", "qc_missing",
                  "补充每季度/新品CMA型式检验报告及>=36个月留样义务"),
        "CL-09": ("因过敏、抽检不合格或召回引起的赔付总额封顶为当批货值的20%，卖方不担监管罚款及下架损失。", "recall_cap=0.20;fine=0", "recall_high",
                  "必改：删去20%赔付封顶与免责，恢复全额直接损失、监管罚款及平台下架连带赔付"),
        "CL-10": ("取消5%质量保证金留存，且明确禁止买方从任何应付账款中扣抵不良赔付款。", "deposit=0.00;offset=0", "deposit_high",
                  "必改：恢复5.0%质保金留存及买方应付账款直接抵扣权"),
        "CL-11": ("常规洗护订单交货周期延长为25个自然日（超出洗护线标准20天）。", "lead=25;peak=1.50", "lead_over",
                  "将洗护交期由25天压回标准<=20个自然日"),
        "CL-12": ("协议正文完全删除卖方延迟交付的违约金计算与赔偿条款。", "pen=missing", "pen_missing_high",
                  "必改：补入0.30%/日延迟违约金（上限>=10.0%）及超15天无责撤单权"),
    },
    "HT-2026-OEM-06": {
        "CL-01": ("报价清单注明「含13%增值税专票」，但开票附注写「按开票当月卖方税率结算，若开普票不减价款」。", "tax=13_vs_plain_conflict", "conflict_high",
                  "必改：删除允许开普票不减价的冲突附注，锁定唯一13%增值税专票口径"),
        "CL-03": ("下单预付10%定金，货到开票后月结30天付清90%尾款。", "pre=0.10;pay=30", "pre_pay_mid",
                  "取消10%预付并将账期由30天延回月结60天"),
        "CL-05": ("交付口径为EXW广州白云工厂自提，杭州干线运费（约¥0.85/瓶）及途损由买方自行承担。", "incoterm=EXW;fr=0.85", "freight_mid",
                  "改为DDP杭州总仓到仓交货或等额扣减单价¥0.85/件"),
        "CL-07": ("洗护产品交付剩余保质期由75%放宽至65%（约15.6个月），保留临期换货。", "shelf=0.65;swap=1", "shelf_mid",
                  "剩余效期红线拉高至>=75%（>=18个月）"),
        "CL-09": ("因质量抽检不合格或召回产生的赔付上限设为当批货值的15%，超出部分双方免责。", "recall_cap=0.15;fine=0", "recall_high",
                  "必改：取消15%低封顶，恢复全额直接与监管连带损失赔付"),
        "CL-11": ("常规洗护及湿巾交货周期约定为28个自然日（超标20天标准）。", "lead=28;peak=1.50", "lead_over",
                  "压缩交付周期至<=20个自然日"),
        "CL-12": ("延迟交付违约金为0.08%/日，单批违约金上限封顶5.0%。", "pen_rate=0.0008;pen_cap=0.05", "pen_weak",
                  "违约金上调回0.30%/日、封顶>=10.0%"),
        "CL-13": ("洗护湿巾单品单批最低起订量MOQ提高至12,000瓶/包（超标5,000上限）。", "moq=12000;flex=0.5", "moq_over",
                  "将MOQ下调回<=5,000瓶/包"),
        "CL-15": ("主条款15.1写研发配方与包材IP归棉朵，但补充条款15.3保留卖方对共研敏肌配方微调后供第三方使用。", "ip=own_vs_reuse_conflict", "conflict_high",
                  "必改：删除补充条款15.3配方复用授权，锁定棉朵100%独家IP所有权"),
        "CL-16": ("协议完全删去商业秘密保密期限及禁止私自尾货窜货条款。", "sec=missing;anti_dump=missing", "sec_missing",
                  "补全>=3年保密条款与严禁尾货/B品私自窜货罚则"),
    },
    "HT-2026-OEM-07": {
        "CL-02": ("每月12日完成对账后10个工作日内开票（保留先票后款原则）。", "recon=12th;pre_inv=1", "recon_low",
                  "建议调整为每月5日前完成上月对账"),
        "CL-03": ("执行0%预付，但账期为月结45天（短于标准60天）。", "pre=0.00;pay=45", "pre_pay_mid",
                  "将账期由45天协商延长至标准月结60天"),
        "CL-06": ("除儿童化妆品小金盾备案及GB 15979外，卖方主动附加提供德国Dermatest敏肌贴斑测试证书。", "xiaojindun=plus_dermatest", "favorable_strict",
                  "锁优保留：将Dermatest贴斑测试作为法定标配写入附件交付清单"),
        "CL-07": ("交付入库剩余保质期由75%放宽至65%（约15.6个月），保留临期换新条款。", "shelf=0.65;swap=1", "shelf_mid",
                  "入库剩余效期回升至>=75%（>=18个月）"),
        "CL-08": ("第三方CMA检验由每季度改为每半年1次，留样期由36个月缩为18个月。", "cma=semi_annual;sample=18m", "qc_weak",
                  "恢复每季度CMA检验及>=36个月同批次留样"),
        "CL-10": ("质量保证金留存比例由5.0%下调至2.0%（保留应付货款直接抵扣权）。", "deposit=0.02;offset=1", "deposit_mid",
                  "质保金补足至标准5.0%（或另补3.0%履约保函）"),
        "CL-17": ("允许包材印字与常规交期微调通过工作微信及邮件确认直接生效。", "change=wechat_ok", "change_mid",
                  "修改为涉及交期及包材规格变更须加盖双方业务章/书面补充协议确认"),
    },
    "HT-2026-OEM-08": {
        "CL-03": ("0%预付且卖方主动给予买方货到开票后月结75天（T+75）优惠账期。", "pre=0.00;pay=75", "favorable_strict",
                  "锁优保留：在最终签署稿中锁定月结75天账期红利"),
        "CL-07": ("承诺交付剩余保质期>=80%（24个月效期品>=19.2个月），且滞销前4个月可无损等价置换。", "shelf=0.80;swap=4m", "favorable_strict",
                  "锁优保留：锁定>=80%剩余效期红线及4个月滞销置换保障"),
        "CL-10": ("卖方同意质量保证金留存提高至8.0%（高于标准5.0%），且支持即时扣抵。", "deposit=0.08;offset=1", "favorable_strict",
                  "锁优保留：固化8.0%质保金保障"),
        "CL-11": ("常规交货周期18天达标，但大促峰值产能锁定比例由150%下调至115%。", "lead=18;peak=1.15", "peak_mid",
                  "大促前30天峰值锁仓比例由115%协商补强至150%"),
        "CL-12": ("延迟交付违约金提高至0.50%/日，单批违约金上限提高至15.0%。", "pen_rate=0.0050;pen_cap=0.15", "favorable_strict",
                  "锁优保留：锁定0.50%/日及15.0%高违约保障"),
        "CL-17": ("保留书面盖章变更原则，但未单列双方送达邮箱与授权签收人清单。", "change=missing_contacts", "change_low",
                  "签署备忘录中补列双方授权邮箱及送达地址清单"),
    },
}


# ============ 4. 8 家代工厂 2023-2025 历史合同偏离台账（附件04 源数据） ============
# 追踪核心惯性条款：CL-01, CL-03, CL-05, CL-06, CL-07, CL-08, CL-09, CL-10, CL-11, CL-12, CL-15, CL-17
# 每厂 3 年（2023/2024/2025）共 24 条历史合同台账
HIST_TRACKED = ["CL-01", "CL-03", "CL-05", "CL-06", "CL-07", "CL-08", "CL-09", "CL-10", "CL-11", "CL-12", "CL-15", "CL-17"]

# (sup_id, year, hist_contract_id, late_batches, qc_exceptions, deviated_clauses_list, summary_note)
HIST_RECORDS = [
    # SUP-01: CL-03(3/3), CL-15(3/3), CL-12(3/3), CL-06(2/3), CL-11(2/3)
    ("SUP-01", 2023, "HT-2023-OEM-01", 3, 1, ["CL-03", "CL-06", "CL-11", "CL-12", "CL-15"], "坚持30%预付、延迟低赔及版型期后复用"),
    ("SUP-01", 2024, "HT-2024-OEM-01", 2, 1, ["CL-03", "CL-12", "CL-15"], "仍推30%预付+15天账期及版型再利用"),
    ("SUP-01", 2025, "HT-2025-OEM-01", 3, 2, ["CL-03", "CL-06", "CL-08", "CL-11", "CL-12", "CL-15"], "抽检替代GB31701全批并出现2次抽检复检"),
    # SUP-02: CL-01(3/3), CL-05(3/3), CL-17(2/3), CL-03(2/3)
    ("SUP-02", 2023, "HT-2023-OEM-02", 2, 0, ["CL-01", "CL-05", "CL-17"], "初始不含税报价+EXW自提+微信改交期"),
    ("SUP-02", 2024, "HT-2024-OEM-02", 1, 0, ["CL-01", "CL-03", "CL-05"], "不含税+20%预付+EXW自提"),
    ("SUP-02", 2025, "HT-2025-OEM-02", 2, 0, ["CL-01", "CL-03", "CL-05", "CL-11", "CL-17"], "坚持不含税及EXW自提，交期拉长至32天"),
    # SUP-03: 早年2023-2024曾有CL-08(2/3)，2025起彻底纠偏并加严48h CMA报告
    ("SUP-03", 2023, "HT-2023-OEM-03", 1, 0, ["CL-08"], "早年CMA送检时效略慢且留样24月"),
    ("SUP-03", 2024, "HT-2024-OEM-03", 0, 0, ["CL-08"], "CMA报告仍未达季度全覆，年末完成整改"),
    ("SUP-03", 2025, "HT-2025-OEM-03", 0, 0, [], "主动加严48h CMA报告与8%质保金，全面对齐标准"),
    # SUP-04: CL-01(3/3), CL-11(3/3), CL-12(2/3), CL-05(2/3)
    ("SUP-04", 2023, "HT-2023-OEM-04", 2, 0, ["CL-01", "CL-05", "CL-11"], "普票开票、EXW佛山自提、交期30天"),
    ("SUP-04", 2024, "HT-2024-OEM-04", 3, 1, ["CL-01", "CL-11", "CL-12"], "普票规避、交期延误3批且违约金折半"),
    ("SUP-04", 2025, "HT-2025-OEM-04", 2, 0, ["CL-01", "CL-05", "CL-11", "CL-12"], "连续3年坚持3%普票及长交期低违约"),
    # SUP-05: CL-03(3/3), CL-07(3/3), CL-09(3/3), CL-10(2/3), CL-06(2/3)
    ("SUP-05", 2023, "HT-2023-OEM-05", 2, 1, ["CL-03", "CL-07", "CL-09"], "40%预付、50%效期及召回赔付20%封顶"),
    ("SUP-05", 2024, "HT-2024-OEM-05", 3, 2, ["CL-03", "CL-06", "CL-07", "CL-09", "CL-10"], "2次客诉过敏拒赔引发争议，企图删小金盾承诺"),
    ("SUP-05", 2025, "HT-2025-OEM-05", 2, 2, ["CL-03", "CL-06", "CL-07", "CL-09", "CL-10", "CL-12"], "全线高危免责与款到发货习惯固化"),
    # SUP-06: CL-09(3/3), CL-15(3/3), CL-11(3/3), CL-05(2/3), CL-12(2/3)
    ("SUP-06", 2023, "HT-2023-OEM-06", 2, 1, ["CL-09", "CL-11", "CL-15"], "召回限赔15%、交期28天、企图保留配方复用"),
    ("SUP-06", 2024, "HT-2024-OEM-06", 3, 1, ["CL-05", "CL-09", "CL-11", "CL-12", "CL-15"], "EXW自提、配方复用冲突与低违约金"),
    ("SUP-06", 2025, "HT-2025-OEM-06", 2, 1, ["CL-05", "CL-09", "CL-11", "CL-12", "CL-15"], "连续3年暗置配方复用与15%召回上限"),
    # SUP-07: CL-07(3/3), CL-03(2/3), CL-08(2/3)
    ("SUP-07", 2023, "HT-2023-OEM-07", 1, 0, ["CL-07", "CL-08"], "试水放宽效期至65%并缩减留样至18月"),
    ("SUP-07", 2024, "HT-2024-OEM-07", 0, 0, ["CL-03", "CL-07"], "账期45天、效期65%，品控合规表现良好"),
    ("SUP-07", 2025, "HT-2025-OEM-07", 1, 0, ["CL-03", "CL-07", "CL-08", "CL-17"], "连续3年压低剩余效期红线并缩短账期"),
    # SUP-08: 早年2023-2024曾有CL-07(2/3)，2025起彻底纠偏升级为80%效期+75天账期
    ("SUP-08", 2023, "HT-2023-OEM-08", 1, 0, ["CL-07"], "初期试单效期要求70%"),
    ("SUP-08", 2024, "HT-2024-OEM-08", 0, 0, ["CL-07"], "效期70%最后一年，次年全面提升至80%"),
    ("SUP-08", 2025, "HT-2025-OEM-08", 0, 0, ["CL-11"], "效期全面纠偏至80%，仅双11旺季峰值锁仓降至120%"),
]
assert len(HIST_RECORDS) == 24


# ============ 5. 确定性判定引擎（用于构造附件、校验并回读复算） ============
# 规则标签 -> (偏离类型, 风险等级)
RULE_TAG_MAP = {
    "aligned": ("一致", "无风险"),
    "favorable_strict": ("加严", "低"),
    "tax_high": ("弱化", "高"),
    "conflict_high": ("冲突", "高"),
    "pre_pay_high": ("超标", "高"),
    "pre_pay_mid": ("超标", "中"),
    "lead_over": ("超标", "中"),
    "moq_over": ("超标", "中"),
    "mandatory_weak": ("弱化", "高"),
    "mandatory_missing": ("缺失", "高"),
    "shelf_high": ("弱化", "高"),
    "shelf_mid": ("弱化", "中"),
    "recall_high": ("弱化", "高"),
    "deposit_high": ("弱化", "高"),
    "deposit_mid": ("弱化", "中"),
    "pen_missing_high": ("缺失", "高"),
    "pen_weak": ("弱化", "中"),
    "ip_weak_high": ("弱化", "高"),
    "qc_weak": ("弱化", "中"),
    "qc_missing": ("缺失", "中"),
    "freight_mid": ("弱化", "中"),
    "price_mid": ("弱化", "中"),
    "peak_mid": ("弱化", "中"),
    "term_mid": ("弱化", "中"),
    "change_mid": ("弱化", "中"),
    "disp_mid": ("弱化", "中"),
    "recon_mid": ("弱化", "中"),
    "sec_missing": ("缺失", "中"),
    "recon_low": ("弱化", "低"),
    "moq_low": ("弱化", "低"),
    "term_low": ("缺失", "低"),
    "sec_low": ("弱化", "低"),
    "change_low": ("缺失", "低"),
}

# 一票否决阻塞条款（高风险即触发拒签）
AUTO_REJECT_CLAUSES = {"CL-06", "CL-09", "CL-15"}

# ============ 6. 写 5 份输入附件 (.xlsx) ============

# 附件01_8家代工厂合同台账与口径参数.xlsx
wb1 = openpyxl.Workbook()
ws1 = wb1.active
ws1.title = "8家代工厂合同台账"
write_title(ws1, f"棉朵BloomBaby 2026 国内有机棉睡袋与敏肌洗护 OEM/ODM 8家代工厂框架合同台账（基准日 {ASOF}）", 19)
put_note(ws1, 2, "口径说明：币种为CNY人民币；标准基准为「含13%增值税专票、DDP买方指定国内仓、0%预付+月结60天、日违约金0.30%/上限10%」。", 19)
att1_rows = []
for c in CONTRACTS:
    att1_rows.append([
        c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8],
        c[9], c[10], c[11], c[12], c[13], c[14], c[15], c[16], c[17], c[18]
    ])
write_sheet_table(
    ws1, 4,
    ["合同编号", "供应商ID", "供应商名称", "产地", "品类线", "合作模式", "主供SKU",
     "年度采购量(件/瓶)", "草案合同金额(CNY)", "草案税票口径", "草案交付口径", "单件标准运费(CNY)",
     "草案预付比例", "草案尾款账期(天)", "草案交期(天)", "草案日违约金率", "草案违约金封顶",
     "核心品控与合规摘要", "商务谈判观察备注"],
    att1_rows,
    widths=[16, 10, 30, 10, 14, 8, 18, 14, 16, 18, 15, 14, 12, 14, 12, 14, 14, 30, 30],
    fmts={8: "#,##0", 9: "#,##0.00", 12: "0.00", 13: "0.0%", 14: "0", 15: "0", 16: "0.00%", 17: "0.0%"}
)
p_att1 = os.path.join(ATT, "附件01_8家代工厂合同台账与口径参数.xlsx")
wb1.save(p_att1)

# 附件02_2026框架合同草案条款清单.xlsx (8 × 18 = 144 rows)
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = "草案条款清单_144条"
write_title(ws2, "2026 年度 8 家国内 OEM/ODM 框架采购合同草案条款清单（CL-01~CL-18 全量 144 条）", 11)
put_note(ws2, 2, "说明：每份合同按 CL-01~CL-18 与附件03标准条款 ST-01~ST-18 一一对应；「草案结构化参数」用于辅助与附件05规则 R-02/R-03 严格对照复算。", 11)
att2_rows = []
seq = 0
for c in CONTRACTS:
    cid, sid, sname, _, pline = c[:5]
    devs = DEVIATIONS_RAW.get(cid, {})
    for std in STD_CLAUSES:
        seq += 1
        st_id, cl_id, dim, cname, scope, std_txt, std_bench, _ = std
        if cl_id in devs:
            draft_txt, param_str, rule_tag, _ = devs[cl_id]
        else:
            draft_txt = f"【按标准条款执行】{std_txt}"
            param_str = f"std={std_bench}"
            rule_tag = "aligned"
        att2_rows.append([
            seq, cid, sid, sname, pline, cl_id, st_id, dim, cname, draft_txt, param_str, rule_tag
        ])
write_sheet_table(
    ws2, 4,
    ["序号", "合同编号", "供应商ID", "供应商名称", "品类线", "条款编号", "对应标准", "条款维度", "条款名称",
     "2026合同草案条款摘要", "草案结构化参数", "规则触发标识"],
    att2_rows,
    widths=[6, 16, 10, 28, 14, 9, 9, 10, 22, 56, 26, 18],
)
p_att2 = os.path.join(ATT, "附件02_2026框架合同草案条款清单.xlsx")
wb2.save(p_att2)

# 附件03_国内OEM_ODM标准合同模板.xlsx
wb3 = openpyxl.Workbook()
ws3 = wb3.active
ws3.title = "标准合同模板ST01_18"
write_title(ws3, "棉朵BloomBaby 2026 国内有机棉睡袋与敏肌洗护 OEM/ODM 标准采购框架合同模板（ST-01~ST-18）", 8)
put_note(ws3, 2, "说明：国内采购统一采用CNY含13%增值税专票DDP到仓口径；睡袋线强制GB 31701 A类，敏肌洗护线强制儿童化妆品备案及小金盾标识。", 8)
att3_rows = [[s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7]] for s in STD_CLAUSES]
write_sheet_table(
    ws3, 4,
    ["标准条款ID", "对应合同条款", "条款维度", "条款名称", "适用范围", "棉朵标准基准条款文本", "量化底线/基准值", "偏离判定与风险分级指引"],
    att3_rows,
    widths=[11, 11, 10, 24, 18, 56, 28, 52],
)
p_att3 = os.path.join(ATT, "附件03_国内OEM_ODM标准合同模板.xlsx")
wb3.save(p_att3)

# 附件04_代工厂历史合同偏离与履约台账.xlsx
wb4 = openpyxl.Workbook()
ws4 = wb4.active
ws4.title = "历史合同偏离台账_24份"
write_title(ws4, "8 家国内 OEM/ODM 代工厂近三年（2023-2025）历史合同条款偏离与履约异常台账（共24份）", 9)
put_note(ws4, 2, "重点追踪12项核心条款：CL-01(税票)/CL-03(账期预付)/CL-05(运费)/CL-06(国标小金盾)/CL-07(效期)/CL-08(批检留样)/CL-09(召回)/CL-10(质保金)/CL-11(交期)/CL-12(违约金)/CL-15(IP)/CL-17(变更)。", 9)
sup_name_map = {c[1]: (c[2], c[4]) for c in CONTRACTS}
att4_rows = []
for hr in HIST_RECORDS:
    sid, yr, hcid, late_b, qc_e, dcls, note = hr
    sname, pline = sup_name_map[sid]
    att4_rows.append([
        sid, sname, pline, yr, hcid, late_b, qc_e,
        ", ".join(dcls) if dcls else "无核心偏离", len(dcls), note
    ])
write_sheet_table(
    ws4, 4,
    ["供应商ID", "供应商名称", "品类线", "签约年份", "历史合同编号", "当年延误批次数", "当年抽检/质量异常次数",
     "历史偏离核心条款清单", "偏离条款数", "履约与条款惯性纪要"],
    att4_rows,
    widths=[10, 28, 14, 9, 16, 14, 16, 36, 11, 38],
    fmts={4: "0", 6: "0", 7: "0", 9: "0"},
)

# 附加表：各供应商追踪条款三年汇总矩阵（方便查阅与核对）
ws4_m = wb4.create_sheet("历史偏离频次矩阵")
write_title(ws4_m, "8 家供应商近三年（2023-2025）追踪条款历史偏离次数矩阵（满分3次）", 15)
m_rows = []
for c in CONTRACTS:
    sid, sname = c[1], c[2]
    recs = [hr for hr in HIST_RECORDS if hr[0] == sid]
    counts = [sum(1 for hr in recs if cl in hr[5]) for cl in HIST_TRACKED]
    tot_late = sum(hr[3] for hr in recs)
    tot_qc = sum(hr[4] for hr in recs)
    m_rows.append([sid, sname] + counts + [tot_late, tot_qc])
write_sheet_table(
    ws4_m, 3,
    ["供应商ID", "供应商名称"] + HIST_TRACKED + ["3年累计延误批", "3年累计质量异常"],
    m_rows,
    widths=[10, 28] + [8] * len(HIST_TRACKED) + [14, 14],
)
p_att4 = os.path.join(ATT, "附件04_代工厂历史合同偏离与履约台账.xlsx")
wb4.save(p_att4)

# 附件05_条款核验规则与签署整改标准.xlsx
wb5 = openpyxl.Workbook()
ws5 = wb5.active
ws5.title = "规则标准R01_R08"
write_title(ws5, "棉朵BloomBaby 采购合同条款核验规则（R-01~R-08）与验收标准（AC-01~AC-08）", 5)
RULES_DEF = [
    ("R-01", "CNY 13%专票与到仓口径还原",
     "统一还原为「CNY 含13%增值税专票 + DDP买方指定国内仓」口径：不含税报价税差=ROUND(草案金额×0.13, 2)；仅开3%普票(进项税不可抵扣)税差=ROUND(草案金额/1.13×0.13, 2)；含13%专票主口径但附注冲突普票者，确认税差=0而单列「潜在冲突税务敞口=ROUND(草案金额/1.13×0.13, 2)」。EXW工厂自提运费还原=ROUND(年采购量×单件标准运费, 2)。",
     "税制还原额、运费还原额、等效标准到仓总额", "全量8份合同金额对齐基准"),
    ("R-02", "六类偏离判定口径",
     "CL-01~CL-18与ST-01~ST-18一一对照，分为6类：一致（符合基准）、加严（比标准对买方更优，如75天账期/80%效期/8%质保金/48h CMA/0.4-0.5%违约金）、弱化（存在条款但降低卖方责任/放宽门槛/降发票/EXW自提）、缺失（法定合规或必备机制完全删除/未约定）、冲突（主条款与附注或条款间自相矛盾）、超标（预付>0%或账期<60天、交期>25/20天、MOQ>1000/5000上限）。",
     "判定结果(一致/偏离)、偏离类型(6选1)", "每合同18条，8合同共144条守恒"),
    ("R-03", "三级风险评估矩阵",
     "高风险（4类触底红线）：①法定合规破防（CL-06 GB31701 A类/儿童化妆品小金盾备案缺失或降级抽检）；②重大资金税票（CL-01年税负差>=5万元，或CL-03预付>=30%/账期<=15天）；③重大质保效期（CL-07洗护效期<60%，CL-09召回封顶<=30%或缺失，CL-10无质保金且禁抵扣，CL-12违约金缺失）；④法律冲突或IP流失（CL-15允许复用转售/冲突，CL-18管辖冲突）。中风险：中小额度/账期/EXW/交期超标/MOQ超标/违约金缩水/留样缩水/口头变更/单方卖方法院。低风险：程序时限微调（负向低风险）及所有「加严」占优条款（锁优低风险）。",
     "风险等级(高/中/低/无风险)", "144条全覆盖无遗漏"),
    ("R-04", "机械签署结论判定门禁",
     "3档机械规则严格执行：①「不予签署（退回重拟）」：存在>=2条高风险，或存在CL-06/CL-09/CL-15一票否决类高风险，或存在「冲突」类高风险；②「有条件签署（限期补正后签）」：不触及拒签红线，但存在1条非一票否决类高风险（如单纯CL-01税负高风险）或0高风险且>=3条中风险；③「直接签署（建议锁优）」：0高风险且<=2条中风险（含加严项须锁优）。",
     "机械签署结论(3档)", "严禁主观放行触发红线合同"),
    ("R-05", "可量化财务风控敞口测算",
     "基于4.80%年化资金成本与标准60天账期：①实际加权账期(天)=ROUND((1-预付比例)×尾款账期 - 预付比例×交期天数, 2)；②账期资金成本差异(CNY)=ROUND(等效总额×(60-实际加权账期)/365×0.048, 2)（负值表示账期加严带来的资金净节约）；③延误违约保障缺口(CNY)=MAX(0, ROUND(等效总额×0.15×(0.03-MIN(10×日违约金率, 封顶比例)), 2))（按旺季15%货值逾期10天对比标准3.00%赔付率）；④可量化财务风控敞口=税制还原额+运费还原额+MAX(0, 账期资金成本差异)+延误违约保障缺口。",
     "账期资金差异、延误违约缺口、财务风控敞口合计", "保留2位小数，全表公式驱动"),
    ("R-06", "供应商条款惯性模式识别",
     "对照附件04近3年(2023-2025)12项核心追踪条款：①「系统性惯性偏离」=近3年历史偏离>=2/3(即>=2次)且2026草案仍偏离同一条款；②「偶发/新增试探」=历史偏离<=1次而2026草案偏离；③「历史惯性已纠偏」=历史偏离>=2次但2026草案已对齐一致或加严；④「持续合规一致」=其余达标项。",
     "惯性状态判定、供应商惯性画像", "3/3=100%与2/3=66.7%惯犯须强绑定补充协议"),
    ("R-07", "整改优先级与确定性排序",
     "对全部偏离条款分为4层动作：①必改项(高风险)；②应改项(中风险)；③建议改(负向低风险)；④锁优保留(加严低风险)。排序主键：整改优先级(必改0>应改1>建议改2>锁优3)→合同结论紧急度(不予签署0>有条件签署1>直接签署2)→是否系统性惯性(是0>否1)→合同编号升序→条款编号升序。",
     "行动编号 ACT-01~ACT-NN", "确保高危阻塞条款与顽固惯犯条款置顶处置"),
    ("R-08", "交付工作簿7表与口径校验",
     "交付《2026国内OEM_ODM采购合同条款核验报告.xlsx》含7张相互勾稽的工作表：汇总指标、8家合同核验总览与签署建议、逐条条款核验明细、偏离条款整改清单、财务口径与风险敞口测算、供应商历史惯性模式对照、品类线与风险维度交叉统计；关键汇总须采用真实Excel公式（SUM/COUNTIFS/SUMIFS/IF/ROUND/MAX）。",
     "7个Sheet齐全、公式与数值双自洽", "全表CNY口径，零美元/跨境贸易术语混入"),
]
write_sheet_table(
    ws5, 4,
    ["规则编号", "规则名称", "公式、阈值与判定口径", "输出字段", "控制目标"],
    RULES_DEF,
    widths=[10, 26, 68, 28, 30],
)

ws5_ac = wb5.create_sheet("验收标准AC01_08")
write_title(ws5_ac, "交付物核验验收标准（AC-01~AC-08）", 4)
AC_DEF = [
    ("AC-01", "全量条款覆盖守恒", "8份合同×18条款=144条全覆盖；一致数+偏离数=144；弱化+加严+缺失+冲突+超标=总偏离数。", "144条零漏行"),
    ("AC-02", "品类法定合规区分", "有机棉睡袋线准确核验GB 31701 A类+GOTS/OCS；敏肌洗护线准确核验儿童化妆品小金盾备案与75%剩余效期红线。", "双品类合规红线零混用"),
    ("AC-03", "税票与运费还原精准", "准确识别SUP-02不含税、SUP-04 3%普票、SUP-06冲突附注及3家EXW自提运费，并完成等效13%专票到仓金额重算。", "税差与运费误差<=0.01元"),
    ("AC-04", "资金与违约敞口公式复算", "实际加权账期、账期资金差异（含SUP-08负值节约）、延误违约保障缺口及敞口合计与R-05公式严格一致。", "Excel公式与缓存数值完全一致"),
    ("AC-05", "机械签署结论零失误", "按R-04严格输出不予签署/有条件签署/直接签署，重点核查SUP-02/04单一税票高风险不误杀、SUP-01/05/06阻断条款全拦截。", "8家合同结论100%匹配R-04"),
    ("AC-06", "占优加严条款识别与锁优", "准确将9项加严条款识别为低风险-占优型并列入「锁优保留」，不得错判为负向弱化或要求供应商改回。", "9项加严零误判"),
    ("AC-07", "历史惯性模式对照闭环", "准确计算附件04中3/3(100%)与2/3(66.7%)历史惯犯条款及纠偏项，并与2026草案整改关联。", "24条历史快照完整映射"),
    ("AC-08", "交付物7表与文档同步", "交付物7个Sheet结构齐全、Excel公式生效，且正文数字与工作簿100%同源一致。", "全链路零数值矛盾"),
]
write_sheet_table(ws5_ac, 3, ["验收ID", "核验维度", "具体验收要求", "通过标准"], AC_DEF, widths=[10, 24, 60, 30])
p_att5 = os.path.join(ATT, "附件05_条款核验规则与签署整改标准.xlsx")
wb5.save(p_att5)


# ============ 7. 从落盘的 5 份附件独立回读并执行 R-01 ~ R-07 全链路计算 ============
w1_d = openpyxl.load_workbook(p_att1, data_only=True)
w2_d = openpyxl.load_workbook(p_att2, data_only=True)
w3_d = openpyxl.load_workbook(p_att3, data_only=True)
w4_d = openpyxl.load_workbook(p_att4, data_only=True)

c_disk_rows = list(w1_d["8家代工厂合同台账"].iter_rows(min_row=5, values_only=True))
cl_disk_rows = list(w2_d["草案条款清单_144条"].iter_rows(min_row=5, values_only=True))
st_disk_rows = list(w3_d["标准合同模板ST01_18"].iter_rows(min_row=5, values_only=True))
h_disk_rows = list(w4_d["历史合同偏离台账_24份"].iter_rows(min_row=5, values_only=True))

assert len(c_disk_rows) == 8
assert len(cl_disk_rows) == 144
assert len(st_disk_rows) == 18
assert len(h_disk_rows) == 24

# 构建历史偏离查找表：(sup_id, cl_id) -> 历史偏离次数(0~3)
hist_cnt = defaultdict(int)
hist_late_by_sup = defaultdict(int)
hist_qc_by_sup = defaultdict(int)
for hr in h_disk_rows:
    sid, _, _, _, _, late_b, qc_e, cls_str, _, _ = hr
    hist_late_by_sup[sid] += int(late_b)
    hist_qc_by_sup[sid] += int(qc_e)
    if cls_str and cls_str != "无核心偏离":
        for cl in [x.strip() for x in cls_str.split(",") if x.strip()]:
            hist_cnt[(sid, cl)] += 1

std_bench_map = {r[1]: (r[5], r[6]) for r in st_disk_rows}

# 逐条核验 144 条条款（完全基于附件02落盘数据与 R-02/R-03/R-06 计算）
CLAUSE_RESULTS = []
for row in cl_disk_rows:
    seq_no, cid, sid, sname, pline, cl_id, st_id, dim, cname, draft_txt, param_str, rule_tag = row
    dev_type, risk_lvl = RULE_TAG_MAP[rule_tag]
    is_aligned = (dev_type == "一致")
    judgement = "一致" if is_aligned else "偏离"

    # 获取整改动作与建议
    devs_dict = DEVIATIONS_RAW.get(cid, {})
    advice = devs_dict[cl_id][3] if cl_id in devs_dict else "保持标准文本，无需整改"

    if is_aligned:
        rect_cat = "无需整改"
    elif risk_lvl == "高":
        rect_cat = "必改项"
    elif risk_lvl == "中":
        rect_cat = "应改项"
    elif dev_type == "加严":
        rect_cat = "锁优保留"
    else:
        rect_cat = "建议改"

    # 历史惯性判定 (R-06)
    is_tracked = cl_id in HIST_TRACKED
    hc = hist_cnt[(sid, cl_id)] if is_tracked else 0
    if not is_tracked:
        inertia_flag = "非追踪常规项"
        is_sys_inertia = False
    elif not is_aligned and dev_type != "加严":
        if hc >= 2:
            inertia_flag = f"系统性惯性偏离({hc}/3={hc/3*100:.1f}%)"
            is_sys_inertia = True
        else:
            inertia_flag = f"偶发/新增试探({hc}/3)"
            is_sys_inertia = False
    else:
        if hc >= 2:
            inertia_flag = f"历史惯性已纠偏({hc}/3->达标)"
        else:
            inertia_flag = f"持续合规一致({hc}/3)"
        is_sys_inertia = False

    std_txt, std_bench = std_bench_map[cl_id]
    CLAUSE_RESULTS.append({
        "seq": seq_no, "cid": cid, "sid": sid, "sname": sname, "pline": pline,
        "cl_id": cl_id, "st_id": st_id, "dim": dim, "cname": cname,
        "draft_txt": draft_txt, "std_bench": std_bench,
        "judgement": judgement, "dev_type": dev_type, "risk_lvl": risk_lvl,
        "hist_cnt": hc, "is_tracked": is_tracked, "inertia_flag": inertia_flag,
        "is_sys_inertia": is_sys_inertia, "rect_cat": rect_cat, "advice": advice,
    })

# 逐合同执行 R-01 / R-04 / R-05 财务与签署结论复算
CONTRACT_RESULTS = []
for idx, cr in enumerate(c_disk_rows, 1):
    (cid, sid, sname, origin, pline, mode, skus, qty, draft_amt,
     tax_basis, deliv_basis, unit_fr, pre_pct, pay_days, lead_days,
     pen_rate, pen_cap, qc_note, obs_note) = cr

    qty_i = int(qty)
    amt_d = d2(draft_amt)
    ufr_d = d2(unit_fr)
    pre_d = Decimal(str(pre_pct))
    pay_i = int(pay_days)
    lead_i = int(lead_days)
    pr_d = Decimal(str(pen_rate))
    pc_d = Decimal(str(pen_cap))

    # R-01 税制与运费还原
    if tax_basis == "不含税报价":
        tax_adj = (amt_d * VAT_STD).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        conflict_tax_exp = Decimal("0.00")
    elif tax_basis == "含3%普票":
        tax_adj = (amt_d / Decimal("1.13") * VAT_STD).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        conflict_tax_exp = Decimal("0.00")
    elif "冲突" in tax_basis:
        tax_adj = Decimal("0.00")
        conflict_tax_exp = (amt_d / Decimal("1.13") * VAT_STD).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    else:
        tax_adj = Decimal("0.00")
        conflict_tax_exp = Decimal("0.00")

    if deliv_basis == "EXW自提":
        fr_adj = (Decimal(qty_i) * ufr_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    else:
        fr_adj = Decimal("0.00")

    std_amt = amt_d + tax_adj + fr_adj

    # R-05 账期与违约敞口
    weighted_days = ((Decimal("1") - pre_d) * Decimal(pay_i) - pre_d * Decimal(lead_i)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    fin_diff = (std_amt * (Decimal(STD_CREDIT_DAYS) - weighted_days) / Decimal("365") * ANNUAL_RATE).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    eff_pen_10d = min(Decimal("10") * pr_d, pc_d)
    if eff_pen_10d < Decimal("0.03"):
        pen_gap = (std_amt * Decimal("0.15") * (Decimal("0.03") - eff_pen_10d)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    else:
        pen_gap = Decimal("0.00")

    total_risk_exp = tax_adj + fr_adj + max(Decimal("0.00"), fin_diff) + pen_gap
    fin_saving = max(Decimal("0.00"), -fin_diff)

    # 聚合合同条款统计
    c_clauses = [x for x in CLAUSE_RESULTS if x["cid"] == cid]
    cnt_aligned = sum(1 for x in c_clauses if x["judgement"] == "一致")
    cnt_dev = sum(1 for x in c_clauses if x["judgement"] == "偏离")
    cnt_high = sum(1 for x in c_clauses if x["risk_lvl"] == "高")
    cnt_mid = sum(1 for x in c_clauses if x["risk_lvl"] == "中")
    cnt_low_neg = sum(1 for x in c_clauses if x["risk_lvl"] == "低" and x["dev_type"] != "加严")
    cnt_strict = sum(1 for x in c_clauses if x["dev_type"] == "加严")
    cnt_conflict = sum(1 for x in c_clauses if x["dev_type"] == "冲突")
    cnt_sys_inertia = sum(1 for x in c_clauses if x["is_sys_inertia"])
    has_blocking_high = any(x["risk_lvl"] == "高" and x["cl_id"] in AUTO_REJECT_CLAUSES for x in c_clauses)

    # R-04 机械签署结论判定
    if cnt_high >= 2 or has_blocking_high or cnt_conflict >= 1:
        verdict = "不予签署（退回重拟）"
        verdict_rank = 0
    elif cnt_high == 1 or cnt_mid >= 3:
        verdict = "有条件签署（限期补正后签）"
        verdict_rank = 1
    else:
        verdict = "直接签署（建议锁优）"
        verdict_rank = 2

    must_fix = [f"{x['cl_id']}{x['cname']}" for x in c_clauses if x["rect_cat"] == "必改项"]
    should_fix = [f"{x['cl_id']}{x['cname']}" for x in c_clauses if x["rect_cat"] == "应改项"]
    minor_fix = [f"{x['cl_id']}{x['cname']}" for x in c_clauses if x["rect_cat"] == "建议改"]
    lock_in = [f"{x['cl_id']}{x['cname']}" for x in c_clauses if x["rect_cat"] == "锁优保留"]

    CONTRACT_RESULTS.append({
        "idx": idx, "cid": cid, "sid": sid, "sname": sname, "origin": origin, "pline": pline,
        "mode": mode, "skus": skus, "qty": qty_i, "draft_amt": float(amt_d),
        "tax_basis": tax_basis, "deliv_basis": deliv_basis, "unit_fr": float(ufr_d),
        "pre_pct": float(pre_d), "pay_days": pay_i, "lead_days": lead_i,
        "pen_rate": float(pr_d), "pen_cap": float(pc_d), "inertia_profile": obs_note,
        "tax_adj": float(tax_adj), "fr_adj": float(fr_adj), "std_amt": float(std_amt),
        "weighted_days": float(weighted_days), "fin_diff": float(fin_diff),
        "fin_saving": float(fin_saving), "pen_gap": float(pen_gap),
        "total_risk_exp": float(total_risk_exp), "conflict_tax_exp": float(conflict_tax_exp),
        "cnt_aligned": cnt_aligned, "cnt_dev": cnt_dev, "cnt_high": cnt_high,
        "cnt_mid": cnt_mid, "cnt_low_neg": cnt_low_neg, "cnt_strict": cnt_strict,
        "cnt_sys_inertia": cnt_sys_inertia, "verdict": verdict, "verdict_rank": verdict_rank,
        "must_fix": "；".join(must_fix) if must_fix else "无",
        "should_fix": "；".join(should_fix) if should_fix else "无",
        "minor_fix": "；".join(minor_fix) if minor_fix else "无",
        "lock_in": "；".join(lock_in) if lock_in else "无",
        "hist_late_3y": hist_late_by_sup[sid], "hist_qc_3y": hist_qc_by_sup[sid],
    })

VERDICT_MAP = {c["cid"]: c["verdict_rank"] for c in CONTRACT_RESULTS}
RECT_RANK = {"必改项": 0, "应改项": 1, "建议改": 2, "锁优保留": 3}

# R-07 偏离条款整改清单确定性排序
RECT_LIST = [x for x in CLAUSE_RESULTS if x["judgement"] == "偏离"]
RECT_LIST.sort(key=lambda x: (
    RECT_RANK[x["rect_cat"]],
    VERDICT_MAP[x["cid"]],
    0 if x["is_sys_inertia"] else 1,
    x["cid"],
    x["cl_id"],
))
for i, r in enumerate(RECT_LIST, 1):
    r["act_id"] = f"ACT-{i:02d}"


# ============ 8. 全局汇总指标（严格自下而上计算） ============
tot_clauses = len(CLAUSE_RESULTS)
tot_aligned = sum(1 for x in CLAUSE_RESULTS if x["judgement"] == "一致")
tot_dev = sum(1 for x in CLAUSE_RESULTS if x["judgement"] == "偏离")
dev_type_cnt = {t: sum(1 for x in CLAUSE_RESULTS if x["dev_type"] == t)
                for t in ["一致", "弱化", "超标", "缺失", "冲突", "加严"]}
risk_cnt = {r: sum(1 for x in CLAUSE_RESULTS if x["risk_lvl"] == r)
            for r in ["高", "中", "低", "无风险"]}
rect_cnt = {k: sum(1 for x in RECT_LIST if x["rect_cat"] == k)
            for k in ["必改项", "应改项", "建议改", "锁优保留"]}
verdict_cnt = {v: sum(1 for c in CONTRACT_RESULTS if c["verdict"] == v)
               for v in ["不予签署（退回重拟）", "有条件签署（限期补正后签）", "直接签署（建议锁优）"]}

tot_qty = sum(c["qty"] for c in CONTRACT_RESULTS)
tot_draft_amt = sum2(c["draft_amt"] for c in CONTRACT_RESULTS)
tot_tax_adj = sum2(c["tax_adj"] for c in CONTRACT_RESULTS)
tot_fr_adj = sum2(c["fr_adj"] for c in CONTRACT_RESULTS)
tot_std_amt = sum2(c["std_amt"] for c in CONTRACT_RESULTS)
tot_fin_diff_pos = sum2(max(0.0, c["fin_diff"]) for c in CONTRACT_RESULTS)
tot_fin_saving = sum2(c["fin_saving"] for c in CONTRACT_RESULTS)
tot_fin_diff_net = sum2(c["fin_diff"] for c in CONTRACT_RESULTS)
tot_pen_gap = sum2(c["pen_gap"] for c in CONTRACT_RESULTS)
tot_risk_exp = sum2(c["total_risk_exp"] for c in CONTRACT_RESULTS)
tot_conflict_tax_exp = sum2(c["conflict_tax_exp"] for c in CONTRACT_RESULTS)
tot_sys_inertia = sum(1 for x in CLAUSE_RESULTS if x["is_sys_inertia"])
tot_corrected_inertia = sum(1 for x in CLAUSE_RESULTS if "已纠偏" in x["inertia_flag"])


# ============ 9. 生成 7-Sheet 交付工作簿（含真实 Excel 公式与缓存写入） ============
wb_del = openpyxl.Workbook()
fcache = {}

# --- Sheet 1: 汇总指标 ---
ws1_d = wb_del.active
ws1_d.title = "汇总指标"
write_title(ws1_d, f"棉朵BloomBaby 2026 国内 OEM/ODM 采购合同条款核验核心指标（基准日 {ASOF}，CNY口径）", 4)
put_note(ws1_d, 2, "全部计数与金额均由公式动态引用明细工作表生成；税制及交付统一还原至「含13%增值税专票+DDP买方指定国内仓」标准口径。", 4)
s1_rows = [
    ["待核验框架合同总数", ("=COUNTA('8家合同核验总览与签署建议'!A4:A11)", 8), "有机棉睡袋线4家（SUP-01~04）+ 敏肌洗护线4家（SUP-05~08）"],
    ["核验条款总单元数", ("=COUNTA('逐条条款核验明细'!A4:A147)", tot_clauses), "8份合同 × 18条标准模板（CL-01~CL-18 对照 ST-01~ST-18）"],
    ["一致条款数", ("=COUNTIF('逐条条款核验明细'!L4:L147,\"一致\")", tot_aligned), f"占全量 {pct(tot_aligned, tot_clauses)}"],
    ["偏离条款总数", ("=COUNTIF('逐条条款核验明细'!L4:L147,\"偏离\")", tot_dev), f"占全量 {pct(tot_dev, tot_clauses)}"],
    ["高风险偏离条款数", ("=COUNTIF('逐条条款核验明细'!N4:N147,\"高\")", risk_cnt["高"]), "对应整改「必改项」，含法定合规/税负/召回/IP/冲突红线"],
    ["中风险偏离条款数", ("=COUNTIF('逐条条款核验明细'!N4:N147,\"中\")", risk_cnt["中"]), "对应整改「应改项」，含EXW运费/短账期/交期超标/违约缩水等"],
    ["低风险偏离条款数（含加严占优）", ("=COUNTIF('逐条条款核验明细'!N4:N147,\"低\")", risk_cnt["低"]), f"其中负向「建议改」{rect_cnt['建议改']}条 + 占优「加严锁优」{rect_cnt['锁优保留']}条"],
    ["不予签署（退回重拟）合同数", ("=COUNTIF('8家合同核验总览与签署建议'!L4:L11,\"不予签署（退回重拟）\")", verdict_cnt["不予签署（退回重拟）"]), "HT-2026-OEM-01 / OEM-05 / OEM-06"],
    ["有条件签署（限期补正）合同数", ("=COUNTIF('8家合同核验总览与签署建议'!L4:L11,\"有条件签署（限期补正后签）\")", verdict_cnt["有条件签署（限期补正后签）"]), "HT-2026-OEM-02 / OEM-04 / OEM-07"],
    ["直接签署（建议锁优）合同数", ("=COUNTIF('8家合同核验总览与签署建议'!L4:L11,\"直接签署（建议锁优）\")", verdict_cnt["直接签署（建议锁优）"]), "HT-2026-OEM-03 / OEM-08"],
    ["8份合同草案金额合计（CNY）", ("='财务口径与风险敞口测算'!F12", tot_draft_amt), "含部分不含税、3%普票与EXW自提混合口径"],
    ["税制还原补差额合计（CNY）", ("='财务口径与风险敞口测算'!H12", tot_tax_adj), "不含税加13%（SUP-02）+ 3%普票进项税损失（SUP-04）"],
    ["EXW自提运费还原合计（CNY）", ("='财务口径与风险敞口测算'!I12", tot_fr_adj), "SUP-02 / SUP-04 / SUP-06 三家EXW自提干线运费"],
    ["统一含13%专票DDP等效总额（CNY）", ("='财务口径与风险敞口测算'!J12", tot_std_amt), "草案总额 + 税制补差 + EXW运费还原"],
    ["账期资金占款净差异（CNY）", ("='财务口径与风险敞口测算'!Q12", tot_fin_diff_net), f"新增占用¥{tot_fin_diff_pos:,.2f} - SUP-08 75天账期节约¥{tot_fin_saving:,.2f}"],
    ["延误违约保障缺口合计（CNY）", ("='财务口径与风险敞口测算'!R12", tot_pen_gap), "按旺季15%货值逾期10天对比标准3.00%赔付保障缺口"],
    ["可量化综合财务风控敞口（CNY）", ("='财务口径与风险敞口测算'!S12", tot_risk_exp), "税制补差 + 运费还原 + 正向账期占用 + 延误违约保障缺口（另含SUP-06冲突潜在税险）"],
    ["潜在冲突税务敞口（CNY）", ("='财务口径与风险敞口测算'!T12", tot_conflict_tax_exp), "SUP-06 CL-01主表写13%专票而附注允许开普票不减价导致的潜在税差"],
    ["系统性惯性偏离条款数（惯犯）", ("=COUNTIF('偏离条款整改清单'!L4:L64,\"系统性惯性偏离*\")", tot_sys_inertia), f"近3年偏离>=2/3且2026仍复发（另识别{tot_corrected_inertia}项历史惯性已纠偏）"],
]
write_sheet_table(
    ws1_d, 3, ["核心指标", "公式计算值", "口径与结构说明"], s1_rows,
    widths=[34, 22, 66], fmts={2: "#,##0.00"}, formula_cache=fcache, sheet_name="汇总指标"
)
# 前10行计数及末行整数用整数格式覆盖
for r_i in [4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 22]:
    ws1_d.cell(row=r_i, column=2).number_format = "#,##0"

# --- Sheet 2: 8家合同核验总览与签署建议 ---
ws2_d = wb_del.create_sheet("8家合同核验总览与签署建议")
write_title(ws2_d, "2026 年度 8 家国内 OEM/ODM 框架合同条款核验总览与机械签署结论（依据附件05 R-04）", 17)
s2_rows = []
for c in CONTRACT_RESULTS:
    r = 3 + c["idx"]
    cid = c["cid"]
    # 注意引用 Sheet 3（逐条条款核验明细 第4~147行）
    f_aln = f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$L$4:$L$147, \"一致\")"
    f_dev = f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$L$4:$L$147, \"偏离\")"
    f_hi = f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$N$4:$N$147, \"高\")"
    f_mi = f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$N$4:$N$147, \"中\")"
    f_ln = f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$N$4:$N$147, \"低\", '逐条条款核验明细'!$M$4:$M$147, \"<>加严\")"
    f_st = f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$M$4:$M$147, \"加严\")"
    f_in = f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$P$4:$P$147, \"系统性惯性偏离*\")"
    # 含一票否决（CL-06/09/15高风险）或冲突的机械签署公式
    f_blk = (f"=COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$N$4:$N$147, \"高\", '逐条条款核验明细'!$F$4:$F$147, \"CL-06\")"
             f"+COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$N$4:$N$147, \"高\", '逐条条款核验明细'!$F$4:$F$147, \"CL-09\")"
             f"+COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$N$4:$N$147, \"高\", '逐条条款核验明细'!$F$4:$F$147, \"CL-15\")"
             f"+COUNTIFS('逐条条款核验明细'!$B$4:$B$147, A{r}, '逐条条款核验明细'!$M$4:$M$147, \"冲突\")")
    blk_val = sum(1 for x in CLAUSE_RESULTS if x["cid"] == cid and ((x["risk_lvl"] == "高" and x["cl_id"] in AUTO_REJECT_CLAUSES) or x["dev_type"] == "冲突"))
    f_verd = f"=IF(OR(G{r}>=2, K{r}>=1), \"不予签署（退回重拟）\", IF(OR(G{r}=1, H{r}>=3), \"有条件签署（限期补正后签）\", \"直接签署（建议锁优）\"))"
    s2_rows.append([
        cid, c["sid"], c["sname"], c["pline"],
        (f_aln, c["cnt_aligned"]), (f_dev, c["cnt_dev"]),
        (f_hi, c["cnt_high"]), (f_mi, c["cnt_mid"]),
        (f_ln, c["cnt_low_neg"]), (f_st, c["cnt_strict"]),
        (f_blk, blk_val), (f_verd, c["verdict"]),
        (f_in, c["cnt_sys_inertia"]), c["must_fix"], c["should_fix"], c["lock_in"], c["inertia_profile"]
    ])
# 合计行（第12行）
s2_rows.append([
    "合计", "8家", "全品类合计", "睡袋4+洗护4",
    ("=SUM(E4:E11)", tot_aligned), ("=SUM(F4:F11)", tot_dev),
    ("=SUM(G4:G11)", risk_cnt["高"]), ("=SUM(H4:H11)", risk_cnt["中"]),
    ("=SUM(I4:I11)", rect_cnt["建议改"]), ("=SUM(J4:J11)", rect_cnt["锁优保留"]),
    ("=SUM(K4:K11)", sum(1 for x in CLAUSE_RESULTS if ((x["risk_lvl"] == "高" and x["cl_id"] in AUTO_REJECT_CLAUSES) or x["dev_type"] == "冲突"))),
    f"拒签{verdict_cnt['不予签署（退回重拟）']}/有条件{verdict_cnt['有条件签署（限期补正后签）']}/直签{verdict_cnt['直接签署（建议锁优）']}",
    ("=SUM(M4:M11)", tot_sys_inertia), "-", "-", "-", "-"
])
write_sheet_table(
    ws2_d, 3,
    ["合同编号", "供应商ID", "供应商名称", "品类线", "一致数", "偏离数", "高风险", "中风险",
     "低风险(负向)", "加严(占优)", "阻塞/冲突触发", "机械签署结论", "惯犯条款数",
     "必改项清单（高风险）", "应改项清单（中风险）", "锁优保留清单（加严）", "供应商惯性模式画像"],
    s2_rows,
    widths=[16, 10, 26, 14, 8, 8, 8, 8, 12, 10, 12, 24, 11, 34, 38, 30, 30],
    fmts={5: "0", 6: "0", 7: "0", 8: "0", 9: "0", 10: "0", 11: "0", 13: "0"},
    bold_last=True, formula_cache=fcache, sheet_name="8家合同核验总览与签署建议"
)

# --- Sheet 3: 逐条条款核验明细 (144 rows) ---
ws3_d = wb_del.create_sheet("逐条条款核验明细")
write_title(ws3_d, "2026 年度 8 家 OEM/ODM 框架采购合同逐条条款核验明细（8份×18条 = 144条全覆盖）", 18)
s3_rows = []
for x in CLAUSE_RESULTS:
    s3_rows.append([
        x["seq"], x["cid"], x["sid"], x["sname"], x["pline"], x["cl_id"], x["st_id"],
        x["dim"], x["cname"], x["draft_txt"], x["std_bench"], x["judgement"],
        x["dev_type"], x["risk_lvl"], x["hist_cnt"], x["inertia_flag"], x["rect_cat"], x["advice"]
    ])
write_sheet_table(
    ws3_d, 3,
    ["序号", "合同编号", "供应商ID", "供应商名称", "品类线", "条款编号", "对应标准", "条款维度", "条款名称",
     "草案条款摘要", "标准模板基准", "判定结果", "偏离类型", "风险等级", "近3年偏离次数",
     "历史惯性判定", "整改分类", "整改或锁优建议"],
    s3_rows,
    widths=[6, 16, 9, 26, 13, 8, 8, 9, 22, 46, 26, 8, 8, 8, 12, 22, 10, 44],
    fmts={1: "0", 15: "0"}
)

# --- Sheet 4: 偏离条款整改清单 (61 rows sorted by R-07) ---
ws4_d = wb_del.create_sheet("偏离条款整改清单")
write_title(ws4_d, f"2026 年度采购合同偏离条款整改与锁优清单（共 {len(RECT_LIST)} 项，按附件05 R-07 优先级排序）", 14)
s4_rows = []
for r in RECT_LIST:
    s4_rows.append([
        r["act_id"], r["rect_cat"], r["risk_lvl"], r["dev_type"],
        r["cid"], r["sname"], CONTRACT_MAP[r["cid"]][4],
        [c["verdict"] for c in CONTRACT_RESULTS if c["cid"] == r["cid"]][0],
        r["cl_id"], r["cname"], r["std_bench"], r["inertia_flag"], r["draft_txt"], r["advice"]
    ])
r4_end = write_sheet_table(
    ws4_d, 3,
    ["行动编号", "整改优先级分类", "风险等级", "偏离类型", "合同编号", "供应商名称", "品类线",
     "所属合同签署结论", "条款编号", "条款名称", "标准模板基准", "历史惯性判定", "草案偏离摘要", "具体整改/锁优操作"],
    s4_rows,
    widths=[9, 13, 8, 8, 16, 26, 13, 22, 8, 22, 24, 22, 44, 44],
)
r4_sum = r4_end + 2
r4_s = r4_sum + 2
r4_e = r4_sum + 5
ws4_d.cell(row=r4_sum, column=1, value=f"分整改动作优先级汇总（与总偏离{len(RECT_LIST)}条守恒）").font = SECT_FONT
rect_sum_rows = [
    ["必改项", (f"=COUNTIF(B4:B{r4_end},\"必改项\")", rect_cnt["必改项"]), "对应所有高风险偏离，未完成书面修订绝对不可放行签署"],
    ["应改项", (f"=COUNTIF(B4:B{r4_end},\"应改项\")", rect_cnt["应改项"]), "对应中风险偏离，须通过正式文本修订或补充协议落地"],
    ["建议改", (f"=COUNTIF(B4:B{r4_end},\"建议改\")", rect_cnt["建议改"]), "对应负向低风险程序微调，可附签署备忘录同步对齐"],
    ["锁优保留", (f"=COUNTIF(B4:B{r4_end},\"锁优保留\")", rect_cnt["锁优保留"]), "对应卖方主动「加严」对我方占优条款，签约锁入终稿防止撤回"],
    ["偏离行动总计", (f"=SUM(B{r4_s}:B{r4_e})", len(RECT_LIST)), "必改+应改+建议改+锁优保留 = 全部偏离条款总数"],
]
write_sheet_table(
    ws4_d, r4_sum + 1, ["动作类别", "条款数量", "谈判执行要求"], rect_sum_rows,
    fmts={2: "0"}, bold_last=True, formula_cache=fcache, sheet_name="偏离条款整改清单"
)

# --- Sheet 5: 财务口径与风险敞口测算 ---
ws5_d = wb_del.create_sheet("财务口径与风险敞口测算")
write_title(ws5_d, "8 家代工厂 13%增值税专票还原、EXW运费还原、账期资金与违约保障敞口测算（CNY口径，含公式）", 20)
put_note(ws5_d, 2, "公式基准：年化资金成本=4.80%，标准账期=60天；延误违约保障缺口按旺季15%货值逾期10天对比标准3.00%赔付率计算；负向账期资金差代表75天账期带来的融资净节约。", 20)
s5_rows = []
for c in CONTRACT_RESULTS:
    r = 3 + c["idx"]
    f_tax = f"=IF(D{r}=\"不含税报价\",ROUND(F{r}*0.13,2),IF(D{r}=\"含3%普票\",ROUND(F{r}/1.13*0.13,2),0))"
    f_fr = f"=IF(E{r}=\"EXW自提\",ROUND(C{r}*G{r},2),0)"
    f_std = f"=F{r}+H{r}+I{r}"
    f_wd = f"=ROUND((1-K{r})*L{r}-K{r}*M{r},2)"
    f_fin = f"=ROUND(J{r}*(60-N{r})/365*0.048,2)"
    f_pg = f"=MAX(0,ROUND(J{r}*0.15*(0.03-MIN(10*O{r},P{r})),2))"
    f_exp = f"=H{r}+I{r}+MAX(0,Q{r})+R{r}"
    f_ctax = f"=IF(ISNUMBER(SEARCH(\"冲突\",D{r})),ROUND(F{r}/1.13*0.13,2),0)"
    s5_rows.append([
        c["cid"], c["sname"], c["qty"], c["tax_basis"], c["deliv_basis"],
        c["draft_amt"], c["unit_fr"],
        (f_tax, c["tax_adj"]), (f_fr, c["fr_adj"]), (f_std, c["std_amt"]),
        c["pre_pct"], c["pay_days"], c["lead_days"],
        (f_wd, c["weighted_days"]), c["pen_rate"], c["pen_cap"],
        (f_fin, c["fin_diff"]), (f_pg, c["pen_gap"]),
        (f_exp, c["total_risk_exp"]), (f_ctax, c["conflict_tax_exp"])
    ])
# 合计行 (Row 12)
s5_rows.append([
    "合计/均值", "8家代工厂汇总",
    ("=SUM(C4:C11)", tot_qty), "多税制混合", "DDP/EXW混合",
    ("=SUM(F4:F11)", tot_draft_amt), ("=AVERAGE(G4:G11)", f2(sum(c["unit_fr"] for c in CONTRACT_RESULTS) / 8)),
    ("=SUM(H4:H11)", tot_tax_adj), ("=SUM(I4:I11)", tot_fr_adj), ("=SUM(J4:J11)", tot_std_amt),
    ("=AVERAGE(K4:K11)", round(sum(c["pre_pct"] for c in CONTRACT_RESULTS) / 8, 4)),
    ("=AVERAGE(L4:L11)", round(sum(c["pay_days"] for c in CONTRACT_RESULTS) / 8, 2)),
    ("=AVERAGE(M4:M11)", round(sum(c["lead_days"] for c in CONTRACT_RESULTS) / 8, 2)),
    ("=AVERAGE(N4:N11)", round(sum(c["weighted_days"] for c in CONTRACT_RESULTS) / 8, 2)),
    ("=AVERAGE(O4:O11)", round(sum(c["pen_rate"] for c in CONTRACT_RESULTS) / 8, 5)),
    ("=AVERAGE(P4:P11)", round(sum(c["pen_cap"] for c in CONTRACT_RESULTS) / 8, 4)),
    ("=SUM(Q4:Q11)", tot_fin_diff_net), ("=SUM(R4:R11)", tot_pen_gap),
    ("=SUM(S4:S11)", tot_risk_exp), ("=SUM(T4:T11)", tot_conflict_tax_exp),
])
write_sheet_table(
    ws5_d, 3,
    ["合同编号", "供应商名称", "年度采购量", "草案税票口径", "草案交付口径", "草案合同金额(CNY)", "单件标准运费",
     "税制还原差额(CNY)", "EXW运费还原额(CNY)", "等效13%专票DDP总额(CNY)", "预付比例", "尾款账期(天)", "交期(天)",
     "实际加权账期(天)", "日违约金率", "违约金上限", "账期资金成本差异(CNY)", "延误违约保障缺口(CNY)",
     "可量化风控敞口合计(CNY)", "潜在冲突税务敞口(CNY)"],
    s5_rows,
    widths=[16, 26, 12, 18, 13, 16, 11, 16, 16, 18, 10, 11, 9, 14, 11, 10, 16, 16, 18, 16],
    fmts={3: "#,##0", 6: "#,##0.00", 7: "0.00", 8: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00",
          11: "0.0%", 12: "0.0", 13: "0.0", 14: "0.00", 15: "0.00%", 16: "0.0%",
          17: "#,##0.00", 18: "#,##0.00", 19: "#,##0.00", 20: "#,##0.00"},
    bold_last=True, formula_cache=fcache, sheet_name="财务口径与风险敞口测算"
)

# --- Sheet 6: 供应商历史惯性模式对照 ---
ws6_d = wb_del.create_sheet("供应商历史惯性模式对照")
write_title(ws6_d, "8 家代工厂 2023-2025 历史条款偏离惯性与 2026 复发对照分析", 11)
s6_rows = []
for idx, c in enumerate(CONTRACT_RESULTS, 1):
    sid = c["sid"]
    sys_list = [f"{x['cl_id']}({x['hist_cnt']}/3)" for x in CLAUSE_RESULTS if x["cid"] == c["cid"] and x["is_sys_inertia"]]
    corr_list = [f"{x['cl_id']}({x['hist_cnt']}/3)" for x in CLAUSE_RESULTS if x["cid"] == c["cid"] and "已纠偏" in x["inertia_flag"]]
    new_list = [x["cl_id"] for x in CLAUSE_RESULTS if x["cid"] == c["cid"] and "偶发/新增试探" in x["inertia_flag"]]
    s6_rows.append([
        sid, c["sname"], c["pline"], c["verdict"], c["hist_late_3y"], c["hist_qc_3y"],
        len(sys_list), "；".join(sys_list) if sys_list else "无",
        "；".join(corr_list) if corr_list else "无",
        "；".join(new_list) if new_list else "无",
        c["inertia_profile"]
    ])
r6_end = write_sheet_table(
    ws6_d, 3,
    ["供应商ID", "供应商名称", "品类线", "2026签署结论", "3年累计延误批", "3年质量异常数",
     "2026系统性惯犯数", "系统性惯犯条款清单(>=2/3且复发)", "历史惯性已纠偏项", "偶发/新增试探项", "惯性模式画像"],
    s6_rows,
    widths=[10, 26, 13, 22, 13, 13, 14, 34, 24, 20, 30],
    fmts={5: "0", 6: "0", 7: "0"}
)
r6_t2 = r6_end + 2
ws6_d.cell(row=r6_t2, column=1, value="2026 系统性惯性偏离明细清单（历史>=2/3次偏离且本届合同再次出现）").font = SECT_FONT
sys_inertia_rows = []
for x in CLAUSE_RESULTS:
    if x["is_sys_inertia"]:
        sys_inertia_rows.append([
            x["sid"], x["sname"], x["cid"], x["cl_id"], x["cname"],
            x["hist_cnt"], f"{x['hist_cnt']}/3={x['hist_cnt']/3*100:.1f}%",
            x["dev_type"], x["risk_lvl"], x["rect_cat"], x["advice"]
        ])
write_sheet_table(
    ws6_d, r6_t2 + 1,
    ["供应商ID", "供应商名称", "合同编号", "条款编号", "条款名称", "近3年偏离次数", "历史偏离频率",
     "2026偏离类型", "风险等级", "整改分类", "硬性锁死策略"],
    sys_inertia_rows,
    widths=[10, 26, 16, 9, 22, 13, 14, 10, 8, 10, 44],
    fmts={6: "0"}
)

# --- Sheet 7: 品类线与风险维度交叉统计 ---
ws7_d = wb_del.create_sheet("品类线与风险维度交叉统计")
write_title(ws7_d, "有机棉睡袋线 vs 敏肌洗护线及四大条款维度交叉统计（全表公式勾稽）", 11)

# 表1：品类线横向对比（Row 4-6）
pline_rows = []
for idx, pl in enumerate(["有机棉睡袋线", "敏肌洗护线"], 4):
    pc_c = [c for c in CONTRACT_RESULTS if c["pline"] == pl]
    pc_cl = [x for x in CLAUSE_RESULTS if x["pline"] == pl]
    f_cnt = f"=COUNTIF('8家合同核验总览与签署建议'!$D$4:$D$11, A{idx})"
    f_da = f"=SUMIFS('财务口径与风险敞口测算'!$F$4:$F$11, '8家合同核验总览与签署建议'!$D$4:$D$11, A{idx})"
    f_sa = f"=SUMIFS('财务口径与风险敞口测算'!$J$4:$J$11, '8家合同核验总览与签署建议'!$D$4:$D$11, A{idx})"
    f_re = f"=SUMIFS('财务口径与风险敞口测算'!$S$4:$S$11, '8家合同核验总览与签署建议'!$D$4:$D$11, A{idx})"
    f_ct = f"=SUMIFS('财务口径与风险敞口测算'!$T$4:$T$11, '8家合同核验总览与签署建议'!$D$4:$D$11, A{idx})"
    f_dv = f"=COUNTIFS('逐条条款核验明细'!$E$4:$E$147, A{idx}, '逐条条款核验明细'!$L$4:$L$147, \"偏离\")"
    f_hi = f"=COUNTIFS('逐条条款核验明细'!$E$4:$E$147, A{idx}, '逐条条款核验明细'!$N$4:$N$147, \"高\")"
    f_mi = f"=COUNTIFS('逐条条款核验明细'!$E$4:$E$147, A{idx}, '逐条条款核验明细'!$N$4:$N$147, \"中\")"
    f_in = f"=COUNTIFS('逐条条款核验明细'!$E$4:$E$147, A{idx}, '逐条条款核验明细'!$P$4:$P$147, \"系统性惯性偏离*\")"
    pline_rows.append([
        pl, (f_cnt, len(pc_c)), (f_da, sum2(c["draft_amt"] for c in pc_c)),
        (f_sa, sum2(c["std_amt"] for c in pc_c)), (f_re, sum2(c["total_risk_exp"] for c in pc_c)),
        (f_ct, sum2(c["conflict_tax_exp"] for c in pc_c)),
        (f_dv, sum(1 for x in pc_cl if x["judgement"] == "偏离")),
        (f_hi, sum(1 for x in pc_cl if x["risk_lvl"] == "高")),
        (f_mi, sum(1 for x in pc_cl if x["risk_lvl"] == "中")),
        (f_in, sum(1 for x in pc_cl if x["is_sys_inertia"])),
        f"拒签{sum(1 for c in pc_c if c['verdict_rank']==0)}/有条件{sum(1 for c in pc_c if c['verdict_rank']==1)}/直签{sum(1 for c in pc_c if c['verdict_rank']==2)}"
    ])
pline_rows.append([
    "全品类合计", ("=SUM(B4:B5)", 8), ("=SUM(C4:C5)", tot_draft_amt), ("=SUM(D4:D5)", tot_std_amt),
    ("=SUM(E4:E5)", tot_risk_exp), ("=SUM(F4:F5)", tot_conflict_tax_exp),
    ("=SUM(G4:G5)", tot_dev), ("=SUM(H4:H5)", risk_cnt["高"]), ("=SUM(I4:I5)", risk_cnt["中"]),
    ("=SUM(J4:J5)", tot_sys_inertia), "全量8家合同"
])
r7_end = write_sheet_table(
    ws7_d, 3,
    ["品类线", "合同数", "草案金额合计(CNY)", "等效13%专票DDP总额(CNY)", "可量化风控敞口(CNY)", "潜在冲突税务敞口(CNY)",
     "偏离条款数", "高风险数", "中风险数", "系统性惯犯数", "签署结论分布"],
    pline_rows,
    widths=[16, 8, 18, 22, 18, 18, 10, 9, 9, 12, 24],
    fmts={2: "0", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0", 8: "0", 9: "0", 10: "0"},
    bold_last=True, formula_cache=fcache, sheet_name="品类线与风险维度交叉统计"
)

# 表2：四大条款维度交叉统计（Row 9-14）
r7_t2 = r7_end + 2
ws7_d.cell(row=r7_t2, column=1, value="四大条款维度分布统计（全量 144 条守恒）").font = SECT_FONT
dim_rows = []
for idx, dname in enumerate(["商务财税", "品控合规", "交付产能", "法律合规"], r7_t2 + 2):
    dc = [x for x in CLAUSE_RESULTS if x["dim"] == dname]
    dim_rows.append([
        dname,
        (f"=COUNTIF('逐条条款核验明细'!$H$4:$H$147, A{idx})", len(dc)),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$M$4:$M$147, \"一致\")", sum(1 for x in dc if x["dev_type"] == "一致")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$M$4:$M$147, \"弱化\")", sum(1 for x in dc if x["dev_type"] == "弱化")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$M$4:$M$147, \"超标\")", sum(1 for x in dc if x["dev_type"] == "超标")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$M$4:$M$147, \"缺失\")", sum(1 for x in dc if x["dev_type"] == "缺失")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$M$4:$M$147, \"冲突\")", sum(1 for x in dc if x["dev_type"] == "冲突")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$M$4:$M$147, \"加严\")", sum(1 for x in dc if x["dev_type"] == "加严")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$N$4:$N$147, \"高\")", sum(1 for x in dc if x["risk_lvl"] == "高")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$N$4:$N$147, \"中\")", sum(1 for x in dc if x["risk_lvl"] == "中")),
        (f"=COUNTIFS('逐条条款核验明细'!$H$4:$H$147, A{idx}, '逐条条款核验明细'!$N$4:$N$147, \"低\")", sum(1 for x in dc if x["risk_lvl"] == "低")),
    ])
s_r, e_r = r7_t2 + 2, r7_t2 + 5
dim_rows.append([
    "全维度合计",
    (f"=SUM(B{s_r}:B{e_r})", tot_clauses),
    (f"=SUM(C{s_r}:C{e_r})", dev_type_cnt["一致"]),
    (f"=SUM(D{s_r}:D{e_r})", dev_type_cnt["弱化"]),
    (f"=SUM(E{s_r}:E{e_r})", dev_type_cnt["超标"]),
    (f"=SUM(F{s_r}:F{e_r})", dev_type_cnt["缺失"]),
    (f"=SUM(G{s_r}:G{e_r})", dev_type_cnt["冲突"]),
    (f"=SUM(H{s_r}:H{e_r})", dev_type_cnt["加严"]),
    (f"=SUM(I{s_r}:I{e_r})", risk_cnt["高"]),
    (f"=SUM(J{s_r}:J{e_r})", risk_cnt["中"]),
    (f"=SUM(K{s_r}:K{e_r})", risk_cnt["低"]),
])
write_sheet_table(
    ws7_d, r7_t2 + 1,
    ["条款维度", "总条款数", "一致", "弱化", "超标", "缺失", "冲突", "加严", "高风险", "中风险", "低风险"],
    dim_rows,
    fmts={c_i: "0" for c_i in range(2, 12)}, bold_last=True, formula_cache=fcache, sheet_name="品类线与风险维度交叉统计"
)

del_path = os.path.join(DEL, "2026国内OEM_ODM采购合同条款核验报告.xlsx")
save_workbook_with_cache(wb_del, del_path, fcache)


# ============ 10. 交付物落盘双通自校验（data_only=True 与 data_only=False） ============
wb_val = openpyxl.load_workbook(del_path, data_only=True)
wb_frm = openpyxl.load_workbook(del_path, data_only=False)
assert wb_val["汇总指标"]["B4"].value == 8
assert wb_val["汇总指标"]["B5"].value == 144
assert wb_val["汇总指标"]["B6"].value == tot_aligned
assert wb_val["汇总指标"]["B7"].value == tot_dev
assert wb_val["8家合同核验总览与签署建议"]["E12"].value == tot_aligned
assert wb_val["8家合同核验总览与签署建议"]["F12"].value == tot_dev
assert wb_val["财务口径与风险敞口测算"]["J12"].value == tot_std_amt
assert wb_val["财务口径与风险敞口测算"]["S12"].value == tot_risk_exp
assert wb_val["偏离条款整改清单"][f"B{r4_e + 1}"].value == len(RECT_LIST)
assert str(wb_frm["偏离条款整改清单"][f"B{r4_e + 1}"].value) == f"=SUM(B{r4_s}:B{r4_e})"
assert str(wb_frm["财务口径与风险敞口测算"]["J4"].value).startswith("=")
assert str(wb_frm["8家合同核验总览与签署建议"]["L4"].value).startswith("=IF(")
assert str(wb_frm["品类线与风险维度交叉统计"]["B6"].value).startswith("=SUM(")

# 分维度统计（用于 stats.json 与文案直接引用）
dim_summary = {}
for dname in ["商务财税", "品控合规", "交付产能", "法律合规"]:
    dc = [x for x in CLAUSE_RESULTS if x["dim"] == dname]
    dim_summary[dname] = {
        "total": len(dc),
        "aligned": sum(1 for x in dc if x["dev_type"] == "一致"),
        "deviated": sum(1 for x in dc if x["judgement"] == "偏离"),
        "high": sum(1 for x in dc if x["risk_lvl"] == "高"),
        "mid": sum(1 for x in dc if x["risk_lvl"] == "中"),
        "low": sum(1 for x in dc if x["risk_lvl"] == "低"),
    }

pline_summary = {}
for pl in ["有机棉睡袋线", "敏肌洗护线"]:
    pc_c = [c for c in CONTRACT_RESULTS if c["pline"] == pl]
    pc_cl = [x for x in CLAUSE_RESULTS if x["pline"] == pl]
    pline_summary[pl] = {
        "contracts": len(pc_c),
        "qty": sum(c["qty"] for c in pc_c),
        "draft_amt": sum2(c["draft_amt"] for c in pc_c),
        "tax_adj": sum2(c["tax_adj"] for c in pc_c),
        "fr_adj": sum2(c["fr_adj"] for c in pc_c),
        "std_amt": sum2(c["std_amt"] for c in pc_c),
        "risk_exp": sum2(c["total_risk_exp"] for c in pc_c),
        "conflict_tax_exp": sum2(c["conflict_tax_exp"] for c in pc_c),
        "deviated": sum(1 for x in pc_cl if x["judgement"] == "偏离"),
        "high": sum(1 for x in pc_cl if x["risk_lvl"] == "高"),
        "mid": sum(1 for x in pc_cl if x["risk_lvl"] == "中"),
        "sys_inertia": sum(1 for x in pc_cl if x["is_sys_inertia"]),
    }

stats = {
    "scenario": {
        "brand": "棉朵BloomBaby",
        "asof": ASOF,
        "currency": "CNY",
        "vat_rate": 0.13,
        "annual_fin_rate": 0.048,
        "std_credit_days": STD_CREDIT_DAYS,
        "contracts_count": len(CONTRACT_RESULTS),
        "clauses_per_contract": len(STD_CLAUSES),
        "clauses_total": tot_clauses,
        "aligned_count": tot_aligned,
        "deviated_count": tot_dev,
        "deviation_rate_pct": round(tot_dev / tot_clauses * 100, 1),
        "hist_contracts_count": len(h_disk_rows),
    },
    "deviation_types": dev_type_cnt,
    "risk_levels": risk_cnt,
    "rectification_counts": rect_cnt,
    "signing_verdicts": verdict_cnt,
    "financials": {
        "total_qty": tot_qty,
        "total_draft_amt_cny": tot_draft_amt,
        "total_tax_adj_cny": tot_tax_adj,
        "total_freight_adj_cny": tot_fr_adj,
        "total_std_amt_cny": tot_std_amt,
        "total_fin_diff_pos_cny": tot_fin_diff_pos,
        "total_fin_saving_cny": tot_fin_saving,
        "total_fin_diff_net_cny": tot_fin_diff_net,
        "total_pen_gap_cny": tot_pen_gap,
        "total_risk_exposure_cny": tot_risk_exp,
        "total_conflict_tax_exp_cny": tot_conflict_tax_exp,
    },
    "inertia_summary": {
        "systemic_inertia_clauses": tot_sys_inertia,
        "corrected_inertia_clauses": tot_corrected_inertia,
        "top_inertia_items": [
            {"sid": x["sid"], "cid": x["cid"], "cl_id": x["cl_id"], "cname": x["cname"],
             "hist_cnt": x["hist_cnt"], "risk_lvl": x["risk_lvl"], "dev_type": x["dev_type"]}
            for x in CLAUSE_RESULTS if x["is_sys_inertia"]
        ],
    },
    "pline_summary": pline_summary,
    "dim_summary": dim_summary,
    "contracts": CONTRACT_RESULTS,
    "top15_actions": [
        {"act_id": r["act_id"], "rect_cat": r["rect_cat"], "risk_lvl": r["risk_lvl"],
         "dev_type": r["dev_type"], "cid": r["cid"], "cl_id": r["cl_id"], "cname": r["cname"],
         "inertia": r["inertia_flag"]}
        for r in RECT_LIST[:15]
    ],
}

stats_path = os.path.join(TMP, "stats.json")
with open(stats_path, "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("Generated attachments:", sorted(os.listdir(ATT)))
print("Generated deliverables:", sorted(os.listdir(DEL)))
print("Summary metrics:")
print(f"  Clauses: total={tot_clauses}, aligned={tot_aligned}, deviated={tot_dev} ({stats['scenario']['deviation_rate_pct']}%)")
print(f"  Types:   {dev_type_cnt}")
print(f"  Risks:   {risk_cnt}")
print(f"  Rect:    {rect_cnt}")
print(f"  Verdict: {verdict_cnt}")
print(f"  Finance: draft=¥{tot_draft_amt:,.2f}, tax_adj=¥{tot_tax_adj:,.2f}, fr_adj=¥{tot_fr_adj:,.2f}, std=¥{tot_std_amt:,.2f}")
print(f"           fin_pos=¥{tot_fin_diff_pos:,.2f}, fin_sav=¥{tot_fin_saving:,.2f}, pen_gap=¥{tot_pen_gap:,.2f}, risk_exp=¥{tot_risk_exp:,.2f}, conflict_tax=¥{tot_conflict_tax_exp:,.2f}")
print(f"  Inertia: systemic={tot_sys_inertia}, corrected={tot_corrected_inertia}")
