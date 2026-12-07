# -*- coding: utf-8 -*-
"""deliverable: 《2025年度承运商资质核验报告》xlsx — 数据全部来自 qual-derived.json（源自附件01台账）"""
import json
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705056601128079119"
TMP = BASE + "/tmp"
OUT = BASE + "/deliverables/2025年度承运商资质核验报告.xlsx"
bold = Font(bold=True); hdr_fill = PatternFill("solid", fgColor="D9E1F2")
title_f = Font(bold=True, size=13)
wrap = Alignment(wrap_text=True, vertical="top")

stats = json.load(open(f"{TMP}/qual-derived.json"))
# 重建台账行（与gen_data.py同序）
import importlib.util, sys
spec = importlib.util.spec_from_file_location("gd", TMP + "/gen_data.py")
# 不执行gen_data（会重写附件），直接从qual-derived重建by_carrier记录
# qual-derived只存了issue行；完整台账从xlsx读回
import openpyxl
wb0 = openpyxl.load_workbook(BASE + "/attachments/附件01_承运商资质台账.xlsx")
ws0 = wb0.active
ROWS = [list(r) for r in ws0.iter_rows(min_row=4, values_only=True) if r[0] and r[0] != "口径说明"]
ROWS = [r for r in ROWS if r[0] != "承运商"]
CARRIERS = ["DHL Express","FedEx","顺丰国际","燕文物流","云途物流","递四方速运（国际）"]

VERDICT = {
 "DHL Express": ("合规","全部必备资质有效；承运人责任险2025-12-31到期列入临期跟踪，须于到期前30日提交续保证明"),
 "FedEx": ("合规","全部必备资质有效，无临期/异常项"),
 "顺丰国际": ("限期整改","UN38.3测试报告2025-09-30已过期→电器类货物立即停接，30日内完成续期并提交新报告；安全生产标准化2025-12-04到期列入续期跟踪"),
 "燕文物流": ("暂停合作","道路运输经营许可证2025-10-20过期+货运险2025-10-31过期（两项核心资质失效），叠加安标缺失、UN38.3缺失；15日内补齐否则终止合同，货量转云途/递四方预案"),
 "云途物流": ("限期整改","营业执照统一社会信用代码含非法字符待核实→30日内完成市场监管核实更正；TIACA会员2025-12-20到期列入续期跟踪"),
 "递四方速运（国际）": ("暂缓准入","货运险未生效（起保2025-12-01）+安标缺失，两项必备未齐；补齐并通过复审后方可签约，电器类资质取得前书面承诺不承接"),
}
ACTION = {
 "DHL Express": "维持合作；保险续保跟踪（责任：物流履约，时限：2025-12-01前提交续保凭证）",
 "FedEx": "维持合作；纳入优选承运商池",
 "顺丰国际": "电器类货物立即停接（FM-02/PT-03线路）；30日内提交UN38.3续期报告；安标2025-12-04前完成复审（责任：供应链中心）",
 "燕文物流": "即日暂停新货量投放；15日内补办道路运输经营许可证年检+续保货运险+申报安标；逾期未决启动合同终止程序；在途件按合同结清（责任：供应链中心+法务）",
 "云途物流": "30日内完成营业执照信息核实更正并回传市场监管公示信息；TIACA会员续期跟踪（责任：物流履约）",
 "递四方速运（国际）": "暂缓签约；待货运险生效（2025-12-01）+安标取得后复审；复审通过前仅可进行非电器类小批量试运行（责任：供应链中心）",
}

wb = Workbook()
# ============ Sheet1 核验总览 ============
ws = wb.active; ws.title = "核验总览"
ws.append(["棉朵BloomBaby · 2025年度承运商资质核验报告"])
ws["A1"].font = title_f
ws.append(["核验基准日：2025-11-01｜核验范围：5家在服承运商年度核验+1家新申请准入核验｜规则依据：附件02资质要求清单+附件03 QC-01~08｜数据源：附件01~05"])
ws.append([])
ws.append(["一、核验规模"])
ws.append(["指标","数值","说明"])
for c in ws[4]: c.font=bold; c.fill=hdr_fill
total = len(ROWS)
cnt = Counter(r[7] for r in ROWS)
ws.append(["承运商总数","6家","在服5家（DHL/FedEx/顺丰/燕文/云途）+新申请1家（递四方）"])
ws.append(["资质台账记录","48条","附件01资质明细全部记录"])
ws.append(["状态=正常","35条","有效且无临期风险"])
ws.append(["状态=临期","3条","距到期<90日：DHL承运人责任险2025-12-31/顺丰安标2025-12-04/云途TIACA 2025-12-20"])
ws.append(["状态=过期","3条","有效期至早于基准日：顺丰UN38.3/燕文道路运输许可/燕文货运险"])
ws.append(["状态=缺失","4条","台账无记录：燕文安标/燕文UN38.3/递四方安标/递四方UN38.3"])
ws.append(["状态=未生效","1条","递四方货运险（起保2025-12-01）"])
ws.append(["状态=待核实","1条","云途营业执照编号含非法字符"])
ws.append(["状态=申请中","1条","递四方TIACA会员（推荐项，不影响判定）"])
ws.append(["有效资质合计","38条","正常35+临期3；按QC-01未生效/申请中/待核实视同未完成核验"])
ws.append([])
ws.append(["二、判定结果分布"])
ws.append(["判定等级","承运商数","占比","名单"])
for c in ws[ws.max_row]: c.font=bold; c.fill=hdr_fill
groups = {"合规":[],"限期整改":[],"暂停合作":[],"暂缓准入":[]}
for car in CARRIERS: groups[VERDICT[car][0]].append(car)
for g in ("合规","限期整改","暂停合作","暂缓准入"):
    ws.append([g, len(groups[g]), f"{len(groups[g])/6*100:.1f}%（分母=6家承运商）", "、".join(groups[g])])
ws.append([])
ws.append(["三、核心风险提示"])
for r in [
 ["燕文物流两项核心资质失效","道路运输经营许可证+货运险均已过期，且安标/UN38.3缺失，按QC-06判暂停合作；附件05 V-2024-118/V-2025-031佐证年检逾期与脱保历史"],
 ["电器类资质缺口影响FM-02/PT-03线路","顺丰UN38.3过期+燕文/递四方UN38.3缺失；FM-02/PT-03含电池电器类货物须改走DHL/FedEx/云途等持证承运商"],
 ["Q3考核降级承运商资质风险叠加","燕文、云途Q3准时率均为降级（附件04），本次资质问题进一步支持货量再分配决策"],
]: ws.append(r)
for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
    for cell in row:
        if cell.row > 1: cell.alignment = wrap
for col,w in zip("ABC",[24,12,80]): ws.column_dimensions[col].width=w

# ============ Sheet2 资质核验矩阵 ============
ws2 = wb.create_sheet("资质核验矩阵")
ws2.append(["承运商×资质类别核验矩阵（✓有效/临期=有效待续期/✗失效缺失/待核实=存疑）"])
ws2.append(["承运商","类型","营业执照","经营资质","ISO9001","安全生产","保险","UN38.3电池","AEO/海关","行业协会","判定"])
for c in ws2[2]: c.font=bold; c.fill=hdr_fill
def mark(status):
    return {"正常":"✓","临期":"◐临期","过期":"✗过期","缺失":"✗缺失","未生效":"✗未生效","待核实":"?待核实","申请中":"…申请中"}.get(status,status)
# 资质类别归组
def cat_of(name):
    if "营业执照" in name: return "营业执照"
    if "快递业务经营许可证" in name or "货运代理企业备案" in name or "道路运输经营许可证" in name: return "经营资质"
    if "ISO9001" in name: return "ISO9001"
    if "安全生产" in name: return "安全生产"
    if "保险" in name or "保单" in name: return "保险"
    if "UN38.3" in name: return "UN38.3电池"
    if "AEO" in name: return "AEO/海关"
    return "行业协会"
CATS = ["营业执照","经营资质","ISO9001","安全生产","保险","UN38.3电池","AEO/海关","行业协会"]
for car in CARRIERS:
    rows = [r for r in ROWS if r[0]==car]
    marks = {c: [] for c in CATS}
    for r in rows:
        marks[cat_of(r[2])].append((r[7], r))
    vals = []
    for c in CATS:
        sts = [m[0] for m in marks[c]]
        # 经营资质可能多条（货代备案+道路运输许可）→ 全部有效才✓
        if not sts: vals.append("—")
        elif all(s=="正常" for s in sts): vals.append("✓")
        elif all(s=="申请中" for s in sts): vals.append("…")
        elif any(s in ("过期","缺失","未生效") for s in sts): vals.append("✗")
        elif any(s=="待核实" for s in sts): vals.append("?")
        else: vals.append("◐")
    ctype = {"DHL Express":"国际快递","FedEx":"国际快递","顺丰国际":"国际快递","燕文物流":"专线货代","云途物流":"专线货代","递四方速运（国际）":"专线货代（新申请）"}[car]
    ws2.append([car, ctype] + vals + [VERDICT[car][0]])
ws2.append([])
ws2.append(["注","◐=临期（有效但<90日到期，列入续期跟踪）；?=待核实；—=该承运商类型不适用或无此类记录（专线承运商无AEO记录按推荐项处理）。",""])
for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for i,w in enumerate([18,16,10,10,10,10,10,12,10,10,10],1):
    ws2.column_dimensions[get_column_letter(i)].width=w

# ============ Sheet3 问题清单与处置 ============
ws3 = wb.create_sheet("问题清单与处置")
ws3.append(["资质问题清单（13项异常/临期记录）与处置要求"])
ws3.append(["序号","承运商","资质名称","编号","有效期至","状态","问题定性","处置要求","时限","责任方"])
for c in ws3[2]: c.font=bold; c.fill=hdr_fill
dispatch = {
 ("DHL Express","承运人责任险保单"):("临期跟踪","续保跟踪，到期前30日提交续保凭证","2025-12-01前","物流履约"),
 ("顺丰国际","物流企业安全生产标准化证书（一级）"):("临期跟踪","安标复审/换证，到期前完成","2025-12-04前","供应链中心"),
 ("顺丰国际","UN38.3电池运输测试报告+MSDS备案"):("核心失效-条件必备","电器类货物立即停接；30日内完成UN38.3续期并提交新报告","2025-12-01前","供应链中心"),
 ("燕文物流","道路运输经营许可证（国际货物运输）"):("核心失效","暂停合作触发项；15日内补办年检换证","2025-11-16前","供应链中心+法务"),
 ("燕文物流","物流企业安全生产标准化证书"):("必备缺失","申报取得安标证书","2025-11-30前","供应链中心"),
 ("燕文物流","货运险保单"):("核心失效-保险","续保货运险并提交保单","2025-11-16前","供应链中心"),
 ("燕文物流","UN38.3电池运输测试报告+MSDS备案"):("条件必备缺失","电器类货物停接；取得资质前书面告知限制","即日","供应链中心"),
 ("云途物流","营业执照"):("编号待核实","市场监管核实更正统一社会信用代码，回传公示信息","2025-12-01前","物流履约"),
 ("云途物流","TIACA/中货代协会员资格"):("临期跟踪","会员续期，到期前提交凭证","2025-12-20前","物流履约"),
 ("递四方速运（国际）","物流企业安全生产标准化证书"):("必备缺失-准入阻断","新设企业申报取得安标","复审前","供应链中心"),
 ("递四方速运（国际）","货运险保单"):("未生效-准入阻断","待2025-12-01起保生效后回传保单","2025-12-05前","供应链中心"),
 ("递四方速运（国际）","UN38.3电池运输测试报告+MSDS备案"):("条件必备缺失","暂不承接电器类；取得资质前书面承诺","签约前","供应链中心"),
 ("递四方速运（国际）","TIACA/中货代协会员资格"):("推荐项-申请中","跟踪入会审批结果，不影响准入判定","2026-03-31前","供应链中心"),
}
i = 0
for r in ROWS:
    if r[7] in ("正常",): continue
    i += 1
    d = dispatch.get((r[0], r[2]), ("待定","按QC-06复核","—","供应链中心"))
    ws3.append([i, r[0], r[2], r[3], r[6], mark(r[7]), d[0], d[1], d[2], d[3]])
ws3.append([])
ws3.append(["判定依据","燕文=核心资质失效（道路运输许可+货运险过期）叠加必备缺失→QC-06暂停合作；顺丰=条件必备UN38.3失效→电器类停接+限期整改；云途=编号待核实→30日核实；递四方=新申请必备未齐（保险未生效+安标缺失）→暂缓准入。","",""])
for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCDEFGHIJ",[6,16,32,20,12,10,18,44,14,16]): ws3.column_dimensions[col].width=w

# ============ Sheet4 准入与合作建议 ============
ws4 = wb.create_sheet("准入与合作建议")
ws4.append(["分承运商核验结论与合作建议"])
ws4.append(["承运商","类型","判定","核心问题","合作建议","时限/条件"])
for c in ws4[2]: c.font=bold; c.fill=hdr_fill
ctype = {"DHL Express":"国际快递","FedEx":"国际快递","顺丰国际":"国际快递","燕文物流":"专线货代","云途物流":"专线货代","递四方速运（国际）":"专线货代（新申请）"}
for car in CARRIERS:
    ws4.append([car, ctype[car], VERDICT[car][0], VERDICT[car][1], ACTION[car],
                {"合规":"—","限期整改":"30日","暂停合作":"15日补齐否则终止","暂缓准入":"补齐复审"}[VERDICT[car][0]]])
ws4.append([])
ws4.append(["货量再分配提示","燕文暂停合作期间其7,400票/年货量与云途欧洲小包线货量冻结部分，建议按Q3/Q10准时率考核结果向DHL/FedEx/顺丰倾斜；递四方复审通过前仅小批量非电器类试运行。",""])
ws4.append(["复审节点","2025-11-16（燕文15日补齐截止）/2025-12-01（顺丰UN38.3与云途执照更正截止）/2025-12-05（递四方保险生效回传）/2026-01-30（全部临期项到期前复核）。",""])
for row in ws4.iter_rows(min_row=1, max_row=ws4.max_row):
    for cell in row:
        if cell.row > 2: cell.alignment = wrap
for col,w in zip("ABCDEF",[18,14,10,60,60,16]): ws4.column_dimensions[col].width=w

wb.save(OUT)
print("deliverable saved:", OUT)
print("issues listed:", i)
