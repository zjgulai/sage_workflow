#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 simulation/attempt_deliverable.xlsx（阶段1盲答交付物）。"""
import sys
sys.path.insert(0, '/Users/pray/project/xpert/answers/7705056190410526464/tmp')
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from sim_blind_calc import C, ORDER, RULES, rows, RANK, LV

OUT = '/Users/pray/project/xpert/answers/7705056190410526464/simulation/attempt_deliverable.xlsx'

thin = Border(*[Side(style='thin')]*4)
hdr_fill = PatternFill('solid', fgColor='D9E1F2')
hi_fill = PatternFill('solid', fgColor='FCE4EC')
mid_fill = PatternFill('solid', fgColor='FFF8E1')

def style_sheet(ws, widths, header_row=1):
    for i,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for cell in ws[header_row]:
        cell.font = Font(bold=True)
        cell.fill = hdr_fill
        cell.border = thin
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = ws.cell(row=header_row+1, column=1)

wb = Workbook()

# ---------- Sheet1 口径说明 ----------
ws = wb.active; ws.title = '口径说明'
lines = [
 ['棉朵BloomBaby · 《商业合同风险识别报告》——风险识别口径说明（基准日2025-11-01）'],
 ['判定范围','对附件01所列8份合同（CT-S01~S08）逐份执行附件02规则RT-01~RT-10逐条判定；一份合同可命中多条规则。'],
 ['风险等级','一份合同的风险等级=其命中规则中的最高等级（高>中>低）。'],
 ['命中计数','风险命中数按规则条数计，同一合同命中同一规则只计一次；通过项不计入。'],
 ['金额口径','合同金额均为USD申报口径；全批8份合同合计5,792,000美元（USD），百分比分母均为该合计。'],
 ['判定依据','仅依据附件01~04独立复核；附件05历史风险事件仅作为佐证纳入处置建议，不直接构成判定。'],
 ['说明项','①RT-08对上海仲裁委员会/杭州仲裁按"我方所在地或中立仲裁"判通过；对方所在地法院/仲裁机构判中。②CT-S06币种CNY但汇率条款未约定"我方承担"，RT-10不命中。③CT-S03违约金我方0%/对方5%，属"仅对方有违约金"，RT-03通过。'],
]
for r in lines: ws.append(r)
ws['A1'].font = Font(bold=True, size=13)
ws.column_dimensions['A'].width = 14; ws.column_dimensions['B'].width = 110
for row in ws.iter_rows(min_row=2):
    row[0].font = Font(bold=True); row[0].alignment = Alignment(vertical='top')
    row[1].alignment = Alignment(vertical='top', wrap_text=True)

# ---------- Sheet2 风险明细 ----------
ws = wb.create_sheet('风险明细')
ws.append(['合同编号','合作方','合同类型','合同金额(USD)','规则编号','核验项','风险点','合同申报值','标准要求（公司口径）','风险等级','处置建议'])
DETAIL = {
 ('CT-S01','RT-07'): ('自动续约条款含自动续约，续约通知期60天','自动续约=有，通知期60天（≥30天）','自动续约须提前≥30天书面通知可终止','低','纳入到期管理，续约前60天启动评审'),
 ('CT-S01','RT-08'): ('管辖地为美国特拉华州法院（对方所在地），争议解决为诉讼','特拉华州法院/诉讼','管辖地为我方所在地法院或中立仲裁机构','中','评估跨境应诉成本；若平台条款不可改，按附件04留书面确认'),
 ('CT-S02','RT-01'): ('独家排他期24个月>12个月且排他对价=无','独家=是，排他期24个月，对价=无','独家排他期≤12个月且须约定对价','高','退回修订排他期至≤12个月并约定对价（返点/最低采购承诺）'),
 ('CT-S02','RT-02'): ('价格约束条款为最低售价约束','最低售价约束','不得限制我方自主定价','高','删除最低售价/MAP类定价限制条款'),
 ('CT-S02','RT-03'): ('我方违约金3% vs 对方0.5%，比值6.0≥2','我方3%/对方0.5%','双方违约责任对等','高','违约金比例对等化'),
 ('CT-S02','RT-04'): ('赔偿上限3倍合同金额≥3倍','3倍合同金额','赔偿上限≤1倍合同金额','高','赔偿上限压至1倍合同金额'),
 ('CT-S02','RT-05'): ('IP归属未约定；品牌授权含对方自有品牌商品','IP归属=未约定，授权含对方自有品牌','IP归属明确我方所有/共有；授权限本合同商品','高','明确IP归属我方所有并限定授权范围'),
 ('CT-S02','RT-07'): ('自动续约通知期15天<30天','通知期15天','自动续约须提前≥30天书面通知可终止','中','续约通知期≥30天'),
 ('CT-S02','RT-08'): ('管辖地为美国特拉华州法院（对方所在地）','特拉华州法院/诉讼','管辖地为我方所在地法院或中立仲裁','中','争取我方所在地或中立仲裁'),
 ('CT-S02','RT-09'): ('单方终止权仅对方；终止赔偿为剩余合同款项全额','仅对方/剩余款项全额','单方终止权双方对等；终止赔偿按实际履约比例','高','终止权对等化并按实际履约比例赔偿'),
 ('CT-S02','RT-10'): ('账期90天，处于61~90天区间','账期90天','账期≤60天','中','压缩账期至60天以内'),
 ('CT-S03','RT-01'): ('独家排他期12个月≤12个月且有对价（最低GMV保证$180k）','排他期12个月，有对价','排他期≤12个月且须约定对价','低','提示关注；GMV承诺须第三方数据验证'),
 ('CT-S03','RT-04'): ('赔偿上限未约定','未约定','赔偿上限≤1倍合同金额','中','补充赔偿上限条款（≤1倍）'),
 ('CT-S03','RT-05'): ('IP归属=共有','共有','IP归属明确我方所有/共有','中','补充共有IP的归属边界与竞品限制期'),
 ('CT-S04','RT-01'): ('独家排他期18个月>12个月（虽有对价：年度最低采购$300k）','排他期18个月，有对价','排他期≤12个月且须约定对价；超12个月须总经理审批','高','排他期压至≤12个月，或提交总经理审批'),
 ('CT-S04','RT-04'): ('赔偿上限2倍合同金额','2倍合同金额','赔偿上限≤1倍合同金额','中','赔偿上限压至1倍合同金额'),
 ('CT-S04','RT-07'): ('自动续约通知期90天≥30天','通知期90天','自动续约须提前≥30天书面通知可终止','低','纳入到期管理'),
 ('CT-S04','RT-08'): ('管辖地为墨西哥城当地法院（对方所在地）','墨西哥城当地法院/诉讼','管辖地为我方所在地法院或中立仲裁','中','争取中立仲裁或评估应诉成本'),
 ('CT-S04','RT-10'): ('账期75天（61~90）且MXN币种汇率风险我方承担','账期75天；汇率=我方承担','账期≤60天；汇率风险共享或约定重议机制','中','压缩账期至60天内，汇率风险改为共享或季度重议（条款已约定±5%重议，仍须压缩账期）'),
 ('CT-S05','RT-02'): ('价格约束条款为价格保护条款（对手盘最低售价）','价格保护条款','不得限制我方自主定价','高','删除MAP/价格保护条款；双11价格自主权为底线'),
 ('CT-S05','RT-03'): ('双方违约金均为0','我方0%/对方0%','双方违约责任对等','中','补充违约金条款或明确仅约束对方'),
 ('CT-S05','RT-04'): ('赔偿上限未约定','未约定','赔偿上限≤1倍合同金额','中','补充赔偿上限条款'),
 ('CT-S05','RT-05'): ('IP归属=共有且品牌授权含对方自有品牌商品','共有+含对方自有品牌','授权限本合同商品','中','明确共有IP边界，授权限约定商品'),
 ('CT-S05','RT-08'): ('管辖地为美国亚利桑那州法院（对方所在地）','亚利桑那州法院/诉讼','我方所在地法院或中立仲裁','中','争取中立仲裁或评估应诉成本'),
 ('CT-S05','RT-09'): ('单方终止权未约定，终止赔偿亦未约定','未约定/—','单方终止权双方对等或均约定','中','补充对等终止权与按比例赔偿条款'),
 ('CT-S06','RT-07'): ('自动续约通知期30天≥30天','通知期30天','自动续约须提前≥30天书面通知可终止','低','纳入到期管理'),
 ('CT-S07','RT-02'): ('价格约束条款为原材料联动调价（±8%触发）','原材料联动调价','调价机制双方对等，联动须设上下限','中','联动调价设涨幅上下限与协商机制'),
 ('CT-S07','RT-03'): ('我方违约金2% vs 对方0.5%，比值4.0≥2','我方2%/对方0.5%','双方违约责任对等','高','违约金比例对等化'),
 ('CT-S07','RT-04'): ('赔偿上限2倍合同金额','2倍合同金额','赔偿上限≤1倍合同金额','中','赔偿上限压至1倍合同金额'),
 ('CT-S07','RT-08'): ('管辖地为佛山市仲裁委员会（对方所在地仲裁机构）','佛山市仲裁委员会/仲裁','中立仲裁或我方所在地','中','争取中立仲裁机构'),
 ('CT-S08','RT-01'): ('独家排他期6个月≤12个月且有对价（授权费$90k即对价）','排他期6个月，有对价','排他期≤12个月且须约定对价','低','提示关注'),
 ('CT-S08','RT-03'): ('双方违约金均为0','我方0%/对方0%','双方违约责任对等','中','补充违约金条款'),
 ('CT-S08','RT-04'): ('赔偿上限未约定','未约定','赔偿上限≤1倍合同金额','中','补充赔偿上限条款'),
 ('CT-S08','RT-05'): ('IP归属未约定且品牌授权不限制用途','未约定+不限制用途','IP归属明确约定；授权限本合同商品','高','明确IP归属我方所有/共有，授权限联名商品'),
 ('CT-S08','RT-07'): ('自动续约通知期45天≥30天','通知期45天','自动续约须提前≥30天书面通知可终止','低','纳入到期管理'),
 ('CT-S08','RT-09'): ('单方终止权仅对方，终止赔偿未约定','仅对方/—','单方终止权双方对等','高','终止权对等化并约定按比例赔偿'),
}
for cid,rid,name,lv in rows:
    d=C[cid]; p,n,req,lv2,adv = DETAIL[(cid,rid)]
    ws.append([cid,d['cp'],d['typ'],d['amt'],rid,name,p,n,req,lv,adv])
    r=ws.max_row
    for cell in ws[r]: cell.border=thin; cell.alignment=Alignment(vertical='top',wrap_text=True)
    if lv=='高':
        for cell in ws[r]: cell.fill=hi_fill
    elif lv=='中':
        for cell in ws[r]: cell.fill=mid_fill
style_sheet(ws,[10,26,20,13,9,16,34,26,30,9,44])

# ---------- Sheet3 风险分级汇总 ----------
ws = wb.create_sheet('风险分级汇总')
ws.append(['一、按规则命中维度（命中数=规则条数；分母=全部规则命中36条）'])
ws.append(['风险等级','命中规则数','占比(分母36)'])
hit_lv={'高':0,'中':0,'低':0}
for _,_,_,lv in rows: hit_lv[lv]+=1
for lv in ('高','中','低'):
    ws.append([lv,hit_lv[lv],f"{hit_lv[lv]/36*100:.1f}%"])
ws.append([])
ws.append(['二、按合同最高风险等级维度（分母=8份合同金额合计5,792,000 USD）'])
ws.append(['合同风险等级','合同数','合同金额(USD)','金额占比(分母5,792,000)'])
by_lv_amt={k:0 for k in ('高','中','低')}; by_lv_cnt={k:0 for k in ('高','中','低')}
for cid in ORDER:
    hits=[lv for c,rid,n,lv in rows if c==cid]
    top=RANK[max(LV[x] for x in hits)]
    by_lv_amt[top]+=C[cid]['amt']; by_lv_cnt[top]+=1
for lv in ('高','中','低'):
    ws.append([lv,by_lv_cnt[lv],by_lv_amt[lv],f"{by_lv_amt[lv]/5792000*100:.2f}%"])
ws.append(['合计',8,5792000,'100.00%'])
ws.append([])
ws.append(['三、分规则命中统计'])
ws.append(['规则编号','核验项','命中合同数','命中规则条数（含等级）'])
from collections import Counter,defaultdict
rc=Counter(); rl=defaultdict(list)
for cid,rid,n,lv in rows:
    rc[rid]+=1; rl[rid].append(lv)
name_map={rid:n for rid,n,_ in RULES}
for rid in sorted(rc):
    lvstr='、'.join(sorted(rl[rid],key=lambda x:-LV[x]))
    ws.append([rid,name_map[rid],len(set(c for c,r2,_,_ in rows if r2==rid)),str(rc[rid])+'（'+lvstr+'）'])
for i,w in enumerate([30,60,12,40],1): ws.column_dimensions[get_column_letter(i)].width=w
for row in ws.iter_rows():
    for cell in row:
        cell.border=thin; cell.alignment=Alignment(vertical='top',wrap_text=True)
for cell in ws[1]: cell.font=Font(bold=True,size=12)
for cell in ws[5]: cell.font=Font(bold=True)
for cell in ws[6]: cell.font=Font(bold=True); cell.fill=hdr_fill
for cell in ws[7]: cell.font=Font(bold=True); cell.fill=hdr_fill
for cell in ws[8]: cell.font=Font(bold=True); cell.fill=hdr_fill
for cell in ws[12]: cell.font=Font(bold=True); cell.fill=hdr_fill
for cell in ws[13]: cell.font=Font(bold=True); cell.fill=hdr_fill
for cell in ws[14]: cell.font=Font(bold=True); cell.fill=hdr_fill
for cell in ws[15]: cell.font=Font(bold=True); cell.fill=hdr_fill

# ---------- Sheet4 签署建议 ----------
ws = wb.create_sheet('签署建议')
ws.append(['合同编号','合作方','合同金额(USD)','合同风险等级','签署建议','处置理由'])
SUGGEST={
 'CT-S01':('修订后签署','命中RT-08中（特拉华州法院=对方所在地）与RT-07低；金额最大(240万美元)但条款整体对等（违约金1%/1%、赔偿1倍、IP我方所有、账期60天）。平台框架续约条款弹性有限：优先争取中立仲裁；若不可改，按附件04对对方所在地管辖评估应诉成本并留书面确认；纳入60天续约提醒。'),
 'CT-S02':('不建议签署（退回重谈）','命中9条规则含5条高：排他期24个月无对价(RT-01)、最低售价约束(RT-02)、违约金3%/0.5%不对等(RT-03)、赔偿上限3倍(RT-04)、IP未约定+授权含对方品牌(RT-05)、终止权仅对方+剩余款项全额赔偿(RT-09)，另有账期90天(RT-10中)、续约通知15天(RT-07中)、特拉华管辖(RT-08中)。多项触及公司底线条款（价格自主权、赔偿上限、对等终止），须全部修订后方可重审；合作方履约评分B+且有2024账期异议记录。'),
 'CT-S03':('修订后签署','命中RT-04中（赔偿上限未约定）、RT-05中（IP共有需明确边界）、RT-01低（排他12个月有GMV对价）。达人曾有刷量整改记录（附件03），最低GMV保证$180k须第三方数据验证；补充赔偿上限与IP竞品限制期后可签。'),
 'CT-S04':('修订后签署','命中RT-01高（排他18个月>12个月；虽有年度最低采购$300k对价，规则仍判高，且附件04规定超12个月须总经理审批）、RT-04中、RT-08中（墨西哥城法院）、RT-10中（账期75天+MXN汇率我方承担）。建议排他期压至12个月并将账期压至60天、汇率风险改共享/重议；如坚持18个月须走总经理审批。合作方履约B-且有2起纠纷（物流延误、返利争议），处置从严。'),
 'CT-S05':('修订后签署','命中RT-02高（价格保护条款=MAP类限制我方定价，双11价格自主权为底线）、RT-03/04/05/08/09中。须删除价格保护条款并补齐违约金、赔偿上限、对等终止权；经销商曾主动要求MAP（附件03），谈判中说明公司底线。'),
 'CT-S06':('可签署','仅命中RT-07低（自动续约通知期30天，满足≥30天下限），其余规则全部通过：账期30天、杭州仲裁、双方对等终止、赔偿1倍、IP不涉及。纳入30天续约到期管理即可；历史盘点差异赔偿事件（附件05 RISK-2024-03）提示履约指标量化条款建议保留。'),
 'CT-S07':('修订后签署','命中RT-03高（违约金我方2%/对方0.5%，比值4.0≥2）、RT-02中（原材料联动调价±8%触发无上下限约定，历史RISK-2024-02同类事件致成本单月+11%）、RT-04中、RT-08中（佛山仲裁=对方所在地）。须违约金对等化、联动调价设上下限与协商机制、赔偿上限压至1倍。'),
 'CT-S08':('修订后签署','命中RT-05高（IP归属未约定+品牌授权不限制用途，历史RISK-2023-02同类事件致维权成本）、RT-09高（终止权仅对方）、RT-03/04中、RT-01/07低。金额小(9万美元)但IP与退出条款风险高：明确IP归属、授权限联名商品、终止权对等后可签；合作方为个人创作者无公司担保，建议要求主体资质补充。'),
}
for cid in ORDER:
    d=C[cid]
    hits=[lv for c,rid,n,lv in rows if c==cid]
    top=RANK[max(LV[x] for x in hits)]
    sug,reason=SUGGEST[cid]
    ws.append([cid,d['cp'],d['amt'],top,sug,reason])
    r=ws.max_row
    for cell in ws[r]: cell.border=thin; cell.alignment=Alignment(vertical='top',wrap_text=True)
style_sheet(ws,[10,26,13,12,22,90])

wb.save(OUT)
print('saved', OUT)
