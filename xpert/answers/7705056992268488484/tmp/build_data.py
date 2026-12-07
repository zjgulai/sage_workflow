#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056992268488484 · 门店排班与工时工作流/核验员工可用时段
场景：棉朵BloomBaby 双11主会场周(2025-11-10~11-16)排班编制前，
核验46名可排班员工的可用时段申报完整性，并测算各班次可覆盖人数vs一线需求，
输出缺口清单与补充建议。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave95_common as W
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

HDR_FILL=PatternFill('solid',fgColor='1F4E79'); HDR_FONT=Font(color='FFFFFF',bold=True,size=10)
TITLE_FONT=Font(bold=True,size=12,color='1F4E79'); NOTE_FONT=Font(size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
GAP_FILL=PatternFill('solid',fgColor='F8CBAD'); OK_FILL=PatternFill('solid',fgColor='E2EFDA')
WARN_FILL=PatternFill('solid',fgColor='FFF2CC')

def sheet_title(ws,text,note):
    ws.cell(1,1,text).font=TITLE_FONT
    ws.cell(2,1,note).font=NOTE_FONT
    return 4

def put_table(ws,r0,headers,rows,widths=None,fill_col=None,fill_fn=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if fill_col is not None and j==fill_col and fill_fn:
                f=fill_fn(row)
                if f: c.fill=f
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

def put_kv(ws,r0,rows,widths=(34,110)):
    for i,(k,v) in enumerate(rows):
        c1=ws.cell(r0+i,1,k); c1.border=THIN; c1.font=Font(bold=True); c1.alignment=WRAP
        c2=ws.cell(r0+i,2,v); c2.border=THIN; c2.alignment=WRAP
    ws.column_dimensions['A'].width=widths[0]; ws.column_dimensions['B'].width=widths[1]
    return r0+len(rows)

def hm(mins):
    return f"{mins//60:02d}:{mins%60:02d}"

PS,PE = date(2025,11,10), date(2025,11,16)
DAYS = [PS+timedelta(days=i) for i in range(7)]
WD_NAME = ['周一','周二','周三','周四','周五','周六','周日']
WD_SHORT = ['一','二','三','四','五','六','日']

ROLE_CN = {'资深导购':'资深导购','导购':'导购','收银':'收银','库管陈列':'库管/陈列',
           '品牌专员':'品牌专员','活动专员':'活动专员','陈列维护':'陈列维护'}
CONTRACT_CN = {'全职':'全职','兼职':'兼职'}

def avail_days_str(emp):
    return ''.join(WD_SHORT[i] for i in sorted(emp['avail_days']))

def avail_win_str(emp, sid):
    av = emp['avail']
    if av['status'] != '已提交':
        return '—'
    w = av['win']
    if w is None:
        st = W.STORES[sid]
        return f"本店全时段({st['open_h']:02d}:00-{st['close_h']:02d}:00)"
    return f"{hm(w[0])}-{hm(w[1])}"

def off_str(emp):
    av = emp['avail']
    if av['status'] != '已提交' or not av['off']:
        return '—'
    parts=[]
    for ds,o in sorted(av['off'].items()):
        d=date.fromisoformat(ds)
        if o=='全天': parts.append(f"{ds[5:]}({WD_NAME[d.weekday()]})全天")
        else: parts.append(f"{ds[5:]}({WD_NAME[d.weekday()]}){hm(o[0])}-{hm(o[1])}")
    return '；'.join(parts)

def decl_status(emp, sid):
    """申报核验结论：未提交/无效窗口/有效"""
    av = emp['avail']
    if av['status'] != '已提交':
        return '未提交'
    ok = any(W.shift_covered(emp, sid, d, c) for d in DAYS for c in W.SHIFT_ORDER)
    return '有效' if ok else '无效窗口'

# ============================================================
# 核心计算：覆盖矩阵 + 申报核验
# ============================================================
frontline = {sid:[e for e in W.store_emps(sid) if W.is_frontline(e)] for sid in W.STORE_ORDER}
# 一线岗位名单(用于覆盖口径)
FL_ROLES = {'资深导购','导购','品牌专员','活动专员'}

matrix=[]   # 覆盖矩阵行
for sid in W.STORE_ORDER:
    for d in DAYS:
        for c in W.SHIFT_ORDER:
            dem = W.shift_need(sid, d, c)
            cov = sum(1 for e in frontline[sid] if W.shift_covered(e, sid, d, c))
            matrix.append(dict(store=sid, store_name=W.STORES[sid]['name'],
                date=d.isoformat(), weekday=WD_NAME[d.weekday()],
                shift=c, shift_name=W.SHIFTS[c][0], shift_time=W.shift_label(sid,c),
                demand=dem, cover=cov, gap=max(0,dem-cov)))

# 申报核验明细
decl=[]
for r in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = r
    e = W.EMP[eid]
    st = decl_status(e, sid)
    # 可覆盖班次数(本周店日×班次中被完整覆盖的数量)
    cov_slots = sum(1 for d in DAYS for c in W.SHIFT_ORDER if W.shift_covered(e, sid, d, c))
    decl.append(dict(eid=eid, store=sid, store_name=W.STORES[sid]['name'], role=role,
        role_cn=ROLE_CN.get(role,role), contract=ctype, contract_cn=CONTRACT_CN[ctype],
        weekly_days=wdays, birth=birth,
        avail_days=avail_days_str(e), avail_win=avail_win_str(e, sid),
        off_dates=off_str(e), status=av['status'], verdict=st,
        cover_slots=cov_slots, frontline=W.is_frontline(e), note=av.get('note','')))

gaps = [m for m in matrix if m['gap']>0]
total_slots = len(matrix)
covered_slots = sum(1 for m in matrix if m['gap']==0)
total_demand = sum(m['demand'] for m in matrix)
total_gap = sum(m['gap'] for m in matrix)

# ============================================================
# 附件01 门店档案与班次模板
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='门店档案'
r=sheet_title(ws,'附件01 门店档案与班次模板（双11周排班核验基准）',
 '口径：门店网络5家=国内直营体验店2家+北美品牌合作店3家；核验期2025-11-10~11-16共7天；全周营业无休息日。')
rows=[]
for sid in W.STORE_ORDER:
    st=W.STORES[sid]
    shifts='、'.join(f"{W.SHIFTS[c][0]}{W.shift_label(sid,c)}" for c in W.SHIFT_ORDER)
    rows.append([sid,st['name'],st['city'],st['country'],st['stype'],
                 st['open_h'],st['close_h'],shifts])
r=put_table(ws,r,['门店编号','门店名称','城市','国家','店型','开店(时)','闭店(时)','班次模板'],
          rows,widths=[10,24,10,8,15,9,9,46])
r+=2; ws.cell(r,1,'口径说明').font=Font(bold=True,size=10); r+=1
for n in [
 '1. 班次模板：早班10:00-14:00、中班14:00-18:00、晚班18:00至闭店；国内店闭店22:00（晚班4h）、LA/SEA闭店20:00（晚班2h）、NY闭店21:00（晚班3h）。',
 '2. 一线岗位=资深导购/导购/品牌专员/活动专员；支持岗=收银/库管陈列/陈列维护。覆盖核验仅统计一线岗位可用时段（附件05规则AV-05）。',
 '3. 各店一线人数：SH-S01共11人、CD-S01共6人、LA-P01共7人、NY-P01共7人、SEA-P01共5人。',
 '4. 员工可用时段申报见附件04；一线班次需求人数见附件03（由分时客流预测测算）。',
]:
    ws.cell(r,1,n).font=NOTE_FONT; r+=1
# 班次模板明细
r+=2; ws.cell(r,1,'班次时段明细').font=Font(bold=True,size=10); r+=1
rows2=[]
for sid in W.STORE_ORDER:
    for c in W.SHIFT_ORDER:
        s,e=W.shift_times(sid,c)
        rows2.append([sid,W.SHIFTS[c][0],f"{s:02d}:00-{e:02d}:00",e-s,W.SHIFTS[c][0]=='晚班'])
r=put_table(ws,r,['门店编号','班次','时段','时长(h)','是否晚班(18:00后开始)'],rows2,
          widths=[10,10,14,10,22])
wb.save(os.path.join(ATT,'附件01_门店档案与班次模板.xlsx'))

# ============================================================
# 附件02 员工花名册
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='员工花名册'
r=sheet_title(ws,'附件02 员工花名册（46名可排班员工，不含店长）',
 '口径：合同周天数=劳动合同约定每周工作天数；兼职上限见附件05规则AV-08；未成年判定以排班周内实际周岁为准。')
rows=[]
for rec in decl:
    age_note = ''
    bd = date.fromisoformat(rec['birth'])
    # 排班周内周岁
    age_wk = min((d-bd).days for d in DAYS)/365.25
    minor = '是(未满18周岁)' if age_wk < 18 else '否'
    rows.append([rec['eid'],rec['store'],rec['store_name'],rec['role_cn'],rec['contract_cn'],
                 rec['weekly_days'],rec['birth'],f"{age_wk:.1f}",minor])
r=put_table(ws,r,['工号','门店编号','门店名称','岗位','合同类型','合同周天数','出生日期','排班周周岁(岁)','是否未成年'],
          rows,widths=[11,10,20,12,10,12,12,16,16])
wb.save(os.path.join(ATT,'附件02_员工花名册.xlsx'))

# ============================================================
# 附件03 双11周一线排班需求表
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='双11周一线需求'
r=sheet_title(ws,'附件03 双11主会场周一线排班需求表（2025-11-10~11-16）',
 '口径：一线需求人数=分时客流预测下各班次所需一线在岗人数（每小时需求=ceil(小时客流÷15)，班次需求=班内各小时需求最大值）；仅一线岗位，不含支持岗。')
rows=[]
for m in matrix:
    rows.append([m['store'],m['store_name'],m['date'],m['weekday'],m['shift_name'],m['shift_time'],
                 m['demand']])
r=put_table(ws,r,['门店编号','门店名称','日期','星期','班次','时段','一线需求人数(人)'],
          rows,widths=[10,20,12,8,10,14,18])
# 汇总sheet
ws2=wb.create_sheet('周汇总')
ws2.cell(1,1,'双11周分店一线需求汇总').font=TITLE_FONT
ws2.cell(2,1,'口径：周一线需求人次=7天×各班次需求人数合计；全店合计=5店合计。').font=NOTE_FONT
r=4
hdr=['门店编号','店型','一线人数','周一线需求人次','其中早班','其中中班','其中晚班']
for j,h in enumerate(hdr,1):
    c=ws2.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
r+=1
for sid in W.STORE_ORDER:
    fl_n=len(frontline[sid])
    per={'AM':0,'PM':0,'EVE':0}
    for m in matrix:
        if m['store']==sid: per[m['shift']]+=m['demand']
    tot=sum(per.values())
    vals=[sid,W.STORES[sid]['stype'],fl_n,tot,per['AM'],per['PM'],per['EVE']]
    for j,v in enumerate(vals,1):
        c=ws2.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
r+=1
fl_total = sum(len(frontline[s]) for s in W.STORE_ORDER)
vals=['合计','',fl_total,total_demand,
      sum(m['demand'] for m in matrix if m['shift']=='AM'),
      sum(m['demand'] for m in matrix if m['shift']=='PM'),
      sum(m['demand'] for m in matrix if m['shift']=='EVE')]
for j,v in enumerate(vals,1):
    c=ws2.cell(r,j,v); c.border=THIN; c.font=Font(bold=True); c.alignment=WRAP
for j,w in enumerate([10,15,10,16,10,10,10],1): ws2.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件03_双11周一线排班需求表.xlsx'))

# ============================================================
# 附件04 员工可用时段申报表
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='可用时段申报'
r=sheet_title(ws,'附件04 员工可用时段申报表（双11周）',
 '口径：员工本人申报的每周可用星期与每日可用时段窗口；特殊日期=请假/休息等不可用日期，优先于常规申报（规则AV-07）。')
rows=[]
for rec in decl:
    av_status = rec['status']
    if av_status != '已提交':
        rows.append([rec['eid'],rec['store'],rec['role_cn'],rec['contract_cn'],
                     '—','—','—',av_status,rec['note'] or '未提交申报'])
    else:
        rows.append([rec['eid'],rec['store'],rec['role_cn'],rec['contract_cn'],
                     rec['avail_days'],rec['avail_win'],rec['off_dates'],av_status,''])
r=put_table(ws,r,['工号','门店编号','岗位','合同类型','可用星期(周一~周日)','可用时段窗口','特殊日期(请假/休息)','申报状态','备注'],
          rows,widths=[11,10,12,10,20,22,34,10,26])
wb.save(os.path.join(ATT,'附件04_员工可用时段申报表.xlsx'))

# ============================================================
# 附件05 可用时段核验规则
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='核验规则'
r=sheet_title(ws,'附件05 可用时段核验规则（AV-01~AV-08）',
 '本附件为可用时段核验的唯一规则依据，编号AV-01~AV-08；与劳动规则检查(L系列)相互独立。')
rows=[
 ['AV-01','申报范围','全部46名可排班员工须在排班周开始前提交可用时段申报（可用星期+每日时段窗口+特殊日期）；未提交者核验不通过，不计入任何班次可覆盖人数','申报完整性'],
 ['AV-02','申报有效性','可用时段窗口须完整包含至少一个本店班次时段（早10-14/中14-18/晚18-闭店）；不包含任何完整班次的申报视为无效申报，不计入可覆盖人数','申报完整性'],
 ['AV-03','可用星期','员工仅在申报可用星期内可被排班；非可用星期即使时段窗口覆盖也不计入当日覆盖','覆盖判定'],
 ['AV-04','班次覆盖判定','班次被覆盖当且仅当：①申报状态=已提交；②当日为可用星期且无特殊日期占用；③申报时段窗口完整包含该班次起止时间（含边界，起≤班次开始且班次结束≤止）','覆盖判定'],
 ['AV-05','覆盖统计口径','可覆盖人数=满足AV-04条件的一线岗位员工数（按人头计，不按工时折算）；覆盖核验仅统计一线岗位（资深导购/导购/品牌专员/活动专员），支持岗不参与一线覆盖核验','覆盖判定'],
 ['AV-06','缺口判定','可覆盖人数<一线需求人数(附件03)时构成覆盖缺口，缺口人数=需求-可覆盖；缺口>0的班次须列入异常清单并给出处置建议','缺口判定'],
 ['AV-07','特殊日期优先','员工申报的特殊日期（请假/休息）优先于常规可用星期与时段窗口；特殊日期当天不计入可覆盖','覆盖判定'],
 ['AV-08','兼职天数提示','兼职员工申报可用天数与劳动合同周天数不一致时，列入口径差异提示（信息项，非违规）；一致时无需提示','口径提示'],
]
r=put_table(ws,r,['规则编号','事项','内容','适用环节'],rows,widths=[9,16,100,12])
wb.save(os.path.join(ATT,'附件05_可用时段核验规则.xlsx'))

# ============================================================
# 交付物：双11周员工可用时段核验报告
# ============================================================
wb=openpyxl.Workbook()
# Sheet1 申报完整性核验
ws=wb.active; ws.title='申报完整性核验'
ws.cell(1,1,'双11周员工可用时段申报完整性核验（46人）').font=TITLE_FONT
ws.cell(2,1,'口径：按附件05规则AV-01/AV-02/AV-07核验；有效=窗口含至少一个完整班次；无效窗口=已提交但不含任何完整班次；未提交=未提交申报。').font=NOTE_FONT
r=4
rows=[]
for rec in decl:
    rows.append([rec['eid'],rec['store'],rec['role_cn'],rec['contract_cn'],rec['avail_days'],
                 rec['avail_win'],rec['off_dates'],rec['status'],rec['verdict'],rec['cover_slots']])
r=put_table(ws,r,['工号','门店编号','岗位','合同类型','可用星期','可用时段窗口','特殊日期','申报状态','核验结论','本周可覆盖班次数'],
          rows,widths=[11,10,12,10,18,24,32,10,12,18],
          fill_col=9,fill_fn=lambda row: WARN_FILL if row[8] in ('无效窗口','未提交') else (OK_FILL if row[8]=='有效' else None))
r+=2
ws.cell(r,1,'核验汇总').font=Font(bold=True,size=10); r+=1
from collections import Counter
vc=Counter(rec['verdict'] for rec in decl)
for k in ['有效','无效窗口','未提交']:
    ws.cell(r,1,f'{k}：{vc.get(k,0)}人').font=NOTE_FONT; r+=1
# Sheet2 班次覆盖核验矩阵
ws2=wb.create_sheet('班次覆盖核验矩阵')
ws2.cell(1,1,'双11周班次覆盖核验矩阵（5店×7天×3班次=105槽）').font=TITLE_FONT
ws2.cell(2,1,'口径：一线需求=附件03；可覆盖=满足AV-04的一线员工数；缺口=max(0,需求-可覆盖)；达标=缺口=0。').font=NOTE_FONT
r=4
rows=[]
for m in matrix:
    rows.append([m['store'],m['store_name'],m['date'],m['weekday'],m['shift_name'],m['shift_time'],
                 m['demand'],m['cover'],m['gap'],'达标' if m['gap']==0 else '缺口'])
r=put_table(ws2,r,['门店编号','门店名称','日期','星期','班次','时段','一线需求(人)','可覆盖人数(人)','缺口(人)','核验结果'],
          rows,widths=[10,20,12,8,10,14,14,16,10,10],
          fill_col=10,fill_fn=lambda row: GAP_FILL if row[9]=='缺口' else None)
# Sheet3 缺口与异常清单
ws3=wb.create_sheet('缺口与异常清单')
ws3.cell(1,1,'双11周覆盖缺口与申报异常清单').font=TITLE_FONT
ws3.cell(2,1,'口径：覆盖缺口按AV-06判定；申报异常按AV-01/AV-02判定；处置建议为排班专员核验意见。').font=NOTE_FONT
r=4
ws3.cell(r,1,'一、覆盖缺口（4个班次槽，合计缺口5人次）').font=Font(bold=True,size=10); r+=1
rows=[]
for m in gaps:
    rows.append([m['store'],m['store_name'],m['date'],m['weekday'],m['shift_name'],m['shift_time'],
                 m['demand'],m['cover'],m['gap']])
r=put_table(ws3,r,['门店编号','门店名称','日期','星期','班次','时段','一线需求(人)','可覆盖人数(人)','缺口(人)'],
          rows,widths=[10,20,12,8,10,14,14,16,10],fill_col=9,fill_fn=lambda row:GAP_FILL)
r+=2
ws3.cell(r,1,'二、申报异常（3人）').font=Font(bold=True,size=10); r+=1
anom=[]
for rec in decl:
    if rec['verdict']=='未提交':
        anom.append([rec['eid'],rec['store'],rec['role_cn'],rec['contract_cn'],
                     '申报未提交','未提交可用时段申报，不计入任何班次可覆盖人数（AV-01）',
                     '责成当事人补交申报；补交并核验前该员工不得排入任何班次'])
    elif rec['verdict']=='无效窗口':
        anom.append([rec['eid'],rec['store'],rec['role_cn'],rec['contract_cn'],
                     f"窗口{rec['avail_win']}不含完整班次",'申报时段窗口不包含任何本店完整班次，视为无效申报（AV-02）',
                     '退回员工重新申报可用时段；核验通过前不得排班'])
r=put_table(ws3,r,['工号','门店编号','岗位','合同类型','异常类型','规则依据','处置建议'],
          anom,widths=[11,10,12,10,30,44,40])
r+=2
ws3.cell(r,1,'三、覆盖薄弱提示（信息项，非缺口）').font=Font(bold=True,size=10); r+=1
thin=[
 '1. SEA-P01一线仅5人，为全网最小班组；除上述4个缺口槽外，其余班次可覆盖人数与需求持平（余量0），任何人请假都会形成新缺口，建议大促周前完成替补预案。',
 '2. NY-P01早班在部分日期可覆盖人数=3人，与需求持平；LA-P01晚班可覆盖人数最低=3人，均处于临界。',
 '3. 兼职员工可覆盖班次数有限（按可用星期×窗口折算），大促周如需增援应优先向可用星期含周末的兼职发出邀约。',
]
for t in thin:
    ws3.cell(r,1,t).font=NOTE_FONT; r+=1
# Sheet4 口径与校验
ws4=wb.create_sheet('口径与校验')
ws4.cell(1,1,'口径与校验').font=TITLE_FONT
r=4
kv=[
 ('核验期','2025-11-10~2025-11-16，共7天（双11主会场周）'),
 ('核验对象','46名可排班员工（不含店长）；覆盖核验仅计一线岗位36人'),
 ('申报核验','有效43人、无效窗口1人(YG-CD-05)、未提交2人(YG-SH-02/YG-SEA-05)'),
 ('覆盖矩阵','5店×7天×3班次=105个班次槽；一线需求合计248人次（与分时客流预测口径一致）'),
 ('缺口判定','可覆盖<需求即缺口；本周共4个缺口槽、合计缺口5人次，全部集中于SEA-P01晚班'),
 ('达标率','班次槽达标率=101/105≈96.2%（分母=105个店日班次槽）；缺口人次=5人次'),
 ('分时需求来源','附件03一线需求人数=ceil(小时客流÷15)班次最大值口径（预测任务同源）'),
 ('边界说明','覆盖人数按人头计不按工时折算；同一员工可同时计入多个班次的可覆盖（上限口径）；特殊日期优先于常规申报'),
]
put_kv(ws4,r,kv)
wb.save(os.path.join(DEL,'双11周员工可用时段核验报告.xlsx'))

# ============================================================
# derived.json
# ============================================================
per_store_gap={}
for m in gaps: per_store_gap.setdefault(m['store'],[]).append(m)
store_week_demand={sid:sum(m['demand'] for m in matrix if m['store']==sid) for sid in W.STORE_ORDER}
shift_week_demand={c:sum(m['demand'] for m in matrix if m['shift']==c) for c in W.SHIFT_ORDER}
# 各店各班次可覆盖人数范围(用于薄弱提示)
cov_range={}
for sid in W.STORE_ORDER:
    for c in W.SHIFT_ORDER:
        vals=[m['cover'] for m in matrix if m['store']==sid and m['shift']==c]
        cov_range[f'{sid}|{c}']={'min':min(vals),'max':max(vals)}

derived={
 'period':'2025-11-10~2025-11-16',
 'matrix':matrix,
 'decl':[{k:v for k,v in d.items() if k not in ('note',)} for d in decl],
 'gaps':gaps,
 'totals':{'slots':total_slots,'covered_slots':covered_slots,'gap_slots':len(gaps),
           'total_demand':total_demand,'total_gap':total_gap,
           'slot_pass_rate':round(covered_slots/total_slots*100,1)},
 'store_week_demand':store_week_demand,
 'shift_week_demand':shift_week_demand,
 'cov_range':cov_range,
 'verdict_counts':{k:vc.get(k,0) for k in ['有效','无效窗口','未提交']},
 'frontline_count':{sid:len(frontline[sid]) for sid in W.STORE_ORDER},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('done. slots',total_slots,'gap_slots',len(gaps),'total_gap',total_gap,'pass_rate',derived['totals']['slot_pass_rate'])
print('verdicts',derived['verdict_counts'],'store_demand',store_week_demand,'grand',total_demand)
print('gaps:',[(g['store'],g['date'],g['shift'],g['demand'],g['cover'],g['gap']) for g in gaps])
