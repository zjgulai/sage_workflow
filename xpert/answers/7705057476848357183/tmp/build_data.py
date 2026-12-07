#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057476848357183 · 门店排班与工时工作流/检查排班劳动规则（双11周）
场景：棉朵BloomBaby 双11主会场周(2025-11-10~11-16)排班草案已提交，
按L1~L10劳动规则逐项核查，输出违规明细、规则统计与整改建议。
产出：attachments 6份xlsx + deliverables 1份xlsx + tmp/derived.json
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
HIGH_FILL=PatternFill('solid',fgColor='F8CBAD'); MID_FILL=PatternFill('solid',fgColor='FFF2CC')
OK_FILL=PatternFill('solid',fgColor='E2EFDA')

PS,PE = date(2025,11,10), date(2025,11,16)
DAYS = [PS+timedelta(days=i) for i in range(7)]
WD_NAME = ['周一','周二','周三','周四','周五','周六','周日']
ROLE_CN = {'资深导购':'资深导购','导购':'导购','收银':'收银','库管陈列':'库管/陈列',
           '品牌专员':'品牌专员','活动专员':'活动专员','陈列维护':'陈列维护'}
CONTRACT_CN = {'全职':'全职','兼职':'兼职'}

# ============================================================
# 排班草案：基线 + 覆盖层（与调优脚本一致，固定种子可复算）
# ============================================================
OVERRIDES = {
    ('YG-LA-02','2025-11-11'): (['AM','PM','EVE'], True),
    ('YG-SH-06','2025-11-16'): (['AM','EVE'], True),
    ('YG-SH-08','2025-11-13'): (['PM','EVE'], True),
    ('YG-CD-07','2025-11-10'): (['AM'], False),
    ('YG-CD-07','2025-11-14'): (['AM'], False),
    ('YG-CD-07','2025-11-15'): (['AM'], False),
    ('YG-SH-03','2025-11-11'): (['AM'], False),
    ('YG-SH-03','2025-11-12'): (['AM'], False),
    ('YG-CD-06','2025-11-12'): (['EVE'], False),
    ('YG-SEA-03','2025-11-12'): (['EVE'], False),
    ('YG-LA-04','2025-11-14'): (['PM','EVE'], True),
    ('YG-SH-07','2025-11-13'): (['PM','EVE'], False),
    ('YG-NY-05','2025-11-14'): None,
}
APPROVALS = {
 'YG-SH-08':[{'kind':'hours','hours':50,'status':'已批准','approver':'华东区人力经理·王岚',
              'adate':'2025-11-06','start':'2025-11-10','end':'2025-11-16'}],
 'YG-SH-03':[{'kind':'days7','status':'已批准','approver':'','adate':'2025-11-06',
              'start':'2025-11-10','end':'2025-11-16'}],
}
KIND_CN = {'hours':'周工时加班','days7':'连续7天工作'}

sched = W.gen_schedule(PS, PE, seed=95)
W.apply_overrides(sched, OVERRIDES)
viol, promo = W.check_labor(sched, PS, PE, APPROVALS)
viol9 = W.check_approvals(APPROVALS, PS, PE)
allv = viol + viol9
assert promo == 'double11'

# 员工周汇总指标（供交付物与derived共用）
emp_week={}
for rec in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = rec
    hrs=0.0; work=0; eve=0; maxs=0; cur=0
    for d in DAYS:
        g=W.sched_get(sched,eid,d); codes=g['shifts']
        if codes:
            work+=1; cur+=1; maxs=max(maxs,cur)
            hrs+=sum(W.shift_hours(sid,c) for c in codes)
            if any(W.shift_times(sid,c)[0]>=18 for c in codes): eve+=1
        else: cur=0
    emp_week[eid]={'store':sid,'role':role,'contract':ctype,'workdays':work,
                   'max_streak':maxs,'hours':round(hrs,1),'eve_days':eve}

def shift_str(codes):
    if not codes: return '休息'
    return '+'.join(codes)

def meal_str(emp_sid, codes, meal):
    if len(codes)!=2: return '—'
    return '已标注' if meal else '未标注'

# ============================================================
# 附件01 门店档案与班次模板（与任务2同源）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='门店档案'
ws.cell(1,1,'附件01 门店档案与班次模板（双11周劳动规则核查基准）').font=TITLE_FONT
ws.cell(2,1,'口径：门店网络5家=国内直营体验店2家+北美品牌合作店3家；核查期2025-11-10~11-16共7天；全周营业无休息日。').font=NOTE_FONT
r=4
rows=[]
for sid in W.STORE_ORDER:
    st=W.STORES[sid]
    shifts='、'.join(f"{W.SHIFTS[c][0]}{W.shift_label(sid,c)}" for c in W.SHIFT_ORDER)
    rows.append([sid,st['name'],st['city'],st['country'],st['stype'],st['open_h'],st['close_h'],shifts])
for j,h in enumerate(['门店编号','门店名称','城市','国家','店型','开店(时)','闭店(时)','班次模板'],1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([10,24,10,8,15,9,9,46],1): ws.column_dimensions[get_column_letter(j)].width=w
r+=2; ws.cell(r,1,'口径说明').font=Font(bold=True,size=10); r+=1
for n in [
 '1. 班次模板：早班10:00-14:00、中班14:00-18:00、晚班18:00至闭店；国内店闭店22:00（晚班4h）、LA/SEA闭店20:00（晚班2h）、NY闭店21:00（晚班3h）。',
 '2. 晚班=18:00后开始的班次（L1定义）；单日工时上限按店型区分（国内≤9h/北美≤8h）。',
 '3. 员工花名册见附件02；可用时段申报见附件03；排班草案见附件04；审批记录见附件05；规则见附件06。',
]:
    ws.cell(r,1,n).font=NOTE_FONT; r+=1
wb.save(os.path.join(ATT,'附件01_门店档案与班次模板.xlsx'))

# ============================================================
# 附件02 员工花名册
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='员工花名册'
ws.cell(1,1,'附件02 员工花名册（46名可排班员工，不含店长）').font=TITLE_FONT
ws.cell(2,1,'口径：合同周天数=劳动合同约定每周工作天数；未成年判定以排班周内实际周岁为准（满18周岁生日当日解禁晚班）。').font=NOTE_FONT
r=4
rows=[]
for rec in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = rec
    bd=date.fromisoformat(birth)
    age_wk=min((d-bd).days for d in DAYS)/365.25
    minor='是(未满18周岁)' if age_wk<18 else '否'
    rows.append([eid,sid,W.STORES[sid]['name'],ROLE_CN.get(role,role),CONTRACT_CN[ctype],
                 wdays,birth,f'{age_wk:.1f}',minor])
for j,h in enumerate(['工号','门店编号','门店名称','岗位','合同类型','合同周天数','出生日期','排班周周岁(岁)','是否未成年'],1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([11,10,20,12,10,12,12,16,16],1): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件02_员工花名册.xlsx'))

# ============================================================
# 附件03 员工可用时段申报表
# ============================================================
WD_SHORT=['一','二','三','四','五','六','日']
def avail_days_str(emp): return ''.join(WD_SHORT[i] for i in sorted(emp['avail_days']))
def hm(m): return f'{m//60:02d}:{m%60:02d}'
def avail_win_str(e,sid):
    av=e['avail']
    if av['status']!='已提交': return '—'
    w=av['win']
    if w is None:
        st=W.STORES[sid]; return f"本店全时段({st['open_h']:02d}:00-{st['close_h']:02d}:00)"
    return f'{hm(w[0])}-{hm(w[1])}'
def off_str(e):
    av=e['avail']
    if av['status']!='已提交' or not av['off']: return '—'
    parts=[]
    for ds,o in sorted(av['off'].items()):
        d=date.fromisoformat(ds)
        parts.append(f"{ds[5:]}({WD_NAME[d.weekday()]})"+('全天' if o=='全天' else f'{hm(o[0])}-{hm(o[1])}'))
    return '；'.join(parts)

wb=openpyxl.Workbook(); ws=wb.active; ws.title='可用时段申报'
ws.cell(1,1,'附件03 员工可用时段申报表（双11周）').font=TITLE_FONT
ws.cell(2,1,'口径：员工本人申报的每周可用星期与每日可用时段窗口；特殊日期优先于常规申报（规则L10）。').font=NOTE_FONT
r=4
rows=[]
for rec in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = rec
    e=W.EMP[eid]
    if av['status']!='已提交':
        rows.append([eid,sid,ROLE_CN.get(role,role),CONTRACT_CN[ctype],'—','—','—',av['status'],av.get('note','')])
    else:
        rows.append([eid,sid,ROLE_CN.get(role,role),CONTRACT_CN[ctype],avail_days_str(e),
                     avail_win_str(e,sid),off_str(e),av['status'],''])
for j,h in enumerate(['工号','门店编号','岗位','合同类型','可用星期(周一~周日)','可用时段窗口','特殊日期(请假/休息)','申报状态','备注'],1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([11,10,12,10,20,24,36,10,26],1): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件03_员工可用时段申报表.xlsx'))

# ============================================================
# 附件04 双11周排班草案（46人×7天）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='排班明细'
ws.cell(1,1,'附件04 双11主会场周排班草案（2025-11-10~11-16，46人×7天）').font=TITLE_FONT
ws.cell(2,1,'口径：班次代码AM=早班10-14/PM=中班14-18/EVE=晚班18-闭店；"班次组合"为同日排班；用餐休息标注仅对双班且合计>6h的班次有效（规则L8）。').font=NOTE_FONT
r=4
rows=[]
for rec in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = rec
    e=W.EMP[eid]
    for d in DAYS:
        g=W.sched_get(sched,eid,d)
        codes=g['shifts']
        day_h=sum(W.shift_hours(sid,c) for c in codes)
        rows.append([eid,sid,ROLE_CN.get(role,role),CONTRACT_CN[ctype],
                     d.isoformat(),WD_NAME[d.weekday()],shift_str(codes),
                     ','.join(codes) if codes else '',day_h,
                     meal_str(sid,codes,g['meal'])])
for j,h in enumerate(['工号','门店编号','岗位','合同类型','日期','星期','班次组合','班次代码','当日工时(h)','用餐休息标注'],1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([11,10,12,10,12,8,14,14,12,20],1): ws.column_dimensions[get_column_letter(j)].width=w
# 员工周汇总sheet
ws2=wb.create_sheet('员工周汇总')
ws2.cell(1,1,'双11周员工周汇总').font=TITLE_FONT
ws2.cell(2,1,'口径：周工时=7天各班次时长合计；连续工作天数=最长连续出勤日数；晚班天数=含18:00后开始班次的天数。').font=NOTE_FONT
r=4
rows=[]
for rec in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = rec
    e=W.EMP[eid]
    hrs=0.0; work=0; eve=0; streak=0; maxs=0; cur=0
    for d in DAYS:
        g=W.sched_get(sched,eid,d); codes=g['shifts']
        if codes:
            work+=1; cur+=1; maxs=max(maxs,cur)
            hrs+=sum(W.shift_hours(sid,c) for c in codes)
            if any(W.shift_times(sid,c)[0]>=18 for c in codes): eve+=1
        else: cur=0
    rows.append([eid,sid,ROLE_CN.get(role,role),CONTRACT_CN[ctype],work,maxs,round(hrs,1),eve])
for j,h in enumerate(['工号','门店编号','岗位','合同类型','出勤天数','最长连续天数','周工时(h)','晚班天数'],1):
    c=ws2.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws2.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([11,10,12,10,10,14,12,10],1): ws2.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件04_双11周排班草案.xlsx'))

# ============================================================
# 附件05 加班审批记录
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='加班审批记录'
ws.cell(1,1,'附件05 双11周加班审批记录').font=TITLE_FONT
ws.cell(2,1,'口径：审批记录由区域人力/店长提交；大促周全职>44h或连续>6天须有效审批（规则L9）；审批有效性核查见规则L9定义。').font=NOTE_FONT
r=4
rows=[]
for eid,arr in APPROVALS.items():
    e=W.EMP[eid]
    for a in arr:
        rows.append([eid,e['store'],ROLE_CN.get(e['role'],e['role']),KIND_CN.get(a['kind'],a['kind']),
                     a.get('hours','—'),a.get('status',''),a.get('approver',''),a.get('adate',''),
                     a.get('start',''),a.get('end','')])
for j,h in enumerate(['工号','门店编号','岗位','审批类型','申请工时(h)','审批状态','审批人','审批日期','覆盖开始','覆盖结束'],1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        if j==7 and v=='': c.fill=HIGH_FILL
    r+=1
for j,w in enumerate([11,10,12,16,12,10,20,12,12,12],1): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件05_加班审批记录.xlsx'))

# ============================================================
# 附件06 劳动规则检查清单（L1~L10）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='劳动规则'
r=4
ws.cell(1,1,'附件06 门店排班劳动规则检查清单（L1~L10）').font=TITLE_FONT
ws.cell(2,1,'本附件为劳动规则核查的唯一规则依据；本周为大促周（双11），适用大促审批通道。').font=NOTE_FONT
rows=[[c,n,t] for c,n,t in W.RULES]
for j,h in enumerate(['规则编号','规则名称','规则内容'],1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([9,16,100],1): ws.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件06_劳动规则检查清单.xlsx'))

# ============================================================
# 交付物：双11周排班劳动规则核查报告
# ============================================================
wb=openpyxl.Workbook()
# Sheet1 排班明细（与附件04同源+违规标注? 不——违规明细独立sheet）
ws=wb.active; ws.title='排班明细'
ws.cell(1,1,'双11周排班明细（46人×7天=322格）').font=TITLE_FONT
ws.cell(2,1,'口径：与附件04排班草案一致；班次代码AM/PM/EVE；当日工时按各店班次时长合计。').font=NOTE_FONT
r=4
rows=[]
for rec in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = rec
    for d in DAYS:
        g=W.sched_get(sched,eid,d); codes=g['shifts']
        day_h=sum(W.shift_hours(sid,c) for c in codes)
        rows.append([eid,sid,ROLE_CN.get(role,role),CONTRACT_CN[ctype],
                     d.isoformat(),WD_NAME[d.weekday()],shift_str(codes),day_h])
for j,h in enumerate(['工号','门店编号','岗位','合同类型','日期','星期','班次组合','当日工时(h)'],1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([11,10,12,10,12,8,14,12],1): ws.column_dimensions[get_column_letter(j)].width=w
# Sheet2 违规明细
ws2=wb.create_sheet('违规明细')
ws2.cell(1,1,'双11周排班劳动规则违规明细（共20条）').font=TITLE_FONT
ws2.cell(2,1,'口径：按附件06规则L1~L10逐项核查；严重度high=工时/未成年/连续天数类，mid=结构/标注/可用时段/审批类。').font=NOTE_FONT
r=4
RULE_NAME={c:n for c,n,t in W.RULES}
rows=[]
for x in sorted(allv,key=lambda z:(z['rule'],z['eid'])):
    rows.append([x['rule'],RULE_NAME.get(x['rule'],''),x['eid'],x['store'],
                 '、'.join(x['dates']),x['evidence'],x['severity'],'high' if x['severity']=='high' else 'mid'])
for j,h in enumerate(['规则编号','规则名称','工号','门店编号','涉及日期','违规证据','严重度','严重度(中英)'],1):
    c=ws2.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws2.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        if j==7:
            c.fill = HIGH_FILL if v=='high' else MID_FILL
    r+=1
for j,w in enumerate([9,14,11,10,26,60,8,14],1): ws2.column_dimensions[get_column_letter(j)].width=w
# Sheet3 规则统计
ws3=wb.create_sheet('规则统计')
ws3.cell(1,1,'双11周劳动规则核查统计').font=TITLE_FONT
ws3.cell(2,1,'口径：违规条数按规则条目计（同一员工同一规则多日期合并为1条）；涉及员工16人。').font=NOTE_FONT
r=4
from collections import Counter
rc=Counter(x['rule'] for x in allv); ec=Counter(x['eid'] for x in allv); sc=Counter(x['store'] for x in allv)
high_n=sum(1 for x in allv if x['severity']=='high'); mid_n=len(allv)-high_n
tot_slots=sum(len(W.sched_get(sched,r[0],d)['shifts']) for r in W.ROSTER for d in DAYS)
tot_hours=sum(W.shift_hours(r[1],c) for r in W.ROSTER for d in DAYS for c in W.sched_get(sched,r[0],d)['shifts'])
store_dist=' / '.join(f'{s}:{sc.get(s,0)}' for s in W.STORE_ORDER if sc.get(s,0))
top_hrs=sorted(((emp_week[e]['hours'],e) for e in emp_week),reverse=True)[:2]
top_str='、'.join(f'{e} {h:.0f}h' for h,e in top_hrs)
rows=[]
for c,n,t in W.RULES:
    rows.append([c,n,rc.get(c,0),'违规' if rc.get(c,0) else '合规',t])
for j,h in enumerate(['规则编号','规则名称','违规条数','核查结论','规则内容'],1):
    c=ws3.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws3.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        if j==3 and v>0: ws3.cell(r,j).fill=HIGH_FILL if False else MID_FILL
    r+=1
r+=2
ws3.cell(r,1,'汇总指标').font=Font(bold=True,size=10); r+=1
for k,v in [('违规总条数',len(allv)),('涉及员工数',len(ec)),('高严重度条数',high_n),('中严重度条数',mid_n),
            ('门店分布',store_dist),
            ('周工时最高',f'{top_str}（均超44h大促上限）'),
            ('全周出勤班次数',tot_slots),('全周总工时',f'{tot_hours:.0f}h')]:
    ws3.cell(r,1,k).font=Font(bold=True); ws3.cell(r,2,v).alignment=WRAP; r+=1
# Sheet4 审批核验
ws4=wb.create_sheet('审批核验')
ws4.cell(1,1,'双11周加班审批记录核验').font=TITLE_FONT
ws4.cell(2,1,'口径：大促周全职>44h或连续>6天须有效审批；有效=已批准+审批人非空+审批日期+范围覆盖+工时≤48h（规则L9）。').font=NOTE_FONT
r=4
rows=[]
for eid,arr in APPROVALS.items():
    e=W.EMP[eid]
    for a in arr:
        probs=[]
        if not a.get('approver'): probs.append('缺审批人')
        if not a.get('adate'): probs.append('缺审批日期')
        if a.get('status')!='已批准': probs.append(f"状态={a.get('status')}")
        if a.get('kind')=='hours' and (a.get('hours') or 0)>48: probs.append('申请工时>48h绝对上限')
        rows.append([eid,e['store'],ROLE_CN.get(e['role'],e['role']),KIND_CN.get(a['kind'],a['kind']),
                     a.get('hours','—'),a.get('status',''),a.get('approver','') or '（空）',a.get('adate',''),
                     a.get('start',''),a.get('end',''),'无效' if probs else '有效','、'.join(probs)])
for j,h in enumerate(['工号','门店编号','岗位','审批类型','申请工时(h)','审批状态','审批人','审批日期','覆盖开始','覆盖结束','核验结论','缺陷说明'],1):
    c=ws4.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for row in rows:
    for j,v in enumerate(row,1):
        c=ws4.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        if j==11: c.fill=HIGH_FILL if v=='无效' else OK_FILL
    r+=1
for j,w in enumerate([11,10,12,16,12,10,16,12,12,12,10,30],1): ws4.column_dimensions[get_column_letter(j)].width=w
r+=2
ws4.cell(r,1,'说明：YG-SH-08审批申请50h>48h绝对上限→审批无效，其48h周工时按无有效审批处理（L4+L9）；YG-SH-03审批缺审批人→审批无效，其7天连续工作按无有效审批处理（L5+L9）。').font=NOTE_FONT
# Sheet5 口径与校验
ws5=wb.create_sheet('口径与校验')
ws5.cell(1,1,'口径与校验').font=TITLE_FONT
r=4
kv=[
 ('核查期','2025-11-10~2025-11-16，共7天；大促周=双11（PROMO_WEEKS.double11:11-08~11-21），适用大促审批通道'),
 ('核查对象','46名可排班员工×7天=322个排班格；另核验2条加班审批记录'),
 ('规则依据','附件06规则L1~L10；L9审批有效性=已批准+审批人+审批日期+范围覆盖+工时≤48h'),
 ('违规合并口径','同一员工同一规则多日期合并为1条违规记录；L4/L5与L9分别计数（规则违反+审批缺陷各计1条）'),
 ('严重度','high=单日工时/周工时/连续天数/未成年/同日班次结构；mid=用餐标注/可用时段/审批记录缺陷'),
 ('可用时段口径','排班班次须完全落在已提交且已核验的可用时段内；未提交申报或窗口不含完整班次均违规（L10）'),
 ('数据边界','排班草案为店长排班系统导出稿；审批记录为区域人力系统导出；两者均为核查输入，不预设结论'),
]
for i,(k,v) in enumerate(kv):
    c1=ws5.cell(r+i,1,k); c1.border=THIN; c1.font=Font(bold=True); c1.alignment=WRAP
    c2=ws5.cell(r+i,2,v); c2.border=THIN; c2.alignment=WRAP
ws5.column_dimensions['A'].width=20; ws5.column_dimensions['B'].width=110
wb.save(os.path.join(DEL,'双11周排班劳动规则核查报告.xlsx'))

# ============================================================
# derived.json
# ============================================================
sched_rows=[]
for rec in W.ROSTER:
    eid,sid,role,ctype,wdays,birth,av = rec
    for d in DAYS:
        g=W.sched_get(sched,eid,d)
        sched_rows.append({'eid':eid,'store':sid,'date':d.isoformat(),'weekday':WD_NAME[d.weekday()],
                           'shifts':g['shifts'],'meal':g['meal'],
                           'hours':round(sum(W.shift_hours(sid,c) for c in g['shifts']),1)})

derived={
 'period':'2025-11-10~2025-11-16','promo':'double11',
 'violations':allv,
 'rule_counts':dict(rc),'store_counts':dict(sc),'emp_counts':dict(ec),
 'emp_week':emp_week,'sched_rows':sched_rows,
 'approvals':APPROVALS,
 'totals':{'violations':len(allv),'high':high_n,'mid':mid_n,'employees':len(ec),
           'shift_slots':tot_slots,'total_hours':round(tot_hours,1)},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('done. violations',len(allv),dict(rc))
print('by store',dict(sc),'employees',len(ec))
