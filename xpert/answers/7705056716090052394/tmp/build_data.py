#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056716090052394 · 门店排班与工时工作流/预测门店分时客流
场景：棉朵BloomBaby 双11主会场周(2025-11-10~11-16)门店分时客流预测
与一线人力需求测算，为排班编制提供底稿。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave95_common as W
import wave36_common as WC
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
style_sheet = WC.style_sheet

HDR_FILL=PatternFill('solid',fgColor='1F4E79'); HDR_FONT=Font(color='FFFFFF',bold=True,size=10)
TITLE_FONT=Font(bold=True,size=12,color='1F4E79'); NOTE_FONT=Font(size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
PEAK_FILL=PatternFill('solid',fgColor='F8CBAD'); OK_FILL=PatternFill('solid',fgColor='E2EFDA')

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

def put_kv(ws,r0,rows,widths=(30,110)):
    for i,(k,v) in enumerate(rows):
        c1=ws.cell(r0+i,1,k); c1.border=THIN; c1.font=Font(bold=True); c1.alignment=WRAP
        c2=ws.cell(r0+i,2,v); c2.border=THIN; c2.alignment=WRAP
    ws.column_dimensions['A'].width=widths[0]; ws.column_dimensions['B'].width=widths[1]
    return r0+len(rows)

PS,PE = date(2025,11,10), date(2025,11,16)
DAYS = [PS+timedelta(days=i) for i in range(7)]
WD_NAME = ['周一','周二','周三','周四','周五','周六','周日']

# ============================================================
# 预测数据：逐日逐小时客流 + 班次需求
# ============================================================
forecast = {}   # (sid, date, hour) -> footfall(1位小数)
need_h = {}     # (sid, date, hour) -> need
shift_need = {} # (sid, date, shift) -> need
daily_tot = {}  # (sid, date) -> footfall(附件03口径=基准×系数)
for sid in W.STORE_ORDER:
    for d in DAYS:
        ff = W.forecast_foot(sid, d)          # {hour: foot} 历史占比口径
        hd = W.hourly_demand(sid, d)
        daily_tot[(sid,d)] = float(W.daily_foot(sid, d))
        for h in W.store_slots(sid):
            forecast[(sid,d,h)] = ff[h]
            need_h[(sid,d,h)] = hd[h][1]
        for c in W.SHIFT_ORDER:
            if c=='EVE' and W.STORES[sid]['close_h']<=18: continue
            shift_need[(sid,d,c)] = W.shift_need(sid,d,c)

# ============================================================
# 附件01 门店档案与营业时间
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='门店档案'
r=sheet_title(ws,'附件01 门店档案与营业时间（双11排班预测基准）',
 '口径：门店网络5家=国内直营体验店2家+北美品牌合作店3家；预测期2025-11-10~11-16共7天；基准日客流=日均到店人次。')
rows=[]
for sid in W.STORE_ORDER:
    st=W.STORES[sid]
    shifts='、'.join(f"{W.SHIFTS[c][0]}{W.shift_label(sid,c)}" for c in W.SHIFT_ORDER if c!='EVE' or st['close_h']>18)
    rows.append([sid,st['name'],st['city'],st['country'],st['stype'],st['open_h'],st['close_h'],
                 st['base_foot'],shifts,W.CAP_H])
r=put_table(ws,r,['门店编号','门店名称','城市','国家','店型','开店(时)','闭店(时)','基准日均客流(人)','班次模板','一线人均小时接待能力(顾客/人·时)'],
          rows,widths=[10,24,10,8,15,9,9,16,44,20])
r+=2; ws.cell(r,1,'口径说明').font=Font(bold=True,size=10); r+=1
for n in [
 '1. 班次模板：早班10:00-14:00、中班14:00-18:00、晚班18:00至闭店；国内店闭店22:00（晚班4h）、LA/SEA闭店20:00（晚班2h）、NY闭店21:00（晚班3h）。',
 '2. 基准日均客流=常态工作日（日客流系数1.0）到店人次，由附件03逐日系数放大。',
 '3. 一线人均每小时接待能力=15顾客/人·小时（附件04规则P3），仅适用于导购/品牌服务/活动专员等一线岗位。',
 '4. 收银、库管/陈列、陈列维护等支持岗不按客流测算，按门店最低配置排班（附件04规则P6）。',
 '5. 门店条线在岗46人（不含店长），其中一线岗位36人、支持岗10人。',
]:
    ws.cell(r,1,n).font=NOTE_FONT; r+=1
wb.save(os.path.join(ATT,'附件01_门店档案与营业时间.xlsx'))

# ============================================================
# 附件02 历史分时客流数据（近4周 2025-10-13~11-09，按星期几×小时平均）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史分时客流'
r=sheet_title(ws,'附件02 历史分时客流（2025-10-13~11-09 四周平均，按星期×小时）',
 '口径：取历史窗口内同一星期几的4天，逐小时客流算术平均；日均客流=当日各小时平均之和。供附件04规则P2分时结构使用。')
hdr=['门店编号','星期','小时起始(时)','平均小时客流(人)','日均客流合计(人)']
rows=[]
for sid in W.STORE_ORDER:
    for wd in range(7):
        day_avg, hh = W.hist_weekday(sid, wd)
        for h in W.store_slots(sid):
            rows.append([sid, WD_NAME[wd], h, round(hh[h],1), round(day_avg,1)])
r=put_table(ws,r,hdr,rows,widths=[10,8,14,18,16])
# 汇总说明
r+=2
ws.cell(r,1,'数据说明').font=Font(bold=True,size=10); r+=1
for n in [
 '1. 历史窗口=2025-10-13~2025-11-09共28天，其中双11预热(11-08/09)仅2天，对星期几均值影响<7%，按全量纳入。',
 '2. 分时结构=各小时平均客流÷日均客流合计；预测小时客流=预测日客流×分时结构（附件04规则P2）。',
 '3. 北美店(US)营业至20:00/21:00，无21时后数据；国内店营业至22:00，有21时档。',
 '4. 数据含门店正常波动噪声（±4%），均值已平滑；异常闭店日已剔除（历史窗口内无闭店记录）。',
]:
    ws.cell(r,1,n).font=NOTE_FONT; r+=1
wb.save(os.path.join(ATT,'附件02_历史分时客流数据.xlsx'))

# ============================================================
# 附件03 双11周日客流预测
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='双11周日客流预测'
r=sheet_title(ws,'附件03 双11主会场周日客流预测（2025-11-10~11-16）',
 '口径：预测日客流=门店基准日均客流×当日客流系数；系数见附件04规则P1及门店档案。')
rows=[]
for d in DAYS:
    for sid in W.STORE_ORDER:
        rows.append([sid,d.isoformat(),WD_NAME[d.weekday()],W.day_type(d),W.day_mult(d),daily_tot[(sid,d)]])
r=put_table(ws,r,['门店编号','日期','星期','时段类型','客流系数','预测日客流(人)'],rows,
          widths=[10,12,8,14,10,16])
# 汇总sheet
ws2=wb.create_sheet('周汇总')
ws2.cell(1,1,'双11周分店预测汇总').font=TITLE_FONT
ws2.cell(2,1,'口径：周总客流=7天预测日客流合计；峰值日=周内日客流最大日。').font=NOTE_FONT
r=4
hdr=['门店编号','店型','周总客流(人)','日均客流(人)','峰值日','峰值日客流(人)']
for j,h in enumerate(hdr,1):
    c=ws2.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
r+=1
for sid in W.STORE_ORDER:
    tot=sum(daily_tot[(sid,d)] for d in DAYS)
    pk=max(DAYS,key=lambda d: daily_tot[(sid,d)])
    vals=[sid,W.STORES[sid]['stype'],round(tot,1),round(tot/7,1),pk.isoformat(),daily_tot[(sid,pk)]]
    for j,v in enumerate(vals,1):
        c=ws2.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([10,15,14,14,12,16],1): ws2.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件03_双11周日客流预测.xlsx'))

# ============================================================
# 附件04 分时客流预测与人力需求规则
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='预测与人力需求规则'
r=sheet_title(ws,'附件04 分时客流预测与一线人力需求规则（P1~P8）',
 '本附件为双11周分时客流预测与排班人力需求测算的唯一规则依据，编号P1~P8。')
rows=[
 ['P1','日客流预测','预测日客流=基准日均客流(附件01)×当日客流系数(附件03)；系数按门店档案统一口径','客流预测'],
 ['P2','分时结构','小时客流占比=附件02同星期几"平均小时客流÷日均客流合计"；预测小时客流=预测日客流×占比，保留1位小数','客流预测'],
 ['P3','一线接待能力','一线岗位(导购/资深导购/品牌专员/活动专员)人均每小时接待15顾客；每小时一线需求=ceil(小时客流÷15)','人力需求'],
 ['P4','班次需求','班次一线需求人数=该班次覆盖时段内各小时需求的最大值（保证峰值小时覆盖）；班次时段=早10-14/中14-18/晚18-闭店','人力需求'],
 ['P5','支持岗配置','收银岗每店每日≥2人次(早+中班各1)；库管/陈列、陈列维护每店每日≥1人次(早班)；不按客流测算','人力需求'],
 ['P6','覆盖率目标','各班次一线在岗人数≥该班次一线需求人数；大促周允许缺口≤1人/班次，缺口>1须提交增补申请','排班校验'],
 ['P7','交付口径','输出=分日分时客流预测表+班次一线需求测算表+口径说明；所有数字须可由附件01~04复算','交付要求'],
 ['P8','数据边界','历史窗口2025-10-13~11-09；预测期2025-11-10~11-16；不使用11-17后数据；门店休息日=无（全周营业）','数据边界'],
]
put_table(ws,r,['规则编号','事项','内容','适用环节'],rows,widths=[9,16,95,12])
wb.save(os.path.join(ATT,'附件04_分时客流预测与人力需求规则.xlsx'))

# ============================================================
# 交付物：双11周门店分时客流预测与一线人力需求表
# ============================================================
wb=openpyxl.Workbook()
# Sheet1 分日分时客流预测
ws=wb.active; ws.title='分时客流预测'
r=sheet_title(ws,'双11周门店分时客流预测（2025-11-10~11-16）',
 '口径：小时客流=预测日客流×附件02同星期几分时占比（规则P2）；保留1位小数。')
# 动态小时列表：统一列10~21点档，US店21点为"—"
hours_all=list(range(10,22))
hdr=['门店编号','日期','星期','预测日客流(人)']+[f'{h}:00起' for h in hours_all]
# 手写表头（含动态列）
for j,h in enumerate(hdr,1):
    c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for sid in W.STORE_ORDER:
    slots=W.store_slots(sid)
    for d in DAYS:
        row=[sid,d.isoformat(),WD_NAME[d.weekday()],round(daily_tot[(sid,d)],1)]
        for h in hours_all:
            if h in slots:
                row.append(round(forecast[(sid,d,h)],1))
            else:
                row.append('—')
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if j>=5 and isinstance(v,float): c.number_format='0.0'
        r+=1
widths=[10,12,8,15]+[9]*12
for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
# Sheet2 班次一线需求测算
ws2=wb.create_sheet('班次一线需求')
ws2.cell(1,1,'双11周班次一线需求测算').font=TITLE_FONT
ws2.cell(2,1,'口径：班次需求=班内各小时需求最大值(规则P4)；每小时需求=ceil(小时客流÷15)(规则P3)；支持岗配置见规则P5。').font=NOTE_FONT
r=4
hdr=['门店编号','日期','星期','早班10-14需求(人)','中班14-18需求(人)','晚班18-闭店需求(人)','当日一线需求合计(人)','日客流(人)']
for j,h in enumerate(hdr,1):
    c=ws2.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
r+=1
for sid in W.STORE_ORDER:
    for d in DAYS:
        am=shift_need[(sid,d,'AM')]; pm=shift_need[(sid,d,'PM')]
        eve=shift_need.get((sid,d,'EVE'),'-')
        tot=am+pm+(eve if isinstance(eve,int) else 0)
        row=[sid,d.isoformat(),WD_NAME[d.weekday()],am,pm,eve,tot,round(daily_tot[(sid,d)],1)]
        for j,v in enumerate(row,1):
            c=ws2.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r+=1
for j,w in enumerate([10,12,8,16,16,18,18,12],1): ws2.column_dimensions[get_column_letter(j)].width=w
# Sheet3 口径与校验
ws3=wb.create_sheet('口径与校验')
ws3.cell(1,1,'口径与校验').font=TITLE_FONT
r=4
# 汇总统计
tot_week={sid:sum(daily_tot[(sid,d)] for d in DAYS) for sid in W.STORE_ORDER}
peak={sid:max(DAYS,key=lambda d:daily_tot[(sid,d)]) for sid in W.STORE_ORDER}
kv=[
 ('预测期','2025-11-10~2025-11-16，共7天（双11主会场周）'),
 ('预测方法','日客流=基准×系数(附件03)；小时客流=日客流×同星期分时占比(附件02)，规则P1/P2'),
 ('一线需求公式','每小时需求=ceil(小时客流÷15)；班次需求=班内各小时需求最大值，规则P3/P4'),
 ('接待能力','一线岗位人均15顾客/人·小时（规则P3）'),
 ('支持岗口径','收银≥2人次/日、库管陈列/陈列维护≥1人次/日，不按客流测算（规则P5）'),
 ('分时占比来源','附件02历史窗口2025-10-13~11-09同星期几4天平均'),
]
put_kv(ws3,r,kv); r+=len(kv)+2
ws3.cell(r,1,'分店周总量校验').font=Font(bold=True,size=10); r+=1
hdr=['门店编号','周总客流(人)','日均客流(人)','峰值日','峰值日客流(人)','峰值日一线需求合计(人)']
for j,h in enumerate(hdr,1):
    c=ws3.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
r+=1
for sid in W.STORE_ORDER:
    pk=peak[sid]
    pkneed=sum(shift_need[(sid,pk,c)] for c in W.SHIFT_ORDER if (sid,pk,c) in shift_need)
    row=[sid,round(tot_week[sid],1),round(tot_week[sid]/7,1),pk.isoformat(),daily_tot[(sid,pk)],pkneed]
    for j,v in enumerate(row,1):
        c=ws3.cell(r,j,v); c.border=THIN; c.alignment=WRAP
    r+=1
for j,w in enumerate([10,14,12,12,16,20],1): ws3.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(DEL,'双11周门店分时客流预测与一线人力需求表.xlsx'))

# ============================================================
# derived.json
# ============================================================
results=[]
for sid in W.STORE_ORDER:
    for d in DAYS:
        needs={c:shift_need[(sid,d,c)] for c in W.SHIFT_ORDER if (sid,d,c) in shift_need}
        results.append(dict(store=sid,date=d.isoformat(),weekday=WD_NAME[d.weekday()],
                            day_type=W.day_type(d),mult=W.day_mult(d),
                            daily=round(daily_tot[(sid,d)],1),needs=needs,
                            day_total_need=sum(needs.values())))
peak_info={}
for sid in W.STORE_ORDER:
    pk=max(DAYS,key=lambda d:daily_tot[(sid,d)])
    peak_info[sid]={'date':pk.isoformat(),'daily':daily_tot[(sid,d) if False else (sid,pk)],
                    'need':sum(shift_need[(sid,pk,c)] for c in W.SHIFT_ORDER if (sid,pk,c) in shift_need)}
# 修正 peak daily 取值
for sid in W.STORE_ORDER:
    pk=max(DAYS,key=lambda d:daily_tot[(sid,d)])
    peak_info[sid]={'date':pk.isoformat(),'daily':daily_tot[(sid,pk)],
                    'need':sum(shift_need[(sid,pk,c)] for c in W.SHIFT_ORDER if (sid,pk,c) in shift_need)}

derived={
 'period':'2025-11-10~2025-11-16','cap_h':W.CAP_H,
 'hist_window':'2025-10-13~2025-11-09',
 'daily':{f'{sid}|{d.isoformat()}':round(daily_tot[(sid,d)],1) for sid in W.STORE_ORDER for d in DAYS},
 'shift_need':{f'{sid}|{d.isoformat()}|{c}':shift_need[(sid,d,c)] for sid in W.STORE_ORDER for d in DAYS for c in W.SHIFT_ORDER if (sid,d,c) in shift_need},
 'results':results,
 'totals':{sid:{'week_foot':round(sum(daily_tot[(sid,d)] for d in DAYS),1),
                'week_need':sum(sum(shift_need[(sid,d,c)] for c in W.SHIFT_ORDER if (sid,d,c) in shift_need) for d in DAYS)}
           for sid in W.STORE_ORDER},
 'peak':peak_info,
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('done. week_foot:',{k:v['week_foot'] for k,v in derived['totals'].items()})
print('peak:',{k:(v['date'],v['daily'],v['need']) for k,v in peak_info.items()})
