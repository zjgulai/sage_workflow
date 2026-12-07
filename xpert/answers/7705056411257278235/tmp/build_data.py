#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056411257278235 · 组织与零售人力规划工作流/规划门店人力供给
场景：棉朵BloomBaby Q4大促门店人力供给规划。门店网络=国内2家直营体验店
（上海SH-S01/成都CD-S01）+北美3家品牌合作店（LA-P01/NY-P01/SEA-P01，棉朵派驻）。
规划期=2025-11-01~12-31（61天，覆盖双11/黑五/圣诞三大促）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave81_common as W
from collections import defaultdict
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
style_sheet = W.style_sheet

HDR_FILL=PatternFill('solid',fgColor='1F4E79'); HDR_FONT=Font(color='FFFFFF',bold=True,size=10)
TITLE_FONT=Font(bold=True,size=12,color='1F4E79'); NOTE_FONT=Font(size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
GAP_FILL=PatternFill('solid',fgColor='F8CBAD'); OK_FILL=PatternFill('solid',fgColor='E2EFDA')
WARN_FILL=PatternFill('solid',fgColor='FFF2CC')

def sheet_title(ws,text,note='口径说明：规划期2025-11-01~12-31共61天；人天=1人工作1个班次；所有测算以附件01~05为准。'):
    ws.cell(1,1,text).font=TITLE_FONT
    ws.cell(2,1,note).font=NOTE_FONT
    return 4

def put_table(ws,r0,headers,rows,widths=None,fill_col=None,fill_fn=None,fmt=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if fill_col is not None and j==fill_col and fill_fn:
                f=fill_fn(row)
                if f: c.fill=f
            if fmt and j in fmt:
                c.number_format=fmt[j]
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

def put_kv(ws,r0,rows,widths=(26,110)):
    for i,(k,v) in enumerate(rows):
        c1=ws.cell(r0+i,1,k); c1.border=THIN; c1.font=Font(bold=True); c1.alignment=WRAP
        c2=ws.cell(r0+i,2,v); c2.border=THIN; c2.alignment=WRAP
    ws.column_dimensions['A'].width=widths[0]; ws.column_dimensions['B'].width=widths[1]
    return r0+len(rows)

# ============================================================
# 模型常量
# ============================================================
PERIOD_START, PERIOD_END = date(2025,11,1), date(2025,12,31)
NDAYS = (PERIOD_END-PERIOD_START).days + 1   # 61
CAP = 40          # 人均每班接待能力（顾客/班）
SHIFT_DIST = (0.30, 0.35, 0.35)              # 早/中/晚班客流占比
FULL_DAYS = round(NDAYS*5/7)                 # 全职周5天 → 44
PART_DAYS = round(NDAYS*3/7)                 # 兼职周3天 → 26
SUPPORT_DEMAND=round(NDAYS*5/7)              # 支持岗按5天/周 → 44人天
CASHIER_PER_DAY=2                            # 直营店收银日人次（早+中班各1）

STORE_CFG = {
 'SH-S01': dict(stype='直营体验店', base_foot=185, pools={'导购':10,'收银':3,'库管陈列':2}),
 'CD-S01': dict(stype='直营体验店', base_foot=125, pools={'导购':6,'收银':2,'库管陈列':1}),
 'LA-P01': dict(stype='北美品牌合作店', base_foot=95,  pools={'品牌服务':6,'陈列维护':1}),
 'NY-P01': dict(stype='北美品牌合作店', base_foot=110, pools={'品牌服务':6,'陈列维护':1}),
 'SEA-P01':dict(stype='北美品牌合作店', base_foot=85,  pools={'品牌服务':5,'陈列维护':1}),
}
POOL_LABEL = {'直营体验店':{'导购':'导购岗(资深导购+导购)','收银':'收银岗','库管陈列':'库管/陈列岗'},
              '北美品牌合作店':{'品牌服务':'品牌服务岗(品牌专员+活动专员)','陈列维护':'陈列维护岗'}}
SUPPORT_POOLS={'库管陈列','陈列维护'}

def day_type(dt):
    m,d=dt.month,dt.day
    if (m,d)==(11,11): return '双11峰值'
    if m==11 and 8<=d<=10: return '双11预热'
    if m==11 and 12<=d<=21: return '双11主会场'
    if m==11 and 22<=d<=27: return '双11返场'
    if m==11 and 28<=d<=30 or (m,d)==(12,1) or (m,d)==(12,2): return '黑五'
    if m==12 and 3<=d<=14: return '常态期'
    if m==12 and 15<=d<=19: return '圣诞预热'
    if m==12 and 20<=d<=25: return '圣诞主会场'
    if m==12 and 26<=d<=31: return '年末'
    return '常态期'   # 11-01~11-07

def day_mult(dt):
    m,d=dt.month,dt.day; wd=dt.weekday()
    special={(11,11):2.8,(11,28):2.4,(11,29):2.6,(11,30):2.8,(12,1):2.6,(12,2):2.2,
             (12,20):2.1,(12,21):2.1,(12,22):2.1,(12,23):2.1}
    if (m,d) in special: mult=special[(m,d)]
    elif m==11 and 8<=d<=10: mult=1.8
    elif m==11 and 12<=d<=21: mult=2.2
    elif m==11 and 22<=d<=27: mult=1.1
    elif m==12 and 3<=d<=14: mult=1.0
    elif m==12 and 15<=d<=19: mult=1.7
    elif m==12 and 24<=d<=31: mult=1.1
    else: mult=1.0
    if wd>=5: mult=max(mult,1.32)
    return mult

def daily_demand(foot, stype):
    f1,f2,f3 = foot*SHIFT_DIST[0], foot*SHIFT_DIST[1], foot*SHIFT_DIST[2]
    frontline = math.ceil(f1/CAP)+math.ceil(f2/CAP)+math.ceil(f3/CAP)
    if stype=='直营体验店':
        return {'导购':frontline,'收银':CASHIER_PER_DAY}
    else:
        return {'品牌服务':frontline}

# ============================================================
# 员工花名册（46人）
# ============================================================
ROSTER=[
 ('YG-SH-01','SH-S01','店长','全职',5,2,'L3'),
 ('YG-SH-02','SH-S01','导购','全职',5,1,'L3'),('YG-SH-03','SH-S01','导购','全职',5,3,'L2'),
 ('YG-SH-04','SH-S01','导购','全职',5,1,'L2'),('YG-SH-05','SH-S01','导购','全职',5,4,'L2'),
 ('YG-SH-06','SH-S01','导购','全职',5,2,'L2'),('YG-SH-07','SH-S01','导购','全职',5,1,'L3'),
 ('YG-SH-08','SH-S01','导购','全职',5,5,'L1'),('YG-SH-09','SH-S01','导购','全职',5,2,'L2'),
 ('YG-SH-10','SH-S01','导购','全职',5,3,'L2'),('YG-SH-11','SH-S01','导购','兼职',3,0,'L1'),
 ('YG-SH-12','SH-S01','收银','全职',5,1,'L2'),('YG-SH-13','SH-S01','收银','全职',5,3,'L2'),
 ('YG-SH-14','SH-S01','收银','兼职',3,0,'L1'),
 ('YG-SH-15','SH-S01','库管陈列','全职',5,2,'L2'),('YG-SH-16','SH-S01','库管陈列','全职',5,4,'L1'),
 ('YG-CD-01','CD-S01','店长','全职',5,1,'L3'),
 ('YG-CD-02','CD-S01','导购','全职',5,2,'L2'),('YG-CD-03','CD-S01','导购','全职',5,3,'L1'),
 ('YG-CD-04','CD-S01','导购','全职',5,1,'L2'),('YG-CD-05','CD-S01','导购','全职',5,4,'L1'),
 ('YG-CD-06','CD-S01','导购','兼职',3,0,'L1'),('YG-CD-07','CD-S01','导购','全职',5,2,'L2'),
 ('YG-CD-08','CD-S01','收银','全职',5,2,'L2'),('YG-CD-09','CD-S01','收银','兼职',3,0,'L1'),
 ('YG-CD-10','CD-S01','库管陈列','全职',5,1,'L1'),
 ('YG-LA-01','LA-P01','品牌专员','全职',5,2,'L3'),('YG-LA-02','LA-P01','品牌专员','全职',5,3,'L2'),
 ('YG-LA-03','LA-P01','品牌专员','全职',5,1,'L2'),('YG-LA-04','LA-P01','品牌专员','兼职',3,0,'L1'),
 ('YG-LA-05','LA-P01','活动专员','全职',5,2,'L2'),('YG-LA-06','LA-P01','活动专员','兼职',3,0,'L1'),
 ('YG-LA-07','LA-P01','陈列维护','全职',5,1,'L1'),
 ('YG-NY-01','NY-P01','品牌专员','全职',5,2,'L3'),('YG-NY-02','NY-P01','品牌专员','全职',5,1,'L2'),
 ('YG-NY-03','NY-P01','品牌专员','全职',5,3,'L2'),('YG-NY-04','NY-P01','品牌专员','兼职',3,0,'L1'),
 ('YG-NY-05','NY-P01','活动专员','全职',5,2,'L2'),('YG-NY-06','NY-P01','活动专员','兼职',3,0,'L1'),
 ('YG-NY-07','NY-P01','陈列维护','全职',5,2,'L1'),
 ('YG-SEA-01','SEA-P01','品牌专员','全职',5,2,'L2'),('YG-SEA-02','SEA-P01','品牌专员','全职',5,3,'L2'),
 ('YG-SEA-03','SEA-P01','品牌专员','兼职',3,0,'L1'),('YG-SEA-04','SEA-P01','品牌专员','全职',5,1,'L1'),
 ('YG-SEA-05','SEA-P01','活动专员','全职',5,3,'L2'),('YG-SEA-06','SEA-P01','陈列维护','全职',5,2,'L1'),
]
assert len(ROSTER)==46

def pool_of(store, role):
    cfg=STORE_CFG[store]
    if cfg['stype']=='直营体验店':
        return {'店长':None,'资深导购':'导购','导购':'导购','收银':'收银','库管陈列':'库管陈列'}.get(role)
    else:
        return {'品牌专员':'品牌服务','活动专员':'品牌服务','陈列维护':'陈列维护'}.get(role)

def avail_days(ctype, weekly, leave):
    base = FULL_DAYS if ctype=='全职' else PART_DAYS
    return base - leave

# ============================================================
# 需求/供给计算
# ============================================================
footfall={}; demand={}; peak={}
for sid,cfg in STORE_CFG.items():
    st=cfg['stype']; base=cfg['base_foot']
    for i in range(NDAYS):
        dt=PERIOD_START+timedelta(days=i)
        foot=round(base*day_mult(dt))
        footfall[(sid,dt)]=foot
        dd=daily_demand(foot,st)
        demand[(sid,dt)]=dd
        tot=sum(dd.values())
        if sid not in peak or tot>peak[sid][1]: peak[sid]=(dt,tot)

store_pool_demand=defaultdict(float); store_pool_head=defaultdict(int)
store_pool_supply=defaultdict(float); store_pool_staff=defaultdict(list)
for eid,sid,role,ctype,weekly,leave,skill in ROSTER:
    pool=pool_of(sid,role)
    if pool is None: continue
    store_pool_staff[(sid,pool)].append((eid,role,ctype,weekly,leave,skill))
    store_pool_head[(sid,pool)]+=1
    store_pool_supply[(sid,pool)]+=avail_days(ctype,weekly,leave)

for (sid,dt),dd in demand.items():
    for pool,v in dd.items():
        store_pool_demand[(sid,pool)]+=v
for sid,cfg in STORE_CFG.items():
    for pool in cfg['pools']:
        if pool in SUPPORT_POOLS:
            store_pool_demand[(sid,pool)]=SUPPORT_DEMAND

# 分时段（day_type）平均日需求
period_days=defaultdict(list)   # (store,day_type)->[foot,...]
for (sid,dt),foot in footfall.items():
    period_days[(sid,day_type(dt))].append(foot)

# ============================================================
# 处置规则与增补建议
# ============================================================
def disposition(gap):
    if gap<=0: return '维持','—'
    if gap<=15: return '弹性补足','大促加班+跨店调剂(不增员)'
    if gap<=90: return '增聘兼职','增聘兼职为主'
    return '增聘组合','兼职+全职组合'

def hires(gap):
    """返回 (兼职人数, 全职人数, 说明)。按兼职26天/全职44天折算；≤15人天用弹性补足不增员。"""
    if gap<=0: return (0,0,'—')
    if gap<=15: return (0,0,'弹性补足(加班/调剂),不增员')
    if gap<=90:
        pt=math.ceil(gap/26); return (pt,0,f'增聘兼职{pt}名(≈{pt*26}人天)')
    pt=math.ceil(gap*0.6/26); ft=math.ceil(gap*0.4/44)
    return (pt,ft,f'增聘兼职{pt}名+全职{ft}名(≈{pt*26+ft*44}人天)')

results=[]
for sid in STORE_CFG:
    cfg=STORE_CFG[sid]
    for pool in cfg['pools']:
        dem=store_pool_demand[(sid,pool)]; head=store_pool_head[(sid,pool)]
        sup=store_pool_supply[(sid,pool)]; gap=dem-sup
        if pool in SUPPORT_POOLS: pdem=1
        else: pdem=max(demand[(sid,dt)].get(pool,0) for dt in [PERIOD_START+timedelta(days=i) for i in range(NDAYS)])
        disp,disp_desc=disposition(gap); pt,ft,hdesc=hires(gap)
        results.append(dict(store=sid,stype=cfg['stype'],pool=pool,pool_label=POOL_LABEL[cfg['stype']][pool],
                            demand=dem,head=head,supply=sup,gap=gap,peak_day=peak[sid][0],peak_total=peak[sid][1],
                            peak_pool=pdem,disp=disp,disp_desc=disp_desc,pt=pt,ft=ft,hdesc=hdesc))

# 汇总统计
n_gap=sum(1 for r in results if r['gap']>0); n_cover=sum(1 for r in results if r['gap']<=0)
tot_gap=sum(r['gap'] for r in results if r['gap']>0)
tot_demand=sum(r['demand'] for r in results); tot_supply=sum(r['supply'] for r in results)
tot_pt=sum(r['pt'] for r in results); tot_ft=sum(r['ft'] for r in results)
print(f"岗位池{len(results)} 缺口{n_gap} 覆盖{n_cover} 总缺口{tot_gap:.0f}人天 总需求{tot_demand:.0f} 总供给{tot_supply:.0f} 建议兼职{tot_pt} 全职{tot_ft}")
for r in results:
    print(f"  {r['store']} {r['pool_label']}: 需{r['demand']:.0f} 供{r['supply']:.0f} 缺{r['gap']:.0f} 高峰{r['peak_pool']} {r['disp']} {r['hdesc']}")

# ============================================================
# 附件01 门店网络与档案
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title='门店网络与档案'; r=sheet_title(ws,'附件01 门店网络与档案（规划期2025-11-01~12-31）')
store_meta={
 'SH-S01':('上海·静安旗舰店','上海','中国','直营体验店','旗舰店','约380㎡','10:00-22:00','3班(4h/班)','门店全量客流'),
 'CD-S01':('成都·春熙里体验店','成都','中国','直营体验店','标准店','约260㎡','10:00-22:00','3班(4h/班)','门店全量客流'),
 'LA-P01':('洛杉矶·南加州合作店','洛杉矶','美国','北美品牌合作店','品牌专区','约45㎡','10:00-20:00','3班(4h/班)','品牌区客流'),
 'NY-P01':('纽约·曼哈顿合作店','纽约','美国','北美品牌合作店','品牌专区','约50㎡','10:00-21:00','3班(4h/班)','品牌区客流'),
 'SEA-P01':('西雅图·太平洋合作店','西雅图','美国','北美品牌合作店','品牌专区','约40㎡','10:00-20:00','3班(4h/班)','品牌区客流'),
}
rows=[]
for sid in STORE_CFG:
    cfg=STORE_CFG[sid]; m=store_meta[sid]
    head=sum(v for k,v in cfg['pools'].items())
    rows.append([sid,m[0],m[1],m[2],m[3],m[4],m[5],m[6],m[7],m[8],head])
r=put_table(ws,r,['门店编号','门店名称','城市','国家','店型','店级','面积','营业时间','班次结构','客流口径','在岗人数(含店长)'],
          rows,widths=[10,22,8,8,14,10,9,14,16,14,16])
# 班次结构说明
r+=2; ws.cell(r,1,'班次与人力口径说明').font=Font(bold=True,size=10); r+=1
notes=[
 '1. 每店每日3个营业时段：早班10:00-14:00、中班14:00-18:00、晚班18:00-22:00（合作店晚班至20:00/21:00），每班4小时。',
 '2. 时段客流分布固定为 早班30% / 中班35% / 晚班35%（附件04规则R2）。',
 '3. 人均每班接待能力=40位顾客/班（附件04规则R3），导购岗与品牌服务岗同口径。',
 '4. 直营店收银岗每日固定2人次（早班+中班各1名，晚班由自助收银与值班店长覆盖，附件04规则R4）。',
 '5. 库管/陈列、陈列维护等支持岗按5天/周口径计需求=44人天/期（附件04规则R5）。',
 '6. 合作店收银由门店合作方负责，棉朵人力供给仅覆盖品牌专区服务与陈列维护。',
 '7. 店长为管理岗，不计入一线排班人天；但可在高峰时段机动支援一线。',
]
for n in notes:
    ws.cell(r,1,n).font=NOTE_FONT; r+=1
wb.save(os.path.join(ATT,'附件01_门店网络与档案.xlsx'))

# ============================================================
# 附件02 门店岗位与技能要求
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='岗位与技能要求'; r=sheet_title(ws,'附件02 门店岗位与技能要求')
rows=[
 ['店长','门店整体运营管理、排班审批、业绩负责','3年以上零售管理','不占一线班；高峰可机动支援','—','—'],
 ['资深导购','高客单转化、VIP维护、新品培训','L3级；婴童品类深度','导购岗一线班','40顾客/班','可顶导购岗全部班次'],
 ['导购','产品咨询、试用引导、成交','L1-L3级；基础婴童知识','导购岗一线班','40顾客/班','—'],
 ['收银','收银结算、退换货、票据','L1-L2级；收银系统操作','收银岗','—','仅收银岗'],
 ['库管/陈列','收货上架、陈列维护、盘点','L1-L2级；货品识别','支持岗(5天/周)','—','—'],
 ['品牌专员','品牌专区产品咨询、体验引导','L2-L3级；英文沟通','品牌服务岗一线班','40顾客/班','可顶品牌服务岗全部班次'],
 ['活动专员','大促活动执行、体验区维护','L1-L2级；活动执行','品牌服务岗一线班','40顾客/班','仅大促期在岗'],
 ['陈列维护','品牌专区陈列、物料补给','L1级','支持岗(5天/周)','—','—'],
]
r=put_table(ws,r,['岗位','核心职责','技能要求','排班归属','人均班接待能力','备注'],rows,
          widths=[12,34,20,18,16,24])
# 技能等级说明
r+=2; ws.cell(r,1,'技能等级说明').font=Font(bold=True,size=10); r+=1
for n in ['L1=入门可上岗；L2=熟练独立作业；L3=骨干可带教/复杂场景。',
          '一线班岗位（导购/品牌服务）按时段客流÷40人/班 计算班次需求；支持岗按5天/周计44人天/期。']:
    ws.cell(r,1,n).font=NOTE_FONT; r+=1
wb.save(os.path.join(ATT,'附件02_门店岗位与技能要求.xlsx'))

# ============================================================
# 附件03 Q4客流预测
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='Q4门店客流预测'; r=sheet_title(ws,'附件03 Q4门店客流预测（2025-11-01~12-31）')
rows=[]
for sid in STORE_CFG:
    for i in range(NDAYS):
        dt=PERIOD_START+timedelta(days=i)
        rows.append([sid,dt.isoformat(),day_type(dt),day_mult(dt),footfall[(sid,dt)]])
put_table(ws,r,['门店编号','日期','时段类型','客流系数','预测客流(人)'],rows,
          widths=[10,12,14,10,16])
# 汇总sheet
ws2=wb.create_sheet('分时段客流汇总')
ws2.cell(1,1,'分时段类型日均客流汇总').font=TITLE_FONT
ws2.cell(2,1,'口径：各时段类型内预测客流的算术平均；天数=该类型覆盖天数。').font=NOTE_FONT
r2=4
hdr=['门店编号','时段类型','天数','日均客流(人)','峰值日客流(人)']
for j,h in enumerate(hdr,1):
    c=ws2.cell(r2,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
all_types=['常态期','双11预热','双11主会场','双11峰值','双11返场','黑五','圣诞预热','圣诞主会场','年末']
rr=r2+1
for sid in STORE_CFG:
    for ty in all_types:
        fs=period_days.get((sid,ty),[])
        if not fs: continue
        ws2.cell(rr,1,sid).border=THIN; ws2.cell(rr,2,ty).border=THIN
        ws2.cell(rr,3,len(fs)).border=THIN
        ws2.cell(rr,4,round(sum(fs)/len(fs),1)).border=THIN
        ws2.cell(rr,5,max(fs)).border=THIN; rr+=1
for j,w in enumerate([10,14,8,14,14],1): ws2.column_dimensions[get_column_letter(j)].width=w
wb.save(os.path.join(ATT,'附件03_Q4门店客流预测.xlsx'))

# ============================================================
# 附件04 人力配置与供给规则
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='人力配置与供给规则'; r=sheet_title(ws,'附件04 人力配置与供给规则')
rows=[
 ['R1','营业时段','每店每日3班：早10-14/中14-18/晚18-22（合作店晚班至20/21点）','排班基础'],
 ['R2','时段客流分布','早班30%、中班35%、晚班35%','一线需求计算'],
 ['R3','人均班接待能力','导购岗/品牌服务岗=40顾客/班；每班需求=ceil(时段客流÷40)','一线需求计算'],
 ['R4','收银配置','直营店每日2人次（早+中班各1，晚班自助收银+店长覆盖）；合作店收银由合作方负责','收银需求'],
 ['R5','支持岗口径','库管/陈列、陈列维护按5天/周→44人天/期','支持岗需求'],
 ['R6','全职供给','周5天→44人天/期(61天)；大促周可申请加班至6天/周(≈+8人天/人,需审批)','供给上限'],
 ['R7','兼职供给','周3天→26人天/期(61天)','供给上限'],
 ['R8','已批休假','自可供人天中扣除（附件05逐人列示）','供给扣减'],
 ['R9','缺口处置-维持','缺口≤0人天：维持现有编制','处置规则'],
 ['R10','缺口处置-弹性补足','0<缺口≤15人天：大促加班+跨店调剂补足，不增员','处置规则'],
 ['R11','缺口处置-增聘兼职','15<缺口≤90人天：增聘兼职为主(兼职≈26人天/人)','处置规则'],
 ['R12','缺口处置-增聘组合','缺口>90人天：兼职+全职组合(兼职约60%/全职约40%)','处置规则'],
 ['R13','跨店调剂','同城/同区域可互调；直营店导购↔收银需同技能认证；合作店美西(LA/SEA)品牌专员可互调，NY独立','调剂边界'],
 ['R14','成本约束','兼职时薪≤¥55/时(国内)/$22/h(北美)；全职月薪按岗位带宽；大促加班费1.5倍','成本上限'],
 ['R15','外包客服','Q4外包客服50人仅覆盖在线客服，不计入门店一线排班','边界说明'],
]
put_table(ws,r,['规则编号','事项','内容','适用环节'],rows,widths=[9,16,80,14])
wb.save(os.path.join(ATT,'附件04_人力配置与供给规则.xlsx'))

# ============================================================
# 附件05 在职员工与排班现状
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='在职员工与排班现状'; r=sheet_title(ws,'附件05 在职员工与排班现状（门店条线46人）')
rows=[]
for eid,sid,role,ctype,weekly,leave,skill in ROSTER:
    pool=pool_of(sid,role)
    pool_label='—' if pool is None else POOL_LABEL[STORE_CFG[sid]['stype']][pool]
    base=FULL_DAYS if ctype=='全职' else PART_DAYS
    rows.append([eid,sid,STORE_CFG[sid]['stype'],role,ctype,weekly,leave,base,base-leave,skill,pool_label])
r=put_table(ws,r,['工号','门店编号','店型','岗位','合同类型','每周天数','已批休假(天)','基准可供人天','净可供人天','技能等级','排班岗位池'],rows,
          widths=[11,9,16,10,9,10,13,13,13,9,20])
# 汇总
n_ft=sum(1 for x in ROSTER if x[3]=='全职'); n_pt=sum(1 for x in ROSTER if x[3]=='兼职')
r+=2; ws.cell(r,1,f'门店条线在岗合计{len(ROSTER)}人（含店长2人不占一线班）；其中全职{n_ft}人、兼职{n_pt}人。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件05_在职员工与排班现状.xlsx'))

# ============================================================
# 交付物：门店人力供给计划
# ============================================================
wb=openpyxl.Workbook()
# Sheet1 供需总览
ws=wb.active; ws.title='供需总览'; r=sheet_title(ws,'Q4门店人力供给计划 · 岗位池供需总览',
    '口径：需求人天=期内各岗位池班次需求合计；可供人天=Σ员工净可供人天；缺口=需求-可供。')
rows=[[x['store'],x['stype'],x['pool_label'],round(x['demand']),x['head'],round(x['supply']),round(x['gap']),
       x['disp'],x['hdesc']] for x in results]
r=put_table(ws,r,['门店编号','店型','岗位池','需求人天','在岗人数','可供人天','缺口人天','处置','增补建议'],rows,
          widths=[9,16,20,10,9,10,10,10,40],
          fill_col=7,fill_fn=lambda row: GAP_FILL if row[6]>0 else (WARN_FILL if row[6]>-30 else OK_FILL))
# 合计行
r+=1
ws.cell(r,1,'合计').font=Font(bold=True)
ws.cell(r,4,round(tot_demand)).font=Font(bold=True)
ws.cell(r,6,round(tot_supply)).font=Font(bold=True)
ws.cell(r,7,round(sum(x['gap'] for x in results))).font=Font(bold=True)
ws.cell(r,9,f"建议增聘兼职{tot_pt}名+全职{tot_ft}名").font=Font(bold=True)
# Sheet2 分岗位缺口明细
ws2=wb.create_sheet('分岗位缺口明细')
ws2.cell(1,1,'分岗位池缺口明细（含高峰日需求）').font=TITLE_FONT
ws2.cell(2,1,'口径：高峰日=期内该店总人次需求最大日；峰值该池=当日该岗位池需求人次。').font=NOTE_FONT
r=4
rows=[[x['store'],x['pool_label'],round(x['demand']),x['head'],round(x['supply']),round(x['gap']),
       x['peak_day'].isoformat(),x['peak_total'],x['peak_pool'],x['disp'],x['hdesc']] for x in results]
put_table(ws2,r,['门店编号','岗位池','需求人天','在岗人数','可供人天','缺口人天','高峰日','高峰日总人次','高峰日该池人次','处置','增补建议'],rows,
          widths=[9,20,10,9,10,10,12,12,14,10,40],
          fill_col=6,fill_fn=lambda row: GAP_FILL if row[5]>0 else OK_FILL)
# Sheet3 分时段需求结构
ws3=wb.create_sheet('分时段需求结构')
ws3.cell(1,1,'分时段类型一线岗位日均需求（导购/品牌服务岗）').font=TITLE_FONT
ws3.cell(2,1,'口径：各时段类型内一线岗位日需求的算术平均；需求=ceil(时段客流÷40)三班合计。').font=NOTE_FONT
r=4
fl_pool={'直营体验店':'导购','北美品牌合作店':'品牌服务'}
rows=[]
for sid in STORE_CFG:
    pool=fl_pool[STORE_CFG[sid]['stype']]
    for ty in all_types:
        # 该类型下各日需求
        ds=[]
        for i in range(NDAYS):
            dt=PERIOD_START+timedelta(days=i)
            if day_type(dt)==ty:
                ds.append(demand[(sid,dt)].get(pool,0))
        if not ds: continue
        rows.append([sid,STORE_CFG[sid]['stype'],ty,len(ds),round(sum(ds)/len(ds),1),max(ds),round(sum(ds),0)])
put_table(ws3,r,['门店编号','店型','时段类型','天数','日均一线需求(人次)','峰值日一线需求(人次)','期内一线需求合计(人次)'],rows,
          widths=[9,16,14,7,18,20,20])
# Sheet4 增补人力建议
ws4=wb.create_sheet('增补人力建议')
ws4.cell(1,1,'Q4增补人力建议汇总').font=TITLE_FONT
ws4.cell(2,1,'口径：兼职≈26人天/人、全职≈44人天/人；按附件04规则R10-R12折算；成本约束见附件04 R14。').font=NOTE_FONT
r=4
rows=[]
for sid in STORE_CFG:
    sub=[x for x in results if x['store']==sid and (x['pt']>0 or x['ft']>0)]
    pt=sum(x['pt'] for x in sub); ft=sum(x['ft'] for x in sub)
    gap=sum(x['gap'] for x in sub if x['gap']>0)
    rows.append([sid,STORE_CFG[sid]['stype'],len(sub),round(gap),pt,ft,
                 '；'.join(sorted(set(x['pool_label'] for x in sub)))])
r=put_table(ws4,r,['门店编号','店型','需增补岗位池数','增补缺口人天','增聘兼职(人)','增聘全职(人)','涉及岗位池'],rows,
          widths=[9,16,14,14,13,13,40])
r+=1
ws4.cell(r,1,f'全网合计：增聘兼职{tot_pt}名+全职{tot_ft}名，覆盖缺口约{round(tot_gap)}人天。').font=Font(bold=True)
# Sheet5 口径与校验
ws5=wb.create_sheet('口径与校验')
ws5.cell(1,1,'口径与校验').font=TITLE_FONT
r=4
kv=[
 ('规划期','2025-11-01~2025-12-31，共61天'),
 ('一线需求公式','每班=ceil(时段客流÷40)；时段客流=日客流×(30%/35%/35%)；日人次=三班合计'),
 ('收银需求','直营店每日2人次（早+中班各1）；合作店收银由合作方负责=0'),
 ('支持岗需求','库管/陈列、陈列维护=44人天/期（5天/周口径）'),
 ('全职供给','44人天/期=round(61×5/7)，大促周可申请加班至6天/周(+8人天/人)'),
 ('兼职供给','26人天/期=round(61×3/7)'),
 ('休假扣减','净可供人天=基准可供人天-已批休假天数（附件05逐人列示）'),
 ('缺口定义','缺口=需求人天-可供人天；>0为缺口，≤0为覆盖'),
 ('处置规则','R10缺口≤15弹性补足(不增员)；R11缺口15-90增聘兼职；R12缺口>90兼职+全职组合'),
 ('校验-需求合计',f'{round(tot_demand)}人天'),
 ('校验-供给合计',f'{round(tot_supply)}人天'),
 ('校验-净缺口',f'{round(sum(x["gap"] for x in results))}人天（含盈余-38等）'),
 ('校验-正缺口合计',f'{round(tot_gap)}人天'),
 ('校验-岗位池数',f'{len(results)}个（5店×岗位池）'),
 ('校验-在岗人数','门店条线46人（全职35+兼职11，含店长2人不占班）'),
]
put_kv(ws5,r,kv)
wb.save(os.path.join(DEL,'门店人力供给计划.xlsx'))

# ============================================================
# derived.json
# ============================================================
derived={
 'period':'2025-11-01~2025-12-31','ndays':NDAYS,'cap':CAP,'full_days':FULL_DAYS,'part_days':PART_DAYS,
 'cashier_per_day':CASHIER_PER_DAY,'support_demand':SUPPORT_DEMAND,
 'roster_total':len(ROSTER),'roster_fulltime':sum(1 for x in ROSTER if x[3]=='全职'),'roster_parttime':sum(1 for x in ROSTER if x[3]=='兼职'),
 'results':results,
 'totals':{'n_pools':len(results),'n_gap':n_gap,'n_cover':n_cover,'tot_gap':round(tot_gap),
           'tot_demand':round(tot_demand),'tot_supply':round(tot_supply),
           'tot_pt':tot_pt,'tot_ft':tot_ft,'net_gap':round(sum(x['gap'] for x in results))},
 'peak':{sid:{'date':peak[sid][0].isoformat(),'total':peak[sid][1]} for sid in peak},
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('derived.json written; deliverable + 5 attachments saved')
