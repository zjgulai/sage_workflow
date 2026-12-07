#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057033091976975 · 门店日常经营工作流/调整门店运营任务
场景：棉朵BloomBaby 5家门店（SH/CD国内体验店 + LA/SEA/AUS北美连锁店）
2025-11-01 门店运营中心月度例会：基于9-10月任务执行数据+经营预警+调整规则，
输出《2025年11月门店运营任务调整方案》。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text, note=''):
    ws.cell(1,1,text).font = TITLE_FONT
    if note: ws.cell(2,1,note).font = NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)) and not isinstance(v,bool): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

# ============ 门店 ============
STORES = [
    ('SH',  '上海体验店（静安大悦城店）', '国内', 9, 12, 26),
    ('CD',  '成都体验店（太古里店）',     '国内', 7, 11, 26),
    ('LA',  '洛杉矶门店（Santa Monica）', '北美', 8, 10, 30),
    ('SEA', '西雅图门店（U-Village）',    '北美', 7, 10, 30),
    ('AUS', '奥斯汀门店（Domain）',       '北美', 6, 10, 30),
]
# code,name,region,编制人数,日均可用工时,月应执行基准(每日任务用)
OCCUP = 0.12  # 运营任务人时占比（附件05 TASK-05口径）
DAYS = 22     # 月计薪天数

# ============ 附件01 任务库 ============
# id,name,cat,freq,role,hours_per_time,scope,nov_only,std
TASKS = [
 ('T01','开店开店检查','日常巡检','每日','店长',0.5,'ALL',False,'开店清单12项核对：照明/空调/陈列/价签/收银/安全'),
 ('T02','闭店检查','日常巡检','每日','店长',0.5,'ALL',False,'闭店清单10项核对：门窗/报警/清洁/金库'),
 ('T03','周度卫生巡检','日常巡检','每周','店员',2.0,'ALL',False,'卫生标准23项，含母婴用品专用清洁'),
 ('T04','消防安全巡检','日常巡检','每周','店长',1.0,'ALL',False,'灭火器压力/通道畅通/应急灯/烟感测试'),
 ('T05','冷链与效期检查','日常巡检','每周','店员',1.0,'ALL',False,'冷藏区温度记录+效期预警SKU核查'),
 ('T06','可售率巡检','商品管理','每周2次','店员',3.0,'ALL',False,'按可售率监控规则盘点应售SKU可售状态'),
 ('T07','缺货补货跟进','商品管理','每日','店员',0.5,'ALL',False,'断货SKU登记、补货单跟进、到货验收'),
 ('T08','价签与促销物料核对','商品管理','每周','店员',1.5,'ALL',False,'价签准确率100%、促销物料合规张贴'),
 ('T09','库存周转检查','商品管理','每周（周度抽查，月度汇总）','店长',3.0,'ALL',False,'滞销90天+SKU清单、周转异常复核'),
 ('T10','会员日活动执行','会员营销','每月2场','店长',4.0,'ALL',False,'会员专享权益执行+到店数据登记'),
 ('T11','社群活动执行','会员营销','每月2~4场（按门店排期）','店长/社群专员',6.0,'ALL',False,'社群活动执行+到店转化记录'),
 ('T12','新品上架培训','会员营销','按批次（约每月4次）','店长',2.0,'ALL',False,'新品卖点培训+全员考核≥80分'),
 ('T13','双11陈列整改','大促专项','11-08~11-21每周','店长',4.0,'ALL',True,'大促陈列SOP执行+动线检查'),
 ('T14','大促库存冻结盘点','大促专项','11-07一次','店长+店员',8.0,'ALL',True,'冻结前全店盘点，差异率<1%'),
 ('T15','大促战报日报','大促专项','11-08~11-21每日','店长',0.5,'ALL',True,'每日20:00前提交销售/库存/客诉战报'),
 ('T16','高峰时段排班加密','大促专项','11-08~11-21每周','店长',2.0,'ALL',True,'周末/节假日双岗接待+收银高峰分流'),
 ('T17','二类备案与标签核查','合规','每月','店长',2.0,'ALL',False,'婴幼儿洗护二类备案文件与标签合规'),
 ('T18','发票与票据规范检查','合规','每月','店长',1.5,'ALL',False,'票据合规率100%、税务资料完整'),
 ('T19','亲子活动角维护','门店特色','每周','店员',1.5,'CN',False,'活动角安全巡检+玩具消毒+器材补充'),
 ('T20','英文服务话术复训','门店特色','每周','店长',2.0,'NA',False,'全员英文服务话术微训+考核'),
 # ---- 11月新增任务（预警触发，由调整方案启用） ----
 ('T21','可售率预警整改专班','专项整改','工作日每日（10个工作日）','店长+资深导购',0.5,'ALL',True,'红色/橙色预警店可售率整改专班，日跟踪不可售SKU清零'),
 ('T22','下架整改替代陈列SOP','专项整改','每周','店长',1.0,'ALL',True,'下架整改SKU期间替代品陈列与推荐话术SOP'),
 ('T23','盘点差异复核整改','专项整改','一次性','店长',2.0,'ALL',True,'账实差异双人复核+差异说明提交'),
 ('T24','专项培训补训','专项整改','一次性','店长',2.0,'ALL',True,'按预警确定内容的集中补训（新品/英文话术）'),
 ('T25','会员数据人工核对','专项整改','一次性','店员',1.5,'ALL',True,'会员系统同步异常期间人工核对会员数据'),
]
TASK_MAP = {t[0]: t for t in TASKS}

def task_scope(t, store):
    if t[6] == 'ALL': return True
    if t[6] == 'CN': return store[2] == '国内'
    if t[6] == 'NA': return store[2] == '北美'
    return False

# ============ 附件02 执行记录（2025-09/10 两个月） ============
# key=(store,task): (sep_req,sep_done,oct_req,oct_done,note)
# 应执行次数：每日任务 CN=26/NA=30；每周=4；T06=8；T09=4；T10=2；T11=4；T12=4；T17/T18=1；T20=5
EXEC = {
 'SH': {
  'T01':(26,26,26,26,''),'T02':(26,26,26,26,''),'T03':(4,4,4,4,''),'T04':(4,4,4,4,''),
  'T05':(4,4,4,4,''),'T06':(8,7,8,6,'10月导购离职交接期周巡检断档'),'T07':(26,26,26,26,''),
  'T08':(4,4,4,4,''),'T09':(4,4,4,4,''),'T10':(2,2,2,2,''),
  'T11':(4,4,4,3,'10月社群活动仅执行2场（应执行4场口径），到店转化一般'),
  'T12':(4,3,4,3,'2名导购离职，培训到课率偏低'),'T17':(1,1,1,1,''),'T18':(1,1,1,1,''),'T19':(4,4,4,4,''),
 },
 'CD': {
  'T01':(26,26,26,26,''),'T02':(26,26,26,26,''),'T03':(4,4,4,4,''),'T04':(4,4,4,4,''),
  'T05':(4,4,4,4,''),'T06':(8,8,8,8,''),'T07':(26,26,26,26,''),
  'T08':(4,4,4,4,''),'T09':(4,4,4,4,''),'T10':(2,2,2,2,''),
  'T11':(4,4,4,4,'10月加办社群探店1场（不计考核口径），到店转化高'),'T12':(4,3,4,3,'社群兼职占比高，培训到课率偏低'),
  'T17':(1,1,1,1,''),'T18':(1,1,1,1,''),'T19':(4,4,4,4,''),
 },
 'LA': {
  'T01':(30,30,30,30,''),'T02':(30,30,30,30,''),'T03':(4,4,4,4,''),'T04':(4,4,4,4,''),
  'T05':(4,4,4,4,''),'T06':(8,7,8,7,''),'T07':(30,28,30,27,''),
  'T08':(4,4,4,3,'10月大促预热物料更换期价签核对延迟'),'T09':(4,3,4,4,''),
  'T10':(2,2,2,2,''),'T11':(4,4,4,4,''),'T12':(4,4,4,4,''),
  'T17':(1,1,1,1,''),'T18':(1,1,1,1,''),'T20':(5,4,5,3,'3名新入职店员英文话术未达标，复训缺勤'),
 },
 'SEA': {
  'T01':(30,30,30,30,''),'T02':(30,30,30,30,''),'T03':(4,4,4,4,''),'T04':(4,4,4,4,''),
  'T05':(4,4,4,4,''),'T06':(8,8,8,8,''),'T07':(30,28,30,29,''),
  'T08':(4,4,4,4,''),'T09':(4,2,4,3,'9月漏做2次、10月补做，连续两月完成率<85%'),'T10':(2,2,2,1,'10月会员日仅办1场'),
  'T11':(4,4,4,2,'10月社群活动到店转化低，仅执行2场'),'T12':(4,4,4,4,''),
  'T17':(1,1,1,1,''),'T18':(1,1,1,1,''),'T20':(5,5,5,4,''),
 },
 'AUS': {
  'T01':(30,30,30,30,''),'T02':(30,30,30,30,''),'T03':(4,4,4,3,'新店磨合期周度卫生巡检频次不足'),
  'T04':(4,4,4,4,''),'T05':(4,4,4,4,''),'T06':(8,7,8,7,''),'T07':(30,27,30,28,''),
  'T08':(4,4,4,4,''),'T09':(4,3,4,3,'新店库存盘点规范未固化，连续两月<85%'),'T10':(2,2,2,1,'10月会员日仅办1场'),
  'T11':(4,3,4,3,'新店社群活动ROI低，执行不饱满'),'T12':(4,4,4,4,''),
  'T17':(1,1,1,1,''),'T18':(1,1,1,1,''),'T20':(5,4,5,4,''),
 },
}

# ============ 附件03 经营预警清单 ============
# store, 编号, 事项, 来源指标, 整改要求, 截止日, 关联
ALERTS = {
 'SH': [
  ('SH-YJ01','可售率关注与盘点差异待复核','2025-10可售率巡检92.59%关注级；MP-60隔尿床笠月末盘点差异未闭环',
   '恢复周可售率巡检到位；盘点差异双人复核并提交说明','2025-11-05','T06加强；新增T23'),
  ('SH-YJ02','导购离职与新人培训缺口','10月2名导购离职交接；T12新品培训10月完成率75%（3/4）',
   '新人话术与新品卖点集中补训，全员考核≥80分','2025-11-14','T12加强；新增T24'),
 ],
 'CD': [
  ('CD-YJ01','开学季断货与备货预测偏差','FM-02辅食料理机开学季断货7天；开学季备货模型偏差','补货跟进加强；备货预测复盘并提交修正建议','2025-11-03','T07加强'),
  ('CD-YJ02','社群活动标杆经验待输出','T11社群活动10月完成率100%并加办超额场次，到店转化高','社群活动SOP沉淀，向其他门店输出','持续执行','T11加强（标杆维持）'),
 ],
 'LA': [
  ('LA-YJ01','可售率红色严重预警','2025-10可售率巡检82.61%红色（<85%），不可售4个SKU','3个工作日内提交红色整改清单；设可售率预警整改专班','2025-11-05','新增T21；T06/T07加强'),
  ('LA-YJ02','下架整改与缺货集中','FM-02下架整改断货15天；NB-DB01/CS-200/TK-100断货未补','替代品陈列SOP落地；断货SKU补货到货验收','2025-11-07','新增T22；T07加强'),
  ('LA-YJ03','英文话术培训缺口','T20英文话术复训10月完成率60%（3/5），3名新入职店员未达标','全员英文服务话术集中补训并考核','2025-11-14','新增T24；T20加强'),
 ],
 'SEA': [
  ('SEA-YJ01','床垫下架整改断货20天','CM-90护脊床垫下架整改（整批抽检），断货20天为全渠道最长','替代品陈列SOP+质检放行进度每日跟踪','2025-11-07','新增T22'),
  ('SEA-YJ02','库存周转检查连续两月<85%','T09完成率9月50%（2/4）、10月75%（3/4）','按TASK-04暂停1个月；补做10月漏项并提交差异说明','2025-11-07','TASK-04暂停T09'),
  ('SEA-YJ03','会员日与社群执行偏弱','T10会员日10月完成率50%（1/2）；T11社群活动10月完成率50%（2/4）','T11频次调整至2场/月；会员日执行整改','2025-11-07','T11频次调整；T10加强'),
  ('SEA-YJ04','会员系统数据同步延迟','10月会员系统两次同步延迟，影响会员权益核销','IT工单跟进+人工核对会员数据','2025-11-10','新增T25'),
 ],
 'AUS': [
  ('AUS-YJ01','可售率预警','2025-10可售率巡检86.96%橙色预警，不可售3个SKU','可售率预警整改专班，日跟踪不可售SKU清零','2025-11-07','新增T21'),
  ('AUS-YJ02','新店任务量超载','11月任务人时测算接近预算上限，低频任务执行不饱满（T09/T10/T11连续两月<85%或完成率偏低）','低频任务精简：T09暂停、T10/T11/T20频次调整','2025-11-07','TASK-04暂停T09；T10/T11/T20频次调整'),
 ],
}

# ============ 附件04 调整规则 ============
RULES = [
 ('TASK-01','执行率分级','门店运营任务以10月完成率分级：≥95%正常；90%（含）~95%关注（加强督导）；80%（含）~90%整改标记（专项整改跟踪）；<80%专项整改（须通过新增任务、频次调整或流程修复闭环）。完成率=完成次数÷应执行次数，分母为附件02应执行次数'),
 ('TASK-02','大促任务包','2025-11-08~11-21双11大促期，5店统一启用大促专项任务包：T13双11陈列整改（每周1次×3周）、T14大促库存冻结盘点（11-07一次）、T15大促战报日报（每日×14天）、T16高峰时段排班加密（每周1次×3周）。大促包单店人时合计33小时，不计入TASK-07单店净增上限'),
 ('TASK-03','新增任务审批','单店新增任务≤3项由区域运营审批；>3项须报总部运营中心审批。每项新增任务须明确任务ID、责任人、执行频次、单次人时与截止日；新增任务仅限预警整改或规则触发，不得新增与经营无关的例行事项'),
 ('TASK-04','例行任务暂停','周期性例行任务（巡检/检查/核对类，如T09库存周转检查）连续两月（2025-09与2025-10）完成率均<85%的，可申请暂停1个月；被预警清单点名整改的任务不适用暂停（预警整改优先）；暂停须提交书面理由并经区域运营审批，暂停月次月复核是否恢复'),
 ('TASK-05','人时预算','2025年11月门店运营任务人时合计≤月度运营任务人时预算。预算=编制人数×日均可用工时×22天×12%（见附件05）。人时=Σ(任务应执行次数×单次人时)+大促包33h+新增任务人时；超预算须通过暂停、频次调整或任务合并消化，方案须附分店人时测算表'),
 ('TASK-06','整改闭环','每项预警整改须明确责任人+截止日+验证方式；整改任务完成情况纳入次月任务执行考核；逾期未闭环的预警升级区域运营督办'),
 ('TASK-07','调整幅度','单店任务净增≤4项（不含TASK-02大促包）；暂停≤2项；频次调整≤3项；超出任一上限须报总部运营中心审批并说明理由'),
 ('TASK-08','输出要求','调整方案须逐任务列示：任务ID/任务名称/动作（保留/加强/新增/暂停/频次调整）/依据（TASK规则编号或预警编号）/责任人/截止日；全部调整须可由附件02执行数据、附件03预警与附件04规则复算，不得输出无依据的调整'),
]

# ============ 附件05 编制与人时预算 ============
# store: (编制, 岗位构成, 日均可用工时) -> 预算=编制×工时×22×12%
STAFF = {
 'SH':  ('店长1/资深导购2/店员4/社群专员1/实习1', 9, 12),
 'CD':  ('店长1/资深导购1/店员4/社群兼职1', 7, 11),
 'LA':  ('店长1/资深导购2/店员4/兼职1', 8, 10),
 'SEA': ('店长1/资深导购1/店员4/兼职1', 7, 10),
 'AUS': ('店长1/店员4/兼职1', 6, 10),
}
PROMO_HOURS = 33.0  # 大促包 T13-T16 人时
NEW_TASK_HOURS = {'T21':5.0,'T22':4.0,'T23':2.0,'T24':2.0,'T25':1.5}  # 单次或周期人时合计

def budget(st):
    return round(st[3]*st[4]*DAYS*OCCUP, 1)

# ============ 计算11月调整方案（golden用） ============
# 动作定义：('keep'|'strong'|'new'|'pause'|'freq', 任务id或说明, 依据, 责任, 截止)
# 频次调整：(task, 新应执行次数说明)
PLAN = {
 'SH': dict(
   strong=['T06','T07','T11','T12'],
   new=[('T23','盘点差异复核整改','SH-YJ01','店长','2025-11-05'),
        ('T24','专项培训补训','SH-YJ02','店长','2025-11-14')],
   pause=[], freq=[],
 ),
 'CD': dict(
   strong=['T07','T11','T12'],
   new=[('T24','专项培训补训','CD-YJ01关联T12完成率75%','店长','2025-11-14')],
   pause=[], freq=[],
 ),
 'LA': dict(
   strong=['T06','T07','T08','T20'],
   new=[('T21','可售率预警整改专班','LA-YJ01','店长+资深导购','2025-11-14工作日'),
        ('T22','下架整改替代陈列SOP','LA-YJ02','店长','2025-11-07'),
        ('T24','专项培训补训（英文话术）','LA-YJ03','店长','2025-11-14')],
   pause=[], freq=[],
 ),
 'SEA': dict(
   strong=['T06','T10'],
   new=[('T22','下架整改替代陈列SOP','SEA-YJ01','店长','2025-11-07'),
        ('T25','会员数据人工核对','SEA-YJ04','店员','2025-11-10')],
   pause=[('T09','TASK-04连续两月<85%（9月50%/10月75%）+SEA-YJ02','店长','2025-11-07补做说明')],
   freq=[('T11','每月4场→2场（SEA-YJ03：10月完成率50%+人时约束）')],
 ),
 'AUS': dict(
   strong=['T06','T03','T20'],
   new=[('T21','可售率预警整改专班','AUS-YJ01','店长+资深导购','2025-11-14工作日')],
   pause=[('T09','TASK-04连续两月<85%（9月75%/10月75%）+AUS-YJ02','店长','2025-11-07')],
   freq=[('T10','每月2场→1场（AUS-YJ02：10月完成率50%）'),
         ('T11','每月4场→1场（AUS-YJ02：连续两月<85%+新店ROI低）'),
         ('T20','每周5次→每月3次（AUS-YJ02：新店人时约束，集中复训）')],
 ),
}
# CD-YJ01 关联错了——CD-YJ01是断货预警对应T07加强；T12补训依据应为执行数据。修正：CD T24依据写TASK-01（T12完成率75%<80%专项整改）
PLAN['CD']['new'] = [('T24','专项培训补训','TASK-01：T12完成率75%<80%专项整改','店长','2025-11-14')]
# SH T24同理依据TASK-01+SH-YJ02
PLAN['SH']['new'][1] = ('T24','专项培训补训','SH-YJ02+TASK-01（T12完成率75%）','店长','2025-11-14')
# LA T24依据LA-YJ03（已含）

def nov_count(task_id, st_code, freq_adj=None):
    """11月应执行次数：大促包固定；频次调整用新值；其余沿用10月应执行次数"""
    t = TASK_MAP[task_id]
    if task_id == 'T13': return 3
    if task_id == 'T14': return 1
    if task_id == 'T15': return 14
    if task_id == 'T16': return 3
    if task_id in ('T21',): return 10   # 10个工作日
    if task_id in ('T22',): return 4    # 每周×4周
    if task_id in ('T23','T24','T25'): return 1
    # 常规任务：沿用10月应执行次数（freq调整除外）
    if freq_adj and task_id == freq_adj[0]:
        return freq_adj[1]
    return EXEC[st_code][task_id][2]  # oct_req

def plan_hours(st_code):
    """返回(dict task->hours, total_recurring, promo, new, total)"""
    st = next(s for s in STORES if s[0]==st_code)
    p = PLAN[st_code]
    freq_map = {f[0]: f[1] for f in p['freq']}
    # freq新值解析 "每月4场→2场" -> 2
    freq_new = {}
    for f in p['freq']:
        # 形如 '每月4场→2场（...）' 或 '每周5次→每月3次（...）'
        import re
        m = re.search(r'→\s*(?:每月)?(\d+)\s*(?:场|次)', f[1])
        if m: freq_new[f[0]] = int(m.group(1))
    hours = {}
    # 常规任务（10月应执行的适用任务，扣除暂停与频次调整后的新频次）
    paused = {x[0] for x in p['pause']}
    for tid,(t) in TASK_MAP.items():
        if t[7]: continue  # nov_only 大促/新增不在此循环
        if not task_scope(t, st): continue
        if tid in paused: continue
        cnt = freq_new.get(tid, EXEC[st_code][tid][2])
        hours[tid] = cnt * t[5]
    recurring = sum(hours.values())
    promo = PROMO_HOURS
    new = sum(NEW_TASK_HOURS.get(n[0],0) for n in p['new'])
    return hours, recurring, promo, new, recurring+promo+new

# ============ 生成附件 ============
# ---- 附件01 任务库 ----
wb = Workbook(); ws = wb.active; ws.title = '门店运营任务库'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件01 门店运营任务库（2025-11版）').font = TITLE_FONT
ws.cell(2,1,'口径：适用范围ALL=全部5店/ CN=仅国内体验店/ NA=仅北美门店；nov_only=是表示该任务为2025-11专项（大促包或预警新增），不在9-10月执行记录内；'
              '单次人时为标准工时，月度人时=应执行次数×单次人时').font = NOTE_FONT
rows = [[t[0],t[1],t[2],t[3],t[4],t[5],'全部5店' if t[6]=='ALL' else ('国内体验店' if t[6]=='CN' else '北美门店'),
         '是' if t[7] else '否',t[8]] for t in TASKS]
put_table(ws, 4, ['任务ID','任务名称','任务类别','执行频率','责任岗位','单次人时(h)','适用范围','11月专项','标准要点'],
          rows, [8,22,10,18,14,10,12,10,60])
wb.save(f'{ATT}/附件01_门店运营任务库.xlsx')

# ---- 附件02 执行记录 ----
wb = Workbook(); ws = wb.active; ws.title = '任务执行记录'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件02 门店运营任务执行记录（2025-09~10）').font = TITLE_FONT
ws.cell(2,1,'口径：应执行次数为该店当月计划执行次数（每日任务CN=26天/NA=30天、每周=4次、T06=8次、T09=4次、T10=2场、T11=4场、T12=4批次、T17/T18=1次、T20=5次）；'
              '完成率=完成次数÷应执行次数（TASK-01）；备注为门店自行填报的异常说明').font = NOTE_FONT
rows = []
for st in STORES:
    sc = st[0]
    for tid, (sr, sd, orq, od, note) in EXEC[sc].items():
        t = TASK_MAP[tid]
        rows.append([st[1], tid, t[1], t[2],
                     sr, sd, f'{sd/sr*100:.1f}%', orq, od, f'{od/orq*100:.1f}%', note if note else '—'])
put_table(ws, 4, ['门店','任务ID','任务名称','任务类别','9月应执行','9月完成','9月完成率',
                  '10月应执行','10月完成','10月完成率','10月异常备注'],
          rows, [24,8,20,10,10,10,10,10,10,10,52])
wb.save(f'{ATT}/附件02_门店运营任务执行记录.xlsx')

# ---- 附件03 预警清单 ----
wb = Workbook(); ws = wb.active; ws.title = '经营预警清单'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件03 门店经营预警与整改要求（2025-11-01）').font = TITLE_FONT
ws.cell(2,1,'口径：预警由门店运营中心基于10月经营数据与专项巡检发起；整改要求与截止日为硬性约束（TASK-06）；'
              '关联列为建议的任务调整方向，最终动作由调整方案按TASK-01~08确定').font = NOTE_FONT
rows = []
for st in STORES:
    for a in ALERTS[st[0]]:
        rows.append([st[1]] + list(a))
put_table(ws, 4, ['门店','预警编号','预警事项','来源指标/证据','整改要求','截止日','关联建议'],
          rows, [22,10,26,52,44,14,30])
wb.save(f'{ATT}/附件03_门店经营预警与整改要求.xlsx')

# ---- 附件04 调整规则 ----
wb = Workbook(); ws = wb.active; ws.title = '任务调整规则'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件04 门店运营任务调整规则（TASK-01~TASK-08）').font = TITLE_FONT
ws.cell(2,1,'版本：2025-10-20版｜适用：2025年11月门店运营任务月度调整').font = NOTE_FONT
rows = [list(r) for r in RULES]
put_table(ws, 4, ['规则编号','规则名称','规则内容'], rows, [10,16,120])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件04_门店运营任务调整规则.xlsx')

# ---- 附件05 编制与人时预算 ----
wb = Workbook(); ws = wb.active; ws.title = '编制与人时预算'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 · 附件05 门店人员编制与运营任务人时预算（2025-11）').font = TITLE_FONT
ws.cell(2,1,'口径：月度运营任务人时预算=编制人数×日均可用工时×22天×12%（TASK-05）；日均可用工时为门店运营任务可投入工时（不含销售接待与库存作业）；'
              '预算为月度运营任务总盘子，含日常任务+大促包+新增任务').font = NOTE_FONT
rows = []
for st in STORES:
    sc = st[0]; comp = STAFF[sc]
    rows.append([st[1], comp[0], comp[1], comp[2], 22, OCCUP,
                 round(comp[1]*comp[2]*22*OCCUP,1), ''])
put_table(ws, 4, ['门店','岗位构成','编制人数','日均可用工时(h/人)','月计薪天数','运营任务占比','月度运营任务人时预算(h)','备注'],
          rows, [24,44,10,14,10,12,20,30])
ws.append([])
ws.append(['备注','AUS店为2025-05开业新店，编制6人为五店最少；LA/SEA/AUS北美店日均可用工时按当地排班口径10h；SH/CD国内店按12h/11h口径。'])
for col,w in zip('ABCDEFGH',[24,44,10,14,10,12,20,30]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件05_门店编制与人时预算.xlsx')

# ============ 人时测算（校验打印用） ============
PLAN_HOURS = {}
for st in STORES:
    sc = st[0]
    h, rec, promo, new, total = plan_hours(sc)
    bud = budget(STORES[[s[0] for s in STORES].index(sc)]) if False else round(st[3]*st[4]*DAYS*OCCUP,1)
    PLAN_HOURS[sc] = dict(recurring=round(rec,1), promo=promo, new=new, total=round(total,1), budget=bud,
                          headroom=round(bud-total,1), hours={k:round(v,1) for k,v in h.items()})

# ============ deliverable《2025年11月门店运营任务调整方案》 ============
wb = Workbook()

def action_label(sc, tid):
    p = PLAN[sc]
    if any(n[0]==tid for n in p['new']): return '新增'
    if any(x[0]==tid for x in p['pause']): return '暂停'
    if any(f[0]==tid for f in p['freq']): return '频次调整'
    if tid in p['strong']: return '加强'
    return '保留'

def action_basis(sc, tid):
    p = PLAN[sc]
    for n in p['new']:
        if n[0]==tid: return n[2]
    for x in p['pause']:
        if x[0]==tid: return x[1]
    for f in p['freq']:
        if f[0]==tid: return f[1]
    if tid in p['strong']:
        t = TASK_MAP[tid]
        e = EXEC[sc][tid]
        oct_rate = e[3]/e[2]*100
        return f'TASK-01：10月完成率{oct_rate:.1f}%'+('<80%专项整改' if oct_rate<80 else '<90%加强督导')
    return '常规保留（10月执行正常）'

# Sheet1 调整总览
ws = wb.active; ws.title = '调整总览'
ws.cell(1,1,'棉朵BloomBaby · 门店月度经营 —— 《2025年11月门店运营任务调整方案》').font = TITLE_FONT
ws.cell(2,1,'编制依据：2025-09~10月任务执行记录（附件02）+经营预警（附件03）+调整规则TASK-01~08（附件04）；11月为双11大促月（11-08~11-21）').font = NOTE_FONT
ws.append([])
ws.append(['一、分店调整动作统计']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows=[]
for st in STORES:
    sc=st[0]; p=PLAN[sc]
    # 统计：该店适用常规任务数，按action_label逐任务归类
    applicable=[tid for tid,t in TASK_MAP.items() if not t[7] and task_scope(t,st) and tid in EXEC[sc]]
    tally={'保留':0,'加强':0,'新增':0,'暂停':0,'频次调整':0}
    for tid in applicable:
        tally[action_label(sc,tid)] += 1
    rows.append([st[1], len(applicable), tally['保留'], tally['加强'], tally['新增'], tally['暂停'], tally['频次调整'], '大促包4项(T13~T16)'])
put_table(ws, ws.max_row+1, ['门店','适用常规任务数','保留','加强','新增','暂停','频次调整','大促专项'],
          rows, [24,14,10,10,10,10,12,20])
ws.append([])
ws.append(['二、分店11月人时预算校验（TASK-05）']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows=[]
for st in STORES:
    sc=st[0]; ph=PLAN_HOURS[sc]
    rows.append([st[1], ph['recurring'], ph['promo'], ph['new'], ph['total'], ph['budget'], ph['headroom'],
                 '达标' if ph['total']<=ph['budget'] else '超支'])
put_table(ws, ws.max_row+1, ['门店','常规任务人时','大促包人时','新增任务人时','11月合计','人时预算','结余','校验'],
          rows, [24,14,12,14,12,12,10,10])
for line in [
 f'· 全渠道11月运营任务人时合计{sum(PLAN_HOURS[sc]["total"] for sc in PLAN_HOURS):,.1f}h vs 预算合计{sum(PLAN_HOURS[sc]["budget"] for sc in PLAN_HOURS):,.1f}h；AUS店结余仅1.9h为最紧约束，方案已通过T09暂停+T10/T11/T20频次调整消化。',
 '· 新增任务合计9项（T21×2店/T22×2店/T23×1店/T24×3店/T25×1店），单店最多LA店3项，均在TASK-03区域审批权限内。',
 '· 暂停任务仅2项（SEA/AUS的T09库存周转检查），均满足TASK-04连续两月<85%且经区域运营审批；频次调整4项均≤3项/店上限。',
]: ws.append([line])
for col,w in zip('ABCDEFGH',[24,14,12,14,12,12,10,10]): ws.column_dimensions[col].width=w

# Sheet2 分店调整明细
ws = wb.create_sheet('分店调整明细')
ws.cell(1,1,'分店任务调整明细（TASK-08）').font = TITLE_FONT
ws.cell(2,1,'动作∈{保留,加强,新增,暂停,频次调整}；依据=TASK规则编号或预警编号；大促包T13~T16统一启用不逐店重复列示').font = NOTE_FONT
ws.append([])
for st in STORES:
    sc=st[0]; p=PLAN[sc]
    ws.append([f'【{st[1]}】']); ws.cell(ws.max_row,1).font=Font(bold=True)
    applicable=[tid for tid,t in TASK_MAP.items() if not t[7] and task_scope(t,st) and tid in EXEC[sc]]
    rows=[]
    for tid in applicable:
        t=TASK_MAP[tid]
        act=action_label(sc,tid)
        if act=='频次调整':
            detail=next(f[1] for f in p['freq'] if f[0]==tid)
        elif act=='暂停':
            detail=next(x[1] for x in p['pause'] if x[0]==tid)
        elif act=='新增':
            detail=next(n[1] for n in p['new'] if n[0]==tid)
        elif act=='加强':
            detail=action_basis(sc,tid)
        else:
            detail='10月执行正常，常规保留'
        owner='店长' if '店长' in t[4] else t[4]
        # 截止日：整改类用预警截止，常规用月底
        deadline='2025-11-30'
        for n in p['new']:
            if n[0]==tid: deadline=n[4]
        for x in p['pause']:
            if x[0]==tid: deadline=x[3]
        rows.append([tid, t[1], act, detail, owner, deadline])
    put_table(ws, ws.max_row+1, ['任务ID','任务名称','动作','依据/说明','责任岗位','截止日'],
              rows, [8,20,10,60,16,16])
    # 大促包行
    for tid in ['T13','T14','T15','T16']:
        t=TASK_MAP[tid]
        ws.append([tid, t[1], '新增(大促包)', 'TASK-02统一启用', '店长', '2025-11-21'])
for col,w in zip('ABCDEF',[8,20,14,60,16,16]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet3 新增任务明细
ws = wb.create_sheet('新增任务明细')
ws.cell(1,1,'11月新增任务明细（预警触发）').font = TITLE_FONT
ws.cell(2,1,'新增任务仅限预警整改或规则触发（TASK-03）；人时计入TASK-05预算').font = NOTE_FONT
rows=[]
for st in STORES:
    for n in PLAN[st[0]]['new']:
        t=TASK_MAP[n[0]]
        rows.append([st[1], n[0], n[1], t[3], t[4], NEW_TASK_HOURS[n[0]], n[2], n[3], n[4]])
put_table(ws, 4, ['门店','任务ID','任务名称','执行频率','责任岗位','人时合计(h)','触发依据','责任人','截止日'],
          rows, [22,8,22,18,16,12,30,16,18])
ws.append([])
ws.append(['合计','', '新增任务9项（T21×2/T22×2/T23×1/T24×3/T25×1），人时合计29.0h'])
for col,w in zip('ABCDEFGHI',[22,8,22,18,16,12,30,16,18]): ws.column_dimensions[col].width=w

# Sheet4 暂停与频次调整
ws = wb.create_sheet('暂停与频次调整')
ws.cell(1,1,'暂停任务与频次调整明细').font = TITLE_FONT
ws.cell(2,1,'暂停依据TASK-04（连续两月<85%例行任务）；频次调整依据预警整改或人时约束').font = NOTE_FONT
ws.append([]); ws.append(['一、暂停任务（2项）']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows=[]
for st in STORES:
    for x in PLAN[st[0]]['pause']:
        t=TASK_MAP[x[0]]
        rows.append([st[1], x[0], t[1], '库存周转检查', x[1], x[2], x[3]])
put_table(ws, ws.max_row+1, ['门店','任务ID','任务名称','类别','暂停依据','责任人','说明/截止'],
          rows, [22,8,18,12,56,14,26])
ws.append([]); ws.append(['二、频次调整（4项）']); ws.cell(ws.max_row,1).font=Font(bold=True)
rows=[]
for st in STORES:
    for f in PLAN[st[0]]['freq']:
        t=TASK_MAP[f[0]]
        rows.append([st[1], f[0], t[1], f[1]])
put_table(ws, ws.max_row+1, ['门店','任务ID','任务名称','频次调整说明'], rows, [22,8,18,80])
for col,w in zip('ABCDEFG',[22,8,18,12,56,14,26]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet5 人时预算校验
ws = wb.create_sheet('人时预算校验')
ws.cell(1,1,'11月人时预算校验（TASK-05）').font = TITLE_FONT
ws.cell(2,1,'预算=编制×日均可用工时×22天×12%（附件05）；人时=Σ(应执行次数×单次人时)+大促包33h+新增任务人时').font = NOTE_FONT
rows=[]
for st in STORES:
    sc=st[0]; ph=PLAN_HOURS[sc]
    rows.append([st[1], ph['recurring'], ph['promo'], ph['new'], ph['total'], ph['budget'], ph['headroom'],
                 '通过' if ph['total']<=ph['budget'] else '超支'])
put_table(ws, 4, ['门店','常规任务人时(h)','大促包人时(h)','新增任务人时(h)','11月合计(h)','预算(h)','结余(h)','校验'],
          rows, [24,16,14,16,14,12,10,10])
ws.append([])
for line in [
 '· AUS店：常规任务118.5h（T09暂停-12h、T10 2→1场-4h、T11 4→1场-18h、T20 5次→3次-4h）+大促包33h+新增T21 5h=156.5h，预算158.4h，结余1.9h——五店最紧，方案经TASK-07幅度复核（暂停1项/频次调整3项/净增1项，均在上限内）。',
 '· SEA店：常规任务132.5h（T09暂停-12h、T11 4→2场-12h）+大促包33h+新增T22 4h+T25 1.5h=171.0h，预算184.8h，结余13.8h。',
 '· LA店：常规任务156.5h+大促包33h+新增T21 5h+T22 4h+T24 2h=200.5h，预算211.2h，结余10.7h；新增3项为区域运营审批上限。',
 '· SH店：常规146.5h+大促包33h+新增T23 2h+T24 2h=183.5h，预算285.1h，结余101.6h（旗舰店预算宽裕）。',
 '· CD店：常规146.5h+大促包33h+新增T24 2h=181.5h，预算203.3h，结余21.8h。',
]: ws.append([line])
for col,w in zip('ABCDEFGH',[24,16,14,16,14,12,10,10]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet6 整改闭环计划
ws = wb.create_sheet('整改闭环计划')
ws.cell(1,1,'预警整改闭环计划（TASK-06）').font = TITLE_FONT
ws.cell(2,1,'每项预警须明确责任人+截止日+验证方式；逾期升级区域运营督办').font = NOTE_FONT
ws.append([])
rows=[]
for st in STORES:
    for a in ALERTS[st[0]]:
        # 对应动作：预警关联建议 + 新增任务中以本预警为依据的任务
        acts=[a[5]]
        for n in PLAN[st[0]]['new']:
            if n[2]==a[0] or a[0] in n[2]: acts.append(f"新增{n[0]}{n[1]}")
        verify = '整改任务完成率≥90%且预警事项闭环验证（TASK-06）' if ('新增' in a[5] or '加强' in a[5] or '频次' in a[5]) else '暂停审批文件归档+次月恢复评估（TASK-04）'
        rows.append([st[1], a[0], a[1][:30], a[3], a[4], '；'.join(acts), verify])
put_table(ws, 4, ['门店','预警编号','预警事项','整改要求','截止日','对应任务动作','验证方式'],
          rows, [22,10,32,40,14,40,44])
for col,w in zip('ABCDEFG',[22,10,32,40,14,40,44]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP
wb.save(f'{DEL}/2025年11月门店运营任务调整方案.xlsx')

# ============ derived.json ============
derived = dict(
    stores=[dict(code=s[0],name=s[1],region=s[2],staff=s[3],hours=s[4],budget=round(s[3]*s[4]*DAYS*OCCUP,1)) for s in STORES],
    plan={sc: dict(strong=PLAN[sc]['strong'],
                   new=[{'id':n[0],'name':n[1],'basis':n[2],'owner':n[3],'deadline':n[4]} for n in PLAN[sc]['new']],
                   pause=[{'id':x[0],'basis':x[1],'owner':x[2],'note':x[3]} for x in PLAN[sc]['pause']],
                   freq=[{'id':f[0],'desc':f[1]} for f in PLAN[sc]['freq']]) for sc in PLAN},
    hours=PLAN_HOURS,
    alerts={sc: [list(a) for a in ALERTS[sc]] for sc in ALERTS},
    totals=dict(hours=sum(PLAN_HOURS[sc]['total'] for sc in PLAN_HOURS),
                budget=sum(PLAN_HOURS[sc]['budget'] for sc in PLAN_HOURS),
                new_tasks=sum(len(PLAN[sc]['new']) for sc in PLAN),
                pause_tasks=sum(len(PLAN[sc]['pause']) for sc in PLAN),
                freq_adj=sum(len(PLAN[sc]['freq']) for sc in PLAN)),
)
json.dump(derived, open(f'{TMP}/derived.json','w'), ensure_ascii=False, indent=1)

# ============ 校验打印 ============
print('=== 11月人时校验 ===')
for sc in PLAN_HOURS:
    ph=PLAN_HOURS[sc]
    print(f"{sc}: 常规{ph['recurring']}+大促{ph['promo']}+新增{ph['new']}={ph['total']} / 预算{ph['budget']} 结余{ph['headroom']}")
print('合计:', derived['totals'])
# 完成率复核
print('=== Oct完成率<90%任务 ===')
for st in STORES:
    sc=st[0]
    for tid,(sr,sd,orq,od,note) in EXEC[sc].items():
        r=od/orq*100
        if r<90: print(f'  {st[1]} {tid} {TASK_MAP[tid][1]}: {od}/{orq}={r:.1f}%')
print('saved derived.json')
