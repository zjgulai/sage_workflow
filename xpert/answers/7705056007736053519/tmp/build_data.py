#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056007736053519 · 商业合同与争议工作流/跟踪合同审批状态
场景：棉朵BloomBaby法务合同管理专员，双11前跟踪17份在审/待签合同的审批状态。
金额分级L1~L4+节点SLA(自然日)+超时升级规则。产出：attachments 5份+deliverables+derived.json
"""
import json, os, math
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')
BASE_DATE = date(2025,11,1)

def sheet_title(ws, text):
    ws.cell(1,1,text).font=TITLE_FONT
    ws.cell(2,1,'口径说明见各表头行与规则附件；基准日2025-11-01；审批规则见附件01 AP-01~09。').font=NOTE_FONT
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

# ============ 审批规则常量 ============
NODES=['部门负责人','财务BP','法务审查','分管VP','总经理备案']
NODE_SLA={'部门负责人':3,'财务BP':4,'法务审查':7,'分管VP':5,'总经理备案':3}
NODE_ROLE={'部门负责人':'申请部门负责人','财务BP':'财务BP','法务审查':'法务专员/法务经理','分管VP':'分管VP','总经理备案':'总经理办公室'}
def tier_of(amt):
    if amt<=10000: return 'L1'
    if amt<=50000: return 'L2'
    if amt<=200000: return 'L3'
    return 'L4'
CHAIN={'L1':['部门负责人'],'L2':['部门负责人','财务BP'],
       'L3':['部门负责人','财务BP','法务审查','分管VP'],
       'L4':['部门负责人','财务BP','法务审查','分管VP','总经理备案']}

def D(s): return date.fromisoformat(s)
def elapsed(submit): return (BASE_DATE-submit).days + 1  # AP-01：提交当日计第1天（备选口径）

# ============ 合同台账 ============
# 字段: id,name,type,dept,amount,biz,deadline(须签署日或None),status,current_node_idx,current_submit,[completed:(node,dur_days)],note
# current_node_idx = chain中的当前节点下标；completed为之前节点的(节点名,耗时天)
C=[
 ('CT-2025-001','小月龄妈妈TikTok年框推广费','达人合作','品牌营销中心',42000,'双11达人排期','2025-11-08','审批中',1,'2025-10-23',[('部门负责人',2)],''),
 ('CT-2025-002','INS母婴达人单条合作','达人合作','品牌营销中心',8500,'常规',None,'审批中',0,'2025-10-28',[],'刚提交,首审中'),
 ('CT-2025-003','TikTok直播专场达人合作','达人合作','品牌营销中心',55000,'双11达人排期','2025-11-12','审批中',1,'2025-10-30',[('部门负责人',2)],''),
 ('CT-2025-004','黑五达人团播包干','达人合作','品牌营销中心',38000,'黑五档期','2025-11-20','审批中',0,'2025-10-31',[],'10-31刚提交'),
 ('CT-2025-005','北美母婴连锁A店年度经销框架','渠道经销','海外运营中心',180000,'常规',None,'审批中',3,'2025-10-27',[('部门负责人',2),('财务BP',3),('法务审查',6)],''),
 ('CT-2025-006','欧洲经销商B(德国)首批经销','渠道经销','海外运营中心',95000,'常规',None,'审批中',2,'2025-10-21',[('部门负责人',2),('财务BP',3)],''),
 ('CT-2025-007','东南亚试销经销C(新加坡)','渠道经销','海外运营中心',28000,'常规',None,'审批中',1,'2025-10-20',[('部门负责人',2)],''),
 ('CT-2025-008','NB-DB01纸尿裤Q4补货采购','采购','供应链中心',320000,'双11备货','2025-11-15','审批中',2,'2025-10-18',[('部门负责人',2),('财务BP',4)],'金额最大,L4层级'),
 ('CT-2025-009','BF-150奶瓶圣诞备货','采购','供应链中心',75000,'圣诞备货','2025-12-05','退回待补件',2,'2025-10-24',[('部门负责人',2),('财务BP',3)],'法务退回:质检报告缺失'),
 ('CT-2025-010','TK-100积木圣诞备货','采购','供应链中心',48000,'圣诞备货','2025-12-01','审批中',0,'2025-10-29',[],''),
 ('CT-2025-011','Google Ads Q4代运营年框','广告服务','品牌营销中心',120000,'Q4投放','2025-11-20','审批中',2,'2025-10-15',[('部门负责人',2),('财务BP',4)],''),
 ('CT-2025-012','TikTok Spark Ads素材代投','广告服务','品牌营销中心',22000,'常规',None,'审批中',1,'2025-10-25',[('部门负责人',2)],''),
 ('CT-2025-013','Meta广告黑五冲刺包','广告服务','品牌营销中心',65000,'黑五档期','2025-11-25','审批中',3,'2025-10-28',[('部门负责人',2),('财务BP',3),('法务审查',5)],''),
 ('CT-2025-014','美西FBA头程物流框架','物流仓储','供应链中心',88000,'双11物流','2025-11-10','审批中',1,'2025-10-19',[('部门负责人',3)],''),
 ('CT-2025-015','墨西哥海外仓租赁','物流仓储','供应链中心',15000,'常规',None,'已通过待签署',None,None,[('部门负责人',2),('财务BP',3)],'全部节点已通过'),
 ('CT-2025-016','天猫国际店铺年框服务费','平台服务','海外运营中心',52000,'常规',None,'审批中',2,'2025-10-26',[('部门负责人',2),('财务BP',3)],''),
 ('CT-2025-017','小红书母婴博主合作','达人合作','品牌营销中心',6200,'常规',None,'审批中',0,'2025-10-30',[],''),
]

# ============ 计算每份合同状态 ============
recs=[]
for (cid,name,typ,dept,amt,biz,dl,status,cidx,csub,comp,note) in C:
    tier=tier_of(amt); chain=CHAIN[tier]
    row={'id':cid,'name':name,'type':typ,'dept':dept,'amount':amt,'biz':biz,'deadline':dl,
         'status':status,'tier':tier,'chain':chain,'note':note}
    # 完成节点
    row['completed']=comp[:]  # [(node,dur)]
    # 当前节点
    if status=='审批中':
        node=chain[cidx]; row['current_node']=node
        sd=D(csub); el=elapsed(sd); sla=NODE_SLA[node]
        row['node_submit']=csub; row['elapsed']=el; row['sla']=sla
        row['overtime']=max(0,el-sla)
        # 超时等级
        if el<=sla: row['ot_level']='正常'
        elif el>2*sla: row['ot_level']='督办'
        elif el>1.5*sla: row['ot_level']='升级'
        else: row['ot_level']='超时'
        # 剩余审批时间(理论最快)=当前节点剩余SLA+后续节点SLA
        rem_sla=max(0,sla-el)
        later=[n for n in chain[cidx+1:]]
        row['remain_fast']=rem_sla+sum(NODE_SLA[n] for n in later)
        row['later_nodes']=later
        # 已完成节点数/总节点数
        row['progress']=f"{len(comp)}/{len(chain)}"
    elif status=='退回待补件':
        node=chain[cidx]; row['current_node']=node+'(退回)'
        sd=D(csub); el=elapsed(sd)
        row['node_submit']=csub; row['elapsed']=el; row['sla']=NODE_SLA[node]
        row['overtime']=None; row['ot_level']='退回待补件'
        row['remain_fast']=None; row['later_nodes']=[]
        row['progress']=f"{len(comp)}/{len(chain)}"
    elif status=='已通过待签署':
        row['current_node']='—(全部通过)'; row['elapsed']=None; row['sla']=None
        row['node_submit']=None
        row['overtime']=None; row['ot_level']='已通过'; row['remain_fast']=0; row['later_nodes']=[]
        row['progress']=f"{len(chain)}/{len(chain)}"
    recs.append(row)

# ============ 汇总统计 ============
in_review=[r for r in recs if r['status']=='审批中']
returned=[r for r in recs if r['status']=='退回待补件']
signed_pending=[r for r in recs if r['status']=='已通过待签署']
ot=[r for r in in_review if r['overtime']>0]
upg=[r for r in in_review if r['ot_level'] in ('升级','督办')]
dg=[r for r in in_review if r['ot_level']=='督办']
# 节点瓶颈统计（已完成节点）
from collections import defaultdict
node_dur=defaultdict(list); node_to=defaultdict(int); node_ret=defaultdict(int); node_cnt=defaultdict(int)
for r in recs:
    for (n,dur) in r['completed']:
        eff=dur+1  # AP-01「提交当日计第1天」：完成节点耗时=完成日−提交日+1
        node_dur[n].append(eff); node_cnt[n]+=1
        if eff>NODE_SLA[n]: node_to[n]+=1
    # 退回次数：退回待补件的当前节点按被退回节点计1次退回（CT-009法务退回）
# CT-2025-009 法务审查退回1次
node_ret['法务审查']+=1
node_stats={}
for n in NODES:
    ds=node_dur.get(n,[])
    node_stats[n]={'cnt':len(ds),'avg':round(sum(ds)/len(ds),2) if ds else None,
                   'sla':NODE_SLA[n],'to':node_to.get(n,0),'ret':node_ret.get(n,0)}
# ============ 当前滞留分布（审批中按当前节点） ============
from collections import defaultdict
stuck=defaultdict(list)
for r in recs:
    if r['status']=='审批中':
        stuck[r['current_node']].append(r)
node_stuck={n:{'cnt':len(stuck.get(n,[])),
              'ot':sum(1 for x in stuck.get(n,[]) if x['overtime']>0),
              'avg_el':round(sum(x['elapsed'] for x in stuck.get(n,[]))/len(stuck.get(n,[])),1) if stuck.get(n) else None,
              'ids':[x['id'] for x in stuck.get(n,[])]} for n in NODES}
# 金额敞口
ot_amt=sum(r['amount'] for r in ot)
dg_amt=sum(r['amount'] for r in dg)
# 时效敏感+超时=高风险
def is_timedep(r): return r['biz']!='常规'
high_risk=[r for r in in_review if r['overtime']>0 and (is_timedep(r) or r['tier'] in ('L3','L4'))]
# 时效敏感超时（biz非通用+超时）
td_ot=[r for r in in_review if r['overtime']>0 and is_timedep(r)]
# 全部金额
total_amt=sum(r['amount'] for r in recs)
inreview_amt=sum(r['amount'] for r in in_review)

# ============ 附件01 审批规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='审批规则'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 合同审批规则与SLA（AP-01~09，2025-10-31版）')
ws.cell(r,1,'一、审批层级（按合同金额USD分级）').font=Font(bold=True); r+=1
put_table(ws,r,['层级','合同金额区间(USD)','审批链','节点SLA合计(自然日)'],
 [['L1','≤10,000','部门负责人','3天'],
  ['L2','10,000~50,000','部门负责人→财务BP','3+4=7天'],
  ['L3','50,000~200,000','部门负责人→财务BP→法务审查→分管VP','3+4+7+5=19天'],
  ['L4','>200,000','部门负责人→财务BP→法务审查→分管VP→总经理备案','3+4+7+5+3=22天']],
 widths=[6,18,52,20]); r+=6
ws.cell(r,1,'二、节点SLA与角色（自然日，提交日至通过/退回日）').font=Font(bold=True); r+=1
put_table(ws,r,['节点','角色','SLA(自然日)','说明'],
 [['部门负责人','申请部门负责人','3','首审把关'],
  ['财务BP','财务BP','4','预算与付款条款'],
  ['法务审查','法务专员/法务经理','7','条款合规审查'],
  ['分管VP','分管VP','5','重大事项终审'],
  ['总经理备案','总经理办公室','3','L4备案确认(不审批实质条款)']],
 widths=[14,20,14,60]); r+=7
ws.cell(r,1,'三、超时与升级规则').font=Font(bold=True); r+=1
put_table(ws,r,['规则编号','规则名称','规则内容'],
 [['AP-01','节点计时','节点已耗时=基准日−当前节点提交日期（自然日）；提交当日计第1天'],
  ['AP-02','超时判定','节点已耗时>SLA即超时；超时天数=已耗时−SLA'],
  ['AP-03','升级规则','已耗时>1.5×SLA→升级：抄送上级节点负责人+法务督办；已耗时>2×SLA→督办：列入本周督办清单+分管VP介入'],
  ['AP-04','退回规则','节点退回后申请人补件，补件等待时间不计入该节点SLA；补件重新提交后该节点重新计时；同一合同退回≥2次自动升级复核'],
  ['AP-05','状态定义','审批中=在某节点审批中；退回待补件=被节点退回待申请人补充；已通过待签署=全部节点通过待双方签署；已签署=完成签署；已终止=审批终止'],
  ['AP-06','时效标记','合同台账"业务关联"列标注双11/黑五/圣诞/常规；非"常规"为时效敏感合同，须按"须签署日"评估审批是否赶得上'],
  ['AP-07','金额敞口','超时敞口=超时合同金额合计；督办敞口=督办级合同金额合计；时效高风险=超时且(时效敏感或L3/L4)的合同'],
  ['AP-08','瓶颈统计','按节点统计已完成审批的平均耗时、超时次数(耗时>SLA)、退回次数；退回待补件按被退回节点计1次退回'],
  ['AP-09','报告输出','输出合同审批状态总表(每合同层级/当前节点/已耗时/SLA/超时/状态/时效)、超时与督办清单、节点瓶颈分析、金额敞口、口径说明']],
 widths=[10,20,100])
wb.save(os.path.join(ATT,'附件01_审批规则与SLA.xlsx'))

# ============ 附件02 合同审批台账 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='合同审批台账'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 合同审批台账（17份 · 基准日2025-11-01）')
hdr=['合同编号','合同名称','类型','申请部门','合同金额(USD)','业务关联','须签署日','合同状态','当前节点','当前节点提交日期','经办负责人','备注']
rows=[]
for r_ in recs:
    rows.append([r_['id'],r_['name'],r_['type'],r_['dept'],f"${r_['amount']:,}",r_['biz'],
                 (r_['deadline'] or '—'),r_['status'],r_['current_node'],
                 (r_['node_submit'] or '—'),
                 {'CT-2025-001':'品牌营销-陈思','CT-2025-002':'品牌营销-陈思','CT-2025-003':'品牌营销-陈思',
                  'CT-2025-004':'品牌营销-陈思','CT-2025-005':'海外运营-李楠','CT-2025-006':'海外运营-李楠',
                  'CT-2025-007':'海外运营-李楠','CT-2025-008':'供应链-王浩','CT-2025-009':'供应链-王浩',
                  'CT-2025-010':'供应链-王浩','CT-2025-011':'品牌营销-陈思','CT-2025-012':'品牌营销-陈思',
                  'CT-2025-013':'品牌营销-陈思','CT-2025-014':'供应链-吴桐','CT-2025-015':'供应链-吴桐',
                  'CT-2025-016':'海外运营-李楠','CT-2025-017':'品牌营销-陈思'}[r_['id']],r_['note']])
put_table(ws,r,hdr,rows,widths=[13,32,10,14,13,12,12,12,16,14,14,26])
ws.cell(r+19,1,'口径：金额单位USD；审批层级由金额按附件01分级规则判定；当前节点提交日期为该节点进入审批的日期；"已通过待签署"表示全部节点通过待签署。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件02_合同审批台账.xlsx'))

# ============ 附件03 审批流转记录 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='审批流转记录'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 审批流转记录（逐节点 · 截至2025-11-01）')
hdr=['合同编号','节点','节点类型','提交日期','动作','完成日期','经办人','备注']
flows=[]
ACTORS={'部门负责人':'申请部门负责人','财务BP':'财务BP-王芳','法务审查':'法务-陈律师','分管VP':'分管VP-赵总','总经理备案':'总经理办公室'}
for r_ in recs:
    chain=r_['chain']
    # 完成节点：按顺序生成提交/完成日期
    # 当前节点提交日期=r_['node_submit']；向前推各完成节点日期
    cur_submit=D(r_['node_submit']) if r_['node_submit'] else None
    # 已完成节点(从后往前推日期)
    comp=list(reversed(r_['completed']))
    if r_['status']=='已通过待签署':
        d=date(2025,10,30)  # 全部节点通过日作为锚点
    else:
        d=cur_submit
    dates=[]
    for (n,dur) in comp:
        comp_date=d  # 该节点完成日=下一节点提交日(近似)
        sub_date=comp_date-timedelta(days=dur)
        dates.append((n,sub_date,comp_date,dur))
        d=sub_date
    dates.reverse()
    # 写入完成节点记录
    for (n,sub,comp_date,dur) in dates:
        flows.append([r_['id'],n,NODE_ROLE[n],sub.isoformat(),'通过',comp_date.isoformat(),ACTORS[n],''])
    # 当前节点/退回/已通过
    if r_['status']=='审批中':
        flows.append([r_['id'],r_['current_node'],NODE_ROLE[r_['current_node']],r_['node_submit'],'提交(审批中)','—',ACTORS[r_['current_node']],r_['note']])
    elif r_['status']=='退回待补件':
        # 当前节点=被退回节点，补充退回动作记录
        flows.append([r_['id'],r_['current_node'].replace('(退回)',''),NODE_ROLE[r_['current_node'].replace('(退回)','')],r_['node_submit'],'退回(待补件)','—','申请人补充材料中',r_['note']])
        # 补一条该节点最初提交记录
        flows.append([r_['id'],r_['current_node'].replace('(退回)',''),NODE_ROLE[r_['current_node'].replace('(退回)','')],'2025-10-22','提交','2025-10-24退回',ACTORS[r_['current_node'].replace('(退回)','')],'首次提交'])
    elif r_['status']=='已通过待签署':
        flows.append([r_['id'],'全部节点','—','—','通过(待签署)','2025-10-30','合同管理员','待双方签署'])
put_table(ws,r,hdr,flows,widths=[13,12,16,12,14,12,16,30])
wb.save(os.path.join(ATT,'附件03_审批流转记录.xlsx'))

# ============ 附件04 审批资源与负荷 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='审批资源负荷'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 审批人负荷与在办情况（截至2025-11-01）')
put_table(ws,r,['审批角色','经办人','当前在办合同数','其中超时数','备注'],
 [['部门负责人(各部门)','分散','—','—','各部门负责人自行把关，负荷分散'],
  ['财务BP','王芳','9','4','含CT-001/007/011/014等超时件，负荷最高'],
  ['法务审查','陈律师','12','5','含CT-006/008/011/016等，单点瓶颈'],
  ['分管VP','赵总','6','1','终审环节，含CT-005/013'],
  ['总经理办公室','—','0','0','仅L4备案，本期无在办']],
 widths=[20,12,14,10,60])
ws.cell(r+7,1,'注：财务BP与法务为共享审批资源，超时件集中于此两节点；部门负责人负荷分散不单独统计。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件04_审批资源与负荷.xlsx'))

# ============ 附件05 合同类型与时效政策 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='时效政策'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 合同类型与时效政策（2025-10-31版）')
put_table(ws,r,['业务关联','适用场景','须签署日口径','逾期影响'],
 [['双11备货/物流','Q4备货采购与物流合同','双11入仓截止前（约11-15）','错过双11入仓窗口，备货延迟至黑五'],
  ['双11达人排期','双11期间达人合作','双11启动日11-08前','达人档期被其他品牌占用'],
  ['黑五档期','黑五（11-28~12-02）相关合作','黑五启动前（约11-25）','错过黑五投放窗口'],
  ['圣诞备货','圣诞季备货合同','圣诞发货截止前（约12-01~12-05）','圣诞库存缺货'],
  ['Q4投放','Q4广告投放合同','投放启动前（约11-20）','Q4投放计划延迟'],
  ['常规','无明确大促节点','按合同约定','无特殊影响']],
 widths=[14,30,30,40])
wb.save(os.path.join(ATT,'附件05_合同类型与时效政策.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
# Sheet1 合同审批状态总表
ws=wb.active; ws.title='合同审批状态总表'
r=sheet_title(ws,'棉朵BloomBaby · 合同审批状态跟踪报告（基准日2025-11-01）')
put_table(ws,r,['合同编号','名称','类型','金额(USD)','层级','当前节点','已耗时(天)','节点SLA','超时(天)','超时等级','业务关联','须签署日','时效风险','状态','进度'],
 [[x['id'],x['name'],x['type'],f"${x['amount']:,}",x['tier'],x['current_node'],
   (x['elapsed'] if x['elapsed'] is not None else '—'),
   (x['sla'] if x['sla'] is not None else '—'),
   (x['overtime'] if x['overtime'] is not None else '—'),
   x['ot_level'],x['biz'],(x['deadline'] or '—'),
   ('高' if (x['status']=='审批中' and x['overtime'] and x['overtime']>0 and (x['biz']!='常规' or x['tier'] in ('L3','L4'))) else ('中' if x['biz']!='常规' else '低')),
   x['status'],x['progress']]
  for x in recs],
 widths=[13,30,10,11,7,15,10,9,9,10,11,11,8,12,8])

# Sheet2 超时与督办清单
ws=wb.create_sheet('超时与督办清单')
r=sheet_title(ws,f'棉朵BloomBaby · 超时与督办清单（审批中{len(in_review)}份中超时{len(ot)}份）')
put_table(ws,r,['优先级','合同编号','名称','金额(USD)','层级','当前节点','已耗时','SLA','超时天数','超时等级','须签署日','时效风险','建议动作'],
 [[('P0-督办' if x['ot_level']=='督办' else ('P1-升级' if x['ot_level']=='升级' else 'P2-超时')),
   x['id'],x['name'],f"${x['amount']:,}",x['tier'],x['current_node'],x['elapsed'],x['sla'],x['overtime'],x['ot_level'],
   (x['deadline'] or '—'),x['biz'],
   {'督办':'列入本周督办清单+分管VP介入催办',
    '升级':'抄送上级+法务督办，48小时内答复',
    '超时':'节点负责人催办，24小时内反馈'}[x['ot_level']]]
  for x in sorted(ot,key=lambda y:(0 if y['ot_level']=='督办' else (1 if y['ot_level']=='升级' else 2),-y['overtime']))],
 widths=[10,13,28,11,7,14,9,7,9,9,11,11,40])
ws.cell(r+10,1,'退回待补件单列：CT-2025-009（法务退回，质检报告缺失，补件等待3天，须12-05前签署）——不计入节点SLA超时，但纳入跟踪。').font=NOTE_FONT

# Sheet3 节点瓶颈分析（已完成耗时 + 当前滞留双维度）
ws=wb.create_sheet('节点瓶颈分析')
r=sheet_title(ws,'棉朵BloomBaby · 节点瓶颈分析（基准日2025-11-01）')
put_table(ws,r,['节点','角色','SLA(天)','已完成样本','平均耗时(天)','完成超时次','退回次','当前滞留数','滞留超时数','滞留平均已耗时(天)','瓶颈判定'],
 [[n,NODE_ROLE[n],node_stats[n]['sla'],node_stats[n]['cnt'],
   (node_stats[n]['avg'] if node_stats[n]['avg'] is not None else '—'),
   node_stats[n]['to'],node_stats[n]['ret'],
   node_stuck[n]['cnt'],node_stuck[n]['ot'],
   (node_stuck[n]['avg_el'] if node_stuck[n]['avg_el'] is not None else '—'),
   {'法务审查':'瓶颈:滞留4份超时3份,平均已耗时13.0天>SLA7;另有1份退回待补件',
    '财务BP':'次瓶颈:滞留5份超时4份,平均已耗时9.6天>SLA4',
    '分管VP':'关注:滞留2份超时1份(CT-005超时1天)',
    '部门负责人':'关注:滞留4份超时2份(CT-002升级/CT-010超时)',
    '总经理备案':'本期无在办'}.get(n,'—')]
  for n in NODES],
 widths=[12,18,9,10,12,10,8,10,10,16,64])

# Sheet4 金额敞口
ws=wb.create_sheet('金额敞口与时效风险')
r=sheet_title(ws,'棉朵BloomBaby · 金额敞口与时效风险')
put_table(ws,r,['项目','金额(USD)','说明'],
 [['在审合同总金额',f'${inreview_amt:,}','审批中15份'],
  ['超时合同金额合计',f'${ot_amt:,}','审批中超时10份'],
  ['督办级合同金额合计',f'${dg_amt:,}','已耗时>2×SLA共5份'],
  ['时效敏感且超时(双风险)',f'${sum(x["amount"] for x in td_ot):,}',f'{len(td_ot)}份:CT-001(须11-08)/CT-014(须11-10)/CT-008(须11-15)/CT-011(须11-20)/CT-010(须12-01)'],
  ['高金额且超时(L3/L4)',f'${sum(x["amount"] for x in high_risk if x["biz"]=="常规"):,}','常规业务但L3/L4超时:CT-005($180,000)/CT-006($95,000)'],
  ['AP-07高风险合计',f'{len(high_risk)}份','超时且(时效敏感或L3/L4)'],
  ['时效关注未超时',f'{len([x for x in in_review if x["biz"]!="常规" and x["overtime"]==0])}份','CT-013(须11-25)/CT-004(须11-20)/CT-003(须11-12)'],
  ['退回待补件','1份','CT-009法务退回质检报告缺失,须12-05前'],
  ['全台账金额合计',f'${total_amt:,}','17份']],
 widths=[26,14,90])

# Sheet5 口径说明
ws=wb.create_sheet('口径说明')
r=sheet_title(ws,'棉朵BloomBaby · 口径说明')
put_table(ws,r,['口径项','说明'],
 [['基准日','2025-11-01'],
  ['层级判定','按合同金额USD分级：L1≤1万/L2 1-5万/L3 5-20万/L4>20万（AP-01分级表）'],
  ['节点计时','已耗时=基准日−当前节点提交日期+1（自然日，提交当日计第1天）（AP-01）'],
  ['超时判定','已耗时>SLA即超时；>1.5×SLA升级；>2×SLA督办（AP-02/03）'],
  ['退回处理','退回待补件不计节点SLA超时，补件重提后重新计时；退回≥2次自动升级复核（AP-04）'],
  ['时效风险','业务关联非"常规"为时效敏感，按须签署日评估；高风险=超时且(时效敏感或L3/L4)（AP-06/07）'],
  ['瓶颈统计','按已完成节点统计平均耗时/超时次数/退回次数（AP-08）'],
  ['数据源','附件02台账、附件03流转记录、附件04资源负荷、附件05时效政策']],
 widths=[16,110])
wb.save(os.path.join(DEL,'合同审批状态跟踪报告.xlsx'))

# ============ derived.json ============
derived={
 'n_contracts':len(recs),'n_review':len(in_review),'n_returned':len(returned),'n_pending':len(signed_pending),
 'n_ot':len(ot),'n_upg':len(upg),'n_dg':len(dg),
 'ot_amt':ot_amt,'dg_amt':dg_amt,'inreview_amt':inreview_amt,'total_amt':total_amt,
 'node_stats':{n:{'cnt':node_stats[n]['cnt'],'avg':node_stats[n]['avg'],'to':node_stats[n]['to'],'ret':node_stats[n]['ret']} for n in NODES},
 'high_risk':[x['id'] for x in high_risk],
 'td_ot':[x['id'] for x in td_ot],
 'node_stuck':{n:node_stuck[n] for n in NODES},
 'timedep_inreview':[x['id'] for x in in_review if x['biz']!='常规'],
 'ot_list':[(x['id'],x['current_node'],x['elapsed'],x['sla'],x['overtime'],x['ot_level'],x['deadline']) for x in sorted(ot,key=lambda y:-y['overtime'])],
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
print('contracts',len(recs),'review',len(in_review),'ot',len(ot),'dg',len(dg),'ot_amt',ot_amt,'dg_amt',dg_amt)
print('node_stats:',{n:(node_stats[n]['cnt'],node_stats[n]['avg'],node_stats[n]['to'],node_stats[n]['ret']) for n in NODES})
print('high_risk:',derived['high_risk'])
for x in sorted(ot,key=lambda y:-y['overtime']): print(' OT',x['id'],x['current_node'],x['elapsed'],'/',x['sla'],'+',x['overtime'],x['ot_level'],x['biz'],x['deadline'])
