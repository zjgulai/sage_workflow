#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 2026战略资源预算配置任务数据生成器
任务：7705057344476139318 公司战略与年度规划工作流 > 配置战略资源预算
生成：
  attachments/附件01_战略专项预算盘子与口径.xlsx
  attachments/附件02_预算需求申报清单.xlsx
  attachments/附件03_评分参数与等级定义.xlsx
  attachments/附件04_预算分配规则BR-01~07.xlsx
  attachments/附件05_部门预算基线与编制.xlsx
  deliverables/2026战略资源预算分配表.xlsx
  tmp/derived.json
与任务7705057233416408867(方案B+D入选)/7705057233416064803(消耗品最大机会)战略结论衔接。
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057344476139318')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'

POOL = 10.5          # 2026战略专项预算总盘子(USD M)
DEPT_CAP = 0.40      # 单一部门分配占比上限
RESERVE_MIN = 1.0    # 机动金阈值

# ============ 预算需求申报清单 ============
# (编号, 名称, 部门, 类别, 申请金额M, 战略对齐1-5, 回报等级1-5, 紧迫度1-5, 说明)
DEPTS = {'商品中心':'PC','供应链中心':'SC','品牌营销中心':'MC','海外运营中心':'OC','财务法务部':'FA'}
ITEMS = [
 # ---- 必保项（BR-02全额保障）----
 ('M-01','欧盟婴幼儿用品法规更新与合规认证','财务法务部','必保',0.6,5,4,5,'2026年EU新规落地前完成认证，逾期影响欧洲站销售'),
 ('M-02','杭州仓消防与安全改造二期','供应链中心','必保',0.4,3,2,5,'年度安全整改刚性支出'),
 ('M-03','ERP/WMS核心系统年度维保与等保测评','财务法务部','必保',0.5,3,2,4,'系统维保合同续约+等保三级测评'),
 # ---- 可选项 ----
 ('OC-01','Amazon DE/UK listing优化与广告提效（方案B）','海外运营中心','战略重点',1.4,5,4,4,'欧洲加码方案落地：标题/主图/A+内容重构+广告结构优化'),
 ('OC-02','欧洲仓(FBA欧洲+海外仓)扩建二期（方案B依赖）','海外运营中心','战略重点',1.0,5,3,5,'方案B依赖项：欧洲仓作业面积+40%，2026-03达产'),
 ('MC-01','私域会员体系建设（方案D）','品牌营销中心','战略重点',0.8,5,5,4,'会员分层+积分体系+私域触达，方案D核心投入'),
 ('MC-02','Shopify独立站改版与邮件/短信通道（方案D依赖）','品牌营销中心','战略重点',0.5,5,4,4,'方案D依赖项：独立站转化漏斗改版+EDM/SMS服务商接入'),
 ('PC-01','消耗品细分SKU扩充（拉拉裤/夜用/大码）','商品中心','战略重点',0.9,5,4,3,'竞争位置评估结论：消耗品TAM最大份额最低，细分规格卡位'),
 ('PC-02','配件品类清库与退出执行','商品中心','战略重点',0.3,4,3,5,'配件品类负增长-11.5%且处退出评估，清库+渠道退出'),
 ('OC-03','TikTok Shop东南亚站点预研与合规（方案A储备）','海外运营中心','常规',0.6,4,3,2,'方案A(东南亚)2027年追加前置：TH/MY站点合规与达人建联'),
 ('MC-03','TikTok达人矩阵扩建','品牌营销中心','常规',0.9,4,4,3,'头部达人复投+腰部达人矩阵，支撑TikTok渠道增速'),
 ('PC-04','童装/孕产新品类供应商开发（方案C储备）','商品中心','常规',1.0,3,3,2,'方案C暂缓中：供应商准入与打样储备，2027年再评估'),
 ('SC-01','智能补货系统升级','供应链中心','常规',0.8,3,4,3,'库龄>90天占比控制，双11备货精准化'),
 ('SC-02','FBA欧洲仓库存前置备货','供应链中心','常规',0.6,4,3,4,'欧洲站放量前置：Q1完成Q2-Q3备货入仓'),
 ('FA-01','财务共享中心与费控系统升级','财务法务部','常规',0.4,3,3,2,'报销/预算/合并报表线上化'),
 ('MC-04','品牌视觉与内容素材库','品牌营销中心','常规',0.4,3,3,2,'统一视觉规范+Ugc素材库，降低内容生产边际成本'),
 ('OC-04','MercadoLibre墨西哥站优化','海外运营中心','常规',0.5,3,3,3,'西语listing本地化+物流时效优化'),
]

def score(it):
    """综合得分=0.4×对齐+0.4×回报+0.2×紧迫度"""
    return round(0.4*it[5]+0.4*it[6]+0.2*it[7],2)

def sort_key(it):
    return (-score(it), -it[6], -it[7], it[4], it[0])

# ============ 分配计算（BR-01~07唯一实现） ============
mandatory = [it for it in ITEMS if it[3]=='必保']
optional = sorted([it for it in ITEMS if it[3]!='必保'], key=sort_key)
mand_total = sum(it[4] for it in mandatory)
pool_opt = POOL - mand_total
alloc = {}   # 编号 -> 分配额
# 必保全额
for it in mandatory: alloc[it[0]] = it[4]
# 可选顺序分配
remain = pool_opt
order=[]
for it in optional:
    req = it[4]
    take = min(req, remain)
    alloc[it[0]] = round(take,4)
    order.append((it[0],req,take,score(it)))
    remain = round(remain-take,4)
    if remain<=1e-9: break
# 未分配到的可选项=0
allocated_opt_ids={x[0] for x in order}
for it in optional:
    if it[0] not in allocated_opt_ids: alloc[it[0]]=0.0
# 部门汇总
dept_alloc={}
for it in ITEMS:
    dept_alloc[it[2]]=dept_alloc.get(it[2],0)+alloc[it[0]]
dept_total=sum(dept_alloc.values())
reserve = round(POOL-dept_total,4)
print('POOL',POOL,'mand',mand_total,'opt_pool',pool_opt,'allocated',dept_total,'reserve',reserve)
for it in optional: print(it[0],it[1][:14],'score',score(it),'req',it[4],'alloc',alloc[it[0]])
print('dept:',{k:round(v,3) for k,v in dept_alloc.items()})
print('order:',[x[0] for x in order])

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes: ws.cell(r,1,n).font = NOTE_FONT; r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border = THIN; c.alignment = WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
        r += 1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width = w

# ============ 附件01 预算盘子与口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预算盘子'
style_sheet(ws,['项目','数值(USD M)','说明'],
 [['2026战略专项预算总盘子',POOL,'董事会2025-10战略会批准，不含各部门基线运营预算'],
  ['其中：必保项保障额度','先扣', '合规/安全/系统维保等刚性支出，全额保障(见附件02类别=必保)'],
  ['可选项分配池',round(pool_opt,2),'总盘子−必保项合计'],
  ['预算周期','2026-01-01~2026-12-31','与公司财年一致'],
  ['计价单位','USD M（百万美元）','与财务月报口径一致'],
  ['审批链','≤单项0.5M部门总监；0.5-1.5M战略委员会；>1.5M董事会','见附件04 BR-07'],
  ['基准日','2025-11-01','战略规划阶段预算配置']],
 [34,14,80],'棉朵BloomBaby · 2026战略专项预算盘子与口径（战略部2025-11-01版）',
 notes=['说明：本盘子为战略专项预算，与各部门年度基线预算（见附件05）分开管理；分配结果须经审批链确认后方可进入采购/立项流程。'])
wb.save(ATT/'附件01_战略专项预算盘子与口径.xlsx')

# ============ 附件02 预算需求申报清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '需求申报'
hdr=['申报编号','项目名称','责任部门','类别','申请金额(USD M)','战略对齐(1-5)','预期回报等级(1-5)','紧迫度(1-5)','申报说明']
style_sheet(ws,hdr,[list(it) for it in ITEMS],[10,36,12,10,15,14,18,12,52],
 '棉朵BloomBaby · 2026战略专项预算需求申报清单（14项可选+3项必保）',
 notes=['口径：①战略对齐=与2026战略方向（欧洲加码B/私域D/消耗品份额/东南亚储备A/品类退出）的匹配度，5=直接支撑已批准战略；②预期回报等级=战略部按方案NPV/ROI评定的1-5级；③紧迫度=5=不做则战略落地受阻/合规风险，1=可延后；④类别=必保（刚性支出全额保障）或可选。'])
ws2 = wb.create_sheet('申报汇总')
style_sheet(ws2,['类别','项目数','申请金额合计(USD M)'],
 [['必保',len(mandatory),round(mand_total,2)],['可选',len(optional),round(sum(it[4] for it in optional),2)],['合计',len(ITEMS),round(sum(it[4] for it in ITEMS),2)]],
 [10,10,22],'申报汇总',['可选项申请合计10.10M > 可选分配池9.00M，存在1.10M缺口，须按BR-03~04排序取舍'])
wb.save(ATT/'附件02_预算需求申报清单.xlsx')

# ============ 附件03 评分参数与等级定义 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分参数'
style_sheet(ws,['维度','等级','锚定定义'],
 [['战略对齐(权重40%)','5','直接支撑已批准2026战略方案（B欧洲加码/D私域/消耗品份额爬坡/A东南亚储备/配件退出）'],
  ['战略对齐(权重40%)','4','支撑战略方向但非直接依赖项（如配套建设/储备）'],
  ['战略对齐(权重40%)','3','常规经营优化，与战略方向间接相关'],
  ['战略对齐(权重40%)','2','低相关度，主要为部门自提需求'],
  ['战略对齐(权重40%)','1','与战略方向无关'],
  ['预期回报等级(权重40%)','5','预期NPV/ROI处于方案测算前25%（参考任务测算：D类资本效率最高）'],
  ['预期回报等级(权重40%)','4','预期回报处于中上水平'],
  ['预期回报等级(权重40%)','3','预期回报处于中等水平'],
  ['预期回报等级(权重40%)','2','预期回报偏低'],
  ['预期回报等级(权重40%)','1','预期回报为负或无法量化'],
  ['紧迫度(权重20%)','5','不做则战略落地受阻或存在合规/安全刚性风险'],
  ['紧迫度(权重20%)','4','2026H1必须启动，否则错过大促或依赖窗口'],
  ['紧迫度(权重20%)','3','2026年内完成即可，不紧急'],
  ['紧迫度(权重20%)','2','可延至2027年'],
  ['紧迫度(权重20%)','1','无时效要求']],
 [30,10,100],'棉朵BloomBaby · 预算评分参数与等级定义（战略部2025-11-01版）',
 notes=['说明：综合得分=0.4×战略对齐+0.4×预期回报等级+0.2×紧迫度，保留2位小数；等级值由申报时战略部预评，分配时不再重算。'])
wb.save(ATT/'附件03_评分参数与等级定义.xlsx')

# ============ 附件04 预算分配规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分配规则'
hdr=['规则编号','规则名称','规则内容','适用范围']
rules=[
 ('BR-01','总盘子','2026战略专项预算总盘子=10.5M USD（附件01）；先全额保障必保项，余额为可选项分配池','全部项目'),
 ('BR-02','必保项保障','类别=必保的项目不参与评分排序，全额按申请金额从总盘子优先扣减；必保项合计=1.5M，可选分配池=9.0M','必保项'),
 ('BR-03','可选项评分','可选项综合得分=0.4×战略对齐+0.4×预期回报等级+0.2×紧迫度；排序键=得分降序→回报等级降序→紧迫度降序→申请金额升序→申报编号升序','可选项'),
 ('BR-04','顺序分配','按BR-03排序依次满足申请金额，直至可选分配池耗尽；池内最后一个可入选项目按剩余金额部分满足（记"部分满足"），其后项目分配0','可选项'),
 ('BR-05','部门约束','单一部门分配合计占总盘子比例≤40%（4.2M）；若排序分配导致超限，超出部分顺延至下一排序项目重算','全部项目'),
 ('BR-06','机动金','分配完成后剩余≥1.0M划为机动金（2026H2战略响应储备）；<1.0M并入排序最后一个已满足项目','全部项目'),
 ('BR-07','审批与交付','输出《2026战略资源预算分配表》xlsx：含预算口径、需求清单与评分、分配结果明细、部门汇总与校验、结论五部分；单项>1.5M须报董事会、0.5-1.5M报战略委员会、≤0.5M部门总监审批','最终交付物'),
]
for r in rules: ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment=WRAP
for w,col in zip([10,16,120],'ABC'): ws.column_dimensions[col].width=w
wb.save(ATT/'附件04_预算分配规则BR-01~07.xlsx')

# ============ 附件05 部门预算基线与编制 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '部门基线'
style_sheet(ws,['部门','2026基线预算(USD M)','全职编制(人)','部门职责','战略专项关联'],
 [['商品中心',6.8,22,'商品企划/采购/供应商管理','SKU扩充与退出执行'],
  ['供应链中心',7.5,30,'仓储/物流/库存计划','欧洲仓扩建/智能补货/备货'],
  ['品牌营销中心',5.2,18,'品牌/内容/达人/独立站','私域会员/达人矩阵/素材库'],
  ['海外运营中心',8.9,26,'Amazon/TikTok/MercadoLibre/Shopify运营','欧洲加码/东南亚储备/MX优化'],
  ['财务法务部',3.1,12,'财务/法务/合规/IT','合规认证/系统维保/费控'],
  ['合计',31.5,108,'','']],
 [18,20,14,50,40],'棉朵BloomBaby · 部门2026基线预算与编制（不含战略专项盘子）',
 notes=['说明：基线预算为各部门年度运营预算，与战略专项盘子（附件01，10.5M）分开；战略专项分配不改变基线预算。'])
wb.save(ATT/'附件05_部门预算基线与编制.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title='预算口径'
w.append(['棉朵BloomBaby · 2026战略资源预算分配表（基准日2025-11-01）'])
w.append([])
for r in [['项目','内容'],
 ['总盘子','10.5M USD（战略专项，不含部门基线预算）'],
 ['分配方法','BR-02必保全额→BR-03评分排序→BR-04顺序分配→BR-05部门约束→BR-06机动金'],
 ['评分公式','综合得分=0.4×战略对齐+0.4×预期回报+0.2×紧迫度；排序键=得分→回报→紧迫度→金额→编号'],
 ['数据来源','附件01盘子、附件02需求清单、附件03评分参数、附件04分配规则、附件05部门基线']]:
    w.append(r)
for row in w.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
for wc,col in zip([22,110],'AB'): w.column_dimensions[col].width=wc

w = wbk.create_sheet('需求清单与评分')
hdr=['申报编号','项目名称','部门','类别','申请金额','战略对齐','回报等级','紧迫度','综合得分','排序']
data=[]
# mandatory不参与排序，标记"—"；名次按BR-03全量排序（含未获分配项）
rank_of={it[0]:i+1 for i,it in enumerate(optional)}
for it in ITEMS:
    sc = '—' if it[3]=='必保' else score(it)
    rk = '—' if it[3]=='必保' else rank_of[it[0]]
    data.append([it[0],it[1],it[2],it[3],it[4],it[5],it[6],it[7],sc,rk])
style_sheet(w,hdr,data,[10,36,12,10,12,12,10,10,10,8],
 '需求清单与评分（必保项不参与排序）',
 notes=['说明：综合得分=0.4×对齐+0.4×回报+0.2×紧迫度；排序按BR-03键：得分降序→回报降序→紧迫度降序→金额升序→编号升序。'])

w = wbk.create_sheet('分配结果明细')
hdr=['排序','申报编号','项目名称','部门','类别','申请金额','分配金额','满足率%','状态','备注']
name_map={it[0]:it for it in ITEMS}
data=[]
for i,(code,req,take,sc) in enumerate(order,1):
    it=name_map[code]
    pct=round(take/req*100,1)
    status='全额满足' if take>=req-1e-9 else ('部分满足' if take>0 else '未满足')
    data.append([i,code,it[1],it[2],it[3],req,take,pct,status,'池内最后项目' if status=='部分满足' else ''])
# 未分配到排序内的可选项（池耗尽后）
order_codes=[x[0] for x in order]
for it in optional:
    if alloc[it[0]]==0.0 and it[0] not in order_codes:
        data.append(['—',it[0],it[1],it[2],it[3],it[4],0.0,0.0,'未满足','排序在后，池已耗尽'])
# 必保项置顶
mand_rows=[['—',it[0],it[1],it[2],it[3],it[4],alloc[it[0]],100.0,'全额满足(必保)','BR-02优先保障'] for it in mandatory]
data = mand_rows + data
opt_req_total = sum(it[4] for it in ITEMS if it[3]=='可选')
data.append(['合计','','','',round(opt_req_total+mand_total,2),'','',round(dept_total,2),'',''])
style_sheet(w,hdr,data,[8,10,36,12,12,12,12,10,14,20],
 '分配结果明细（必保项置顶+可选项按排序）',
 notes=['口径：分配金额=BR-04顺序满足结果；满足率=分配÷申请；部分满足=池内最后项目按剩余金额满足；未满足=排序在后池已耗尽。'])

w = wbk.create_sheet('部门汇总与校验')
hdr=['部门','必保分配','可选分配','分配合计','占总盘子%','≤40%校验','基线预算(参考)']
base={'商品中心':6.8,'供应链中心':7.5,'品牌营销中心':5.2,'海外运营中心':8.9,'财务法务部':3.1}
base_map={'PC':'商品中心','SC':'供应链中心','MC':'品牌营销中心','OC':'海外运营中心','FA':'财务法务部'}
data=[]
for dname in ['商品中心','供应链中心','品牌营销中心','海外运营中心','财务法务部']:
    m=sum(alloc[it[0]] for it in ITEMS if it[2]==dname and it[3]=='必保')
    o=sum(alloc[it[0]] for it in ITEMS if it[2]==dname and it[3]!='必保')
    tot=round(m+o,4)
    pct=round(tot/POOL*100,1)
    data.append([dname,round(m,2),round(o,2),tot,pct,'通过' if tot<=POOL*DEPT_CAP+1e-9 else '超限',base[dname]])
data.append(['合计',round(mand_total,2),round(dept_total-mand_total,2),round(dept_total,2),100.0,'—','31.5'])
data.append([])
data.append(['机动金',reserve,'','剩余<1.0M并入排序最后已满足项目（MC-04）','—','—','—'])
style_sheet(w,hdr,data,[16,12,12,12,12,12,16],
 '部门分配汇总与约束校验',
 notes=['口径：占比=部门分配合计÷总盘子10.5M；BR-05上限40%=4.2M；本次分配后剩余0，无独立机动金。'])

w = wbk.create_sheet('结论与建议')
w.append(['项目','结论','依据'])
w.append(['分配结果','总盘子10.5M全额分配：必保1.5M+可选9.0M；14项可选中12项全额、1项部分(MC-04分0.3/0.4)、1项未满足(PC-04)',
          'BR-02~04顺序分配；可选申请合计10.10M缺口1.10M'])
w.append(['战略一致性','战略重点6项全部入选且合计5.8M占可选池64.4%；B方案依赖项(OC-01+OC-02)全额2.4M；D方案依赖项(MC-01+MC-02)全额1.3M',
          '与2026战略B+D入选方案及消耗品份额爬坡结论一致'])
w.append(['部门分布','海外运营中心3.5M(33.3%)>品牌营销2.5M(23.8%)>供应链1.8M>财务法务1.5M>商品中心1.2M；均≤40%上限',
          'BR-05校验全部通过，未触发顺延重算'])
w.append(['风险提示','PC-04童装/孕产供应商开发未获预算，与方案C暂缓决策一致；MC-04素材库仅获0.3M，建议H2机动响应时复核',
          '方案C悲观情景NPV为负的既定结论'])
for row in w.iter_rows(min_row=2):
    for c in row: c.border=THIN; c.alignment=WRAP
for wc,col in zip([18,90,60],'ABC'): w.column_dimensions[col].width=wc

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment=WRAP
wbk.save(DEL/'2026战略资源预算分配表.xlsx')

# ============ derived.json ============
out={
 'pool':POOL,'mand_total':round(mand_total,4),'pool_opt':round(pool_opt,4),
 'reserve':reserve,'dept_total':round(dept_total,4),
 'alloc':alloc,'order':order,'score':{it[0]:score(it) for it in ITEMS if it[3]!='必保'},
 'dept_alloc':{k:round(v,4) for k,v in dept_alloc.items()},
 'partial':[x[0] for x in order if 0<x[2]<x[1]],
 'unfunded':[it[0] for it in optional if alloc[it[0]]==0.0 and it[0] not in [x[0] for x in order]],
 'opt_total_req':round(sum(it[4] for it in optional),4),
}
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('DONE reserve=',reserve,'partial=',out['partial'],'unfunded=',out['unfunded'])
