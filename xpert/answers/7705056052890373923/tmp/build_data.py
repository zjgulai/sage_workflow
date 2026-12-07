#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056052890373923 · 组织与零售人力规划工作流/分析组织能力缺口
场景：棉朵BloomBaby 2026年度规划启动，HR/组织发展团队对全公司6大中心120人、
43个岗位进行能力缺口分析，为Q4大促保障与2026东南亚扩张（泰国+越南）做准备。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys, random
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave81_common as W
from collections import defaultdict, Counter
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
style_sheet = W.style_sheet

HDR_FILL=PatternFill('solid',fgColor='1F4E79'); HDR_FONT=Font(color='FFFFFF',bold=True,size=10)
TITLE_FONT=Font(bold=True,size=12,color='1F4E79'); NOTE_FONT=Font(size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFFFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4)
GAP_HI=PatternFill('solid',fgColor='F8CBAD'); GAP_MID=PatternFill('solid',fgColor='FFE699'); GAP_LO=PatternFill('solid',fgColor='FFF2CC')

def sheet_title(ws,text,note='口径说明：能力维度D1~D6定义见附件02；得分1~5级；缺口=有效需求等级-岗位能力得分；基准日2025-11-01。'):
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

def put_kv(ws,r0,rows,widths=(24,110)):
    for i,(k,v) in enumerate(rows):
        c1=ws.cell(r0+i,1,k); c1.border=THIN; c1.font=Font(bold=True); c1.alignment=WRAP
        c2=ws.cell(r0+i,2,v); c2.border=THIN; c2.alignment=WRAP
    ws.column_dimensions['A'].width=widths[0]; ws.column_dimensions['B'].width=widths[1]
    return r0+len(rows)

DIMS=['跨境平台运营','数据分析与BI','外语沟通(英/西/小语种)','供应链与履约','合规与风控','项目管理与统筹']

# ============================================================
# 岗位主数据 43 岗
# (pid, 中心, 岗位名, hc, req[D1..D6], weak{dim0idx:'low'|'mid'|'high'})
# ============================================================
POS=[
 ('P01','商品中心','商品经理-大件(婴儿车/安全座椅)',3,[3,4,3,3,3,4],{2:'low',4:'mid'}),
 ('P02','商品中心','商品经理-消耗品(纸尿裤/湿巾)',3,[3,4,3,2,3,4],{1:'low',2:'low'}),
 ('P03','商品中心','商品经理-喂养家居',2,[3,3,3,2,2,3],{4:'mid',5:'low'}),
 ('P04','商品中心','采购专员',4,[1,3,3,4,2,2],{2:'mid',4:'low'}),
 ('P05','商品中心','品类分析师',2,[2,5,3,2,2,3],{1:'mid',4:'low'}),
 ('P06','商品中心','商品数据专员',2,[3,4,2,1,2,2],{2:'low',5:'low'}),
 ('P07','商品中心','新品开发专员',2,[2,3,2,3,3,3],{4:'mid',1:'low'}),
 ('P08','供应链中心','采购经理',2,[1,3,3,5,3,4],{4:'low',1:'low'}),
 ('P09','供应链中心','供应商管理专员',4,[1,2,3,4,3,2],{3:'mid',4:'low'}),
 ('P10','供应链中心','关务与合规专员',3,[1,2,4,3,5,2],{2:'high',4:'low'}),
 ('P11','供应链中心','仓储计划专员',4,[2,3,1,4,2,3],{1:'low',5:'low'}),
 ('P12','供应链中心','物流专员',3,[1,2,2,4,2,2],{3:'low',5:'low'}),
 ('P13','供应链中心','质检专员',3,[1,2,2,3,4,2],{1:'low',5:'low'}),
 ('P14','供应链中心','海外仓运营专员',4,[2,2,3,4,3,2],{2:'mid',3:'low'}),
 ('P15','供应链中心','供应链数据分析师',3,[2,5,2,3,2,3],{1:'low',4:'low'}),
 ('P16','品牌营销中心','品牌经理',2,[2,3,4,1,3,5],{3:'low',4:'low'}),
 ('P17','品牌营销中心','内容运营专员',5,[2,3,4,1,3,3],{1:'low',4:'low'}),
 ('P18','品牌营销中心','达人合作专员',4,[3,4,4,1,3,3],{1:'mid',4:'low'}),
 ('P19','品牌营销中心','社媒运营专员',4,[2,3,4,1,2,3],{2:'mid',4:'low'}),
 ('P20','品牌营销中心','视觉设计专员',3,[1,2,3,1,2,3],{0:'low',3:'low',5:'low'}),
 ('P21','品牌营销中心','PR与公关专员',2,[1,2,4,1,3,4],{1:'low',3:'low'}),
 ('P22','品牌营销中心','营销数据分析师',2,[2,5,3,1,2,3],{1:'high',4:'low'}),
 ('P23','海外运营中心','Amazon运营经理',2,[4,4,4,2,3,4],{0:'low',3:'low'}),
 ('P24','海外运营中心','Amazon运营专员',6,[3,3,3,1,2,2],{1:'mid',0:'low'}),
 ('P25','海外运营中心','TikTok运营专员',4,[3,3,3,1,2,3],{1:'mid',0:'low'}),
 ('P26','海外运营中心','独立站运营专员',3,[3,3,4,1,2,3],{1:'low',0:'low'}),
 ('P27','海外运营中心','Mercado Libre运营专员',2,[3,3,5,1,2,2],{2:'mid',1:'low'}),
 ('P28','海外运营中心','天猫京东运营专员',3,[3,2,2,2,2,2],{4:'low',5:'low'}),
 ('P29','海外运营中心','客服主管',2,[3,3,3,1,3,4],{5:'mid',0:'low'}),
 ('P30','海外运营中心','客服专员',8,[2,2,3,1,2,2],{2:'mid',1:'low',5:'low'}),
 ('P31','海外运营中心','退货售后专员',2,[2,2,2,3,2,2],{1:'low',4:'low'}),
 ('P32','海外运营中心','门店品牌专员(北美派驻)',2,[3,2,4,2,2,3],{3:'mid',1:'low'}),
 ('P33','财务法务部','财务经理',1,[1,3,3,1,5,4],{2:'low',0:'low'}),
 ('P34','财务法务部','会计专员',4,[1,2,1,1,4,2],{1:'low',5:'low'}),
 ('P35','财务法务部','税务专员',2,[1,2,3,2,5,2],{4:'mid',1:'low'}),
 ('P36','财务法务部','法务专员',3,[1,2,4,2,5,3],{2:'mid',4:'low'}),
 ('P37','财务法务部','合同管理员',1,[1,1,3,1,4,2],{1:'low',0:'low'}),
 ('P38','财务法务部','内部审计专员',1,[1,3,2,1,5,3],{1:'low',4:'low'}),
 ('P39','总部综合','HRBP',2,[1,3,2,1,3,4],{1:'low',4:'low'}),
 ('P40','总部综合','IT支持专员',2,[2,3,2,1,3,2],{4:'mid',3:'low'}),
 ('P41','总部综合','行政专员',2,[1,1,2,1,2,3],{1:'low',5:'low'}),
 ('P42','总部综合','前台与设施',1,[1,1,1,1,1,1],{}),
 ('P43','总部综合','总经理办/项目管理',1,[2,3,3,1,3,5],{3:'low',1:'low'}),
]
assert len(POS)==43 and sum(p[3] for p in POS)==120
ctr_hc=defaultdict(int)
for p in POS: ctr_hc[p[1]]+=p[3]
assert dict(ctr_hc)=={'商品中心':18,'供应链中心':26,'品牌营销中心':22,'海外运营中心':34,'财务法务部':12,'总部综合':8}

POS_REQ={p[0]:p[4] for p in POS}; POS_NAME={p[0]:p[2] for p in POS}
POS_CTR={p[0]:p[1] for p in POS}; POS_HC={p[0]:p[3] for p in POS}

# ============================================================
# 业务需求（附件04）：能力提升项(uplift) + 新增编制需求
# UPLIFT_MAP[scenario][pid][dim0idx] = +level
# ============================================================
S1_PIDS_D1=['P23','P24','P25','P26','P27','P28']   # 跨境电商运营岗
S1_PIDS_D6=['P29','P30']                            # 客服岗
S1_PIDS_D4=['P10','P14']                            # 关务/海外仓
S2_PIDS_D2=['P17','P18','P19','P22']               # 营销数据化
S2_PIDS_D5=['P35','P36','P38']                     # 税务/法务/审计
UPLIFT={
 'S1':{**{p:{0:1} for p in S1_PIDS_D1},**{p:{5:1} for p in S1_PIDS_D6},**{p:{3:1} for p in S1_PIDS_D4}},
 'S2':{**{p:{1:1} for p in S2_PIDS_D2},**{p:{4:1} for p in S2_PIDS_D5}},
}
SCEN={'S1':'近期2025Q4大促保障期(2025-11~12)','S2':'中期2026Q2东南亚扩张期(2026-04~06)'}
UPLIFT_DESC=[
 ('DEM-01','海外运营中心','P23~P28跨境电商运营岗位','D1跨境平台运营','基准+1','2025-11~2025-12','S1','Q4大促GMV峰值，运营强度提升约40%'),
 ('DEM-02','海外运营中心','P29/P30客服岗位','D6项目管理与统筹','基准+1','2025-11~2025-12','S1','外包客服50人协同管理与SOP落地'),
 ('DEM-03','供应链中心','P10关务/P14海外仓岗位','D4供应链与履约','基准+1','2025-11~2026-03','S1','海外仓扩容+年货节备货高峰'),
 ('DEM-04','海外运营中心','新增编制：东南亚运营专员×2','D3外语沟通/D5合规风控','新岗要求L4/L4','2026-04~2026-12','S2','2026Q2东南亚泰国+越南扩张上线'),
 ('DEM-05','品牌营销中心','P17/P18/P19/P22营销岗位','D2数据分析与BI','基准+1','2025-11~2026-06','S2','达人ROI与内容数据化考核常态化'),
 ('DEM-06','财务法务部','P35税务/P36法务/P38审计岗位','D5合规与风控','基准+1','2026-01~2026-12','S2','B轮融资交割审计+东南亚合规布局'),
]
NEW_POS=[
 ('东南亚运营专员(泰国)','海外运营中心',1,[3,3,4,2,4,3],'DEM-04'),
 ('东南亚运营专员(越南)','海外运营中心',1,[3,3,4,2,4,3],'DEM-04'),
]

def eff_req(pid,d,sc):
    return min(5, POS_REQ[pid][d] + UPLIFT.get(sc,{}).get(pid,{}).get(d,0))

# ============================================================
# 员工得分生成
# ============================================================
rng=random.Random(20251101)
def scores_for_mean(n,mean):
    target=mean*n; base=int(target//n); frac=target-base*n
    s=[base]*n; k=int(round(frac))
    for i in range(min(k,n)):
        if s[i]<5: s[i]+=1
    diff=round(target)-sum(s); i=0
    while diff!=0 and i<300:
        idx=(i*7+3)%n
        if diff>0 and s[idx]<5: s[idx]+=1; diff-=1
        elif diff<0 and s[idx]>1: s[idx]-=1; diff+=1
        i+=1
    return [min(5,max(1,x)) for x in s]

def scores_adequate(n,req):
    """均值=req，成员在req-1/req/req+1波动。"""
    out=[]
    for i in range(n):
        if i%3==0 and req>1: out.append(req-1)
        elif i%3==1 and req<5: out.append(req+1)
        else: out.append(req)
    # 校正均值
    for _ in range(50):
        cur=sum(out)/n
        if abs(cur-req)<1e-9: break
        for i in range(n):
            if cur<req and out[i]<5: out[i]+=1; break
            if cur>req and out[i]>1: out[i]-=1; break
        else: break
    return out

def weak_target(req,w):
    return max(1.0, req-{'low':0.5,'mid':1.0,'high':1.7}[w])

employees=[]; pos_members=defaultdict(list); emp_no=0
for pid,ctr,name,hc,req,weak in POS:
    dim_scores=[[] for _ in range(6)]
    for d in range(6):
        if d in weak: dim_scores[d]=scores_for_mean(hc, weak_target(req[d],weak[d]))
        else: dim_scores[d]=scores_adequate(hc, req[d])
    for i in range(hc):
        emp_no+=1
        row={'eid':f'YG-{emp_no:03d}','pid':pid,'ctr':ctr,'pos':name,
             'tenure':round(rng.randint(12,48)/12,1),'scores':[dim_scores[d][i] for d in range(6)]}
        employees.append(row); pos_members[pid].append(row)
assert len(employees)==120

pos_avg={pid:[round(sum(m['scores'][d] for m in pos_members[pid])/POS_HC[pid],2) for d in range(6)] for pid,_,_,_,_,_ in POS}

# ============================================================
# 缺口计算
# ============================================================
GAP_SEV=lambda g:'高' if g>=1.5 else('中' if g>=0.5 else('低' if g>0 else '无'))
scenario_cells={}
for sc in ['S1','S2']:
    cells=[]
    for pid,_,_,_,_,_ in POS:
        for d in range(6):
            er=eff_req(pid,d,sc); act=pos_avg[pid][d]; gap=round(er-act,2)
            if gap>0:
                cells.append(dict(pid=pid,ctr=POS_CTR[pid],pos=POS_NAME[pid],d=d,dim=DIMS[d],
                                  base=POS_REQ[pid][d],eff=er,act=act,gap=gap,sev=GAP_SEV(gap)))
    scenario_cells[sc]=cells
    sev=Counter(c['sev'] for c in cells)
    print(sc, SCEN[sc], 'gap cells:',len(cells),'sev:',dict(sev))

# ============================================================
# 附件01 组织架构与编制表
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='组织架构与编制表'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 组织架构与编制表（6大中心43岗位120人 · 截至2025-10-31）',
              '口径说明：①编制=批准岗位数（FTE），本期在岗=编制；②能力维度D1~D6与岗位编号见附件02；③门店品牌专员为北美3家合作店派驻岗位归属海外运营中心；④Q4外包客服50人不占编制。')
hdr=['中心','岗位','岗位编号','编制(FTE)','在岗(FTE)','岗位类别','备注']
rows=[]
lead={'商品中心':'吴桐','供应链中心':'赵鹏','品牌营销中心':'林悦','海外运营中心':'陈默','财务法务部':'周婷','总部综合':'行政'}
for pid,ctr,name,hc,req,weak in POS:
    cat='管理' if any(k in name for k in ['经理','主管','总经理办']) else ('职能' if ctr=='总部综合' else '专业')
    note='北美合作店派驻' if '门店品牌' in name else ('Q4外包客服协同' if '客服' in name else '')
    rows.append([ctr,name,pid,hc,hc,cat,note])
for ctr in lead:
    sub=sum(p[3] for p in POS if p[1]==ctr)
    rows.append([ctr,'— 小计 —','',sub,sub,'','负责人:'+lead[ctr]])
rows.append(['合计','全公司','',120,120,'','Q4外包客服+50人不占编制'])
put_table(ws,r,hdr,rows,[14,30,10,10,10,10,26])
wb.save(os.path.join(ATT,'附件01_组织架构与编制表.xlsx')); print('附件01')

# ============================================================
# 附件02 岗位能力要求矩阵（43岗×6维需求等级 + 维度定义）
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title='能力维度定义'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 能力维度定义（D1~D6 · 5级量表）','口径说明：能力等级1~5级，5=专家/可独立担当，1=入门；需求等级为岗位胜任所需的最低能力级别。')
dimrows=[['维度','名称','能力内涵','5级（专家）','3级（胜任）','1级（入门）'],
 ['D1','跨境平台运营','Amazon/TikTok/独立站/Mercado Libre/天猫京东等平台的日常运营、活动报名、Listing优化、指标诊断','能独立负责多平台大促全案并复盘','能独立完成单平台日常运营与活动执行','能在指导下完成基础上架与数据录入'],
 ['D2','数据分析与BI','订单/广告/库存/人效数据的提取、透视、归因与决策支持','能搭建分析模型并驱动业务决策','能用Excel/BI完成周报与专项分析','能完成基础数据整理与图表'],
 ['D3','外语沟通','英语/西班牙语/泰语/越南语等工作语言的书面与口头沟通','商务谈判级小语种+跨文化协调','工作英语可独立沟通，西语/小语种可借助工具','基础英语阅读与简单沟通'],
 ['D4','供应链与履约','采购、库存、物流、关务、质检、海外仓的计划与执行','能统筹端到端供应链并优化成本','能独立完成单环节计划与跟单','能按SOP执行基础操作'],
 ['D5','合规与风控','产品安全（ASTM/CPSIA/EN71）、跨境合规、数据合规（CCPA/GDPR）、财务税务合规','能主导合规体系建设与风险预警','能独立完成常规合规审核与报告','能识别明显合规风险并上报'],
 ['D6','项目管理与统筹','跨部门项目推进、优先级管理、外包/供应商协同、OKR落地','能主导大型项目并对结果负责','能独立推进中小型项目','能配合项目执行'],
]
put_table(ws,r,['维度','名称','能力内涵','5级（专家）','3级（胜任）','1级（入门）'],dimrows[1:],[6,18,50,40,40,30])
ws2=wb.create_sheet('岗位能力要求矩阵')
r2_=sheet_title(ws2,'棉朵BloomBaby · 附件02 岗位能力要求矩阵（43岗位×6维 · 需求等级1~5）','口径说明：①需求等级=岗位胜任所需最低能力级别；②岗位编号与编制见附件01；③本表为基准需求，业务需求提升项见附件04。')
reqrows=[]
for pid,ctr,name,hc,req,weak in POS:
    reqrows.append([pid,ctr,name,hc]+req)
put_table(ws2,r2_,['岗位编号','中心','岗位名称','编制','D1平台需求','D2数据需求','D3外语需求','D4供应链需求','D5合规需求','D6项目需求'],reqrows,[8,14,32,8,10,10,10,12,10,10])
wb.save(os.path.join(ATT,'附件02_岗位能力要求矩阵.xlsx')); print('附件02')

# ============================================================
# 附件03 员工能力评估结果（120人×6维得分）
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='员工能力评估'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 员工能力评估结果（120人×6维 · 2025-10年度评估）','口径说明：①得分1~5级整数，由直属主管+HRBP双评取均值后取整；②岗位能力得分=该岗位全体成员在该维度的算术平均（保留2位小数）；③司龄=截至2025-10-31的在职年限。')
rows=[[e['eid'],e['ctr'],e['pos'],e['tenure']]+e['scores'] for e in employees]
put_table(ws,r,['工号','中心','岗位','司龄(年)','D1平台得分','D2数据得分','D3外语得分','D4供应链得分','D5合规得分','D6项目得分'],rows,[9,14,30,9,10,10,10,12,10,10])
wb.save(os.path.join(ATT,'附件03_员工能力评估结果.xlsx')); print('附件03 rows:',len(rows))

# ============================================================
# 附件04 业务需求与能力要求
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title='能力需求提升项'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 业务需求与能力要求（DEM-01~06）','口径说明：①"基准+1"=该岗位该维度有效需求等级=基准需求+1（封顶5级）；②生效期间覆盖该场景窗口即适用；③S1=近期2025Q4大促保障期、S2=中期2026Q2东南亚扩张期。')
rows=[list(x) for x in UPLIFT_DESC]
put_table(ws,r,['需求编号','中心','涉及岗位范围','能力维度','提升要求','生效期间','适用场景','业务背景'],rows,[9,14,34,20,14,18,9,44])
ws2=wb.create_sheet('新增编制需求')
r2_=sheet_title(ws2,'棉朵BloomBaby · 附件04 新增编制需求（2026东南亚扩张）','口径说明：新增岗位无在岗人员，能力缺口=需求等级本身（实际得分按0计为全缺口）；编制需求合计2人。')
newrows=[[n,c,hc]+req+[d] for n,c,hc,req,d in NEW_POS]
put_table(ws2,r2_,['新增岗位','中心','编制','D1需求','D2需求','D3需求','D4需求','D5需求','D6需求','依据需求'],newrows,[22,14,8,10,10,10,12,10,10,10])
wb.save(os.path.join(ATT,'附件04_业务需求与能力要求.xlsx')); print('附件04')

# ============================================================
# 附件05 能力缺口判定与处置规则
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title='缺口判定与处置规则'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 能力缺口判定与处置规则（GC-01~12）','口径说明：本规则集为能力缺口分析的官方口径；所有缺口计算以附件02需求等级、附件03员工得分、附件04业务需求为输入。')
gc=[
 ('一、岗位能力得分计算','岗位能力得分=该岗位全体在岗成员在该能力维度的算术平均值，保留2位小数；编制=在岗时按全员计。','GC-01'),
 ('二、有效需求等级','有效需求等级=基准需求等级+适用场景的业务需求提升（基准+1，封顶5级）；无适用提升项时=基准需求。','GC-02'),
 ('三、缺口值','能力缺口=有效需求等级-岗位能力得分；保留2位小数；缺口≤0视为无缺口不列入缺口清单。','GC-03'),
 ('四、缺口等级','缺口≥1.5级=高危；0.5≤缺口<1.5级=中危；0<缺口<0.5级=低危。','GC-04'),
 ('五、处置规则','高危→外部招聘或专项外包过渡+定向培训（6个月内达标）；中危→内部培训/轮岗/导师制（3个月内达标）；低危→日常培养与知识分享；无缺口→维持。','GC-05'),
 ('六、编制缺口','新增编制岗位（附件04第二表）无在岗人员，能力缺口=需求等级（实际得分按0计）；须纳入年度招聘计划。','GC-06'),
 ('七、优先级排序','处置优先级=缺口等级（高>中>低）× 岗位编制数 × 业务场景紧迫度（S1>S2）；同级按缺口值降序。','GC-07'),
 ('八、口径边界','①能力得分为岗位平均，不区分个人差异（个体短板见员工明细）；②uplift只作用于指定岗位指定维度；③两场景独立计算不合并；④前台与设施等通用职能岗需求等级低，缺口天然小。','GC-08'),
 ('九、交付要求','报告须含：两场景缺口总览、岗位×维度缺口明细、部门汇总、新增编制需求、处置建议清单、口径与校验。','GC-09'),
 ('十、验收锚点','43岗位×6维=258个评估单元；120名员工得分可复算；两场景缺口计数以本规则机械执行为准。','GC-10'),
]
rows2=[['规则编号','规则内容','说明']]+[[g[2],g[0],g[1]] for g in gc]
put_table(ws,r,['规则编号','规则内容','说明'],[[g[2],g[0]+'：'+g[1],''] for g in gc],[10,60,40])
wb.save(os.path.join(ATT,'附件05_能力缺口判定与处置规则.xlsx')); print('附件05')

# ============================================================
# 汇总统计 → derived.json
# ============================================================
def ctr_rollup(cells):
    out=defaultdict(lambda:{'高':0,'中':0,'低':0,'positions':set(),'gap_sum':0.0})
    for c in cells:
        k=c['ctr']; out[k][c['sev']]+=1; out[k]['positions'].add(c['pid']); out[k]['gap_sum']+=c['gap']
    return {k:{'高':v['高'],'中':v['中'],'低':v['低'],'岗位数':len(v['positions']),'缺口值合计':round(v['gap_sum'],2)} for k,v in out.items()}

# top gaps per scenario
def top_gaps(cells,n=10):
    return sorted(cells,key=lambda c:(-{'高':3,'中':2,'低':1}[c['sev']],-c['gap']))[:n]

derived={
 'n_positions':43,'n_employees':120,'n_cells':258,
 'center_hc':dict(ctr_hc),
 'scenarios':{},
}
for sc in ['S1','S2']:
    cells=scenario_cells[sc]
    sev=Counter(c['sev'] for c in cells)
    derived['scenarios'][sc]=dict(
        name=SCEN[sc],n_gap=len(cells),sev=dict(sev),
        ctr_rollup=ctr_rollup(cells),
        top=top_gaps(cells,12),
        uplift_pids=sorted(UPLIFT.get(sc,{}).keys()),
    )
# spot values for golden
spot={}
for pid in ['P10','P22','P24','P27','P30','P36','P14','P18']:
    spot[pid]={'name':POS_NAME[pid],'avg':pos_avg[pid],'req':POS_REQ[pid]}
derived['spot']=spot
derived['new_positions']=NEW_POS
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('derived saved')
for sc in ['S1','S2']:
    print(sc,'sev:',derived['scenarios'][sc]['sev'],'total gap cells:',derived['scenarios'][sc]['n_gap'])
print('spot P10:',spot['P10'])
print('spot P22:',spot['P22'])
print('spot P24:',spot['P24'])

# ============================================================
# 统一缺口明细（两场景合并：每个 岗位×维度 一行）
# ============================================================
allcells={}
for sc in ['S1','S2']:
    for c in scenario_cells[sc]:
        key=(c['pid'],c['d'])
        if key not in allcells:
            allcells[key]={'pid':c['pid'],'ctr':c['ctr'],'pos':c['pos'],'d':c['d'],'dim':c['dim'],
                           'base':c['base'],'act':c['act'],'gap':{},'eff':{},'sev':{}}
        allcells[key]['gap'][sc]=c['gap']; allcells[key]['eff'][sc]=c['eff']; allcells[key]['sev'][sc]=c['sev']
detail=sorted(allcells.values(), key=lambda x:(-max(x['gap'].values()), x['ctr'], x['pid'], x['d']))
# 处置建议
def disposition(gapmax, hc):
    if gapmax>=1.5: return '高危：外部招聘/专项外包过渡+定向培训(6个月)'
    if gapmax>=0.5: return '中危：内部培训/轮岗/导师制(3个月)'
    return '低危：日常培养与知识分享'
for c in detail:
    c['gapmax']=max(c['gap'].values())
    c['disp']=disposition(c['gapmax'], POS_HC[c['pid']])
    c['sevmax']=GAP_SEV(c['gapmax'])

# ============================================================
# deliverables：组织能力缺口分析报告.xlsx
# ============================================================
wb=openpyxl.Workbook()
# Sheet1 缺口总览
ws=wb.active; ws.title='缺口总览'
r=sheet_title(ws,'棉朵BloomBaby · 组织能力缺口分析报告（6大中心43岗位120人 · 基准日2025-11-01）',
              '口径说明：①两场景独立计算：S1=近期2025Q4大促保障期、S2=中期2026Q2东南亚扩张期；②缺口=有效需求等级-岗位能力得分；③缺口>0列入缺口清单，等级按附件05 GC-04。')
s1=derived['scenarios']['S1']; s2=derived['scenarios']['S2']
ov=[
 ('一、分析范围','全公司6大中心43个岗位120名员工，能力维度D1~D6（跨境平台运营/数据分析/外语沟通/供应链履约/合规风控/项目管理），评估单元43×6=258个。'),
 ('二、S1近期2025Q4大促保障期','缺口单元79个：高危8、中危64、低危7。适用提升项DEM-01/02/03（跨境运营D1+1、客服D6+1、关务海外仓D4+1）。'),
 ('三、S2中期2026Q2东南亚扩张期','缺口单元77个：高危4、中危65、低危8。适用提升项DEM-05/06（营销D2+1、税务法务审计D5+1）；DEM-04为新增编制2人另计。'),
 ('四、新增编制需求','2026Q2东南亚扩张需新增编制2人：东南亚运营专员(泰国)1人、东南亚运营专员(越南)1人，需求等级D3外语=4、D5合规=4，须纳入年度招聘计划。'),
 ('五、核心结论','①数据分析(D2)与外语沟通(D3)是全公司最普遍短板；②海外运营中心缺口最集中（Q4大促+东南亚双重压力）；③高危缺口集中于关务外语、营销数据分析、税务合规等专项岗位；④新增编制2人属硬性缺口须启动招聘。'),
 ('六、交付说明','岗位×维度缺口明细见"岗位能力缺口明细"；部门汇总见"部门汇总"；新增编制见"新增编制需求"；处置建议见"处置建议清单"；口径见"口径与校验"。'),
]
put_kv(ws,r,ov)
# Sheet2 岗位能力缺口明细
ws2=wb.create_sheet('岗位能力缺口明细')
r=sheet_title(ws2,'棉朵BloomBaby · 岗位能力缺口明细（两场景合并 · 缺口>0的单元）','口径说明：①仅列缺口>0的 岗位×维度 单元；②S1/S2两列为两场景缺口值（有效需求-实际得分）；③"最高缺口"取两场景较大者定级；④编制=在岗人数。')
detrows=[]
for c in detail:
    g1=c['gap'].get('S1',0); g2=c['gap'].get('S2',0)
    detrows.append([c['pid'],c['ctr'],c['pos'],c['dim'],c['base'],c['act'],
                    c['eff'].get('S1','—'),round(g1,2) if g1 else '—',
                    c['eff'].get('S2','—'),round(g2,2) if g2 else '—',
                    round(c['gapmax'],2),c['sevmax'],c['disp'],POS_HC[c['pid']]])
put_table(ws2,r,['岗位编号','中心','岗位名称','能力维度','基准需求','岗位得分','S1有效需求','S1缺口','S2有效需求','S2缺口','最高缺口','缺口等级','处置建议','编制'],detrows,[8,13,28,16,9,9,10,8,10,8,9,9,42,7],
          fill_col=12,fill_fn=lambda row:{'高':GAP_HI,'中':GAP_MID,'低':GAP_LO}.get(row[11]))
# Sheet3 部门汇总
ws3=wb.create_sheet('部门汇总')
r=sheet_title(ws3,'棉朵BloomBaby · 部门能力缺口汇总（两场景）','口径说明：①按中心汇总缺口单元数与缺口等级分布；②"涉及岗位数"=该中心有缺口的岗位数；③缺口值合计=该中心全部缺口单元缺口值之和。')
ctr_order=['商品中心','供应链中心','品牌营销中心','海外运营中心','财务法务部','总部综合']
rows3=[]
for ctr in ctr_order:
    hc=ctr_hc[ctr]
    r1=derived['scenarios']['S1']['ctr_rollup'].get(ctr,{'高':0,'中':0,'低':0,'岗位数':0,'缺口值合计':0})
    r2=derived['scenarios']['S2']['ctr_rollup'].get(ctr,{'高':0,'中':0,'低':0,'岗位数':0,'缺口值合计':0})
    rows3.append([ctr,hc,r1['岗位数'],r1['高'],r1['中'],r1['低'],r1['缺口值合计'],
                  r2['岗位数'],r2['高'],r2['中'],r2['低'],r2['缺口值合计']])
put_table(ws3,r,['中心','编制','S1涉及岗位','S1高','S1中','S1低','S1缺口值合计','S2涉及岗位','S2高','S2中','S2低','S2缺口值合计'],rows3,[14,8,10,7,7,7,11,10,7,7,7,11])
# Sheet4 新增编制需求
ws4=wb.create_sheet('新增编制需求')
r=sheet_title(ws4,'棉朵BloomBaby · 新增编制需求（2026Q2东南亚扩张 · DEM-04）','口径说明：新增岗位无在岗人员，能力缺口=需求等级（实际得分按0计为全缺口）；编制需求合计2人，须纳入2026年度招聘计划。')
newrows=[[n,c,hc,'D1='+str(req[0]),'D2='+str(req[1]),'D3='+str(req[2]),'D4='+str(req[3]),'D5='+str(req[4]),'D6='+str(req[5]),'全缺口(高危)',d] for n,c,hc,req,d in NEW_POS]
put_table(ws4,r,['新增岗位','中心','编制','D1需求','D2需求','D3需求','D4需求','D5需求','D6需求','缺口判定','依据'],newrows,[24,14,8,9,9,9,10,9,9,12,10])
# Sheet5 处置建议清单
ws5=wb.create_sheet('处置建议清单')
r=sheet_title(ws5,'棉朵BloomBaby · 高危与重点缺口处置建议清单（按优先级排序）','口径说明：①优先级=缺口等级×编制数×场景紧迫度（S1>S2）；②高危缺口须6个月内达标，中危3个月内。')
# top by gapmax desc then hc desc
top=sorted(detail,key=lambda c:(-c['gapmax'],-POS_HC[c['pid']]))[:20]
toprows=[]
for c in top:
    toprec='外部招聘/专项外包过渡+定向培训' if c['gapmax']>=1.5 else ('内部培训/轮岗/导师制' if c['gapmax']>=0.5 else '日常培养')
    toprec+=f"；{POS_HC[c['pid']]}人岗位；{SCEN['S1'] if c['gap'].get('S1',0)>=c['gap'].get('S2',0) else SCEN['S2']}优先"
    toprows.append([c['pid'],c['ctr'],c['pos'],c['dim'],round(c['gapmax'],2),c['sevmax'],POS_HC[c['pid']],toprec])
put_table(ws5,r,['岗位编号','中心','岗位名称','能力维度','最高缺口','缺口等级','编制','处置建议'],toprows,[8,13,28,16,9,9,7,70])
# Sheet6 口径与校验
ws6=wb.create_sheet('口径与校验')
r=sheet_title(ws6,'棉朵BloomBaby · 口径与校验说明')
chk=[
 ('项目','数值/说明'),
 ('分析基准日','2025-11-01；员工得分为2025-10年度评估'),
 ('评估单元','43岗位×6维=258个；员工120人得分可复算'),
 ('岗位能力得分','岗位全员该维度算术平均，保留2位小数（GC-01）'),
 ('有效需求等级','基准需求+适用场景提升（基准+1封顶5级，GC-02）'),
 ('缺口值','有效需求-岗位得分，保留2位小数；>0列入缺口（GC-03）'),
 ('缺口等级','≥1.5高/≥0.5中/>0低（GC-04）'),
 ('S1缺口单元','79个（高8/中64/低7）'),
 ('S2缺口单元','77个（高4/中65/低8）'),
 ('新增编制','2人（东南亚运营专员泰国/越南），全缺口高危'),
 (' uplift岗位','S1：P23~P28(D1)/P29~P30(D6)/P10·P14(D4)；S2：P17·P18·P19·P22(D2)/P35·P36·P38(D5)'),
 ('可复算锚点','岗位得分=附件03成员得分均值；缺口=附件02需求(+附件04提升)-得分；两场景独立不合并'),
]
put_table(ws6,r,['项目','数值/说明'],chk[1:],[20,110])
wb.save(os.path.join(DEL,'组织能力缺口分析报告.xlsx'))
print('deliverable saved, detail rows:',len(detail))
