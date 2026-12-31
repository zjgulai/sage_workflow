#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056652357078824 · 供应商寻源工作流/检索候选供应商（B2）
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby供应链中心，基准日2025-11-01。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 1. 寻源需求参数 ============
REQ = dict(
 item='NB码纸尿裤日用型（日用NB, Size NB Daily）',
 purpose='2026年Q1第二供应商引入+现有合同价对标（现有供应商J合同价$0.142/片偏高）',
 monthly_demand=800000,      # 片/月
 target_price=0.135,         # USD/片 FOB含税
 capacity_req=1200000,       # 片/月 = 需求×1.5
 moq_limit=400000,           # 片/单
 lead_limit=45,              # 天
 credit_min='B',
 certs=['OEKO-TEX Standard 100','ISO9001'],
)

# ============ 2. 供应商池（36家） ============
# code, name, category, capacity(片/月), moq(片), price(USD/片), lead(天), credit, status, region, note
SUP = [
 # ---- 纸尿裤日用NB/全码型/母婴综合（类目匹配候选） ----
 ('SUP-01','恒康纸业','纸尿裤日用NB',2000000,300000,0.128,35,'A','合作中','浙江绍兴','现有二级供应商'),
 ('SUP-02','晨光卫生用品','纸尿裤日用NB',1500000,350000,0.132,42,'B','开发中','福建泉州','样品已寄送'),
 ('SUP-03','蓝天母婴','纸尿裤（全码型）',1200000,400000,0.118,38,'B','合作中','浙江义乌','全码型厂商'),
 ('SUP-04','正泰无纺','纸尿裤（全码型）',2400000,500000,0.124,30,'A','合作中','江苏南通','MOQ超限'),
 ('SUP-05','顺达护理','纸尿裤日用NB',900000,300000,0.115,40,'A','合作中','江苏苏州','产能不足'),
 ('SUP-06','安康婴儿用品','母婴综合（含纸尿裤）',1600000,450000,0.131,48,'B','开发中','广东广州','MOQ与交期双超'),
 ('SUP-09','博纳卫生','纸尿裤日用NB',2000000,300000,0.142,33,'A','合作中','北京市','报价超目标价'),
 ('SUP-10','中宠日化','母婴综合（含纸尿裤）',1300000,400000,0.133,39,'C','开发中','上海','信用C级'),
 ('SUP-11','优贝母婴','纸尿裤日用NB',1500000,250000,0.127,45,'A','合作中','福建厦门','交期边界45天'),
 ('SUP-12','恒信无纺','纸尿裤（全码型）',1100000,350000,0.122,41,'B','开发中','浙江宁波','产能1.1M不足'),
 ('SUP-13','安氏纸品','纸尿裤日用NB',1800000,320000,0.130,37,'B','合作中','安徽合肥','有未结处罚'),
 ('SUP-14','天成护理','纸尿裤日用NB',1600000,400000,0.125,35,'A','合作中','山东青岛','缺OEKO认证'),
 ('SUP-23','东方纸品','纸尿裤日用NB',2200000,300000,0.138,34,'A','合作中','河北保定','报价超目标价'),
 ('SUP-24','恒丰无纺','纸尿裤（全码型）',1900000,380000,0.127,46,'A','开发中','江苏泰州','交期46天超限'),
 ('SUP-25','安洁卫生','纸尿裤日用NB',800000,200000,0.120,30,'B','开发中','湖南长沙','产能不足'),
 ('SUP-26','顺清日化','母婴综合（含纸尿裤）',1500000,420000,0.130,42,'D','开发中','四川成都','信用D级'),
 ('SUP-27','永昌纸业','纸尿裤日用NB',2500000,300000,0.119,32,'A','黑名单','浙江温州','2025-08列入黑名单'),
 ('SUP-28','利尔卫生','纸尿裤日用NB',1700000,300000,0.124,36,'B','停用','福建漳州','2025-09合作终止'),
 ('SUP-29','远大无纺','纸尿裤日用NB',1300000,350000,0.126,39,'C','开发中','安徽芜湖','信用C级'),
 ('SUP-30','天瑞无纺','纸尿裤日用NB',1200000,300000,0.121,36,'B','开发中','浙江嘉兴','产能边界1.2M'),
 ('SUP-31','宏毅护理','纸尿裤日用NB',1500000,300000,0.123,46,'A','开发中','山东潍坊','交期46天超限'),
 ('SUP-32','顺邦护理','纸尿裤日用NB',1400000,350000,0.134,44,'B','开发中','江苏盐城','报价接近上限'),
 ('SUP-33','安吉纸品','纸尿裤日用NB',1600000,400000,0.129,40,'A','合作中','浙江安吉','MOQ边界40万'),
 ('SUP-34','佳尔纸品','纸尿裤日用NB',1400000,401000,0.128,38,'B','开发中','江西赣州','MOQ 401k超限'),
 ('SUP-35','中禾日化','母婴综合（含纸尿裤）',1800000,280000,0.135,33,'B','合作中','广东中山','报价边界0.135'),
 ('SUP-36','联合卫生','纸尿裤日用NB',1600000,350000,0.136,37,'B','开发中','河南周口','报价0.136超限'),
 # ---- 类目不匹配（纸尿裤其他码型/其他品类） ----
 ('SUP-07','华柔科技','纸尿裤（拉拉裤）',1800000,300000,0.126,36,'A','合作中','江苏常州','仅拉拉裤不产日用NB'),
 ('SUP-08','绿源护理','纸尿裤夜用NB+',1400000,300000,0.129,34,'B','开发中','四川成都','仅夜用NB+不产日用'),
 ('SUP-16','亮娃纸品','湿巾+纸尿裤夜用',1000000,300000,0.128,38,'B','开发中','广东佛山','湿巾为主+夜用纸尿裤'),
 ('SUP-15','洁柔湿巾','婴儿湿巾',2000000,300000,0.045,30,'A','合作中','浙江湖州','湿巾单价为每片'),
 ('SUP-17','贝因美','奶瓶PP/硅胶',800000,200000,0.85,25,'A','合作中','浙江嵊州','奶瓶按只计'),
 ('SUP-18','纽贝婴童','奶瓶+辅食器具',600000,150000,1.20,28,'B','开发中','广东中山','器具类'),
 ('SUP-19','柔软家纺','床品四件套',500000,200000,6.50,40,'B','开发中','江苏南通','床品按套计'),
 ('SUP-20','康贝家居','床垫/床围',400000,100000,22.00,45,'B','开发中','广东佛山','大件家居'),
 ('SUP-21','乐孕玩具','益智玩具',300000,80000,4.80,35,'A','合作中','广东汕头','玩具按件计'),
 ('SUP-22','智育积木','积木玩具',250000,50000,5.20,32,'B','开发中','河北保定','玩具按件计'),
]

# ============ 3. 资质与风险台账 ============
# code: (OEKO-TEX到期日, ISO9001到期日, 未结处罚数, 风险备注)
QUAL = {
 'SUP-01':('2027-06-30','2027-03-31',0,''),
 'SUP-02':('2027-01-31','2027-08-31',0,''),
 'SUP-03':('2027-04-30','2027-11-30',0,''),
 'SUP-04':('—','2027-09-30',0,'缺OEKO-TEX证书'),
 'SUP-05':('2027-05-31','2027-12-31',0,''),
 'SUP-06':('2027-03-31','2027-10-31',0,''),
 'SUP-07':('2027-07-31','2027-04-30',0,''),
 'SUP-08':('2027-02-28','2027-09-30',0,''),
 'SUP-09':('2027-08-31','2027-05-31',0,''),
 'SUP-10':('2026-01-15','2027-06-30',0,'OEKO-TEX证书剩余75天<90天,临期警示'),
 'SUP-11':('2027-09-30','2028-01-31',0,''),
 'SUP-12':('2027-04-30','2027-11-30',0,''),
 'SUP-13':('2027-06-30','2027-03-31',1,'2025-09质量抽检不合格处罚未结'),
 'SUP-14':('—','2027-07-31',0,'无OEKO-TEX证书'),
 'SUP-15':('2025-11-20','2027-02-28',0,'OEKO-TEX证书临期(19天)但类目不匹配'),
 'SUP-16':('2027-03-31','2027-10-31',0,''),
 'SUP-17':('—','2027-01-31',0,'无OEKO-TEX(奶瓶类目不适用)'),
 'SUP-18':('2027-05-31','2027-12-31',0,''),
 'SUP-19':('—','2027-08-31',0,'床品类目ISO only'),
 'SUP-20':('—','2027-04-30',0,''),
 'SUP-21':('—','2027-06-30',0,'玩具类目CE认证'),
 'SUP-22':('—','2027-02-28',0,'玩具类目CE认证'),
 'SUP-23':('2027-01-31','2027-08-31',0,''),
 'SUP-24':('2027-03-31','2027-10-31',0,''),
 'SUP-25':('2027-05-31','2027-12-31',0,''),
 'SUP-26':('2027-04-30','2027-11-30',0,''),
 'SUP-27':('2027-02-28','2027-09-30',0,'黑名单:2025-08因货期严重延误列入'),
 'SUP-28':('2027-06-30','2027-03-31',0,'停用:2025-09合作终止'),
 'SUP-29':('2027-07-31','2027-04-30',0,''),
 'SUP-30':('2026-01-15','2028-01-31',0,'OEKO-TEX证书剩余75天<90天,临期警示'),
 'SUP-31':('2027-02-28','2027-09-30',0,''),
 'SUP-32':('2027-05-31','2027-12-31',0,''),
 'SUP-33':('2027-09-30','2028-01-31',0,''),
 'SUP-34':('2027-04-30','2027-11-30',0,''),
 'SUP-35':('2027-06-30','2027-03-31',0,''),
 'SUP-36':('2027-03-31','2027-10-31',0,''),
}

# ============ 4. 门槛判定引擎（G1~G8） ============
from datetime import date
BASE_D = date(2025,11,1)
CAT_OK_KEYS = ['纸尿裤日用','纸尿裤（全码型）','母婴综合（含纸尿裤）']
CREDIT_RANK = {'A':3,'B':2,'C':1,'D':0}

def gates(s):
    """G1~G8门槛判定；G1类目不匹配者后续门槛记None(不适用)，淘汰原因仅列G1"""
    code,name,cat,cap,moq,price,lead,credit,status,region,note = s
    oeko,iso,penalty,risk = QUAL[code]
    g1 = any(k in cat for k in CAT_OK_KEYS)
    if not g1:
        return {'G1':False,'G2':None,'G3':None,'G4':None,'G5':None,'G6':None,'G7':None,'G8':None}
    g = {'G1':True}
    # G2 状态
    g['G2'] = status in ('合作中','开发中')
    # G3 认证：OEKO-TEX+ISO9001均有效(到期日>基准日)
    def valid(d):
        if d=='—': return False
        return date.fromisoformat(d) > BASE_D
    g['G3'] = valid(oeko) and valid(iso)
    # G4 产能
    g['G4'] = cap >= REQ['capacity_req']
    # G5 MOQ
    g['G5'] = moq <= REQ['moq_limit']
    # G6 价格
    g['G6'] = price <= REQ['target_price']
    # G7 交期
    g['G7'] = lead <= REQ['lead_limit']
    # G8 信用+处罚
    g['G8'] = CREDIT_RANK[credit] >= CREDIT_RANK[REQ['credit_min']] and penalty == 0
    return g

GATE_NAME = {'G1':'类目匹配','G2':'状态有效','G3':'认证有效','G4':'产能达标','G5':'MOQ达标','G6':'价格达标','G7':'交期达标','G8':'信用与处罚'}

results = []
for s in SUP:
    g = gates(s)
    passed = all(v is True for v in g.values())
    fails = [GATE_NAME[k] for k,v in g.items() if v is False]
    results.append(dict(s=s, gates=g, passed=passed, fails=fails))

# ============ 5. 合格候选评分 ============
def cert_warn(code):
    """证书剩余有效期<90天→临期警示（G3规则：警示不淘汰）"""
    o,i,p,r = QUAL[code]
    warns=[]
    for label,d in [('OEKO-TEX',o),('ISO9001',i)]:
        if d!='—':
            days=(date.fromisoformat(d)-BASE_D).days
            if days<90: warns.append(f'{label}剩余{days}天')
    return '；'.join(warns) if warns else '—'

def scores(s):
    code,name,cat,cap,moq,price,lead,credit,status,region,note = s
    p_score = round(REQ['target_price']/price*100, 1)
    l_score = 100 if lead <= 35 else 75
    c_score = {'A':100,'B':80}[credit]
    cap_score = round(min(cap/2400000,1)*100,1)
    comp = round(0.5*p_score + 0.25*l_score + 0.15*c_score + 0.10*cap_score, 2)
    return dict(price_score=p_score, lead_score=l_score, credit_score=c_score,
                cap_score=cap_score, comp=comp)

cands = []
for r in results:
    if r['passed']:
        sc = scores(r['s'])
        cands.append(dict(code=r['s'][0], name=r['s'][1], cat=r['s'][2], cap=r['s'][3],
                          moq=r['s'][4], price=r['s'][5], lead=r['s'][6], credit=r['s'][7],
                          status=r['s'][8], region=r['s'][9], note=r['s'][10],
                          cert_warn=cert_warn(r['s'][0]), **sc))
cands.sort(key=lambda x:-x['comp'])

# 淘汰原因汇总
from collections import Counter
fail_cnt = Counter()
for r in results:
    if not r['passed']:
        for f in r['fails']: fail_cnt[f]+=1
print('FAIL_CNT', dict(fail_cnt))

summary = dict(n_total=len(SUP), n_pass=len(cands), n_fail=len(SUP)-len(cands),
               cands=cands, fail_cnt=dict(fail_cnt), pass_codes=[c['code'] for c in cands])
print(json.dumps(summary, ensure_ascii=False, indent=1, default=str))
json.dump(dict(req=REQ, sup=SUP, qual=QUAL, results=[dict(code=r['s'][0],gates=r['gates'],passed=r['passed'],fails=r['fails']) for r in results],
               cands=cands, fail_cnt=dict(fail_cnt), summary=summary),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============ 6. xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and j>1: c.number_format='#,##0'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---------- 附件01 寻源需求书 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='寻源需求'
hdr=['参数','取值','说明']
data=[
 ['品项','NB码纸尿裤日用型（日用NB, Size NB Daily）','2026年Q1新增采购品项'],
 ['寻源目的','第二供应商引入+现有合同价对标','现有供应商J合同价$0.142/片，目标压降至$0.135以内'],
 ['月采购需求','800,000片/月','≈66,700片/天，按Q1日均口径'],
 ['目标到岸价','≤$0.135/片（FOB含税）','硬性上限，超出即淘汰'],
 ['质量认证','OEKO-TEX Standard 100 + ISO9001','两项证书均须在有效期内（基准日2025-11-01）'],
 ['月产能要求','≥1,200,000片/月','=月需求×1.5安全系数'],
 ['MOQ上限','≤400,000片/单','首单试产量上限'],
 ['交期上限','≤45天','PO确认至装柜离厂'],
 ['信用要求','≥B评级且无未结处罚','信用评级A/B/C/D，D级直接淘汰'],
 ['状态要求','合作中或开发中','黑名单/停用供应商一律排除'],
 ['排除范围','黑名单、停用、信用D、类目不匹配','详见附件03筛选规则G1~G8'],
]
style_sheet(ws,hdr,data,[18,50,52],
 '棉朵BloomBaby · 供应商寻源工作流 · 附件01 寻源需求书（2025-11-01）',
 notes=['口径说明：①目标价为FOB含税到岸价口径（不含国际运费与关税）；②产能要求=月需求800,000×1.5安全系数；③所有硬性门槛见附件03 G1~G8，任一不满足即淘汰。'])
wb.save(os.path.join(ATT,'附件01_寻源需求书.xlsx'))

# ---------- 附件02 供应商池 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='供应商池'
hdr=['供应商编码','供应商名称','经营类目','月产能(片/月)','MOQ(片/单)','报价(USD/片)','交期(天)','信用评级','合作状态','所在地区','备注']
data=[[s[0],s[1],s[2],f"{s[3]:,}",f"{s[4]:,}",f"${s[5]}",s[6],s[7],s[8],s[9],s[10]] for s in SUP]
style_sheet(ws,hdr,data,[10,16,22,13,12,12,9,9,9,10,30],
 '棉朵BloomBaby · 供应商寻源工作流 · 附件02 供应商池主数据（36家，2025-11-01）',
 notes=['口径说明：①报价为FOB含税USD/片（奶瓶/床品/玩具类供应商单位不同，仅作类目参考）；②月产能为该品项口径；③资质与风险明细见附件04；④合作状态含合作中/开发中/黑名单/停用。'])
wb.save(os.path.join(ATT,'附件02_供应商池主数据.xlsx'))

# ---------- 附件03 筛选规则与评分口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='筛选规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['G1','类目匹配','经营类目须包含"纸尿裤日用"、"纸尿裤（全码型）"或"母婴综合（含纸尿裤）"；仅夜用/拉拉裤/湿巾/奶瓶/床品/玩具等非匹配类目→淘汰'],
 ['G2','状态有效','合作状态须为"合作中"或"开发中"；黑名单/停用→淘汰'],
 ['G3','认证有效','OEKO-TEX Standard 100与ISO9001证书均须在有效期内（到期日>基准日2025-11-01）；证书到期日剩余<90天标记"临期警示"但不淘汰；缺任一证书→淘汰'],
 ['G4','产能达标','月产能≥1,200,000片/月（=月需求800,000×1.5）'],
 ['G5','MOQ达标','MOQ≤400,000片/单'],
 ['G6','价格达标','报价≤$0.135/片（FOB含税）'],
 ['G7','交期达标','交期≤45天'],
 ['G8','信用与处罚','信用评级≥B（A/B/C/D序）且无未结处罚记录；C/D级或有未结处罚→淘汰'],
 ['SC-1','价格得分','价格得分=round(目标价0.135÷供应商报价×100,1)；报价越低得分越高'],
 ['SC-2','交期得分','交期≤35天→100分；36~45天→75分'],
 ['SC-3','信用得分','A→100分；B→80分'],
 ['SC-4','产能得分','产能得分=round(min(月产能÷2,400,000,1)×100,1)；产能≥240万片封顶100分'],
 ['SC-5','综合得分','综合得分=round(0.5×价格得分+0.25×交期得分+0.15×信用得分+0.10×产能得分,2)；仅对通过G1~G8全部门槛的供应商计算'],
 ['OUT-1','交付要求','输出《NB纸尿裤日用型候选供应商检索报告》：寻源需求与门槛、全量筛选判定表（每家供应商G1~G8逐项判定）、合格候选排名（综合得分降序）、淘汰原因汇总；所有判定须可由附件数据复算'],
]
style_sheet(ws,hdr,rules,[10,16,100],
 '棉朵BloomBaby · 供应商寻源工作流 · 附件03 候选筛选规则与评分口径（2025-11-01版）',
 notes=['说明：G1~G8为硬性门槛，任一不满足即淘汰；SC-1~5为合格候选排序评分；临期证书为警示项不影响门槛判定。'])
wb.save(os.path.join(ATT,'附件03_候选筛选规则与评分口径.xlsx'))

# ---------- 附件04 资质与风险台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='资质与风险'
hdr=['供应商编码','供应商名称','OEKO-TEX到期日','ISO9001到期日','未结处罚数','风险备注']
data=[]
for s in SUP:
    o,i,p,r = QUAL[s[0]]
    data.append([s[0],s[1],o,i,p,r if r else '—'])
style_sheet(ws,hdr,data,[10,16,14,14,12,52],
 '棉朵BloomBaby · 供应商寻源工作流 · 附件04 供应商资质与风险台账（基准日2025-11-01）',
 notes=['口径说明：①证书到期日>2025-11-01视为有效；②剩余有效期<90天标记临期警示（不淘汰）；③未结处罚数>0触发G8淘汰；④黑名单/停用原因见备注列。'])
wb.save(os.path.join(ATT,'附件04_供应商资质与风险台账.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 需求与门槛
ws = wb.active; ws.title='寻源需求与门槛'
hdr=['参数','取值','规则编号']
data=[
 ['品项','NB码纸尿裤日用型（日用NB）','附件01'],
 ['月采购需求','800,000片/月','附件01'],
 ['目标到岸价','≤$0.135/片','G6'],
 ['月产能要求','≥1,200,000片/月','G4'],
 ['MOQ上限','≤400,000片/单','G5'],
 ['交期上限','≤45天','G7'],
 ['认证要求','OEKO-TEX Standard 100+ISO9001有效','G3'],
 ['信用要求','≥B且无未结处罚','G8'],
 ['状态要求','合作中/开发中','G2'],
 ['类目要求','纸尿裤日用/全码型/母婴综合（含纸尿裤）','G1'],
]
style_sheet(ws,hdr,data,[18,52,10],
 '棉朵BloomBaby · NB纸尿裤日用型候选供应商检索报告（基准日2025-11-01）',
 notes=['口径说明：硬性门槛G1~G8任一不满足即淘汰；评分规则SC-1~5仅用于合格候选排序。'])
# Sheet2 全量筛选判定
ws2 = wb.create_sheet('全量筛选判定')
hdr2=['供应商编码','供应商名称','经营类目','G1类目','G2状态','G3认证','G4产能','G5 MOQ','G6价格','G7交期','G8信用','判定','淘汰原因']
data=[]
for r in results:
    s=r['s']; g=r['gates']
    mark=lambda k:'✓' if g[k] is True else ('✗' if g[k] is False else '—')
    data.append([s[0],s[1],s[2],mark('G1'),mark('G2'),mark('G3'),mark('G4'),mark('G5'),mark('G6'),mark('G7'),mark('G8'),
                 '合格' if r['passed'] else '淘汰','、'.join(r['fails']) if r['fails'] else '—'])
style_sheet(ws2,hdr2,data,[10,16,24,8,8,8,8,8,8,8,8,8,44],
 '棉朵BloomBaby · 供应商池全量筛选判定（36家×G1~G8）',
 notes=['口径说明：✓=满足门槛，✗=不满足；判定=合格/淘汰；淘汰原因列出未满足的门槛名称。'])
# Sheet3 合格候选排名
ws3 = wb.create_sheet('合格候选排名')
hdr3=['排名','供应商编码','供应商名称','报价(USD/片)','交期(天)','信用','月产能(片/月)','MOQ(片)','价格得分','交期得分','信用得分','产能得分','综合得分','认证警示']
data=[]
for i,c in enumerate(cands,1):
    data.append([i,c['code'],c['name'],f"${c['price']}",c['lead'],c['credit'],f"{c['cap']:,}",f"{c['moq']:,}",
                 c['price_score'],c['lead_score'],c['credit_score'],c['cap_score'],c['comp'],c['cert_warn']])
style_sheet(ws3,hdr3,data,[6,10,16,13,9,7,14,12,10,10,10,10,10,26],
 '棉朵BloomBaby · 合格候选供应商排名（综合得分降序，SC-1~5）',
 notes=['口径说明：①综合得分=0.5×价格+0.25×交期+0.15×信用+0.10×产能；②价格得分=0.135÷报价×100；③仅8家通过G1~G8全部门槛；④认证警示=证书剩余有效期<90天（G3规则：警示不淘汰，建议签约前要求更新证书）。'])
# Sheet4 淘汰原因汇总
ws4 = wb.create_sheet('淘汰原因汇总')
hdr4=['淘汰门槛','未满足家数','涉及供应商','典型原因']
data=[
 ['G1 类目匹配',fail_cnt.get('类目匹配',0),'SUP-07/08/15/16/17/18/19/20/21/22','仅夜用/拉拉裤/湿巾/奶瓶/床品/玩具等非匹配类目(后续门槛不适用)'],
 ['G2 状态有效',fail_cnt.get('状态有效',0),'SUP-27/28','黑名单(2025-08列入)/停用(2025-09终止)'],
 ['G3 认证有效',fail_cnt.get('认证有效',0),'SUP-04/14','缺OEKO-TEX Standard 100证书'],
 ['G4 产能达标',fail_cnt.get('产能达标',0),'SUP-05/12/25','月产能<1,200,000片/月'],
 ['G5 MOQ达标',fail_cnt.get('MOQ达标',0),'SUP-04/06/26/34','MOQ>400,000片/单'],
 ['G6 价格达标',fail_cnt.get('价格达标',0),'SUP-09/23/36','报价>$0.135/片'],
 ['G7 交期达标',fail_cnt.get('交期达标',0),'SUP-06/24/31','交期>45天'],
 ['G8 信用与处罚',fail_cnt.get('信用与处罚',0),'SUP-10/13/26/29','信用C/D级或有未结处罚'],
]
style_sheet(ws4,hdr4,data,[14,12,40,60],
 '棉朵BloomBaby · 淘汰原因汇总（按门槛聚合，一家可多因）',
 notes=['口径说明：①一家供应商可因多项门槛被淘汰，故各行家数合计>淘汰总数28；②淘汰总数=36-合格8=28家。'])
wb.save(os.path.join(DEL,'NB纸尿裤日用型候选供应商检索报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
