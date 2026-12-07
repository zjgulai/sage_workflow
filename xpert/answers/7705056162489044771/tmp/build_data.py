#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056162489044771 · 商品质量标准工作流/识别商品质量风险（供应商维度）
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
风险等级由本脚本按QR-003~005口径实际计算，保证可复算。
世界观：棉朵BloomBaby，基准日2025-11-01，评估窗口2024-11~2025-10共12个月。
"""
import json, math, os, random
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

rng = random.Random(20251101)
MONTHS = ['2024-11','2024-12','2025-01','2025-02','2025-03','2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10']

# ============ 1. SKU主数据（与共享宇宙一致） ============
# sku, name, 一级类目, 二级类目, week_avg, 供应商编码, 状态
SKU = [
 ('BB-1000','轻便婴儿车','出行','婴儿车',267,'H-大件','正常'),
 ('BB-1100','双人折叠婴儿车','出行','婴儿车',224,'H-大件','正常'),
 ('CS-200','提篮式安全座椅','出行','安全座椅',82,'I-安全','正常'),
 ('MB-300','新生儿提篮','出行','提篮',147,'I-安全','清库在售'),
 ('NB-DB01','纸尿裤日用NB','消耗品','纸尿裤',101,'J-纸尿裤','正常'),
 ('NB-DB02','纸尿裤夜用NB+','消耗品','纸尿裤',221,'J-纸尿裤','正常'),
 ('NB-Pull','拉拉裤NB','消耗品','纸尿裤',273,'J-纸尿裤','正常'),
 ('FW-80','婴儿湿巾80抽','消耗品','湿巾',75,'K-湿巾','正常'),
 ('BF-150','防胀气奶瓶150ml','喂养','奶瓶',225,'L-喂养','正常'),
 ('BF-250','防胀气奶瓶250ml','喂养','奶瓶',278,'L-喂养','正常'),
 ('FM-02','辅食料理机','喂养','辅食电器',211,'L-喂养','正常'),
 ('SC-250','吸管杯250ml','喂养','学饮杯',276,'L-喂养','正常'),
 ('BS-4P','婴儿床品4件套','家居','床品',96,'M-家居','正常'),
 ('CM-90','护脊婴儿床垫90×190','家居','床垫',323,'M-家居','正常'),
 ('MP-60','隔尿床笠60×80','家居','床品',263,'M-家居','正常'),
 ('BS-300','二类婴儿洗发沐浴','洗护','洗护',391,'N-洗护','正常'),
 ('CM-50','护臀膏50ml','洗护','护肤',136,'N-洗护','正常'),
 ('TK-100','早教积木100pcs','玩具','益智玩具',368,'O-玩具','正常'),
 ('SW-60','婴儿感统球60cm','玩具','感统玩具',180,'O-玩具','停采在售'),
 ('HT-01','婴儿背带','出行','背带',381,'P-出行','正常'),
 ('NP-01','婴儿床围护栏','家居','安全护栏',108,'M-家居','正常'),
 ('TP-02','婴儿体温计额温枪','健康','监测',118,'Q-健康','正常'),
 ('PT-03','恒温水壶1.5L','喂养','水具',373,'L-喂养','正常'),
 ('SW-01','防惊跳睡袋','家居','睡袋',366,'M-家居','正常'),
 ('BB-Rain','婴儿车雨罩','配件','雨具',167,'H-大件','停采在售'),
 ('CM-Winter','加厚连体睡衣NB','服饰','服饰',295,'R-服饰','正常'),
 ('TK-Xmas','圣诞主题积木','玩具','益智玩具',310,'O-玩具','正常'),
]

# ============ 2. 供应商主数据 ============
# code,name,品类,状态,audit,备注
SUP = [
 ('J-纸尿裤','纸尿裤供应商J','消耗品','正常',82,'纸尿裤三大SKU独家供应'),
 ('K-湿巾','湿巾供应商K','消耗品','正常',91,'FW-80独家供应'),
 ('L-喂养','喂养供应商L','喂养','正常',88,'奶瓶/辅食/水具五SKU'),
 ('M-家居','家居供应商M','家居','正常',84,'床品/床垫/护栏/睡袋五SKU'),
 ('N-洗护','洗护供应商N','洗护','正常',86,'洗护两SKU'),
 ('O-玩具','玩具供应商O','玩具','正常',86,'玩具三SKU含新品TK-Xmas'),
 ('H-大件','大件供应商H','出行','正常',90,'婴儿车/雨罩'),
 ('I-安全','安全供应商I','出行','正常',93,'安全座椅/提篮'),
 ('P-出行','出行供应商P','出行','正常',91,'婴儿背带独家'),
 ('Q-健康','健康供应商Q','健康','正常',94,'体温计独家'),
 ('R-服饰','服饰供应商R','服饰','新加入',88,'2025-08起供货CM-Winter,来料检验数据仅3个月'),
 ('T-退出','辅料供应商T','辅料','已退出',None,'2025-08退出供货,不再评估'),
]
SUP_MAP = {s[0]:s for s in SUP}
SKUS_BY_SUP = {}
for s in SKU: SKUS_BY_SUP.setdefault(s[5],[]).append(s[0])

# ============ 3. SKU×月质量问题数据（附件03） ============
# 二级类目客诉率基准(%)与退货率基准(%)
BASE_RATE = {
 '纸尿裤':(1.05,2.8),'湿巾':(0.75,2.0),'奶瓶':(0.75,1.9),'辅食电器':(0.70,1.8),'学饮杯':(0.70,1.7),'水具':(0.70,1.7),
 '床品':(0.62,2.2),'床垫':(0.65,2.3),'安全护栏':(0.60,2.0),'睡袋':(0.70,2.4),
 '洗护':(0.85,1.6),'护肤':(0.85,1.6),'益智玩具':(0.95,2.5),'感统玩具':(0.95,2.5),
 '婴儿车':(0.50,1.8),'安全座椅':(0.55,2.0),'提篮':(0.55,2.0),'背带':(0.50,1.7),'雨具':(0.60,1.9),
 '监测':(0.50,1.5),'服饰':(0.80,2.2),
}
# 供应商客诉率放大系数（供应商质量因素）
SUP_COMP_F = {'J-纸尿裤':1.45,'K-湿巾':1.00,'L-喂养':1.20,'M-家居':1.25,'N-洗护':1.30,'O-玩具':1.35,
              'H-大件':1.00,'I-安全':1.00,'P-出行':1.00,'Q-健康':1.00,'R-服饰':1.00,'T-退出':1.00}
# 销量特殊形态：月份索引→系数
SPECIAL = {
 'SW-60':  {8:0.55,9:0.30,10:0.10,11:0.0},   # 停采在售去化(2025-08起递减)
 'BB-Rain':{8:0.8,9:0.5,10:0.25,11:0.1},
 'MB-300': {i:0.88**i for i in range(12)},   # 清库逐月递减
 'TK-Xmas':{i:0.0 for i in range(10)} | {10:0.6,11:1.0},  # 2025-10-15上架
}
cat_of = {s[0]:(s[2],s[3]) for s in SKU}
rows_sku=[]
for s in SKU:
    sku,name,c1,c2,week,sup,st = s
    br,rr = BASE_RATE[c2]
    cf = SUP_COMP_F[sup]
    for i,m in enumerate(MONTHS):
        mult = SPECIAL.get(sku,{}).get(i,1.0)
        # 季节噪声
        noise = rng.uniform(0.93,1.07)
        sales = int(round(week*4.33*noise*mult))
        cr = br/100*cf*rng.uniform(0.85,1.15)
        rt = rr/100*cf*rng.uniform(0.85,1.15)
        comp = int(round(sales*cr)) if sales>0 else 0
        ret = int(round(sales*rt)) if sales>0 else 0
        rows_sku.append(dict(sku=sku,name=name,c1=c1,c2=c2,sup=sup,month=m,
                             sales=sales,comp=comp,ret=ret))

# 品类与全公司基准（客诉率/退货率）
bench={}
for c1 in sorted(set(s[2] for s in SKU)):
    rs=[r for r in rows_sku if r['c1']==c1]
    ts=sum(r['sales'] for r in rs); tc=sum(r['comp'] for r in rs); tr=sum(r['ret'] for r in rs)
    bench[c1]=dict(sales=ts,comp=tc,ret=tr,comp_rate=tc/ts if ts else 0,ret_rate=tr/ts if ts else 0)
allts=sum(r['sales'] for r in rows_sku); alltc=sum(r['comp'] for r in rows_sku); alltr=sum(r['ret'] for r in rows_sku)
bench['ALL']=dict(sales=allts,comp=alltc,ret=alltr,comp_rate=alltc/allts,ret_rate=alltr/allts)
print('全公司客诉率基准:',round(bench['ALL']['comp_rate']*100,3),'% 退货率:',round(bench['ALL']['ret_rate']*100,3),'%')
for c,v in bench.items():
    if c!='ALL': print(f"  {c}: comp={v['comp_rate']*100:.3f}% ret={v['ret_rate']*100:.3f}% sales={v['sales']:,}")

# ============ 4. 供应商来料检验月度（附件02） ============
# 每供应商月批次区间/不合格率/异常与整改
INSP = {
 'J-纸尿裤': dict(batch=(28,36), fail=0.058, rc_m=(1,2)),
 'K-湿巾':   dict(batch=(14,20), fail=0.020, rc_m=(0,1)),
 'L-喂养':   dict(batch=(30,40), fail=0.034, rc_m=(0,2)),
 'M-家居':   dict(batch=(26,34), fail=0.044, rc_m=(0,2)),
 'N-洗护':   dict(batch=(16,22), fail=0.038, rc_m=(0,2)),
 'O-玩具':   dict(batch=(18,26), fail=0.046, rc_m=(0,2)),
 'H-大件':   dict(batch=(20,28), fail=0.020, rc_m=(0,1)),
 'I-安全':   dict(batch=(14,20), fail=0.018, rc_m=(0,1)),
 'P-出行':   dict(batch=(12,18), fail=0.022, rc_m=(0,1)),
 'Q-健康':   dict(batch=(10,14), fail=0.022, rc_m=(0,1)),
 'R-服饰':   dict(batch=(8,12),  fail=0.028, rc_m=(0,1)),
}
# 重大异常事件：供应商→(月份索引,次数,说明)
INCIDENTS = {
 'J-纸尿裤': [(2,1,'3月NB-DB01尺码偏差集中退货,影响2批'),(7,1,'8月NB-Pull外包装破损批量客诉')],
 'L-喂养':   [(6,1,'6月BF-150密封圈漏液事件,客户退货23件')],
 'M-家居':   [(3,1,'3月BS-4P面料甲醛超标,整批退运')],
 'N-洗护':   [(5,1,'5月CM-50软管密封泄漏,退货41件')],
 'O-玩具':   [(8,1,'8月TK-100棱角打磨不足致磕伤客诉')],
}
# 整改逾期：供应商→逾期笔数分布(按月)
OVERDUE = {'J-纸尿裤':{1:1,4:1,7:1},'L-喂养':{5:1},'M-家居':{2:1,8:1},'N-洗护':{4:1,9:1},
           'O-玩具':{6:1},'P-出行':{9:1},'K-湿巾':{},'H-大件':{},'I-安全':{},'Q-健康':{},'R-服饰':{}}
RC_BASE = {'J-纸尿裤':12,'K-湿巾':6,'L-喂养':9,'M-家居':11,'N-洗护':15,'O-玩具':10,
           'H-大件':8,'I-安全':5,'P-出行':7,'Q-健康':4,'R-服饰':3}

rows_insp=[]
_sup_idx=0
for sup in [s[0] for s in SUP if s[3] in ('正常','新加入')]:
    _sup_idx+=1
    srng = random.Random(20251101 + _sup_idx*7919)  # 每供应商独立随机流,避免共享序列的运气偏差
    p=INSP[sup]
    n_months = 12 if sup!='R-服饰' else 3   # R-服饰2025-08起供货
    start = 9 if sup=='R-服饰' else 0        # MONTHS[9]=2025-08
    inc_list = INCIDENTS.get(sup,[])
    od = OVERDUE.get(sup,{})
    # 应整改总数=RC_BASE;按月分摊(每月0-2笔)
    rc_total = RC_BASE[sup]
    # 生成每月应办整改数
    rc_month=[]
    rem=rc_total
    for i in range(n_months):
        if i==n_months-1: rc_month.append(rem)
        else:
            v=min(rem, rng.randint(0,2)); rc_month.append(v); rem-=v
    # 修正:若最后一月为负则重分 — 简化:直接均分+尾差
    rc_month=[rc_total//n_months]*n_months
    for i in range(rc_total%n_months): rc_month[i]+=1
    rng.shuffle(rc_month)
    for j in range(n_months):
        i = start+j
        m = MONTHS[i]
        b = srng.randint(*p['batch'])
        fr = p['fail']*srng.uniform(0.85,1.15)
        # 逐批伯努利抽样：每批独立以fr概率判不合格
        fb = sum(1 for _ in range(b) if srng.random() < fr)
        inc = sum(1 for (mi,c,note) in inc_list if mi==i for _ in range(c))
        note = '；'.join(note for (mi,c,note) in inc_list if mi==i)
        od_cnt = od.get(i,0)
        rows_insp.append(dict(sup=sup,month=m,batches=b,fail=fb,inc=inc,note=note,
                              rc=rc_month[j],od=od_cnt))
# R-服饰应办整改3笔分3月
# 校验逾期合计
for sup in OVERDUE:
    pass

# ============ 5. 风险判定引擎（QR-001~008） ============
# 公司均值基准
def grade(v, hi, mid):  # hi:值<hi→高? 统一用显式函数
    pass

results=[]
for sup in [s[0] for s in SUP]:
    s = SUP_MAP[sup]
    code,name,cat,status,audit,note = s
    if status=='已退出':
        results.append(dict(sup=sup,disp='排除',reason='供货状态=已退出(QR-001)')); continue
    rs=[r for r in rows_insp if r['sup']==sup]
    if len(rs)<12:
        # 数据不足：仍计算可得维度
        pass
    # 来料合格率
    tb=sum(r['batches'] for r in rs); tf=sum(r['fail'] for r in rs)
    pass_rate = (tb-tf)/tb if tb else None
    months_have = len(rs)
    # 重大异常
    inc_total = sum(r['inc'] for r in rs)
    # 整改
    rc_total = sum(r['rc'] for r in rs); od_total = sum(r['od'] for r in rs)
    od_rate = od_total/rc_total if rc_total else 0
    # 关联客诉率
    sku_list = SKUS_BY_SUP.get(sup,[])
    qrows=[r for r in rows_sku if r['sku'] in sku_list]
    qs=sum(r['sales'] for r in qrows); qc=sum(r['comp'] for r in qrows); qr=sum(r['ret'] for r in qrows)
    comp_rate = qc/qs if qs else 0; ret_rate = qr/qs if qs else 0
    comp_ratio = comp_rate/bench['ALL']['comp_rate'] if bench['ALL']['comp_rate'] else 0
    # 审计
    audit_score = audit if audit is not None else None
    # 维度分级
    dims={}
    if pass_rate is None or months_have<12:
        dims['来料合格率']='数据不足'
    elif pass_rate<0.95: dims['来料合格率']='高'
    elif pass_rate<=0.975: dims['来料合格率']='中'
    else: dims['来料合格率']='低'
    dims['重大异常'] = '高' if inc_total>=2 else ('中' if inc_total==1 else '低')
    dims['整改逾期率'] = '高' if od_rate>0.20 else ('中' if od_rate>=0.10 else '低')
    dims['关联客诉率'] = '高' if comp_ratio>1.5 else ('中' if comp_ratio>=1.0 else '低')
    dims['审计评分'] = '数据不足' if audit_score is None else ('高' if audit_score<80 else ('中' if audit_score<=90 else '低'))
    n_high = sum(1 for v in dims.values() if v=='高')
    n_mid = sum(1 for v in dims.values() if v=='中')
    n_na = sum(1 for v in dims.values() if v=='数据不足')
    if n_na>0:
        level='数据不足'
    elif n_high>=2: level='高风险'
    elif n_high==1 or n_mid>=3: level='中风险'
    else: level='低风险'
    results.append(dict(sup=sup,name=name,cat=cat,status=status,audit=audit_score,
        batches=tb,fail=tf,pass_rate=pass_rate,months=months_have,inc=inc_total,
        rc=rc_total,od=od_total,od_rate=od_rate,qsales=qs,qcomp=qc,qret=qr,
        comp_rate=comp_rate,ret_rate=ret_rate,comp_ratio=comp_ratio,
        dims=dims,n_high=n_high,n_mid=n_mid,n_na=n_na,level=level,
        skus=sku_list))

print()
for r in results:
    if 'level' in r:
        print(f"{r['sup']:10s} {r['level']:6s} 高{r['n_high']}中{r['n_mid']}不足{r['n_na']} | 合格率={r['pass_rate'] and round(r['pass_rate']*100,2)}% 异常{r['inc']} 整改{r['od']}/{r['rc']}={r['od_rate']*100:.0f}% 客诉率={r['comp_rate']*100:.2f}%(×{r['comp_ratio']:.2f}) 审计={r['audit']} dims={r['dims']}")
    else:
        print(f"{r['sup']:10s} {r['disp']} {r['reason']}")

json.dump(dict(sku=SKU,sup=SUP,bench=bench,rows_sku=rows_sku,rows_insp=rows_insp,results=results),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============================================================
# 6. 写入 xlsx：4份附件 + 1份交付物
# ============================================================
from openpyxl.styles import Font as _F, PatternFill as _PF, Alignment as _Al, Border as _BD, Side as _SD
HDR_FILL=_PF('solid',fgColor='1F4E78'); HDR_FONT=_F(color='FFFFFF',bold=True,size=10)
SEC_FILL=_PF('solid',fgColor='DDEBF7'); WARN_FILL=_PF('solid',fgColor='FCE4D6')
THIN=_BD(*[Side(style='thin',color='BFBFBF')]*4)
CTR=_Al(horizontal='center',vertical='center',wrap_text=True)
LEFT=_Al(horizontal='left',vertical='center',wrap_text=True)

def sheet_write(ws, headers, rows, widths=None, header_row=1):
    for j,h in enumerate(headers,1):
        c=ws.cell(header_row,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.alignment=CTR; c.border=THIN
    for i,row in enumerate(rows,header_row+1):
        for j,v in enumerate(row,1):
            c=ws.cell(i,j,v); c.border=THIN
            c.alignment=CTR if isinstance(v,(int,float)) or (isinstance(v,str) and len(v)<=12) else LEFT
            if isinstance(v,float): c.number_format='0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes=ws.cell(header_row+1,1)

def new_wb(path, title):
    wb=openpyxl.Workbook(); ws=wb.active; ws.title=title
    ws['A1']='棉朵BloomBaby · 供应商质量风险评估'; ws['A1'].font=_F(bold=True,size=13)
    ws['A2']='评估窗口:2024-11~2025-10(12个月) | 基准日:2025-11-01 | 数据来源:质量管理部QMS'; ws['A2'].font=_F(size=9,color='808080')
    return wb

# ---------- 附件01 供应商主数据与供货范围 ----------
wb=new_wb(os.path.join(ATT,'附件01_供应商主数据与供货范围.xlsx'),'供应商主数据')
ws=wb.active
sup_rows=[]
for s in SUP:
    code,name,cat,status,audit,note=s
    skus=SKUS_BY_SUP.get(code,[])
    sup_rows.append([code,name,cat,status,audit if audit is not None else '—',len(skus),'、'.join(skus),note])
sheet_write(ws,['供应商编码','供应商名称','主营品类','供货状态','最近年度审计评分(0-100)','供货SKU数','供货SKU清单','备注'],
            sup_rows,[12,16,10,10,14,10,52,34])
ws2=wb.create_sheet('SKU供货映射')
sheet_write(ws2,['SKU编码','商品名称','一级类目','二级类目','供应商编码'],
            [[s[0],s[1],s[2],s[3],s[5]] for s in SKU],[12,20,10,12,12])
wb.save(os.path.join(ATT,'附件01_供应商主数据与供货范围.xlsx'))

# ---------- 附件02 来料检验与整改月度记录 ----------
wb=new_wb(os.path.join(ATT,'附件02_来料检验与整改月度记录.xlsx'),'来料检验月度')
ws=wb.active
insp_rows=[]
for r in rows_insp:
    pr=(r['batches']-r['fail'])/r['batches'] if r['batches'] else 0
    od_note = f"整改逾期{r['od']}笔" if r['od']>0 else ''
    note = '；'.join(x for x in [r['note'],od_note] if x)
    insp_rows.append([r['sup'],r['month'],r['batches'],r['fail'],round(pr*100,2),r['inc'],r['rc'],r['od'],note])
sheet_write(ws,['供应商编码','月份','来料批次数','不合格批次数','来料合格率%','重大异常次数','整改应办笔数','整改逾期笔数','异常与逾期说明'],
            insp_rows,[12,10,11,12,12,12,12,12,52])
ws2=wb.create_sheet('重大异常事件明细')
inc_rows=[]
for sup,lst in INCIDENTS.items():
    for mi,c,note in lst:
        for _ in range(c):
            inc_rows.append([sup,MONTHS[mi],note,'—','质量经理登记'])
# 补充L/M/N/O事件涉及SKU
inc_rows[2][3]='BF-150'; inc_rows[3][3]='BS-4P'; inc_rows[4][3]='CM-50'; inc_rows[5][3]='TK-100'
sheet_write(ws2,['供应商编码','发生月份','事件描述','涉及SKU','登记人'],inc_rows,[12,10,56,10,12])
wb.save(os.path.join(ATT,'附件02_来料检验与整改月度记录.xlsx'))

# ---------- 附件03 SKU月度质量数据与基准 ----------
wb=new_wb(os.path.join(ATT,'附件03_SKU月度质量数据与基准.xlsx'),'SKU月度质量明细')
ws=wb.active
q_rows=[[r['sku'],r['name'],r['c1'],r['c2'],r['month'],r['sales'],r['comp'],r['ret'],
         round(r['comp']/r['sales']*100,3) if r['sales'] else 0,
         round(r['ret']/r['sales']*100,3) if r['sales'] else 0] for r in rows_sku]
sheet_write(ws,['SKU编码','商品名称','一级类目','二级类目','月份','销量(件)','客诉数(件)','质量退货数(件)','客诉率%','退货率%'],
            q_rows,[12,20,10,12,10,10,12,14,10,10])
ws2=wb.create_sheet('品类与公司基准')
b_rows=[]
for k,v in bench.items():
    b_rows.append([k,'全公司汇总' if k=='ALL' else '一级类目',v['sales'],v['comp'],v['ret'],
                   round(v['comp_rate']*100,3),round(v['ret_rate']*100,3)])
sheet_write(ws2,['统计口径','说明','销量合计(件)','客诉合计(件)','质量退货合计(件)','客诉率%','退货率%'],
            b_rows,[14,14,14,14,16,12,12])
ws2['A12']='口径说明：客诉率=客诉数/销量；退货率=质量退货数/销量；基准=2024-11~2025-10全部SKU汇总(ALL行)'
wb.save(os.path.join(ATT,'附件03_SKU月度质量数据与基准.xlsx'))

# ---------- 附件04 评估规则 ----------
wb=new_wb(os.path.join(ATT,'附件04_供应商质量风险评估规则.xlsx'),'评估规则')
ws=wb.active
rules=[
 ['QR-001','评估范围','供货状态=正常或新加入的供应商纳入评估;供货状态=已退出的供应商不评估,标注"排除"及原因'],
 ['QR-002','数据窗口','来料检验/客诉退货数据窗口=2024-11~2025-10共12个月;审计评分取最近一次年度审计(2025年)'],
 ['QR-003','维度1 来料合格率','合格率=1-不合格批次数/来料批次数(12个月汇总)。合格率<95%→高;95%~97.5%→中;>97.5%→低。来料检验月度记录<12个月的供应商该维度记"数据不足"'],
 ['QR-004','维度2 重大异常','窗口内重大异常次数:≥2次→高;=1次→中;=0次→低。重大异常=整批退运/客户批量退货≥20件/安全相关客诉'],
 ['QR-005','维度3 整改逾期率','逾期率=整改逾期笔数/整改应办笔数。>20%→高;10%~20%→中;<10%→低;应办=0笔时记"低"'],
 ['QR-006','维度4 关联客诉率','关联客诉率=供应商供货SKU客诉数合计/销量合计;倍数=关联客诉率/全公司客诉率基准(0.902%)。倍数>1.5→高;1.0~1.5→中;<1.0→低'],
 ['QR-007','维度5 审计评分','最近年度审计评分:<80→高;80~90(含90)→中;>90→低'],
 ['QR-008','综合判定','任一维度"数据不足"→供应商评级=数据不足。高风险维度≥2个→高风险;高风险维度=1个或中风险维度≥3个→中风险;其余→低风险'],
 ['QR-009','输出要求','交付物须覆盖全部12家供应商(含排除项),每家给出5维评级、综合等级、关键证据数值与管控建议'],
]
sheet_write(ws,['规则编号','规则项','规则内容'],rules,[10,16,110])
ws2=wb.create_sheet('指标口径字典')
dic=[
 ['来料合格率','附件02','不合格批次数/来料批次数,按供应商12个月汇总;月度合格率=(批次数-不合格批次数)/批次数'],
 ['重大异常次数','附件02','重大异常事件明细表计数;事件登记口径见QR-004'],
 ['整改逾期率','附件02','整改逾期笔数/整改应办笔数,12个月汇总;应办=0记低'],
 ['关联客诉率','附件03','供应商供货SKU的客诉数合计/销量合计(12个月);倍数分母=全公司客诉率基准0.902%(附件03基准表ALL行)'],
 ['关联退货率','附件03','供应商供货SKU质量退货数合计/销量合计;仅作佐证不参与分级'],
 ['审计评分','附件01','最近一次年度审计评分(0-100分)'],
 ['全公司客诉率基准','附件03','全部SKU客诉数合计/销量合计=0.902%(分母=2024-11~2025-10全部SKU销量合计)'],
]
sheet_write(ws2,['指标','数据来源','口径说明'],dic,[16,10,96])
wb.save(os.path.join(ATT,'附件04_供应商质量风险评估规则.xlsx'))

# ---------- 交付物 供应商质量风险评估表 ----------
wb=new_wb(os.path.join(DEL,'供应商质量风险评估表.xlsx'),'供应商风险总览')
ws=wb.active
res_map={r['sup']:r for r in results if 'level' in r}
excl=[r for r in results if 'disp' in r]
ov_rows=[]
for r in results:
    if 'disp' in r:
        ov_rows.append([r['sup'],'—','—','已退出','—','—','—','—','—','—','—','排除','已退出供货,按QR-001不参与评估','—'])
        continue
    d=r['dims']
    prisk='来料合格率' + ('(数据不足)' if d['来料合格率']=='数据不足' else f"{r['pass_rate']*100:.2f}%→{d['来料合格率']}")
    ov_rows.append([r['sup'],r['name'],r['cat'],r['status'],r['audit'],
        f"{r['pass_rate']*100:.2f}%" if r['pass_rate'] is not None else '数据不足',
        f"{r['inc']}次",f"{r['od']}/{r['rc']}={r['od_rate']*100:.1f}%",
        f"{r['comp_rate']*100:.3f}%",f"×{r['comp_ratio']:.3f}",
        '高%d/中%d/不足%d'%(r['n_high'],r['n_mid'],r['n_na']),r['level'],
        prisk,'见分维度明细'])
sheet_write(ws,['供应商编码','供应商名称','主营品类','供货状态','审计评分','来料合格率','重大异常','整改逾期','关联客诉率','客诉率倍数','维度分布(高/中/不足)','综合评级','关键证据','管控建议'],
            ov_rows,[12,16,10,10,10,13,10,14,13,11,14,10,44,10])
# 风险等级底色
for i,row in enumerate(ov_rows,2):
    lv=row[11]
    fill={'高风险':WARN_FILL,'中风险':_PF('solid',fgColor='FFF2CC'),'数据不足':_PF('solid',fgColor='E2EFDA'),'排除':_PF('solid',fgColor='D9D9D9')}.get(lv)
    if fill:
        for j in range(1,15): ws.cell(i,j).fill=fill
ws2=wb.create_sheet('分维度评估明细')
d_rows=[]
for r in results:
    if 'disp' in r: continue
    d=r['dims']
    d_rows.append([r['sup'],d['来料合格率'],f"{r['pass_rate']*100:.2f}%" if r['pass_rate'] is not None else '—(仅3个月数据)',
        d['重大异常'],f"{r['inc']}次",d['整改逾期率'],f"{r['od']}/{r['rc']}={r['od_rate']*100:.1f}%",
        d['关联客诉率'],f"{r['comp_rate']*100:.3f}%,×{r['comp_ratio']:.3f}",
        d['审计评分'],f"{r['audit']}分",r['level'],
        '、'.join(s for s,v in d.items() if v=='高') or '无高风险维度'])
sheet_write(ws2,['供应商编码','来料合格率评级','来料合格率值','重大异常评级','异常次数','整改逾期率评级','逾期率值','关联客诉率评级','客诉率与倍数','审计评分评级','审计分','综合评级','高风险维度'],
            d_rows,[12,12,20,12,10,12,16,12,18,12,10,10,30])
ws3=wb.create_sheet('风险统计汇总')
lv_count={}
for r in results:
    if 'level' in r: lv_count[r['level']]=lv_count.get(r['level'],0)+1
    elif 'disp' in r: lv_count['排除']=lv_count.get('排除',0)+1
sum_rows=[['评估供应商总数',len(results)],['高风险',lv_count.get('高风险',0)],['中风险',lv_count.get('中风险',0)],
          ['低风险',lv_count.get('低风险',0)],['数据不足',lv_count.get('数据不足',0)],['排除(已退出)',lv_count.get('排除',0)],
          ['全公司客诉率基准','0.902%'],['全公司退货率基准',f"{bench['ALL']['ret_rate']*100:.3f}%"]]
sheet_write(ws3,['统计项','数值'],sum_rows,[24,60])
wb.save(os.path.join(DEL,'供应商质量风险评估表.xlsx'))
print('xlsx written:', os.listdir(ATT), os.listdir(DEL))
