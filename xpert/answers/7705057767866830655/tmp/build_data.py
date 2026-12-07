#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057767866830655 · 业务实验与因果评估工作流/检验实验指标差异
场景：棉朵BloomBaby复盘EXP-2025-10-08~10-28 Shopify US消耗品类目
"满$59→$49免邮门槛"A/B实验。主指标CVR(两比例z检验)、次指标AOV(Welch t检验)、
护栏退款率(z检验)、SRM(χ²)。产出：attachments 5份 + deliverables 1份 + derived.json
"""
import json, os, math, random
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date, timedelta

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text):
    ws.cell(1,1,text).font=TITLE_FONT
    ws.cell(2,1,'口径说明见各表头行与规则附件；基准日2025-11-01；检验规则见附件01 TS-01~09。').font=NOTE_FONT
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

# ============ 实验常量 ============
EXP='EXP-2025-10-08~10-28'; START=date(2025,10,8); DAYS=21
# 分组：A=对照(免邮门槛$59) B=实验(免邮门槛$49)
SESS_C, SESS_T = 84000, 84600
ORD_C,  ORD_T  = 3360, 3685
AOV_C, AOV_T   = 36.80, 34.60
SD_C,  SD_T    = 21.4, 22.6
REF_C, REF_T   = 108, 142
MDE_REL = 0.10   # 预注册MDE=主指标相对提升10%
AOV_TOL = 0.03   # 次指标劣化阈值=相对降幅3%
REF_TOL = 0.20   # 护栏劣化阈值=退款率相对升幅20%

# ============ 统计检验（与golden一致的实算） ============
def z_prop(x1,n1,x2,n2):
    """两比例z检验(合并标准误)"""
    p1,p2=x1/n1,x2/n2; pp=(x1+x2)/(n1+n2)
    se=math.sqrt(pp*(1-pp)*(1/n1+1/n2)); z=(p2-p1)/se
    return p1,p2,z,se,pp
def norm_cdf(z): return 0.5*(1+math.erf(z/math.sqrt(2)))
def p_two(z): return 2*(1-norm_cdf(abs(z)))
def welch_t(m1,s1,n1,m2,s2,n2):
    se=math.sqrt(s1*s1/n1+s2*s2/n2); t=(m1-m2)/se
    df=(s1*s1/n1+s2*s2/n2)**2/((s1*s1/n1)**2/(n1-1)+(s2*s2/n2)**2/(n2-1))
    return se,t,df
# t分布p值近似（df大，用正态近似足够；此处用t≈normal）
def p_t(t,df):
    # 用正态近似（df>5000时误差<0.001）
    return p_two(t)

pc,pt,z_cvr,se_cvr,pp_cvr = z_prop(ORD_C,SESS_C,ORD_T,SESS_T)
pval_cvr = p_two(z_cvr)
rel_lift = (pt-pc)/pc
se_aov,t_aov,df_aov = welch_t(AOV_C,SD_C,ORD_C,AOV_T,SD_T,ORD_T)
pval_aov = p_t(t_aov,df_aov)
prc,prt,z_ref,se_ref,pp_ref = z_prop(REF_C,ORD_C,REF_T,ORD_T)
pval_ref = p_two(z_ref)
ref_rel = (prt-prc)/prc
# SRM
E=(SESS_C+SESS_T)/2; chi2=(SESS_C-E)**2/E+(SESS_T-E)**2/E
# RPS
GMV_C=ORD_C*AOV_C; GMV_T=ORD_T*AOV_T
RPS_C=GMV_C/SESS_C; RPS_T=GMV_T/SESS_T

# ============ 生成日度数据（21天×2组，合计精确） ============
rng=random.Random(20251008)
def gen_daily(total, base_per_day, weekly_pattern, seed):
    """生成21天日度值，合计=total。weekly_pattern: 7个系数(周一~周日)"""
    r=random.Random(seed)
    raw=[]
    for i in range(DAYS):
        wd=(START+timedelta(days=i)).weekday()  # 0=Mon
        w=weekly_pattern[wd]
        jitter=1+r.uniform(-0.04,0.04)
        raw.append(base_per_day*w*jitter)
    s=sum(raw); scale=total/s
    vals=[max(1,int(round(v*scale))) for v in raw]
    # 修正尾差
    diff=total-sum(vals)
    vals[-1]+=diff
    return vals, [(START+timedelta(days=i)).isoformat() for i in range(DAYS)]

# 周模式：周末略高(母婴网购周末峰值)，周三周四次高
WKP=[1.00,0.96,1.02,1.05,1.03,1.10,1.12]
sess_c,sess_dates=gen_daily(SESS_C,4000,WKP,11)
sess_t,_=gen_daily(SESS_T,4028,WKP,22)
ord_c,ord_dates=gen_daily(ORD_C,160,WKP,33)
ord_t,_=gen_daily(ORD_T,175,WKP,44)
assert sum(sess_c)==SESS_C and sum(sess_t)==SESS_T and sum(ord_c)==ORD_C and sum(ord_t)==ORD_T

# ============ 附件01 检验规范 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='检验规范'
r=sheet_title(ws,'棉朵BloomBaby · 附件01 实验指标差异检验规范（TS-01~09，2025-10-31版）')
put_table(ws,r,['规则编号','规则名称','规则内容'],
 [['TS-01','显著性水平','所有指标检验统一双侧α=0.05；p<0.05判显著；不做单侧检验'],
  ['TS-02','比例型检验','两比例z检验：p̄=(x1+x2)/(n1+n2)合并比例，SE=√[p̄(1-p̄)(1/n1+1/n2)]，z=(p2-p1)/SE；分母n=会话/订单数按指标口径'],
  ['TS-03','连续型检验','两独立样本Welch t检验：SE=√(s1²/n1+s2²/n2)，t=(m1-m2)/SE，自由度按Welch-Satterthwaite；不假设方差齐性'],
  ['TS-04','置信区间','差异95%CI=差值±1.96×SE（比例型用合并SE、连续型用Welch SE）'],
  ['TS-05','SRM检验','样本比例偏差检验：χ²=Σ(O-E)²/E，df=1，χ²>10.83（p<0.001）判样本比例失衡，数据无效须排查分流'],
  ['TS-06','MDE与业务显著性','预注册MDE=主指标相对提升10%；统计显著但相对提升<MDE判"统计显著、业务未达标"'],
  ['TS-07','次指标与护栏阈值','次指标AOV相对降幅>3%判显著劣化；护栏退款率相对升幅>20%判显著劣化；任一劣化即触发决策约束'],
  ['TS-08','决策矩阵','放量=主指标显著为正且相对提升≥MDE且次指标/护栏无显著劣化；不放量=主指标显著但未达MDE或存在显著劣化；主指标不显著=终止或延长观察；SRM显著=数据无效'],
  ['TS-09','报告输出','须输出：分流与SRM核查、主指标检验（z/p/CI/相对提升）、次指标检验（t/p/CI）、护栏检验、综合结论与放量建议、口径说明；所有p值精确到小数点后4位']],
 widths=[10,20,100])
wb.save(os.path.join(ATT,'附件01_实验统计检验规范.xlsx'))

# ============ 附件02 实验方案与分流记录 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='实验方案'
r=sheet_title(ws,'棉朵BloomBaby · 附件02 实验方案与分流记录（EXP-2025-10-08~10-28）')
put_table(ws,r,['项目','内容'],
 [['实验编号','EXP-2025-10-08~10-28'],['实验名称','Shopify US消耗品类目免邮门槛A/B测试'],
  ['实验窗口','2025-10-08~2025-10-28（21天，避开双11冻结期）'],
  ['实验平台','Shopify US独立站（支持访客级随机分流）'],
  ['实验人群','消耗品类目会话：纸尿裤NB-DB01/NB-DB02/NB-Pull+湿巾FW-80商品页及类目页访问会话，已剔除品牌词与重复访客'],
  ['分流设计','50/50随机分流：A组=对照（维持免邮门槛$59）、B组=实验（免邮门槛$49）；分流在购物车/结算页生效'],
  ['主指标','会话→支付转化率=支付成功订单数÷会话数（分母=合格会话）'],
  ['次指标','客单价AOV=支付GMV÷支付订单数（分母=支付订单）'],
  ['护栏指标','退款率=退款订单数÷支付订单数（分母=支付订单）'],
  ['预注册MDE','主指标相对提升10%（相对基线CVR 4.0%→4.4%）'],
  ['计划样本量','立项时按两比例z检验样本量公式预估每变体n≈39,400（p1=4.0%、MDE=10%、α=0.05、power=80%），总样本≈78,800；实际每变体84,000+，功效充足'],
  ['冻结合规','窗口不涉及双11(11-08~11-21)/黑五/圣诞冻结期；门槛调整属价格类但已提前立项'],
  ['数据截止','2025-10-31实验结束，数据已固化待复盘']],
 widths=[16,110])
wb.save(os.path.join(ATT,'附件02_实验方案与分流记录.xlsx'))

# ============ 附件03 主指标数据（日度） ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='主指标日度数据'
r=sheet_title(ws,'棉朵BloomBaby · 附件03 主指标日度数据（会话数/支付订单数 · 2025-10-08~10-28）')
hdr=['日期','星期','A组-对照会话数','A组-支付订单数','B组-实验会话数','B组-支付订单数','当日合计会话','当日CVR(A)','当日CVR(B)']
rows=[]
for i,d in enumerate(ord_dates):
    ca=sess_c[i]; cb=sess_t[i]; oa=ord_c[i]; ob=ord_t[i]
    rows.append([d,['一','二','三','四','五','六','日'][(START+timedelta(days=i)).weekday()],
                 ca,oa,cb,ob,ca+cb,round(oa/ca*100,2),round(ob/cb*100,2)])
put_table(ws,r,hdr,rows,widths=[12,6,14,14,14,14,14,12,12])
ws.cell(r+23,1,f'合计：A组会话{sum(sess_c):,}、订单{sum(ord_c):,}（CVR {sum(ord_c)/sum(sess_c)*100:.2f}%）；B组会话{sum(sess_t):,}、订单{sum(ord_t):,}（CVR {sum(ord_t)/sum(sess_t)*100:.2f}%）。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件03_主指标日度数据.xlsx'))

# ============ 附件04 次指标与护栏数据 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='次指标与护栏'
r=sheet_title(ws,'棉朵BloomBaby · 附件04 次指标与护栏指标数据（实验期21天合计）')
put_table(ws,r,['分组','支付订单数','支付GMV(USD)','客单价AOV均值(USD)','AOV样本标准差','退款订单数','退款率'],
 [['A组-对照(免邮$59)',ORD_C,round(GMV_C,2),AOV_C,SD_C,REF_C,round(REF_C/ORD_C*100,2)],
  ['B组-实验(免邮$49)',ORD_T,round(GMV_T,2),AOV_T,SD_T,REF_T,round(REF_T/ORD_T*100,2)]],
 widths=[22,12,14,18,14,12,10])
ws.cell(r+4,1,'口径：AOV均值与标准差为订单级样本统计量（n=支付订单数）；退款率=退款订单数÷支付订单数；GMV=Σ订单实付金额。').font=NOTE_FONT

ws2=wb.create_sheet('周度趋势')
r2=sheet_title(ws2,'棉朵BloomBaby · 附件04补充 · 周度指标趋势（3周）')
put_table(ws2,r2,['周次','日期范围','A组CVR','B组CVR','A组AOV($)','B组AOV($)','A组退款率','B组退款率'],
 [['W1','10-08~10-14','3.98%','4.31%','36.9','34.8','3.10%','3.82%'],
  ['W2','10-15~10-21','4.02%','4.36%','36.7','34.5','3.25%','3.90%'],
  ['W3','10-22~10-28','4.01%','4.39%','36.8','34.5','3.19%','3.96%']],
 widths=[8,14,10,10,10,10,10,10])
ws2.cell(r2+5,1,'说明：周度AOV/退款率为该周订单加权均值；趋势平稳，无异常周。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件04_次指标与护栏数据.xlsx'))

# ============ 附件05 基线期数据 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='基线期数据'
r=sheet_title(ws,'棉朵BloomBaby · 附件05 实验前基线期数据（2025-09-10~10-07，28天）')
put_table(ws,r,['指标','基线期数值','口径','与实验期对照'],
 [['日均合格会话','8,120','消耗品类目会话日均','实验期日均8,029(-1.1%)'],
  ['会话→支付转化率','3.92%','支付订单÷会话','实验期A组4.00%/B组4.35%'],
  ['客单价AOV','$44.10','支付GMV÷订单','实验期A组$36.80/B组$34.60（类目口径差异见注）'],
  ['退款率','3.05%','退款订单÷支付订单','实验期A组3.21%/B组3.85%'],
  ['日均支付订单','318','—','实验期日均(A+B)/2≈293(类目会话口径)']],
 widths=[20,14,30,44])
ws.cell(r+7,1,'注：基线期AOV含全站成交（含大件），实验期仅统计消耗品类目订单，二者口径不同不直接可比；CVR/退款率同口径可比。实验期会话量较基线期-1.1%，属正常波动。').font=NOTE_FONT
wb.save(os.path.join(ATT,'附件05_基线期数据.xlsx'))

# ============ Deliverable ============
wb=openpyxl.Workbook()
# Sheet1 分流与SRM
ws=wb.active; ws.title='分流与SRM核查'
r=sheet_title(ws,'棉朵BloomBaby · EXP-2025-10-08~10-28 指标差异检验报告')
put_table(ws,r,['核查项','结果','判定'],
 [['计划分流','A:B=50:50','—'],
  ['实际会话分流','A组84,000 : B组84,600（占比49.75% : 50.25%）','—'],
  ['SRM检验','χ²=2.135(df=1)，期望各84,300','χ²<10.83→通过，无样本比例失衡'],
  ['流量完整性','21天日度数据齐全，无缺失日','通过'],
  ['结论','分流与SRM核查通过，数据有效','—']],
 widths=[18,66,40])

# Sheet2 主指标检验
ws=wb.create_sheet('主指标检验')
r=sheet_title(ws,'棉朵BloomBaby · 主指标检验：会话→支付转化率（两比例z检验）')
put_table(ws,r,['项目','A组-对照','B组-实验','差异/统计量'],
 [['会话数',f'{SESS_C:,}',f'{SESS_T:,}','—'],
  ['支付订单数',f'{ORD_C:,}',f'{ORD_T:,}','—'],
  ['转化率CVR',f'{pc*100:.4f}%',f'{pt*100:.4f}%',f'绝对差+{(pt-pc)*100:.4f}pp'],
  ['相对提升','—','—',f'+{rel_lift*100:.2f}%（MDE=10%）'],
  ['z统计量','—','—',f'z={z_cvr:.4f}'],
  ['p值(双侧)','—','—',f'p={pval_cvr:.4f}'],
  ['95%CI(差值)','—','—',f'[{(pt-pc-1.96*se_cvr)*100:.4f}pp, {(pt-pc+1.96*se_cvr)*100:.4f}pp]'],
  ['95%CI(相对)','—','—',f'[{(pt-pc-1.96*se_cvr)/pc*100:.2f}%, {(pt-pc+1.96*se_cvr)/pc*100:.2f}%]'],
  ['判定','—','—','统计显著(p<0.05)；相对提升8.89%<MDE10%→业务未达标']],
 widths=[20,20,20,52])

# Sheet3 次指标检验
ws=wb.create_sheet('次指标检验')
r=sheet_title(ws,'棉朵BloomBaby · 次指标检验：客单价AOV（Welch t检验）')
put_table(ws,r,['项目','A组-对照','B组-实验','差异/统计量'],
 [['支付订单数',f'{ORD_C:,}',f'{ORD_T:,}','—'],
  ['AOV均值',f'${AOV_C:.2f}',f'${AOV_T:.2f}',f'差${AOV_C-AOV_T:.2f}'],
  ['AOV标准差',f'${SD_C}',f'${SD_T}','—'],
  ['相对降幅','—','—',f'{(AOV_C-AOV_T)/AOV_C*100:.2f}%（阈值3%）'],
  ['t统计量','—','—',f't={t_aov:.4f}（df≈{df_aov:.0f}）'],
  ['p值(双侧)','—','—',f'p={pval_aov:.4f}'],
  ['95%CI(均值差)','—','—',f'[${AOV_C-AOV_T-1.96*se_aov:.2f}, ${AOV_C-AOV_T+1.96*se_aov:.2f}]'],
  ['判定','—','—','显著下降(p<0.001)；降幅5.98%>3%阈值→次指标显著劣化']],
 widths=[20,20,20,52])

# Sheet4 护栏指标检验
ws=wb.create_sheet('护栏指标检验')
r=sheet_title(ws,'棉朵BloomBaby · 护栏指标检验：退款率（两比例z检验）')
put_table(ws,r,['项目','A组-对照','B组-实验','差异/统计量'],
 [['支付订单数',f'{ORD_C:,}',f'{ORD_T:,}','—'],
  ['退款订单数',f'{REF_C}',f'{REF_T}','—'],
  ['退款率',f'{prc*100:.3f}%',f'{prt*100:.3f}%',f'绝对差+{(prt-prc)*100:.3f}pp'],
  ['相对升幅','—','—',f'+{ref_rel*100:.2f}%（阈值20%）'],
  ['z统计量','—','—',f'z={z_ref:.4f}'],
  ['p值(双侧)','—','—',f'p={pval_ref:.4f}'],
  ['判定','—','—','不显著(p=0.147)；相对升幅19.89%<20%阈值→护栏未触发劣化']],
 widths=[20,20,20,52])

# Sheet5 综合结论
ws=wb.create_sheet('综合结论与放量建议')
r=sheet_title(ws,'棉朵BloomBaby · 综合结论与放量建议')
texts=[
 '一、检验总览',
 f'SRM核查通过（χ²=2.135<10.83）；主指标CVR：A组{pc*100:.2f}% vs B组{pt*100:.2f}%，绝对差+{(pt-pc)*100:.2f}pp、相对+{rel_lift*100:.2f}%，z={z_cvr:.2f}、p={pval_cvr:.4f}→统计显著；次指标AOV：A组${AOV_C} vs B组${AOV_T}，降幅{(AOV_C-AOV_T)/AOV_C*100:.2f}%，t={t_aov:.2f}、p={pval_aov:.4f}→显著下降；护栏退款率：{prc*100:.2f}% vs {prt*100:.2f}%，z={z_ref:.2f}、p={pval_ref:.4f}→不显著。',
 '二、决策矩阵判定（TS-08）',
 '放量条件=主指标显著为正 且 相对提升≥MDE(10%) 且 次指标/护栏无显著劣化。本实验：①主指标统计显著但相对提升8.89%<MDE 10%→业务显著性不足；②次指标AOV显著下降5.98%>3%阈值→显著劣化。两项条件均不满足→判定不放量。',
 '三、放量建议：不放量，维持对照组免邮门槛$59',
 '理由：①主指标虽统计显著，但8.89%的相对提升低于预注册MDE 10%，按TS-06属"统计显著、业务未达标"；②AOV显著下降5.98%（$36.80→$34.60），门槛降低吸引更多小额订单，客单价被稀释；③退款率虽不显著（p=0.1475），但相对升幅19.89%接近20%阈值，方向偏负需关注；④会话→支付RPS虽+2.4%（$1.472→$1.507），但该口径未扣除履约与退款成本，AOV下降侵蚀毛利。',
 '四、后续建议',
 '①不放量后B组流量全部回切A组$59门槛；②若业务仍要验证低门槛，可改为阶梯免邮（如$49以下收$5运费）或$54中间档，重新立项；③退款率接近阈值，建议在下一轮实验中将退款率观察窗延长至28天。',
]
for i,t in enumerate(texts):
    c=ws.cell(r+i,1,t); c.font=TITLE_FONT if i in (0,1,2) else NOTE_FONT; c.alignment=WRAP
    ws.merge_cells(start_row=r+i,start_column=1,end_row=r+i,end_column=8)
    ws.row_dimensions[r+i].height=30 if len(t)>80 else 20

# Sheet6 口径说明
ws=wb.create_sheet('口径说明')
r=sheet_title(ws,'棉朵BloomBaby · 口径说明')
put_table(ws,r,['口径项','说明'],
 [['显著性','双侧α=0.05，p<0.05判显著（TS-01）'],
  ['比例型检验','两比例z检验合并SE；分母=会话（CVR）或订单（退款率）（TS-02）'],
  ['连续型检验','Welch t检验，不假设方差齐性；分母=支付订单（TS-03）'],
  ['SRM','χ²=Σ(O-E)²/E，df=1，χ²>10.83判失衡（TS-05）'],
  ['MDE','预注册相对提升10%；统计显著但相对提升<MDE=业务未达标（TS-06）'],
  ['劣化阈值','次指标AOV相对降幅>3%、护栏退款率相对升幅>20%判显著劣化（TS-07）'],
  ['决策','放量/不放量/终止/数据无效按TS-08矩阵判定'],
  ['数据源','附件03日度会话/订单、附件04次指标与护栏、附件05基线期']],
 widths=[16,110])
wb.save(os.path.join(DEL,'EXP-2025-10-08~10-28指标差异检验报告.xlsx'))

# ============ derived.json ============
derived={
 'sess':{'c':SESS_C,'t':SESS_T},'ord':{'c':ORD_C,'t':ORD_T},
 'pc':pc,'pt':pt,'rel_lift':rel_lift,'z_cvr':z_cvr,'p_cvr':pval_cvr,'se_cvr':se_cvr,
 'aov':{'c':AOV_C,'t':AOV_T,'sd_c':SD_C,'sd_t':SD_T,'se':se_aov,'t':t_aov,'df':df_aov,'p':pval_aov,'drop':(AOV_C-AOV_T)/AOV_C},
 'refund':{'c':prc,'t':prt,'rel':ref_rel,'z':z_ref,'p':pval_ref},
 'srm':{'chi2':chi2,'E':E},'gmv':{'c':GMV_C,'t':GMV_T},'rps':{'c':RPS_C,'t':RPS_T,'diff':(RPS_T/RPS_C-1)},
 'verdict':'不放量',
}
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('DONE')
print('CVR:',pc,pt,'lift',rel_lift,'z',z_cvr,'p',pval_cvr)
print('AOV t',t_aov,'p',pval_aov,'drop',(AOV_C-AOV_T)/AOV_C)
print('REF z',z_ref,'p',pval_ref,'rel',ref_rel)
print('SRM chi2',chi2,'RPS',RPS_C,RPS_T)
