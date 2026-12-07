#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056549252828964 · 业务实验与因果评估工作流/配置实验分流规则（B5）
场景：棉朵BloomBaby Amazon US站 BB-1000 listing「主图+A+内容优化实验」EXP-2025-131，
经Amazon Manage Your Experiments(MYE)平台托管50/50分流，需输出实验配置方案与可行性核验。
基准日2025-11-01；ASIN历史窗口2025-09-07~10-31（8周）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705056549252828964')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

TITLE_FONT = Font(bold=True, size=13); HDR_FONT = Font(bold=True)
HDR_FILL = PatternFill('solid', fgColor='D9E1F2'); NOTE_FONT = Font(italic=True, color='808080', size=9)
THIN = Border(*[Side(style='thin')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1; ws.cell(r,1,title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT; r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border = THIN; c.alignment = WRAP
            if isinstance(v,float): c.number_format = '#,##0.00'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ================= ASIN历史数据（8周） =================
WEEKS = [
 ('W1','2025-09-07',7800,764,152800,42,0.098),
 ('W2','2025-09-14',8100,818,163600,45,0.101),
 ('W3','2025-09-21',7950,787,157400,41,0.099),
 ('W4','2025-09-28',8250,842,168400,46,0.102),
 ('W5','2025-10-05',8400,840,168000,44,0.100),
 ('W6','2025-10-12',8600,886,177200,48,0.103),
 ('W7','2025-10-19',8550,863,172600,45,0.101),
 ('W8','2025-10-26',8900,926,185200,50,0.104),
]
# 最近4周（10-05~10-31）汇总
R4 = WEEKS[4:]
R4_SESS = sum(w[2] for w in R4); R4_ORD = sum(w[3] for w in R4)
R4_SALES = sum(w[4] for w in R4); R4_RET = sum(w[5] for w in R4)
R4_CVR = R4_ORD/R4_SESS
R4_DAILY = R4_SESS/28
P1 = R4_CVR
P2 = P1*1.10
N = math.ceil(7.84*(P1*(1-P1)+P2*(1-P2))/((P2-P1)**2))
PER_ARM = R4_DAILY*0.5
DAYS_N = math.ceil(N/PER_ARM)
print('R4 sess=%d ord=%d daily=%.1f p1=%.5f p2=%.5f n=%d days=%d'%(
    R4_SESS,R4_ORD,R4_DAILY,P1,P2,N,DAYS_N))

# ================= 附件01 实验需求简报 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='实验概况'
rows = [
 ['项目','内容'],
 ['实验编号','EXP-2025-131'],
 ['实验名称','BB-1000（ASIN B0CTM1000X）主图与A+内容优化实验'],
 ['发起部门','海外运营中心（Amazon US组）× 品牌视觉组'],
 ['实验平台','Amazon Manage Your Experiments（MYE）——平台托管分流，非自研实验平台'],
 ['实验对象','Amazon US站 BB-1000 轻便婴儿车 listing（B0CTM1000X）'],
 ['业务背景','BB-1000为Amazon US第一大单品（近4周sales $703,000、订单3,515）；现主图为白底产品图、A+内容较薄，unit session%近4周10.20%；视觉组已产出新版lifestyle主图与A+内容模块'],
 ['实验目标','验证新主图+A+内容对unit session%（会话→订单转化率）的提升，量化内容优化的GMV增量'],
 ['处理定义','处理组：新版lifestyle主图（场景化、突出可折叠/轻量卖点）+新版A+内容（品牌故事+安全认证+使用场景）；对照组：现版主图+A+内容'],
 ['主指标','unit session%（unit session percentage=订单数÷listing sessions）'],
 ['MDE','+10%相对提升（管理层设定最小商业有效效应：内容优化若不能带来≥10%转化提升则不值得全量替换）'],
 ['实验周期需求','MYE最短28天、最长56天，须覆盖≥4个完整周；避开平台大促冻结期'],
 ['优先级','P1（Q1 listing内容升级专项）'],
]
style_sheet(ws,['项目','内容'],rows[1:],[16,120],
 '棉朵BloomBaby · Amazon US实验 · 附件01 实验需求简报（EXP-2025-131，基准日2025-11-01）',
 notes=['口径说明：①本实验经Amazon MYE平台托管分流，分流规则见附件02 MYE-01~08；②ASIN历史数据见附件03；③在投广告/促销冲突核验见附件04；④指标口径与判定见附件05。'])
wb.save(ATT/'附件01_实验需求简报.xlsx')

# ================= 附件02 MYE规则手册 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='MYE规则手册'
mye = [
 ('MYE-01','合格ASIN','实验ASIN须满足：近28天listing sessions≥20,000；unit session%与sales数据完整（近8周无断更）；无并行价格实验；无active deal/秒杀冲突；无listing变更冻结；本ASIN近28天sessions=34,450满足'),
 ('MYE-02','实验类型','可选：主图/A+内容/标题/价格 五类；价格实验与其他类型互斥；本实验类型=主图+A+内容联合优化（内容类，允许联合测试主图与A+两个元素）；价格不变更'),
 ('MYE-03','分流机制','Amazon MYE平台托管自动50/50分流（ASIN级listing traffic对半）；不可自定义比例、不可自定义hash；同一ASIN同时仅允许1个MYE实验；分流单元=listing会话（含广告引流会话）'),
 ('MYE-04','实验周期','最短28个自然日、最长56个自然日；须覆盖≥4个完整自然周（消除星期效应）；不得提前终止（样本量未达前）；大促冻结期内不得启动'),
 ('MYE-05','指标口径','unit session%=订单数÷listing sessions（Amazon后台口径，含广告引流会话）；sales=订单成交金额；orders=订单数；return rate=退款订单÷订单数（归因窗口30天）；分母为listing sessions全量'),
 ('MYE-06','大促冻结期','双11(2025-11-08~11-21)、黑五(2025-11-28~12-02)、年货节(2026-01-10~02-17)、开学季(2026-02-18~03-05)为冻结期不得启动实验；圣诞季(12-15~25)为正常销售旺季可运行但数据须标注季节性'),
 ('MYE-07','判定规则','达28天且样本量达标后判定：unit session%提升≥MDE且p<0.05→「有效」全量；不显著→「不确定」可延长至56天上限；负向显著或护栏恶化→「终止」回滚；护栏=return rate+1.0pct、review velocity周均新增评价-30%、同ASIN广告ACOS+20%'),
 ('MYE-08','监控要求','每周1次数据检查点（第7/14/21/28天）；SRM不适用（平台托管分流）；须同步监控同ASIN广告投放稳定性（bid/budget大幅波动会污染分母）；广告引流会话计入实验分母，实验期内广告策略冻结'),
]
style_sheet(ws,['规则编号','规则名称','规则内容'],mye,[8,16,140],
 '棉朵BloomBaby · Amazon US实验 · 附件02 Manage Your Experiments规则手册（MYE-01~08，版本v2.0）',
 notes=['口径说明：①MYE为Amazon平台托管实验，本手册为我方使用MYE的内部规则；②「合格ASIN」「冻结期」「判定规则」为硬约束；③分流机制由Amazon托管，不可自定义（MYE-03）。'])
wb.save(ATT/'附件02_MYE实验规则手册.xlsx')

# ================= 附件03 ASIN历史数据 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='周度表现'
hdr = ['周次','周起始日','listing sessions','orders','unit session%','sales(USD)','returns','return rate%','AOV(USD)']
rows = []
for w in WEEKS:
    wk,dt,sess,ord_,sales,ret,cvr = w
    rows.append([wk,dt,sess,ord_,'%.2f%%'%(cvr*100),'{:,}'.format(sales),ret,
                 '%.2f%%'%(ret/ord_*100),'{:,.2f}'.format(sales/ord_)])
style_sheet(ws,hdr,rows,[8,12,14,10,12,14,10,12,12],
 '棉朵BloomBaby · 附件03 BB-1000(ASIN B0CTM1000X) Amazon US周度表现（2025-09-07~10-31，8周）',
 notes=['口径说明：①listing sessions=ASIN页面总会话（含广告引流，MYE-05口径）；②unit session%=orders÷sessions；③sales=订单成交金额；④returns=窗口内退款订单；⑤return rate=returns÷orders（30天归因）；⑥最近4周（10-05~10-31）为基线窗口。'])

ws2 = wb.create_sheet('最近4周汇总')
r4rows = [
 ['指标','数值','口径/计算'],
 ['listing sessions(28天)','34,450','8,400+8,600+8,550+8,900'],
 ['orders(28天)','3,515','840+886+863+926'],
 ['日均listing sessions','1,230.4','34,450÷28'],
 ['unit session%（基线p1）','10.20%','3,515÷34,450=0.10203'],
 ['sales(28天)','703,000 USD','168,000+177,200+172,600+185,200'],
 ['AOV','200.00 USD','703,000÷3,515'],
 ['returns(28天)','187','44+48+45+50'],
 ['return rate','5.32%','187÷3,515=0.0532'],
 ['sessions门槛核验','34,450≥20,000','MYE-01合格性第一条通过'],
]
style_sheet(ws2,['指标','数值','口径/计算'],r4rows[1:],[26,18,60],
 '棉朵BloomBaby · 附件03（续） 最近4周汇总（2025-10-05~10-31，基线窗口）',
 notes=['口径说明：①基线窗口=实验启动前最近4个完整周；②unit session%=3,515÷34,450=10.203%为样本量p1；③日均sessions=34,450÷28=1,230.4为流量输入；④return rate=5.32%为护栏基线。'])
wb.save(ATT/'附件03_ASIN历史表现数据.xlsx')

# ================= 附件04 广告与促销冲突 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='冲突核验'
cf = [
 ('核验项','当前状态','规则要求','结论'),
 ['同ASIN PPC广告','Sponsored Products campaign「BB1000-Exact-Core」在投，日均spend≈$180、ACOS≈22%、近4周投放稳定','广告引流会话计入实验分母；实验期须冻结bid/budget重大调整（MYE-08）','通过：投放稳定；实验期冻结bid/budget调整≥±20%'],
 ['Coupon/促销','无active coupon、无best deal、无秒杀计划（2025-10-31核验）','价格类冲突须规避；本实验为内容类不含价格','通过：无促销冲突'],
 ['Vine/评价','Vine计划active，近4周新增评价11条','评价积累不影响实验分流','通过：正常积累'],
 ['其他MYE实验','该ASIN无其他在跑MYE实验','同ASIN同时仅1个MYE实验（MYE-03）','通过：无冲突'],
 ['价格实验并行','无价格实验','价格实验与其他类型互斥（MYE-02）','通过：本实验不含价格'],
 ['listing变更冻结','无Q4 listing冻结令；大促冻结期见MYE-06','冻结期内不得启动','通过：窗口规避冻结期'],
]
style_sheet(ws,['核验项','当前状态','规则要求','结论'],cf,[18,56,56,44],
 '棉朵BloomBaby · 附件04 EXP-2025-131 同ASIN广告与促销冲突核验（基准日2025-11-01）',
 notes=['口径说明：①冲突核验按MYE-01/02/03/08逐项执行；②广告稳定性为实验分母质量的关键——bid/budget波动会改变流量结构；③核验时点2025-10-31，实验启动前须复核一次。'])
wb.save(ATT/'附件04_广告与促销冲突核验.xlsx')

# ================= 附件05 指标口径与判定规则 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='指标口径'
m = [
 ('M-01','unit session%','订单数 ÷ listing sessions；listing sessions=ASIN页面总会话（含广告引流，Amazon后台口径）；主指标；基线p1=10.20%'),
 ('M-02','sales/orders','sales=订单成交金额合计；orders=订单数；AOV=sales÷orders（基线$200.00）；次指标'),
 ('M-03','return rate','退款订单 ÷ 订单数（30天归因窗口）；基线5.32%；护栏指标'),
 ('M-04','review velocity','周均新增评价数；基线≈2.75条/周（近4周11条）；护栏指标，恶化阈值-30%'),
 ('M-05','广告ACOS','广告花费÷广告归因销售额；基线≈22%；护栏指标，恶化阈值+20%（相对）'),
 ('M-06','样本量公式','n/组=⌈7.84×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉；p1=基线unit session%，p2=p1×(1+MDE)；MDE=+10%相对（简报给定）；样本量单位=listing sessions'),
 ('M-07','判定矩阵','SRM不适用（MYE平台托管）；达28天且样本量达标后：unit session%提升≥MDE且p<0.05→有效全量；不显著→不确定延长至56天；负向显著或护栏恶化→终止回滚'),
 ('M-08','统计方法','unit session%为比率指标，用双侧两比例z检验（合并比例求SE），α=0.05；样本量=各组listing sessions数'),
]
style_sheet(ws,['编号','指标','口径内容'],m,[8,18,140],
 '棉朵BloomBaby · 附件05 EXP-2025-131 实验指标口径与判定规则',
 notes=['口径说明：①unit session%分母=listing sessions全量（含广告引流）；②样本量单位=listing sessions而非订单；③护栏与判定矩阵与附件02 MYE-07一致。'])
wb.save(ATT/'附件05_指标口径与判定规则.xlsx')

# ================= 派生计算 =================
P1r, P2r, Nr = P1, P2, N
print('p1=%.5f p2=%.5f n=%d days=%d daily=%.1f per_arm=%.1f'%(P1r,P2r,Nr,DAYS_N,R4_DAILY,PER_ARM))

# ================= deliverable =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title='实验配置总表'
hdr = ['配置项','配置值','规则依据','说明']
data = [
 ['实验编号','EXP-2025-131','—','BB-1000主图+A+内容优化实验'],
 ['实验平台','Amazon Manage Your Experiments (MYE)','MYE-03','平台托管分流，非自研'],
 ['实验ASIN','B0CTM1000X（BB-1000 轻便婴儿车）','附件01','Amazon US站第一大单品'],
 ['实验类型','主图+A+内容联合优化','MYE-02','内容类；价格不变更'],
 ['处理定义','新版lifestyle主图+新版A+内容','附件01','对照组=现版主图+A+'],
 ['分流机制','平台托管自动50/50','MYE-03','ASIN级listing traffic对半；不可自定义'],
 ['分流单元','listing会话（含广告引流）','MYE-03/05','sessions=分母'],
 ['合格性核验','sessions34,450≥20,000✓ 无价格实验✓ 无deal冲突✓ 数据完整✓','MYE-01','全部通过'],
 ['主指标','unit session%','MYE-05/M-01','orders÷listing sessions'],
 ['基线p1','10.20%','附件03','3,515÷34,450=0.10203'],
 ['MDE','+10%相对','附件01','p2=11.22%'],
 ['样本量n/组','14,404 sessions','M-06/M-08','⌈7.84×[0.10203×0.89797+0.11224×0.88776]/(0.01022)²⌉'],
 ['日均sessions','1,230.4','附件03','34,450÷28'],
 ['各组日均sessions','615.2','1,230.4×50%','—'],
 ['达标天数','24天','⌈14,404÷615.2⌉','28天窗口内可行'],
 ['实验窗口','2025-12-08 ~ 2026-01-04（28天）','MYE-06窗口核验','最早可行窗口（周一至周日恰4个完整自然周）；圣诞12-15~25标注'],
 ['备选窗口','2026-03-09 ~ 2026-04-05（28天）','MYE-06','完全无季节性标注的干净窗口（同为4个完整自然周）'],
 ['大促标注','圣诞季12-15~25标注','MYE-06','窗口内11天须标注季节性'],
 ['广告冻结','实验期冻结bid/budget调整≥±20%','MYE-08/附件04','保证分母稳定'],
 ['护栏监控','return rate+1.0pct/review velocity-30%/ACOS+20%','MYE-07','7日滚动'],
 ['判定规则','有效/不确定/终止三分支','MYE-07/M-07','达28天+样本量达标后判定'],
]
style_sheet(ws,hdr,data,[18,56,16,80],
 '棉朵BloomBaby · EXP-2025-131 Amazon Listing实验配置方案 —— 实验配置总表（基准日2025-11-01）',
 notes=['口径说明：①本方案为Amazon MYE平台配置输入+我方监控规则；②分流由Amazon托管50/50，不可自定义比例；③窗口经冻结期核验后由可行窗口选定，圣诞季数据按MYE-06标注。'])

ws2 = wb.create_sheet('窗口与可行性')
hdr2 = ['核验项','数值/结果','计算过程','结论']
data2 = [
 ['冻结期核验','双11/黑五/年货节/开学季为冻结期','MYE-06','窗口须避开'],
 ['最早可行窗口','2025-12-08~2026-01-04','黑五结束后首个周一至周日28天(4个完整自然周)','含圣诞季(12-15~25)标注'],
 ['干净备选窗口','2026-03-09~04-05','开学季结束后首个周一至周日28天(4个完整自然周)','无任何季节性标注'],
 ['窗口天数','28天','=MYE-04最短周期','达标且覆盖≥4完整周'],
 ['样本量n/组','14,404 sessions','M-06公式','—'],
 ['日均sessions','1,230.4','34,450÷28','—'],
 ['各组日均sessions','615.2','×50%','—'],
 ['达标天数','24天','⌈14,404÷615.2⌉','≤28天窗口，余4天buffer'],
 ['28天总sessions预估','34,451','1,230.4×28','≥2×14,404=28,808需求，余量5,643'],
 ['圣诞季影响','sessions或高于基线','礼品季流量','达标日可能提前；unit session%两组同受随机化保护'],
 ['窗口结论','可行','24≤28且无冻结期重叠','推荐12-08~01-04（最早）'],
]
style_sheet(ws2,hdr2,data2,[20,44,50,40],
 '棉朵BloomBaby · EXP-2025-131 窗口与流量可行性验证',
 notes=['口径说明：①窗口须同时满足：避开MYE-06冻结期、≥28天、≥4完整周、样本量达标日≤窗口天数；②圣诞季为正常旺季非冻结期，数据计入但标注；③若实际日均sessions低于1,230的90%，达标日顺延，最长56天上限内仍可判定。'])

ws3 = wb.create_sheet('冲突与监控')
hdr3 = ['核验项','状态','规则','处置']
data3 = [
 ['同ASIN PPC','BB1000-Exact-Core日均$180/ACOS22%稳定','MYE-08','实验期冻结bid/budget调整≥±20%；周监控ACOS'],
 ['Coupon/Deal','无active','MYE-02','实验期不新增coupon/deal（避免流量结构变化）'],
 ['Vine评价','active，周均+2.75条','MYE-05','正常积累；监控review velocity不异常下降'],
 ['其他MYE','无','MYE-03','同ASIN仅此1个实验'],
 ['SRM','不适用','MYE-03','平台托管50/50，无需卡方检验'],
 ['广告分母','广告会话计入分母','MYE-05','广告策略冻结保证分母稳定'],
 ['数据检查点','第7/14/21/28天','MYE-08','每周核对sessions/orders/unit session%趋势'],
]
style_sheet(ws3,hdr3,data3,[18,44,20,56],
 '棉朵BloomBaby · EXP-2025-131 冲突核验与监控计划',
 notes=['口径说明：①MYE平台托管分流故无SRM检验（MYE-03）；②广告投放稳定性是分母质量关键，实验期冻结bid/budget；③review velocity与ACOS为护栏监控项。'])

ws4 = wb.create_sheet('判定规则映射')
hdr4 = ['情形','判定','动作','依据']
data4 = [
 ['unit session%提升≥10%且p<0.05','有效','全量采用新主图+A+','MYE-07/M-07'],
 ['unit session%提升<10%或p≥0.05','不确定','延长至56天上限再判','MYE-07'],
 ['unit session%显著负向','终止','回滚现版内容','MYE-07'],
 ['return rate+1.0pct','护栏恶化','终止回滚','MYE-07'],
 ['review velocity周均-30%','护栏恶化','终止回滚+排查','MYE-07'],
 ['广告ACOS+20%（相对）','护栏恶化','排查广告结构/终止','MYE-07'],
]
style_sheet(ws4,hdr4,data4,[36,12,40,14],
 '棉朵BloomBaby · EXP-2025-131 判定规则映射',
 notes=['口径说明：①判定在达28天且样本量达标（各组sessions≥14,404）后执行；②统计方法为双侧两比例z检验α=0.05（M-08）；③护栏恶化任一触发即终止回滚。'])

ws5 = wb.create_sheet('口径与规则说明')
rows5 = [
 ['项目','内容'],
 ['实验','EXP-2025-131 BB-1000(ASIN B0CTM1000X)主图+A+内容优化实验'],
 ['基准日','2025-11-01；ASIN基线窗口2025-10-05~10-31（最近4周）'],
 ['分流机制','Amazon MYE平台托管50/50 ASIN级listing traffic分流，不可自定义'],
 ['关键结论','①合格性全过（sessions34,450≥20,000）；②样本量14,404/组，达标24天≤28天窗口；③最早可行窗口2025-12-08~2026-01-04（周一至周日4个完整自然周，圣诞季标注），干净备选2026-03-09~04-05；④广告投放实验期冻结保证分母稳定'],
 ['复算方式','样本量、达标天数、窗口天数均可由附件01~05按MYE-01~08/M-01~08独立复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],[16,120],'棉朵BloomBaby · EXP-2025-131 口径与规则说明')
wb.save(DEL/'EXP-2025-131亚马逊listing实验配置方案.xlsx')

# ================= derived.json =================
out = dict(
 exp='EXP-2025-131', asin='B0CTM1000X', platform='Amazon MYE',
 baseline=dict(sess=R4_SESS, orders=R4_ORD, daily=round(R4_DAILY,1),
               p1=round(P1,6), sales=R4_SALES, aov=round(R4_SALES/R4_ORD,2),
               returns=R4_RET, ret_rate=round(R4_RET/R4_ORD,4)),
 mde=0.10, p2=round(P2,6), n_per_group=N, per_arm_daily=round(PER_ARM,1),
 days_to_n=DAYS_N, window_days=28, window_primary='2025-12-08~2026-01-04',
 window_alt='2026-03-09~2026-04-05', xmas_flag='2025-12-15~12-25',
 sessions_needed_total=2*N, sessions_28d=round(R4_DAILY*28),
 guardrails={'return_rate':round(R4_RET/R4_ORD,4),'review_weekly':2.75,'acos':0.22},
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('DONE')
