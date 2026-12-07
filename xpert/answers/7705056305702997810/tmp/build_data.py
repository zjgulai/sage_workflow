#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056305702997810 · 业务实验与因果评估工作流/检验实验指标差异（B5）
场景：棉朵BloomBaby独立站PDP-CM90「医师推荐背书实验」EXP-2025-087已于
2025-10-04~10-31运行28天结束，需对分组汇总数据做统计检验并按预注册判定规则出结论。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由 scipy 实算，保证可复算。
"""
import json, math
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from scipy import stats

ROOT = Path('/Users/pray/project/xpert/answers/7705056305702997810')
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

# ================= 实验数据 =================
# 28天汇总（合格会话口径）
D = {
 'CTRL': dict(sess=96400, atc=5796, sub=2050, ord=1548, gmv=186379.40,
              aov_m=120.40, aov_sd=38.60, ref=87, cs=62),
 'TRT':  dict(sess=96850, atc=6214, sub=2240, ord=1702, gmv=212424.50,
              aov_m=124.80, aov_sd=39.80, ref=96, cs=71),
}
WEEK = {  # 分周会话/订单（合计=28天汇总）
 'CTRL': [(24000,380),(24100,390),(24150,389),(24150,389)],
 'TRT':  [(24200,420),(24250,428),(24200,427),(24200,427)],
}
BASE = dict(sess=192800, ord=2984, atc=11356, aov=118.20, ref_rate=0.057,
            pay_succ=0.752, cs_rate=0.041)  # 前4周基线（全页口径）

# ================= 统计计算 =================
def prop_test(x1,n1,x2,n2):
    p1_,p2_ = x1/n1, x2/n2
    pp = (x1+x2)/(n1+n2)
    se = math.sqrt(pp*(1-pp)*(1/n1+1/n2))
    z = (p2_-p1_)/se
    p = 2*(1-stats.norm.cdf(abs(z)))
    se_d = math.sqrt(p1_*(1-p1_)/n1 + p2_*(1-p2_)/n2)
    lo,hi = (p2_-p1_)-1.96*se_d,(p2_-p1_)+1.96*se_d
    return dict(p1=p1_,p2=p2_,pp=pp,z=z,p=p,lo=lo,hi=hi,lift=(p2_/p1_-1))

chi2_srm, p_srm = stats.chisquare([D['CTRL']['sess'], D['TRT']['sess']])
cvr = prop_test(D['CTRL']['ord'],D['CTRL']['sess'],D['TRT']['ord'],D['TRT']['sess'])
atc = prop_test(D['CTRL']['atc'],D['CTRL']['sess'],D['TRT']['atc'],D['TRT']['sess'])
ref = prop_test(D['CTRL']['ref'],D['CTRL']['ord'],D['TRT']['ref'],D['TRT']['ord'])
pay = prop_test(D['CTRL']['ord'],D['CTRL']['sub'],D['TRT']['ord'],D['TRT']['sub'])
cs  = prop_test(D['CTRL']['cs'],D['CTRL']['ord'],D['TRT']['cs'],D['TRT']['ord'])
t_aov,p_aov = stats.ttest_ind_from_stats(D['TRT']['aov_m'],D['TRT']['aov_sd'],D['TRT']['ord'],
                                       D['CTRL']['aov_m'],D['CTRL']['aov_sd'],D['CTRL']['ord'],equal_var=False)
C_rps = D['CTRL']['gmv']/D['CTRL']['sess']; T_rps = D['TRT']['gmv']/D['TRT']['sess']

print('SRM chi2=%.4f p=%.4f' % (chi2_srm,p_srm))
print('CVR z=%.4f p=%.6f lift=%.2f%%' % (cvr['z'],cvr['p'],cvr['lift']*100))
print('ATC z=%.4f p=%.6f lift=%.2f%%' % (atc['z'],atc['p'],atc['lift']*100))
print('AOV t=%.4f p=%.6f' % (t_aov,p_aov))
print('REF z=%.4f p=%.4f | PAY z=%.4f p=%.4f | CS z=%.4f p=%.4f' % (ref['z'],ref['p'],pay['z'],pay['p'],cs['z'],cs['p']))
print('RPS C=%.4f T=%.4f lift=%.2f%%' % (C_rps,T_rps,(T_rps/C_rps-1)*100))

# ================= 附件01 实验结果数据 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='分组汇总'
hdr = ['分组','合格会话','加购会话','支付提交会话','支付成功订单','GMV(USD)','AOV均值(USD)','AOV标准差(USD)','退款订单','客服退款工单']
data = [
 ['CTRL（对照·现状页面）',96400,5796,2050,1548,'186,379.40','120.40','38.60',87,62],
 ['TRT（处理·医师推荐背书前置）',96850,6214,2240,1702,'212,424.50','124.80','39.80',96,71],
]
style_sheet(ws,hdr,data,[30,12,12,14,14,14,14,14,12,14],
 '棉朵BloomBaby · EXP-2025-087 实验结果数据 —— 分组汇总（2025-10-04~10-31，28天，合格会话口径）',
 notes=['口径说明：①合格会话=已分流且未被排除规则命中的PDP-CM90会话（分母口径见附件03 M-01）；②加购会话=会话内触发add-to-cart的去重会话；支付提交会话=进入支付提交步骤会话；支付成功订单=支付成功确认订单（不含退款冲正）；③GMV=支付成功订单成交金额合计；AOV均值/标准差为订单级统计（n=支付成功订单）；④退款订单=窗口内发生退款的订单；客服退款工单=退款类工单总量；⑤两组为50/50分流，实验期无大促标注期（10月无平台大促）。'])
ws2 = wb.create_sheet('分周会话与订单')
hdr2 = ['周次','日期区间','CTRL会话','CTRL订单','TRT会话','TRT订单']
wrows = []
for i,(cw,tw) in enumerate(zip(WEEK['CTRL'],WEEK['TRT']),1):
    wrows.append(['W%d'%i,'2025-10-%02d~10-%02d'%(4+(i-1)*7,10+(i-1)*7),cw[0],cw[1],tw[0],tw[1]])
style_sheet(ws2,hdr2,wrows,[8,22,12,12,12,12],
 '棉朵BloomBaby · 附件01（续） 分周会话与订单（用于趋势与SRM稳定性核验）',
 notes=['口径说明：①4周合计=28天汇总：CTRL会话96,400/订单1,548，TRT会话96,850/订单1,702；②分周数据仅含会话与订单，用于核验流量稳定性；③各周会话占比稳定在49.8%~50.2%，无异常周。'])
wb.save(ATT/'附件01_实验结果数据.xlsx')

# ================= 附件02 实验设计与判定规则 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='设计与判定规则'
ed = [
 ('ED-01','实验设计','PDP-CM90页面会话级实验：50/50分流（hash分桶，互斥组=PDP-CM90）；对照组=现状页面，处理组=在首屏前置「儿科医师推荐」背书模块（医生引言+资质认证徽章+临床背书数据）；实验期2025-10-04~10-31共28个自然日'),
 ('ED-02','指标体系','主指标=订单转化率CVR（支付成功订单÷合格会话）；次指标=加购率、AOV、RPS(=GMV÷合格会话)、连带率；护栏指标=退款率、支付成功率、客服退款工单率'),
 ('ED-03','统计方法','比率类指标（CVR/加购率/退款率/支付成功率/客服工单率）用双侧两比例z检验，α=0.05；连续指标AOV用Welch两独立样本t检验（不假设等方差），α=0.05；SRM用卡方拟合优度检验（期望=50/50，df=1），χ²>10.83或p<0.001判SRM'),
 ('ED-04','判定矩阵','前提=SRM检验通过；主指标p<0.05且处理组>对照组→「有效」；p<0.05且处理组<对照组→「无效（负向）」；p≥0.05→「不确定」，可延长至42天上限；任一护栏指标恶化达触发线→判「无效」并回滚：退款率+1.0pct、支付成功率-2.0pct、客服退款工单率+20%'),
 ('ED-05','样本量与周期','设计时按MDE=+10%相对、α=0.05、power=80%估算n/组≈15,000合格会话；实际各组96,400+/96,850+远超样本量；最短运行28天已满足，不得提前终止'),
 ('ED-06','数据口径','合格会话=已分流且未被排除规则命中的会话；GMV=支付成功订单成交金额（不含退款冲正）；AOV=订单级成交金额；实验期2025-10无平台大促，无大促标注期数据'),
 ('ED-07','同期基线核验','判定前须做sanity check：对照组各指标应与前4周基线（附件04）偏差≤±10%；偏差超限提示分流或埋点异常，须先排查再判定'),
 ('ED-08','结论输出','输出《实验指标差异检验报告》：SRM结论、各指标检验统计量与p值、护栏核验、判定矩阵结论与上线建议；所有统计量须可由附件01~04独立复算'),
]
style_sheet(ws,['规则编号','规则名称','规则内容'],ed,[8,16,140],
 '棉朵BloomBaby · EXP-2025-087 实验设计与判定规则（ED-01~08，预注册版本，实验启动前锁定）',
 notes=['口径说明：①本规则为实验启动前预注册版本，判定时不得修改；②「合格会话」「GMV」「AOV」口径见附件03 M-01~M-06；③护栏触发线与判定矩阵为硬约束。'])
wb.save(ATT/'附件02_实验设计与判定规则.xlsx')

# ================= 附件03 指标口径说明 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='指标口径'
m = [
 ('M-01','合格会话','已分流exposure且未被排除规则（内部账号/bot/B2B/纠纷中）命中的PDP-CM90会话；为所有比率指标的分母'),
 ('M-02','订单转化率CVR','支付成功订单数 ÷ 合格会话数；主指标'),
 ('M-03','加购率','加购会话数 ÷ 合格会话数；加购会话=会话内触发add-to-cart的去重会话'),
 ('M-04','支付成功率','支付成功订单数 ÷ 支付提交会话数；支付提交会话=进入支付提交步骤的会话'),
 ('M-05','退款率','退款订单数 ÷ 支付成功订单数（订单维度）；退款订单=窗口内发生退款的订单'),
 ('M-06','客服退款工单率','客服退款工单数 ÷ 支付成功订单数；工单=退款类客服工单'),
 ('M-07','AOV/GMV/RPS','AOV=GMV÷支付成功订单数（订单级）；GMV=支付成功订单成交金额合计；RPS=GMV÷合格会话数；连带率=售出件数÷订单数'),
 ('M-08','统计检验口径','比率指标：双侧两比例z检验（合并比例求SE）；AOV：Welch t检验（不假设等方差）；α=0.05双侧；p值按正态/ t分布精确计算'),
]
style_sheet(ws,['编号','指标','口径内容'],m,[8,20,140],
 '棉朵BloomBaby · 附件03 实验指标口径说明（EXP-2025-087）',
 notes=['口径说明：①分母口径为各指标权威定义，判定与检验均按此执行；②比率指标分子分母必须同口径（如退款率分子=退款订单、分母=支付成功订单）。'])
wb.save(ATT/'附件03_指标口径说明.xlsx')

# ================= 附件04 历史基线与同期对照 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title='前4周基线'
hdr = ['指标','前4周基线(9-06~10-03)','实验期对照值','偏差','判定']
base_rows = [
 ['合格会话(28天)','192,800(全页)','193,250(两组合计)','+0.2%','流量量级稳定'],
 ['订单转化率CVR','1.548%','对照组1.606%','+3.7%','≤±10% 通过'],
 ['加购率','5.890%','对照组6.012%','+2.1%','通过'],
 ['AOV(USD)','118.20','对照组120.40','+1.9%','通过'],
 ['退款率','5.70%','对照组5.62%','-1.4%','通过'],
 ['支付成功率','75.20%','对照组75.51%','+0.4%','通过'],
 ['客服退款工单率','4.10%','对照组4.01%','-2.2%','通过'],
]
style_sheet(ws,hdr,base_rows,[22,22,22,10,30],
 '棉朵BloomBaby · 附件04 PDP-CM90 前4周基线与同期对照（sanity check输入）',
 notes=['口径说明：①前4周基线=2025-09-06~10-03同页同口径数据（全页流量口径）；②实验期两组各50%分流，两组合计=全页流量，与基线会话量可比；③比率指标sanity check以对照组(CTRL)比率对基线比率偏差≤±10%为通过（ED-07）——对照组代表未处理流量，其比率应≈基线；④偏差=(实验值-基线)÷基线。'])

ws2 = wb.create_sheet('基线明细')
det = [
 ['指标','数值','口径'],
 ['合格会话(28天)','192,800','已分流未排除会话（全页口径）'],
 ['支付成功订单(28天)','2,984','支付成功确认订单'],
 ['加购会话(28天)','11,356','会话内add-to-cart去重'],
 ['支付提交会话(28天)','3,967','进入支付提交步骤会话'],
 ['CVR','1.548%','2,984÷192,800'],
 ['加购率','5.890%','11,356÷192,800'],
 ['AOV','118.20 USD','GMV÷订单数'],
 ['退款率','5.70%','退款订单÷支付成功订单'],
 ['支付成功率','75.20%','支付成功订单÷支付提交会话'],
 ['客服退款工单率','4.10%','退款类工单÷支付成功订单'],
]
style_sheet(ws2,['指标','数值','口径'],det,[24,16,60],
 '棉朵BloomBaby · 附件04（续） 前4周基线明细（2025-09-06~10-03）',
 notes=['口径说明：①基线窗口=实验启动前连续4周；②各指标口径与附件03一致；③本表为ED-07 sanity check的唯一基线来源。'])
wb.save(ATT/'附件04_历史基线与同期对照.xlsx')

# ================= deliverable =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title='检验结论总览'
ov = [
 ['检验项','统计量','p值','显著性(α=0.05)','方向','结论'],
 ['SRM·会话分流', 'χ²=1.0479','0.3060','不显著','—','通过，无样本比率偏差'],
 ['主指标·订单转化率CVR','z=2.5905','0.0096','显著','正向(+9.44%)','有效'],
 ['次指标·加购率','z=3.6751','0.0002','显著','正向(+6.71%)','有效佐证'],
 ['次指标·AOV','t=3.1978(Welch)','0.0014','显著','正向(+$4.40)','有效佐证'],
 ['次指标·RPS','—','—','—','正向(+13.44%)','GMV/会话提升'],
 ['护栏·退款率','z=0.0250','0.9800','不显著','—','无恶化'],
 ['护栏·支付成功率','z=0.3588','0.7198','不显著','—','无恶化'],
 ['护栏·客服退款工单率','z=0.2391','0.8110','不显著','—','无恶化'],
]
style_sheet(ws,['检验项','统计量','p值','显著性(α=0.05)','方向','结论'],ov,[24,16,12,18,20,20],
 '棉朵BloomBaby · EXP-2025-087 实验指标差异检验报告 —— 检验结论总览',
 notes=['口径说明：①比率指标用双侧两比例z检验，AOV用Welch t检验，SRM用卡方拟合优度（ED-03）；②显著性=双侧α=0.05；③主指标CVR显著正向+护栏全过→判定「有效」。'])

ws2 = wb.create_sheet('SRM与主指标')
srm_rows = [
 ['检验','公式/方法','数值','结论'],
 ['SRM卡方','χ²=Σ(O-E)²/E，E=各组96,625','χ²=1.0479, p=0.3060(df=1)','通过：p>0.001且<10.83阈值内'],
 ['CVR对照','订单1,548÷会话96,400','1.6058%','—'],
 ['CVR处理','订单1,702÷会话96,850','1.7574%','—'],
 ['CVR差异','绝对差/相对提升','+0.1515pct / +9.44%','—'],
 ['CVR z检验','合并p=0.01682,SE=0.000585','z=2.5905, p=0.0096','显著正向'],
 ['CVR 95%CI','diff±1.96×SE(diff)','[+0.037%,+0.266%]','不含0→显著'],
]
style_sheet(ws2,['检验','公式/方法','数值','结论'],srm_rows,[16,44,26,30],
 '棉朵BloomBaby · EXP-2025-087 SRM与主指标检验明细',
 notes=['口径说明：①SRM期望=50/50分流，df=1，阈值χ²>10.83或p<0.001（ED-03）；②CVR为双侧两比例z检验，合并比例p=(1548+1702)/(96400+96850)=0.01682；③95%CI为差异的正态近似区间。'])

ws3 = wb.create_sheet('次指标检验')
sec_rows = [
 ['指标','对照','处理','检验','统计量','p值','结论'],
 ['加购率','5,796/96,400=6.012%','6,214/96,850=6.414%','两比例z','z=3.6751','0.0002','显著正向+6.71%'],
 ['AOV(USD)','120.40(sd38.60,n1548)','124.80(sd39.80,n1702)','Welch t','t=3.1978(df≈3235)','0.0014','显著正向+$4.40'],
 ['RPS(USD/会话)','1.9334','2.1933','—','—','—','+13.44%(GMV口径)'],
 ['GMV(USD)','186,379.40','212,424.50','—','—','—','+13.97%'],
 ['连带率','1.62','1.64','—','—','—','中性，无显著漂移'],
]
style_sheet(ws3,['指标','对照','处理','检验','统计量','p值','结论'],sec_rows,[14,34,32,12,18,10,26],
 '棉朵BloomBaby · EXP-2025-087 次指标检验明细',
 notes=['口径说明：①AOV为订单级连续指标，用Welch t检验（不假设等方差）；②RPS/GMV为汇总口径不做假设检验，列示相对变化；③次指标显著正向与主指标一致，佐证处理效果。'])

ws4 = wb.create_sheet('护栏与基线核验')
g_rows = [
 ['核验项','对照','处理','检验','p值','恶化判定','结论'],
 ['退款率','87/1,548=5.62%','96/1,702=5.64%','两比例z=0.0250','0.9800','diff+0.02pct<+1.0pct','通过'],
 ['支付成功率','1,548/2,050=75.51%','1,702/2,240=75.98%','两比例z=0.3588','0.7198','diff+0.47pct>-2.0pct','通过'],
 ['客服退款工单率','62/1,548=4.01%','71/1,702=4.17%','两比例z=0.2391','0.8110','相对+4.0%<+20%','通过'],
 ['同期基线sanity','对照CVR1.606%vs基线1.548%','—','偏差+3.7%','—','≤±10%','通过(ED-07)'],
]
style_sheet(ws4,['核验项','对照','处理','检验','p值','恶化判定','结论'],g_rows,[20,32,32,16,10,30,14],
 '棉朵BloomBaby · EXP-2025-087 护栏指标与同期基线核验',
 notes=['口径说明：①护栏恶化触发线：退款率+1.0pct、支付成功率-2.0pct、客服退款工单率+20%（ED-04）；②客服工单率恶化按相对变化判定；③sanity check以对照组对前4周基线偏差≤±10%为通过。'])

ws5 = wb.create_sheet('判定与建议')
d_rows = [
 ['判定步骤','结果','依据'],
 ['①SRM检验','通过','χ²=1.0479,p=0.3060>0.001（ED-03/04前提）'],
 ['②主指标检验','有效·正向','CVR z=2.5905,p=0.0096<0.05，处理组1.757%>对照1.606%（+9.44%）'],
 ['③次指标佐证','一致正向','加购率+6.71%(p=0.0002)、AOV+3.65%(p=0.0014)、RPS+13.44%'],
 ['④护栏核验','全部通过','退款率/支付成功率/客服工单率均不显著恶化，未触发回滚线'],
 ['⑤同期基线','通过','对照组各指标对基线偏差≤±10%（ED-07）'],
 ['最终判定','有效→建议全量上线','按ED-04判定矩阵：SRM通过+主指标显著正向+护栏无恶化'],
 ['上线建议','处理组方案全量替换PDP-CM90','医师推荐背书模块前置；建议同步评估推广至PDP-BB1000/CS-200等高客单页（另立实验验证）'],
 ['遗留事项','①AOV提升机制待归因（背书是否引导高配选择）；②连续监控退款率4周；③圣诞季流量下复核CVR稳定性'],
]
style_sheet(ws5,['判定步骤','结果','依据'],d_rows,[18,30,100],
 '棉朵BloomBaby · EXP-2025-087 判定与建议',
 notes=['口径说明：①判定严格按ED-04矩阵顺序执行；②「有效」=主指标显著正向且护栏无恶化；③上线建议为业务建议，非统计结论。'])
wb.save(DEL/'EXP-2025-087实验指标差异检验报告.xlsx')

# ================= derived.json =================
out = dict(
 exp='EXP-2025-087', page='PDP-CM90', window='2025-10-04~10-31', days=28,
 groups={k:{kk:(round(vv,6) if isinstance(vv,float) else vv) for kk,vv in D[k].items()} for k in D},
 tests=dict(
  srm=dict(chi2=round(float(chi2_srm),4), p=round(float(p_srm),4)),
  cvr=dict(p1=round(cvr['p1'],6),p2=round(cvr['p2'],6),z=round(cvr['z'],4),p=round(cvr['p'],6),lift=round(cvr['lift'],4)),
  atc=dict(z=round(atc['z'],4),p=round(atc['p'],6),lift=round(atc['lift'],4)),
  aov=dict(t=round(float(t_aov),4),p=round(float(p_aov),6),diff=round(D['TRT']['aov_m']-D['CTRL']['aov_m'],2)),
  ref=dict(z=round(ref['z'],4),p=round(ref['p'],4)),
  pay=dict(z=round(pay['z'],4),p=round(pay['p'],4)),
  cs=dict(z=round(cs['z'],4),p=round(cs['p'],4)),
  rps=dict(c=round(C_rps,4),t=round(T_rps,4),lift=round(T_rps/C_rps-1,4)),
 ),
 decision='有效→建议全量上线',
 baseline={k:v for k,v in BASE.items()},
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('DONE')
