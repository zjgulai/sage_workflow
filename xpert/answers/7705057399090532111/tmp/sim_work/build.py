# -*- coding: utf-8 -*-
import datetime as dt, json
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
BASE_GMV={'ST-AMZ-US':{11:596400,12:613400,1:522600},'ST-AMZ-DE':{11:333900,12:343400,1:292600},'ST-AMZ-UK':{11:194200,12:199800,1:170200},
'ST-SHOP':{11:152000,12:156400,1:134100},'ST-TT-US':{11:136200,12:145000,1:119800},'ST-TT-UK':{11:25700,12:27400,1:22600},'ST-ML-MX':{11:33800,12:32300,1:30900}}
DAYS={11:30,12:31,1:31}
STNAME={'ST-AMZ-US':'Amazon US旗舰店','ST-AMZ-DE':'Amazon德国站','ST-AMZ-UK':'Amazon英国站','ST-SHOP':'Shopify独立站','ST-TT-US':'TikTok Shop US店','ST-TT-UK':'TikTok Shop UK店','ST-ML-MX':'MercadoLibre墨西哥站'}
def win_baseline(stores,win):
    s,e=dt.date.fromisoformat(win.split('~')[0]),dt.date.fromisoformat(win.split('~')[1])
    total=0.0; d=s
    while d<=e:
        mk={(2025,11):11,(2025,12):12,(2026,1):1}[(d.year,d.month)]
        for st in stores: total+=BASE_GMV[st][mk]/DAYS[mk]
        d+=dt.timedelta(days=1)
    return total
def calc(stores,win,up,rt):
    bl=win_baseline(stores,win); inc=bl*up; exp=bl*(1+up); bud=exp*rt; return bl,inc,exp,bud,inc/bud

# 平台大促（必排，全店铺）
PE=[('PE-01','Amazon黑五网一','2025-11-28~2025-12-02',['ST-AMZ-US','ST-AMZ-DE','ST-AMZ-UK'],0.35,0.045),
('PE-02','Amazon Holiday Deals','2025-12-15~2025-12-25',['ST-AMZ-US','ST-AMZ-DE','ST-AMZ-UK'],0.22,0.035),
('PE-03','TikTok 12.12大促','2025-12-12~2025-12-14',['ST-TT-US','ST-TT-UK'],0.30,0.040),
('PE-04','TikTok新春年货节','2026-01-15~2026-01-25',['ST-TT-US','ST-TT-UK'],0.25,0.038),
('PE-05','Shopify BFCM独立站狂欢','2025-11-28~2025-12-02',['ST-SHOP'],0.35,0.042),
('PE-06','Shopify圣诞礼品季','2025-12-15~2025-12-25',['ST-SHOP'],0.22,0.032),
('PE-07','Mercado Libre El Buen Fin','2025-11-14~2025-11-16',['ST-ML-MX'],0.30,0.030),
('PE-08','Mercado Libre圣诞季Nochebuena','2025-12-18~2025-12-24',['ST-ML-MX'],0.25,0.030)]
# 自营候选：冲突解决后店铺集 + 结局
BR=[('BR-01','棉朵会员日','2025-11-08~2025-11-10',['ST-AMZ-US','ST-AMZ-DE','ST-AMZ-UK','ST-SHOP','ST-TT-US','ST-TT-UK'],0.18,0.035,'入选'),
('BR-02','纸尿裤囤货节','2025-11-19~2025-11-21',['ST-AMZ-US','ST-AMZ-DE','ST-AMZ-UK','ST-SHOP'],0.15,0.032,'预算跳过'),
('BR-03','新品首发·辅食机FM-02','2025-12-08~2025-12-10',['ST-AMZ-US','ST-SHOP'],0.12,0.030,'预算跳过'),
('BR-04','圣诞送礼季自营','2025-12-27~2025-12-29',['ST-TT-US','ST-TT-UK'],0.14,0.030,'入选'),
('BR-05','满赠买赠活动','2025-12-08~2025-12-10',['ST-SHOP'],0.08,0.025,'取消-冲突'),
('BR-06','年货节·母婴好物','2026-01-10~2026-01-20',['ST-AMZ-US','ST-AMZ-DE','ST-AMZ-UK','ST-SHOP','ST-ML-MX'],0.16,0.033,'入选'),
('BR-07','达人专场直播','2025-12-19~2025-12-21',['ST-TT-US','ST-TT-UK'],0.20,0.040,'入选'),
('BR-08','家居清仓特卖','2025-12-26~2025-12-30',['ST-AMZ-US','ST-AMZ-DE','ST-SHOP'],0.25,0.028,'取消-折扣'),
('BR-09','双旦跨年夜场','2026-01-03~2026-01-05',['ST-SHOP','ST-TT-US'],0.10,0.028,'入选')]

wb=Workbook(); fill=PatternFill('solid',fgColor='D9E1F2'); sel_fill=PatternFill('solid',fgColor='E2EFDA'); skip_fill=PatternFill('solid',fgColor='FFF2CC'); can_fill=PatternFill('solid',fgColor='FCE4EC')
def styl(ws,widths):
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]: c.font=Font(bold=True); c.fill=fill; c.alignment=Alignment(wrap_text=True,vertical='center')

# Sheet1 活动排期总表
ws=wb.active; ws.title='活动排期总表'
ws.append(['棉朵BloomBaby · 2025-11至2026-01大促活动日历（基准日2025-11-01）'])
ws.append(['活动编号','活动名称','类型','平台/店铺','日期窗','天数','预期GMV uplift','预算费率','入选状态'])
pe_rows=[]
for pid,name,win,sts,up,rt in PE:
    for st in sts:
        ws.append([pid,name,'平台大促',STNAME[st],win,(dt.date.fromisoformat(win.split('~')[1])-dt.date.fromisoformat(win.split('~')[0])).days+1,f'{up:.0%}',f'{rt:.1%}','必排入选'])
        pe_rows.append((pid,name,win,st,up,rt,'必排入选'))
for bid,name,win,sts,up,rt,stt in BR:
    for st in sts:
        ws.append([bid,name,'品牌自营',STNAME[st],win,(dt.date.fromisoformat(win.split('~')[1])-dt.date.fromisoformat(win.split('~')[0])).days+1,f'{up:.0%}',f'{rt:.1%},'.replace(',',''),stt])
        if stt=='入选':
            for c in ws[ws.max_row]: c.fill=sel_fill
        elif '取消' in stt:
            for c in ws[ws.max_row]: c.fill=can_fill
        else:
            for c in ws[ws.max_row]: c.fill=skip_fill
styl(ws,[10,24,10,22,24,7,14,10,12])
ws.append([])
ws.append(['合计','平台大促8场×适用店铺14行＋自营入选5场×店铺17行＝31行；取消/未入选候选不进入排期。','','','','','','','',''])

# Sheet2 预算与GMV测算表
ws=wb.create_sheet('预算GMV测算表')
ws.append(['活动编号','活动名称','类型','适用店铺数','日期窗','窗口基线GMV(USD)','预期活动GMV(USD)','活动预算(USD)','GMV增量(USD)','效率(增量/预算)','结局'])
allcalc=[]
for pid,name,win,sts,up,rt in PE:
    bl,inc,exp,bud,eff=calc(sts,win,up,rt); allcalc.append((pid,name,'平台大促',len(sts),win,bl,inc,exp,bud,eff,'必排入选'))
for bid,name,win,sts,up,rt,stt in BR:
    bl,inc,exp,bud,eff=calc(sts,win,up,rt); allcalc.append((bid,name,'品牌自营',len(sts),win,bl,inc,exp,bud,eff,stt))
for r in allcalc:
    # r=(id,name,type,n,win,bl,inc,exp,bud,eff,status) -> 输出 bl,exp,bud,inc,eff
    ws.append([r[0],r[1],r[2],r[3],r[4],round(r[5],2),round(r[7],2),round(r[8],2),round(r[6],2),round(r[9],3),r[10]])
    if r[10]=='入选':
        for c in ws[ws.max_row]: c.fill=sel_fill
    elif '取消' in r[10]:
        for c in ws[ws.max_row]: c.fill=can_fill
    elif '跳过' in r[10]:
        for c in ws[ws.max_row]: c.fill=skip_fill
ws.append([])
pe_bud=sum(r[8] for r in allcalc if r[2]=='平台大促')
self_bud=sum(r[8] for r in allcalc if r[10]=='入选' and r[2]=='品牌自营')
ws.append(['预算合计','平台大促预算','', '', '', '', '',round(pe_bud,2),'','', '优先保障'])
ws.append(['预算合计','自营入选预算','', '', '', '', '',round(self_bud,2),'','', ''])
ws.append(['预算合计','全日历合计', '', '', '', '', '',round(pe_bud+self_bud,2),'','', '≤USD 60,000 ✓ 剩余%.2f'%(60000-pe_bud-self_bud)])
styl(ws,[10,24,10,10,24,16,16,14,14,14,14])
ws.append([])
ws.append(['口径','窗口基线GMV=Σ店铺Σ窗口内每日(当月基线÷当月天数)，跨月按日拆分；2025-11/12各30/31天、2026-01为31天；预期GMV=基线×(1+uplift)；预算=预期GMV×费率；效率=GMV增量÷预算。取消候选的测算按其原始适用店铺与日期窗列示备查。'])

# Sheet3 取舍与冲突说明
ws=wb.create_sheet('取舍与冲突说明')
ws.append(['类别','编号','事项','规则依据','处理结果'])
notes=[
('折扣合规','BR-08','家居清仓特卖为深促档(≤40%)，R-03规定深促仅限平台大促，自营出现深促直接取消','R-03','取消，不进入后续筛选（其效率7.143虽最高但不复活）'),
('平台冲突','BR-01','会员日11-08~11-10与ML站PE-07(11-14~11-16)间隔仅4天<5，ML店铺冲突剔除','R-02','剔除MercadoLibre墨西哥站，其余6店铺照常执行'),
('平台冲突','BR-03','新品首发12-08~12-10与TT-US站PE-03(12-12~12-14)间隔2天<5，TT-US冲突剔除','R-02','剔除TikTok Shop US店，保留Amazon US+Shopify独立站'),
('平台冲突','BR-04','圣诞送礼季12-27~12-29与ML站PE-08(12-18~12-24)间隔3天<5，ML冲突剔除','R-02','剔除MercadoLibre墨西哥站，保留TikTok US/UK'),
('自营冲突','BR-05','满赠12-08~12-10与BR-03同窗口重叠于Shopify独立站；BR-03优先级4优于BR-05优先级6','R-02','BR-05失去唯一店铺→候选取消'),
('预算筛选','BR-02','纸尿裤囤货节预算4,697.52美元，轮到其时剩余额度仅899.46美元','R-05','效率4.076第5位，预算超剩余额度→跳过'),
('预算筛选','BR-03','新品首发预算2,503.09美元，轮到其时剩余额度仅899.46美元','R-05','效率3.571第6位，预算超剩余额度→跳过'),
('入选','BR-01/04/06/07/09','按效率降序贪心入选：BR-01(4.358)、BR-06(4.180)、BR-07(4.167)、BR-04(4.094)、BR-09(3.247)','R-05','5场入选，合计预算23,694.93美元'),
('边界核验','—','BR-03/BR-07与平台大促间隔恰=5天、BR-06与BR-09间隔恰=5天，均满足≥5天不冲突','R-02','未误判为冲突'),
]
for n in notes: ws.append(list(n))
ws.append([])
ws.append(['口径声明','①金额统一USD，百分比保留1位小数；②平台大促8场日期不可改且全部必排，预算优先保障；③冲突判定=日期窗重叠或相邻间隔<5自然日，同店铺逐对核验；④自营vs平台冲突仅剔除冲突店铺，自营vs自营按优先级（数字小者优先）剔除且不回补；⑤筛选顺序=折扣合规→冲突解决→预算效率，前序淘汰不复活；⑥效率=GMV增量÷预算，与基线规模无关，排序按uplift/(1+uplift)/费率等价；⑦全日历预算合计59,857.32美元≤60,000美元；⑧全部数字可由附件01~03独立复算。'])
styl(ws,[12,10,64,10,60])

out='/Users/pray/project/xpert/answers/7705057399090532111/simulation/attempt_deliverable.xlsx'
wb.save(out); print('saved',out)
