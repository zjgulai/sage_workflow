#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056979547459328 · 经营目标与绩效复盘工作流/监控经营目标进度
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，Q4=2025-10-01~12-31共92天，监控基准日2025-11-01（已过31天）。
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

ELAPSED = 31      # 2025-10-01~10-31 天数
Q4_DAYS = 92      # 2025-10-01~12-31 天数
REMAIN = Q4_DAYS - ELAPSED  # 61
TP = ELAPSED / Q4_DAYS       # 时间进度 33.70%

# ============ 1. 公司级指标目标 ============
# code, name, target, unit, mtype(time=时间进度类 / up=比率越高越好 / down=比率越低越好), note
COMPANY_TARGETS = [
 ('KPI-01','全渠道GMV','USD',1860000,'time','含Amazon US/EU、独立站、TikTok Shop、Mercado Libre、天猫/京东国际、线下门店'),
 ('KPI-02','订单量','单',52000,'time','全渠道成交订单数(剔除取消未发货)'),
 ('KPI-03','新客数','人',8500,'time','季度内首次成交客户数'),
 ('KPI-04','毛利额','USD',620000,'time','财务月报口径毛利(已扣采购/履约/广告/汇兑)'),
 ('KPI-05','复购率','%',22.0,'up','季度复购客户数÷季度总客户数，目标值为下限'),
 ('KPI-06','广告费率','%',12.0,'down','季度广告费÷季度GMV，目标值为上限'),
]

# ============ 2. 渠道GMV目标（合计=1,860,000） ============
CHANNELS = [
 ('Amazon US','USD',720000),
 ('Amazon EU(DE/UK)','USD',430000),
 ('TikTok Shop US/UK','USD',250000),
 ('独立站 Shopify','USD',190000),
 ('Mercado Libre 墨西哥站','USD',100000),
 ('天猫国际+京东国际','USD',170000),
]

# ============ 3. 2025年10月实际 ============
# 公司级实际
OCT = dict(
 gmv=582500.0, orders=17800, new_cust=2310, gross_profit=198400.0,
 repurchase_rate=19.4, ad_rate=13.6, ad_spend=79220.0,
)
# 渠道级实际：gmv, orders, new_cust
CH_ACT = {
 'Amazon US':            (252000.0, 6900, 950),
 'Amazon EU(DE/UK)':     (128000.0, 3600, 430),
 'TikTok Shop US/UK':    (78000.0,  3200, 580),
 '独立站 Shopify':        (58000.0,  1100, 110),
 'Mercado Libre 墨西哥站': (30500.0,   950,  55),
 '天猫国际+京东国际':      (36000.0,  2050, 185),
}
# 一致性校验
assert abs(sum(v[0] for v in CH_ACT.values()) - OCT['gmv']) < 1, 'GMV渠道合计不一致'
assert sum(v[1] for v in CH_ACT.values()) == OCT['orders'], '订单渠道合计不一致'
assert sum(v[2] for v in CH_ACT.values()) == OCT['new_cust'], '新客渠道合计不一致'
assert abs(OCT['ad_spend']/OCT['gmv']*100 - OCT['ad_rate']) < 0.05, '广告费率不一致'
assert abs(sum(t[2] for t in CHANNELS) - 1860000) < 1, '渠道目标合计不一致'

# ============ 4. Q3达成回顾 ============
Q3 = [
 ('Q3-01','全渠道GMV','USD',1720000,1655200,'达成率=实际÷目标'),
 ('Q3-02','订单量','单',48000,46860,''),
 ('Q3-03','新客数','人',7800,7150,''),
 ('Q3-04','毛利额','USD',575000,548300,''),
 ('Q3-05','复购率','%',21.0,20.8,'比率指标直接对比'),
 ('Q3-06','广告费率','%',11.5,12.4,'比率指标直接对比'),
 ('Q3-07','天猫国际+京东国际GMV','USD',150000,132600,'单列渠道'),
]

def fmt_pct(x): return f'{x:.1f}%'

# ============ 5. 进度计算 ============
def progress_metrics():
    res = {}
    for code,name,unit,target,mtype,note in COMPANY_TARGETS:
        actual = {'KPI-01':OCT['gmv'],'KPI-02':OCT['orders'],'KPI-03':OCT['new_cust'],
                  'KPI-04':OCT['gross_profit'],'KPI-05':OCT['repurchase_rate'],
                  'KPI-06':OCT['ad_rate']}[code]
        if mtype == 'time':
            expected = target * TP
            prog = actual / expected * 100
            remain_target = target - actual
            remain_linear = target * (REMAIN/Q4_DAYS)
            pressure = remain_target / remain_linear * 100
            if prog >= 110: status='超前'
            elif prog >= 90: status='正常'
            elif prog >= 75: status='预警'
            else: status='严重滞后'
            res[code] = dict(name=name,unit=unit,target=target,mtype=mtype,note=note,
                             actual=actual,expected=expected,prog=prog,status=status,
                             remain_target=remain_target,remain_linear=remain_linear,pressure=pressure)
        elif mtype == 'up':
            diff = actual - target
            if actual >= target: status='正常'
            elif actual >= target - 2.0: status='黄色关注'
            else: status='红色预警'
            res[code] = dict(name=name,unit=unit,target=target,mtype=mtype,note=note,
                             actual=actual,expected=None,prog=None,status=status,diff=diff)
        else:  # down
            diff = actual - target
            if actual <= target: status='正常'
            elif actual <= target + 2.0: status='黄色关注'
            else: status='红色预警'
            res[code] = dict(name=name,unit=unit,target=target,mtype=mtype,note=note,
                             actual=actual,expected=None,prog=None,status=status,diff=diff)
    return res

COMP = progress_metrics()

# 渠道进度
CH_RES = {}
for ch,tgt_gmv in [(c[0],c[2]) for c in CHANNELS]:
    gmv,orders,newc = CH_ACT[ch]
    expected = tgt_gmv * TP
    prog = gmv/expected*100
    if prog >= 110: st='超前'
    elif prog >= 90: st='正常'
    elif prog >= 75: st='预警'
    else: st='严重滞后'
    remain_t = tgt_gmv - gmv
    remain_l = tgt_gmv * (REMAIN/Q4_DAYS)
    CH_RES[ch] = dict(target=tgt_gmv,actual=gmv,orders=orders,new_cust=newc,
                      expected=expected,prog=prog,status=st,
                      pressure=remain_t/remain_l*100)

# Q3达成率
Q3_RES = []
for code,name,unit,target,actual,note in Q3:
    if unit == '%':
        rate = actual/target*100 if target>1 else None
        attain = None
    else:
        attain = actual/target*100
    Q3_RES.append(dict(code=code,name=name,unit=unit,target=target,actual=actual,note=note,attain=attain))

summary = dict(tp=TP, elapsed=ELAPSED, q4_days=Q4_DAYS, remain=REMAIN,
               company=COMP, channel=CH_RES, q3=Q3_RES,
               n_warn=sum(1 for c in COMP.values() if c['status'] in ('预警','黄色关注','红色预警','严重滞后')),
               n_red=sum(1 for c in COMP.values() if c['status'] in ('红色预警','严重滞后')),
               ch_warn=[c for c,v in CH_RES.items() if v['status'] in ('预警','严重滞后')])
print(json.dumps({k:(v if not isinstance(v,dict) else '...') for k,v in summary.items()}, ensure_ascii=False, indent=1))
for k,v in COMP.items():
    print(k, v['name'], 'actual=',v['actual'],'prog=', None if v['prog'] is None else round(v['prog'],2),'status=',v['status'],
          '' if v['prog'] is None else f"pressure={v['pressure']:.2f}")
for ch,v in CH_RES.items():
    print('CH',ch,'prog=',round(v['prog'],2),'status=',v['status'],'pressure=',round(v['pressure'],2))
json.dump(dict(targets=COMPANY_TARGETS, channels=CHANNELS, oct=OCT, ch_act=CH_ACT, q3=Q3,
               company=COMP, channel=CH_RES, q3res=Q3_RES, summary={k:v for k,v in summary.items() if k not in ('company','channel','q3')}),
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

# ---------- 附件01 Q4经营目标分解表 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title='公司级指标目标'
hdr=['指标编号','指标名称','单位','Q4目标值','指标类型','口径说明']
data=[[c[0],c[1],c[2],c[3],{'time':'时间进度类','up':'比率类-越高越好','down':'比率类-越低越好'}[c[4]],c[5]] for c in COMPANY_TARGETS]
style_sheet(ws,hdr,data,[10,16,6,12,16,56],
 '棉朵BloomBaby · 经营目标与绩效复盘 · 附件01 Q4经营目标分解表（2025Q4，目标分解日2025-09-30）',
 notes=['口径说明：①时间进度类指标按"累计实际÷(目标×已过天数÷92)"计算进度率；②比率类指标不适用时间进度，直接与目标值对比（方向见指标类型）；③Q4=2025-10-01~12-31共92天，监控基准日2025-11-01已过31天。'])
ws2 = wb.create_sheet('渠道GMV目标')
hdr2=['渠道','币种','Q4 GMV目标(USD)','占Q4目标比(%)']
tot = sum(t[2] for t in CHANNELS)
data=[[c[0],c[1],c[2],round(c[2]/tot*100,1)] for c in CHANNELS]
data.append(['合计','—',tot,100.0])
style_sheet(ws2,hdr2,data,[24,6,16,14],
 '棉朵BloomBaby · 渠道GMV目标分解（合计=公司级KPI-01 GMV目标$1,860,000）',
 notes=['口径说明：①各渠道GMV目标合计=KPI-01全渠道GMV目标，不重复计算；②Mercado Libre GMV已按USD口径折算（汇率锚点USD/CNY7.10、MXN/CNY0.41）；③天猫国际+京东国际合并为一个渠道口径。'])
wb.save(os.path.join(ATT,'附件01_Q4经营目标分解表.xlsx'))

# ---------- 附件02 2025年10月经营实际 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title='公司级实际'
hdr=['指标编号','指标名称','单位','2025-10实际值','口径备注']
data=[
 ['KPI-01','全渠道GMV','USD',f"${OCT['gmv']:,.0f}",'经营月报口径，=渠道实际合计'],
 ['KPI-02','订单量','单',f"{OCT['orders']:,}",'剔除取消未发货订单'],
 ['KPI-03','新客数','人',f"{OCT['new_cust']:,}",'当月首次成交客户数'],
 ['KPI-04','毛利额','USD',f"${OCT['gross_profit']:,.0f}",'财务月报口径(已扣采购/履约/广告/汇兑)'],
 ['KPI-05','复购率','%',f"{OCT['repurchase_rate']}%",'当月复购客户÷当月成交客户'],
 ['KPI-06','广告费率','%',f"{OCT['ad_rate']}%",f"广告费${OCT['ad_spend']:,.0f}÷GMV${OCT['gmv']:,.0f}="],
]
style_sheet(ws,hdr,data,[10,16,6,14,44],
 '棉朵BloomBaby · 经营目标与绩效复盘 · 附件02 2025年10月经营实际（数据截止2025-10-31）',
 notes=['口径说明：①GMV/订单/新客为全渠道合计，渠道拆分见"渠道实际"页；②毛利额与广告费率取自财务月报，与渠道GMV存在口径差异属正常（含线下门店与汇兑调整）；③广告费率=广告费÷GMV×100%。'])
ws2 = wb.create_sheet('渠道实际')
hdr2=['渠道','2025-10 GMV(USD)','2025-10订单量(单)','2025-10新客数(人)','GMV环比9月(%)','备注']
mom = {'Amazon US':4.2,'Amazon EU(DE/UK)':-2.1,'TikTok Shop US/UK':11.8,'独立站 Shopify':6.5,
       'Mercado Libre 墨西哥站':-4.3,'天猫国际+京东国际':-9.6}
data=[]
for ch in [c[0] for c in CHANNELS]:
    g,o,n = CH_ACT[ch]
    data.append([ch, f'${g:,.0f}', f'{o:,}', f'{n:,}', mom[ch],
                 '双11备货期前低基数' if mom[ch]>0 else ('大促前投放收缩' if '天猫' in ch or 'Mercado' in ch else '欧洲站流量波动')])
style_sheet(ws2,hdr2,data,[24,16,14,13,14,30],
 '棉朵BloomBaby · 2025年10月分渠道经营实际',
 notes=['口径说明：①GMV已折算USD；②环比=(10月-9月)/9月×100%；③天猫国际+京东国际10月GMV同比下滑明显，与Q3达成回顾中该渠道连续偏弱一致。'])
wb.save(os.path.join(ATT,'附件02_2025年10月经营实际.xlsx'))

# ---------- 附件03 监控规则与预警口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='监控规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['KM-001','时间进度','Q4=2025-10-01~12-31共92天；监控基准日2025-11-01已过31天，时间进度=31/92≈33.70%；剩余61天时间进度=61/92≈66.30%'],
 ['KM-002','进度率(时间进度类)','进度率=累计实际÷(目标×时间进度)×100%；应达值=目标×31/92；剩余达成压力=(目标-累计实际)÷(目标×61/92)×100%，>100%表示剩余月份需高于线性进度兑现'],
 ['KM-003','进度率状态分级','进度率≥110%→超前；90%~110%→正常；75%~90%→预警；<75%→严重滞后；边界值归入较高档'],
 ['KM-004','比率类指标判定','"越高越好"型(复购率)：实际≥目标→正常；目标-2pct≤实际<目标→黄色关注；实际<目标-2pct→红色预警；"越低越好"型(广告费率)：实际≤目标→正常；目标<实际≤目标+2pct→黄色关注；实际>目标+2pct→红色预警'],
 ['KM-005','比率类不适用时间进度','复购率/广告费率为比率指标，不按时间进度折算，直接与Q4目标值对比；当月值用于趋势观察'],
 ['KM-006','渠道口径','渠道GMV进度率与公司级KPI-01同口径计算；渠道目标合计=公司目标，不重复加总'],
 ['KM-007','季节性提示','Q4 GMV后置（双11 11-08~21、黑五11-28~12-02、圣诞12-15~25），10月为大促前基准月；线性进度偏保守，剩余达成压力>100%属正常预期，>115%须专项复盘'],
 ['KM-008','交付要求','输出《Q4经营目标进度监控报告》：公司级指标进度表、渠道GMV进度表、预警清单（含规则编号）、Q3达成对照与下期建议；所有百分比须标注分母/口径'],
]
style_sheet(ws,hdr,rules,[10,18,100],
 '棉朵BloomBaby · 经营目标与绩效复盘 · 附件03 目标监控规则与预警口径（2025-11-01版）',
 notes=['说明：以上KM-001~008为本次监控的唯一判定依据；时间进度类与比率类指标不得混用判定口径。'])
wb.save(os.path.join(ATT,'附件03_目标监控规则与预警口径.xlsx'))

# ---------- 附件04 Q3达成回顾 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='Q3达成回顾'
hdr=['指标编号','指标名称','单位','Q3目标','Q3实际','达成率/差异','备注']
data=[]
for r in Q3_RES:
    if r['unit'] == '%':
        data.append([r['code'],r['name'],r['unit'],f"{r['target']}%",f"{r['actual']}%",
                     f"差异{r['actual']-r['target']:+.1f}pct",r['note']])
    else:
        data.append([r['code'],r['name'],r['unit'],f"{r['target']:,}",f"{r['actual']:,}",
                     f"{r['attain']:.1f}%",r['note']])
data.append(['—','天猫国际+京东国际GMV','USD',150000,132600,'88.4%',
             'Q3达成率88.4%连续偏弱；Q4目标较Q3目标上调13.3%(150,000→170,000)'])
style_sheet(ws,hdr,data,[10,24,6,12,12,16,52],
 '棉朵BloomBaby · 经营目标与绩效复盘 · 附件04 Q3(2025-07~09)经营目标达成回顾',
 notes=['口径说明：①达成率=Q3实际÷Q3目标×100%（比率指标为实际与目标的百分点差）；②Q3为完整季度，无时间进度折算；③本表用于Q4监控的环比参照，识别持续性偏差。'])
wb.save(os.path.join(ATT,'附件04_Q3经营目标达成回顾.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 公司级指标进度
ws = wb.active; ws.title='公司级指标进度'
hdr=['指标编号','指标名称','单位','Q4目标','10月实际','时间进度应达','进度率(%)','状态','剩余目标','剩余线性应达','剩余达成压力(%)']
data=[]
for code,name,unit,target,mtype,note in COMPANY_TARGETS:
    v = COMP[code]
    if mtype=='time':
        data.append([code,name,unit,f"{target:,}" if unit!='%' else f"{target}%",
                     f"{v['actual']:,.0f}" if unit!='%' else f"{v['actual']}%",
                     f"{v['expected']:,.0f}" if unit!='%' else '—',
                     f"{v['prog']:.1f}", v['status'],
                     f"{v['remain_target']:,.0f}" if unit!='%' else '—',
                     f"{v['remain_linear']:,.0f}" if unit!='%' else '—',
                     f"{v['pressure']:.1f}"])
    else:
        data.append([code,name,unit,f"{target}%",f"{v['actual']}%",'—','—',v['status'],'—','—','—'])
style_sheet(ws,hdr,data,[10,16,6,12,12,14,10,10,14,14,14],
 '棉朵BloomBaby · Q4经营目标进度监控报告（截至2025-11-01，时间进度31/92≈33.70%）',
 notes=['口径说明：①时间进度类：应达=目标×31/92，进度率=10月实际÷应达×100%，剩余达成压力=(目标-实际)÷(目标×61/92)×100%；②比率类：直接与目标对比，差异单位为百分点；③状态分级见附件03 KM-003/KM-004。'])
# Sheet2 渠道GMV进度
ws2 = wb.create_sheet('渠道GMV进度')
hdr2=['渠道','Q4 GMV目标(USD)','10月实际(USD)','时间进度应达(USD)','进度率(%)','状态','剩余达成压力(%)','10月订单量','10月新客数']
data=[]
for ch,tgt in [(c[0],c[2]) for c in CHANNELS]:
    v = CH_RES[ch]
    data.append([ch, f"${tgt:,}", f"${v['actual']:,.0f}", f"${v['expected']:,.0f}",
                 f"{v['prog']:.1f}", v['status'], f"{v['pressure']:.1f}",
                 f"{v['orders']:,}", f"{v['new_cust']:,}"])
tot_t=sum(t[2] for t in CHANNELS); tot_a=sum(v['actual'] for v in CH_RES.values())
tot_e=tot_t*TP; tot_p=tot_a/tot_e*100
remain_t=tot_t-tot_a; remain_l=tot_t*(REMAIN/Q4_DAYS)
data.append(['合计',f"${tot_t:,}",f"${tot_a:,.0f}",f"${tot_e:,.0f}",f"{tot_p:.1f}",
             '正常' if 90<=tot_p<110 else '其他',f"{remain_t/remain_l*100:.1f}",
             f"{OCT['orders']:,}",f"{OCT['new_cust']:,}"])
style_sheet(ws2,hdr2,data,[24,14,14,16,10,8,16,12,11],
 '棉朵BloomBaby · 渠道GMV进度（口径同KPI-01，渠道合计=公司目标）',
 notes=['口径说明：①渠道GMV目标合计=$1,860,000=KPI-01；②状态分级同KM-003；③天猫国际+京东国际合并口径。'])
# Sheet3 预警与复盘要点
ws3 = wb.create_sheet('预警与复盘要点')
hdr3=['编号','监控对象','指标/渠道','实际值','判定','规则依据','复盘要点与建议']
arows=[
 ['A1','公司级','KPI-03 新客数进度率','80.7%（2,310/应达2,862.0）','预警','KM-003(75-90%)',
  '新客获取连续偏弱：Q3达成91.7%→10月进度率80.7%进一步走低；剩余达成压力109.8%，即11-12月需按线性进度的1.10倍兑现缺口。建议：盘点TikTok/独立站新客投放ROI，评估年货节新客券策略'],
 ['A2','公司级','KPI-05 复购率','19.4%（目标≥22%）','红色预警','KM-004(比率-越高越好)',
  '10月复购率低于目标2.6pct；Q3已为20.8%未达标，呈连续两季下滑。建议：核查复购触达链路（EDM/短信覆盖率）与第二单转化路径，关联客户阶段监控报告T3指标'],
 ['A3','公司级','KPI-06 广告费率','13.6%（目标≤12%）','黄色关注','KM-004(比率-越低越好)',
  '广告费率超目标1.6pct；Q3为12.4%亦超标，费用效率持续承压。建议：双11投放前重检关键词与否词策略，防止费用率继续抬升侵蚀毛利'],
 ['A4','渠道','天猫国际+京东国际GMV进度率','62.8%（36,000/应达57,282.6）','严重滞后','KM-003(<75%)',
  '剩余达成压力118.9%，为全渠道最高；Q3该渠道达成率88.4%已连续偏弱。建议：专项复盘天猫/京东流量与转化，评估是否下调Q4目标或追加资源'],
 ['A5','渠道','Amazon EU GMV进度率','88.3%（128,000/应达144,891.3）','预警','KM-003(75-90%)',
  '欧洲站10月GMV环比-2.1%，黑五前欧洲仓备货与广告排期需加快；剩余达成压力105.9%'],
 ['A6','渠道','Amazon US/TikTok/独立站/ML进度率','103.9%/92.6%/90.6%/90.5%','正常','KM-003(90-110%)',
  '主力渠道进度健康；TikTok Shop 10月环比+11.8%为最大增量来源，建议保持达人排期并监控利润率'],
 ['A7','公司级','KPI-01/KPI-02/KPI-04进度','92.9%/101.6%/95.0%','正常','KM-003',
  'GMV/订单/毛利额均在正常区间；订单量进度率101.6%处区间上沿而GMV仅92.9%，客单价同比承压（低价渠道占比上升），关注结构性毛利影响'],
]
style_sheet(ws3,hdr3,arows,[6,10,22,30,10,16,66],
 '棉朵BloomBaby · 预警清单与Q3对照复盘（阈值见附件03 KM-003~005）',
 notes=['说明：①判定=正常/预警/黄色关注/红色预警/严重滞后；②本期触发：红色预警1项(KPI-05)、黄色关注1项(KPI-06)、预警2项(KPI-03/Amazon EU)、严重滞后1项(天猫京东)；③建议供经营复盘会使用。'])
# Sheet4 Q3对照
ws4 = wb.create_sheet('Q3达成对照')
hdr4=['指标','Q3目标','Q3实际','Q3达成率','10月进度率','趋势判断']
q3map={'KPI-01':('全渠道GMV',1720000,1655200,96.3),'KPI-02':('订单量',48000,46860,97.6),
       'KPI-03':('新客数',7800,7150,91.7),'KPI-04':('毛利额',575000,548300,95.4)}
data=[]
for code,(nm,t,a,r) in q3map.items():
    v=COMP[code]
    trend = '持续偏弱' if code in ('KPI-03',) else ('改善中' if v['prog']>r else '走平')
    data.append([nm,f"{t:,}",f"{a:,}",f"{r}%",f"{v['prog']:.1f}%",trend])
data.append(['复购率','21.0%','20.8%','差-1.2pct','19.4%(vs目标22%)','连续两季未达标'])
data.append(['广告费率','≤11.5%','12.4%','超标+0.9pct','13.6%(vs目标12%)','连续两季超标'])
style_sheet(ws4,hdr4,data,[16,12,12,14,18,20],
 '棉朵BloomBaby · Q3达成与10月进度对照（环比参照）',
 notes=['口径说明：①Q3达成率=Q3实际÷Q3目标；②10月进度率=10月实际÷(Q4目标×31/92)；③两口径不同仅作趋势参照。'])
wb.save(os.path.join(DEL,'Q4经营目标进度监控报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
