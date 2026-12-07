#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056375294480162 · 转化率优化工作流/制定转化实验假设
生成：
  attachments/附件01_实验设计规范与样本量规则.xlsx
  attachments/附件02_独立站转化漏斗数据.xlsx
  attachments/附件03_优化建议与候选实验清单.xlsx
  attachments/附件04_历史实验台账.xlsx
  deliverables/Q4转化实验假设清单.xlsx
  tmp/derived.json（全部 golden 数字）
基准日：2025-11-01；数据窗：2025-10-04~10-31（28天）
"""
import json, os, math
from pathlib import Path
from collections import OrderedDict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705056375294480162')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

# ============ 漏斗数据（28天，2025-10-04~10-31） ============
WEEKLY = [  # (周次, 起止, sessions, PDP, ATC, checkout, orders)
 ('W1','2025-10-04~10-10', 98000, 44500, 8300, 5200, 2520),
 ('W2','2025-10-11~10-17',101000, 45800, 8600, 5350, 2450),
 ('W3','2025-10-18~10-24',104000, 47200, 8850, 5500, 2400),
 ('W4','2025-10-25~10-31',109000, 48500, 9100, 5650, 2440),
]
DEVICE = [  # (设备, sessions, PDP, ATC, checkout, orders)
 ('Mobile',  280160, 118400, 21900, 14200, 5890),
 ('Desktop', 118360,  55800, 11100,  6300, 3620),
 ('Tablet',   13480,  11800,  1850,  1200,  300),
]
TOT = {k: sum(w[i] for w in WEEKLY) for i,k in enumerate(['wk','rng','sessions','pdp','atc','checkout','orders'],0)} if False else None
SESSIONS = sum(w[2] for w in WEEKLY); PDP = sum(w[3] for w in WEEKLY)
ATC = sum(w[4] for w in WEEKLY); CHK = sum(w[5] for w in WEEKLY); ORD = sum(w[6] for w in WEEKLY)
assert (SESSIONS,PDP,ATC,CHK,ORD)==(412000,186000,34850,21700,9810)
assert sum(d[1] for d in DEVICE)==SESSIONS and sum(d[5] for d in DEVICE)==ORD

# ============ 候选实验（附件03输入参数） ============
# id, 名称, 目标环节, 页面, 自变量数, 预估提升区间%, 实现成本人天, 流量口径
CAND = [
 ('H-01','结账页首屏前置运费与预计送达日','结算开始→支付成功','checkout',1,(8,16),5,'结算开始UV'),
 ('H-02','结账页新增Express支付按钮（PayPal/Apple Pay）','结算开始→支付成功','checkout',1,(8,12),9,'结算开始UV'),
 ('H-03','结账表单字段由11减至7（移除非必填）','结算开始→支付成功','checkout',1,(10,18),12,'结算开始UV'),
 ('H-04','商品页加购CTA改sticky按钮+免邮提示文案','商品页→加购','pdp',1,(10,14),4,'商品页UV'),
 ('H-05','商品页评论评分与图片前置到首屏','商品页→加购','pdp',1,(8,14),6,'商品页UV'),
 ('H-06','移动端结账表单优化（自动填充+大按钮）','移动端结算→支付','checkout_mobile',1,(8,14),10,'移动端结算开始UV'),
 ('H-07','首页Banner按用户分层个性化','会话→商品页','home',1,(8,12),18,'会话数'),
 ('H-08','商品标题+主图+价格同测改版','会话→支付成功','sitewide',3,(10,20),20,'会话数'),
 ('H-09','结账页信任徽章与安全标识','结算开始→支付成功','checkout',1,(2,6),7,'结算开始UV'),
 ('H-10','购物车页免邮进度条','加购→结算开始','cart',1,(4,9),6,'加购UV'),
 ('H-11','结账页信任体系改版（安全认证+买家保障）','结算开始→支付成功','checkout',1,(8,14),30,'结算开始UV'),
 ('H-12','结账页地址自动补全与验证服务接入','结算开始→支付成功','checkout',1,(8,12),26,'结算开始UV'),
]

# 漏斗阶段基线（附件02计算）：(分子,分母,流量口径key) —— CVR=分子/分母
STAGE = {
 '结算开始→支付成功':      (ORD, CHK, 'checkout'),
 '商品页→加购':            (ATC, PDP, 'pdp'),
 '会话→商品页':            (PDP, SESSIONS, 'sessions'),
 '移动端结算→支付':        (5890, 14200, 'checkout_mobile'),
 '会话→支付成功':          (ORD, SESSIONS, 'sessions'),
 '加购→结算开始':          (CHK, ATC, 'atc'),
}
DAILY = {'sessions':SESSIONS/28,'pdp':PDP/28,'atc':ATC/28,'checkout':CHK/28,'checkout_mobile':14200/28}
DAILY_LOSS = {
 '结算开始→支付成功': CHK/28 - ORD/28,
 '商品页→加购': PDP/28 - ATC/28,
 '会话→商品页': SESSIONS/28 - PDP/28,
 '移动端结算→支付': 14200/28 - 5890/28,
 '会话→支付成功': SESSIONS/28 - ORD/28,
 '加购→结算开始': ATC/28 - CHK/28,
}

def sample_size(p1, mde=0.10):
    p2 = p1*(1+mde)
    n = (1.96+0.84)**2 * (p1*(1-p1)+p2*(1-p2)) / (p2-p1)**2
    return math.ceil(n)

def score_dims(impact_daily, lift_mid, cost_days):
    s1 = 5 if impact_daily>=500 else 4 if impact_daily>=200 else 3 if impact_daily>=50 else 2 if impact_daily>=10 else 1
    s2 = 5 if lift_mid>=15 else 4 if lift_mid>=10 else 3 if lift_mid>=5 else 2 if lift_mid>=2 else 1
    s3 = 5 if cost_days<=3 else 4 if cost_days<=7 else 3 if cost_days<=14 else 2 if cost_days<=25 else 1
    return s1,s2,s3, round(0.4*s1+0.4*s2+0.2*s3,2)

# 历史实验（附件04）：(编号,页面,自变量,结论)
HIST = [
 ('EXP-2025-08-01','checkout','结账页信任徽章与安全标识','lift +1.2%，p=0.31，7天，不显著'),
 ('EXP-2025-08-02','pdp','商品页图文A/B（ lifestyle vs 白底）','lift +6.8%，p=0.02，14天，显著胜出并全量'),
 ('EXP-2025-09-01','cart','购物车页免邮进度条','lift +4.5%，p=0.04，10天，显著胜出并全量'),
 ('EXP-2025-09-02','checkout','结账步骤数4→3','lift -0.8%，p=0.62，7天，不显著'),
 ('EXP-2025-09-03','search','搜索结果排序算法v2','lift +3.1%，p=0.09，14天，边缘不显著'),
 ('EXP-2025-10-01','pdp','价格展示（月付vs一次付）','lift +2.4%，p=0.18，10天，不显著'),
 ('EXP-2025-10-02','email','弃购邮件召回文案v2','lift +11.3%，p<0.01，21天，显著胜出'),
 ('EXP-2025-10-03','home','首页Banner轮播vs单图','lift +1.9%，p=0.22，10天，不显著'),
]
DUP_KEY = {('cart','免邮进度条')}   # H-10命中

results=[]
for cid,name,stage,page,nvar,(lo,hi),cost,traffic in CAND:
    lift_mid=(lo+hi)/2
    gate=[]
    if nvar>1: gate.append('多变量')
    if lift_mid < 10: gate.append('预期提升<MDE')
    if (page=='cart' and '免邮进度条' in name) or (page=='checkout' and '信任徽章' in name):
        gate.append('重复实验')
    base_n, base_d, tk = STAGE[stage]
    p1 = base_n/base_d
    daily = DAILY[tk]
    n1 = sample_size(p1)
    total_n = 2*n1
    days = max(7, math.ceil(total_n/daily))
    days = min(days,21)
    impact = DAILY_LOSS[stage]
    s1,s2,s3,sc = score_dims(impact,lift_mid,cost)
    verdict = '不予立项' if gate else ('立项' if sc>=3.5 else '暂缓')
    results.append(dict(id=cid,name=name,stage=stage,page=page,nvar=nvar,lo=lo,hi=hi,
        lift_mid=lift_mid,cost=cost,traffic=traffic,p1=p1,daily=daily,n1=n1,total_n=total_n,
        days=days,impact=impact,s1=s1,s2=s2,s3=s3,score=sc,gate=gate,verdict=verdict))
    print(f"{cid} {name[:20]:22} p1={p1*100:.2f}% n1={n1} total={total_n} days={days} "
          f"impact={impact:.1f} lift={lift_mid}% cost={cost} score={sc} {verdict} {gate}")

# 排名（立项+暂缓内按score降序，平分按lift_mid降序、cost升序）
ranked = sorted([r for r in results if r['verdict'] in ('立项','暂缓')],
                key=lambda r:(-r['score'],-r['lift_mid'],r['cost']))
for i,r in enumerate(ranked,1): r['rank']=i
print('ranked:', [(r['id'],r['score'],r['rank']) for r in ranked])

# ============ 写附件 ============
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
            elif isinstance(v,int) and abs(v)>=1000: c.number_format='#,##0'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---- 附件01 实验设计规范 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='实验设计规范'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('EXP-001','显著性与功效','所有实验采用双侧显著性检验α=0.05、统计功效power=80%；对应正态分位数Z(α/2)=1.96、Z(β)=0.84'),
 ('EXP-002','样本量公式','每变体最小样本量 n=⌈(1.96+0.84)²×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉，其中p1=基线转化率、p2=p1×(1+MDE)；总样本量=2n（对照+实验两变体各n）；n向上取整到整数'),
 ('EXP-003','最小可检测效应MDE','主指标MDE=基线值的10%相对提升；候选假设的预期提升中值低于10%相对提升的，不予立项（即使做出也无法在规定窗口内检出）'),
 ('EXP-004','实验窗口与周期','实验周期=⌈总样本量÷日均合格流量⌉，下限7天、上限21天；本轮实验窗口=2025-11-22~12-06（双11大促与黑五高峰后的平稳期，共15天），所需周期不得超过15天'),
 ('EXP-005','单变量原则','每个实验只允许改变1个自变量；同时改标题+主图+价格等多变量改版不予立项，应拆分为多个单变量实验'),
 ('EXP-006','护栏指标','所有实验须设护栏指标：跳出率、客单价、退货率相对对照组劣化不超过1%；任一护栏越限即判实验失败并回滚'),
 ('EXP-007','优先级评分','三维评分各1-5分：影响面=目标环节日均流失人数（≥500→5、200-499→4、50-199→3、10-49→2、<10→1）；预期提升=候选预估提升中值（≥15%→5、10-14.9%→4、5-9.9%→3、2-4.9%→2、<2%→1）；成本效率=实现成本人天（≤3→5、4-7→4、8-14→3、15-25→2、>25→1）。综合分=0.4×影响面+0.4×预期提升+0.2×成本效率，保留2位小数；同分按预期提升中值降序、再按成本人天升序排序'),
 ('EXP-008','立项与排期','综合分≥3.50立项、3.00-3.49暂缓、<3.00不予立项；另设三道前置门禁：G1单变量（EXP-005）、G2预期提升中值≥MDE（EXP-003）、G3非重复实验（与附件04台账同页面同自变量即不予立项）；门禁不过者不参与评分直接不予立项'),
 ('EXP-009','交付要求','输出《Q4转化实验假设清单》含：实验假设总览、漏斗基线复核、逐候选判定明细（门禁/评分/样本量/周期/结论）、实验排期建议、口径说明；每条假设须含假设陈述（若X则Y因为Z）、自变量、因变量、主指标、护栏指标、基线值、MDE、样本量、周期'),
]
style_sheet(ws,hdr,rules,[10,20,110],
 '棉朵BloomBaby · 转化率优化工作流 · 附件01 实验设计规范与样本量规则（EXP-001~009，2025-10-31版）',
 notes=['说明：以上EXP-001~009为本轮转化实验假设的唯一判定依据；基准日2025-11-01；候选清单见附件03，漏斗基线见附件02，历史实验见附件04。'])
wb.save(ATT/'附件01_实验设计规范与样本量规则.xlsx')

# ---- 附件02 漏斗数据 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title='周度漏斗数据'
hdr=['周次','日期范围','会话数','商品页UV','加购UV','结算开始UV','支付成功订单数']
data=[[w[0],w[1],w[2],w[3],w[4],w[5],w[6]] for w in WEEKLY]
data.append(['合计','2025-10-04~10-31',SESSIONS,PDP,ATC,CHK,ORD])
style_sheet(ws,hdr,data,[8,20,12,12,11,14,14],
 '棉朵BloomBaby · 独立站（Shopify US）转化漏斗周度数据（2025-10-04~10-31，4周）',
 notes=['口径说明：①会话数=独立站US站全量会话（去重session）；②商品页UV=进入任一商品详情页的去重UV；③加购UV=点击加入购物袋的去重UV；④结算开始UV=进入checkout第一步的去重UV；⑤支付成功订单数=支付完成订单数（不含退款）；⑥数据已剔除内部测试流量与已确认作弊流量；⑦环比分析以周为粒度。'])
ws2 = wb.create_sheet('设备分层数据')
hdr2=['设备类型','会话数','商品页UV','加购UV','结算开始UV','支付成功订单数']
data2=[[d[0],d[1],d[2],d[3],d[4],d[5]] for d in DEVICE]
data2.append(['合计',SESSIONS,PDP,ATC,CHK,ORD])
style_sheet(ws2,hdr2,data2,[12,12,12,11,14,14],
 '棉朵BloomBaby · 独立站漏斗设备分层数据（同周期28天合计）',
 notes=['口径说明：①设备分层按会话UA判定（Mobile=手机、Desktop=桌面、Tablet=平板）；②各层级合计与周度数据合计一致；③移动端流量占比=280,160/412,000。'])
ws3 = wb.create_sheet('漏斗环节定义')
hdr3=['环节','定义','分母口径']
stages=[
 ('会话→商品页','会话中进入任一商品详情页的比例','分母=会话数'),
 ('商品页→加购','商品页UV中点击加入购物袋的比例','分母=商品页UV'),
 ('加购→结算开始','加购UV中进入checkout第一步的比例','分母=加购UV'),
 ('结算开始→支付成功','结算开始UV中支付完成的比例','分母=结算开始UV'),
 ('会话→支付成功','会话中完成支付的整体转化率','分母=会话数'),
]
style_sheet(ws3,hdr3,stages,[18,60,24],
 '棉朵BloomBaby · 漏斗环节口径定义',
 notes=['说明：各环节转化率=下级人数÷上级人数；分层实验以对应环节UV为合格流量。'])
wb.save(ATT/'附件02_独立站转化漏斗数据.xlsx')

# ---- 附件03 候选实验清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='候选实验清单'
hdr=['候选编号','实验名称','目标页面','目标漏斗环节','自变量数','预估提升区间(相对)','预估提升中值','实现成本(人天)','建议流量口径','优化依据']
data=[]
basis={
 'H-01':'近4周结算→支付CVR从48.5%降至43.2%，用户至第2步才看到运费',
 'H-02':'结账页无express支付，移动端支付摩擦大',
 'H-03':'结账表单11个字段含6个非必填，移动端填写耗时',
 'H-04':'加购按钮位于首屏底部，移动端需滚动；无免邮提示',
 'H-05':'评论评分在页面中下部，首屏不可见',
 'H-06':'移动端结算→支付CVR 41.5%显著低于桌面57.5%',
 'H-07':'首页Banner统一投放未分层，跳出率偏高',
 'H-08':'商品页标题/主图/价格均为转化短板，提案整体改版',
 'H-09':'结账页无信任元素，担心支付安全的用户流失',
 'H-10':'购物车页无运费门槛引导，加购后弃购率高',
 'H-11':'结账页信任元素分散，需整体升级安全认证与买家保障展示',
 'H-12':'地址输入错误导致配送失败与退款，需自动补全验证',
}
for cid,name,stage,page,nvar,(lo,hi),cost,traffic in CAND:
    data.append([cid,name,page,stage,nvar,f'{lo}%~{hi}%',f'{(lo+hi)/2:.1f}%',cost,traffic,basis[cid]])
style_sheet(ws,hdr,data,[9,30,10,16,9,14,12,12,18,52],
 '棉朵BloomBaby · 转化率优化工作流 · 附件03 优化建议与候选实验清单（2025-10-31 UX审计+数据复盘）',
 notes=['口径说明：①预估提升区间为优化团队基于同类案例的预估，仅供优先级参考；②自变量数=实验同时改变的变量个数；③目标漏斗环节对应附件02环节口径；④建议流量口径=该实验合格流量的分母口径；⑤本清单为候选集，须按附件01 EXP规则逐条判定。'])
wb.save(ATT/'附件03_优化建议与候选实验清单.xlsx')

# ---- 附件04 历史实验台账 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title='历史实验台账'
hdr=['实验编号','实验日期','目标页面','自变量','实验周期(天)','主指标提升','p值','结论']
data=[[h[0],h[0].split('-')[1]+'-'+h[0].split('-')[2] if False else '',h[1],h[2],'','', '',h[3]] for h in []]
data=[]
for i,h in enumerate(HIST,1):
    data.append([h[0],'2025-08' if i<=2 else ('2025-09' if i<=5 else '2025-10'),h[1],h[2],
                 '7' if '7天' in h[3] else ('10' if '10天' in h[3] else ('14' if '14天' in h[3] else '21')),
                 h[3].split('，')[0].replace('lift ',''), h[3].split('，')[1], h[3].split('，')[2]])
style_sheet(ws,hdr,data,[15,10,10,40,12,12,10,30],
 '棉朵BloomBaby · 独立站历史实验台账（2025-08~10，已完结8项）',
 notes=['口径说明：①本台账为已完结实验的唯一事实来源；②主指标提升为相对提升；③"显著胜出并全量"=已全量上线；④重复实验判定以"同页面+同自变量"为准（EXP-008 G3）。'])
wb.save(ATT/'附件04_历史实验台账.xlsx')

# ============ deliverable ============
wb = openpyxl.Workbook()
# Sheet1 总览
ws = wb.active; ws.title='实验假设总览'
stand = [r for r in ranked if r['verdict']=='立项']
shelf = [r for r in ranked if r['verdict']=='暂缓']
rej = [r for r in results if r['verdict']=='不予立项']
rows=[['棉朵BloomBaby · Q4转化实验假设清单（基准日2025-11-01，数据窗2025-10-04~10-31）'],
 [],
 ['判定规则',f'附件01 EXP-001~009；候选{len(results)}条（附件03）；基线附件02；历史台账附件04'],
 ['结论分档',f"立项{len(stand)}条 / 暂缓{len(shelf)}条 / 不予立项{len(rej)}条（分母=候选{len(results)}条）"],
 ['实验窗口','2025-11-22~12-06（15天，双11与黑五高峰后平稳期）'],
 [],
 ['排名','候选编号','实验名称','综合分','判定','建议周期(天)'],
]
for i,r in enumerate(ranked,1):
    rows.append([i,r['id'],r['name'],f"{r['score']:.2f}",r['verdict'],r['days']])
for r in rej:
    rows.append(['—',r['id'],r['name'],'—','不予立项（'+'、'.join(r['gate'])+'）','—'])
for row in rows: ws.append(row)
ws.column_dimensions['A'].width=8; ws.column_dimensions['B'].width=10; ws.column_dimensions['C'].width=40
ws.column_dimensions['D'].width=10; ws.column_dimensions['E'].width=30; ws.column_dimensions['F'].width=14
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet2 漏斗基线复核
ws2 = wb.create_sheet('漏斗基线复核')
rows2=[['环节','上级人数','下级人数','转化率','日均流失人数','环比说明'],
 ['会话→商品页',f'{SESSIONS:,}',f'{PDP:,}',f'{PDP/SESSIONS*100:.2f}%',f'{(SESSIONS-PDP)/28:,.1f}','流量入口环节'],
 ['商品页→加购',f'{PDP:,}',f'{ATC:,}',f'{ATC/PDP*100:.2f}%',f'{(PDP-ATC)/28:,.1f}','PDP承接力'],
 ['加购→结算开始',f'{ATC:,}',f'{CHK:,}',f'{CHK/ATC*100:.2f}%',f'{(ATC-CHK)/28:,.1f}','购物车到结算'],
 ['结算开始→支付成功',f'{CHK:,}',f'{ORD:,}',f'{ORD/CHK*100:.2f}%',f'{(CHK-ORD)/28:,.1f}','最大绝对流失环节；周CVR 48.5%→43.2%持续下滑'],
 ['会话→支付成功',f'{SESSIONS:,}',f'{ORD:,}',f'{ORD/SESSIONS*100:.2f}%',f'{(SESSIONS-ORD)/28:,.1f}','整体转化率'],
 [],
 ['设备分层','会话数','结算开始UV','支付成功订单','结算→支付CVR','对比'],
 ['Mobile',f'{280160:,}','14,200','5,890','41.48%','显著低于桌面'],
 ['Desktop',f'{118360:,}','6,300','3,620','57.46%','基准'],
 ['Tablet',f'{13480:,}','1,200','300','25.00%','样本小'],
]
for row in rows2: ws2.append(row)
ws2.column_dimensions['A'].width=22; ws2.column_dimensions['B'].width=14; ws2.column_dimensions['C'].width=14
ws2.column_dimensions['D'].width=14; ws2.column_dimensions['E'].width=16; ws2.column_dimensions['F'].width=40
for row in ws2.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet3 逐候选判定明细
ws3 = wb.create_sheet('逐候选判定明细')
hdr3=['排名','候选编号','实验名称','目标环节','基线p1','门禁结果','影响面分','提升分','成本分','综合分','每变体样本量','总样本量','建议周期(天)','判定']
data3=[]
for r in results:
    gate='通过' if not r['gate'] else '不予立项（'+'、'.join(r['gate'])+'）'
    data3.append([r.get('rank','—'),r['id'],r['name'],r['stage'],f"{r['p1']*100:.2f}%",gate,
                  r['s1'],r['s2'],r['s3'],f"{r['score']:.2f}",r['n1'],r['total_n'],r['days'],r['verdict']])
style_sheet(ws3,hdr3,data3,[6,9,30,16,9,26,9,8,8,9,14,12,12,10],
 '棉朵BloomBaby · 逐候选判定明细（12条候选，EXP-001~009）',
 notes=['口径说明：①门禁G1单变量/G2预期提升≥MDE10%/G3非重复实验，任一不过直接不予立项不评分；②综合分=0.4×影响面+0.4×提升+0.2×成本（EXP-007）；③样本量按EXP-002公式，MDE=10%相对提升；④周期=⌈总样本量÷日均合格流量⌉夹取[7,21]天；⑤分档：≥3.50立项、3.00-3.49暂缓。'])

# Sheet4 假设书（立项5条）
ws4 = wb.create_sheet('实验假设书')
hdr4=['排名','候选编号','假设陈述（若X则Y因为Z）','自变量','因变量','主指标','护栏指标','基线值','MDE','每变体样本量','建议周期','优先级说明']
HYP={
 'H-01':'若在结账页首屏即展示运费与预计送达日，则结算→支付转化率将提升，因为当前用户到第2步才看到运费产生中途流失',
 'H-02':'若在结账页新增Express支付按钮（PayPal/Apple Pay），则结算→支付转化率将提升，因为一键支付减少表单填写与页面跳转流失',
 'H-03':'若将结账表单字段由11减至7（仅保留必填），则结算→支付转化率将提升，因为非必填字段增加移动端填写耗时与放弃率',
 'H-04':'若将加购按钮改为sticky悬浮按钮并加入免邮提示文案，则商品页→加购转化率将提升，因为当前按钮位于首屏底部且无动机提示',
 'H-05':'若将评论评分与图片前置到商品页首屏，则商品页→加购转化率将提升，因为社会证明元素当前位于页面中下部不可见',
 'H-06':'若优化移动端结账表单（自动填充+大按钮），则移动端结算→支付转化率将提升，因为移动端CVR 41.5%显著低于桌面57.5%',
 'H-07':'若首页Banner按用户分层个性化投放，则会话→商品页转化率将提升，因为统一Banner与用户兴趣不匹配拉低点击率',
}
IVAR={'H-01':'运费与送达日展示位置','H-02':'支付方式选项','H-03':'表单字段数量与布局','H-04':'加购按钮形态与文案','H-05':'评论模块位置','H-06':'移动端表单交互','H-07':'Banner内容分层逻辑'}
DV={'H-01':'结算开始UV中支付成功订单占比','H-02':'结算开始UV中支付成功订单占比','H-03':'结算开始UV中支付成功订单占比','H-04':'商品页UV中加购UV占比','H-05':'商品页UV中加购UV占比','H-06':'移动端结算开始UV中支付成功订单占比','H-07':'会话数中商品页UV占比'}
data4=[]
for r in stand:
    data4.append([r['rank'],r['id'],HYP[r['id']],IVAR[r['id']],DV[r['id']],r['stage'],
                  '跳出率/客单价/退货率劣化≤1%',f"{r['p1']*100:.2f}%",'10%相对提升',r['n1'],
                  f"{r['days']}天（2025-11-22~12-06窗口内）",'优先排期' if r['rank']<=3 else '次优先排期'])
style_sheet(ws4,hdr4,data4,[6,9,56,18,30,16,24,10,12,12,18,24],
 '棉朵BloomBaby · Q4转化实验假设书（立项7条，按优先级排序）',
 notes=['口径说明：①假设陈述采用“若X则Y因为Z”格式；②主指标=目标环节转化率相对提升；③MDE=基线10%相对提升；④护栏指标=跳出率/客单价/退货率劣化≤1%（EXP-006）；⑤样本量与周期按EXP-002/EXP-004。'])

# Sheet5 实验排期建议（同页面实验串行、跨页面可并行；窗口2025-11-22~12-06共15天）
ws5 = wb.create_sheet('实验排期建议')
rows5=[['批次','候选编号','实验名称','建议周期','建议时间窗','排期说明'],
 ['第一批·并行','H-04','加购CTA sticky+免邮提示','7天','2025-11-22~11-28','优先级第1；pdp页流量6,643/日'],
 ['第一批·并行','H-01','结账页运费与送达日前置','7天','2025-11-22~11-28','优先级第3；checkout页流量775/日，与H-04不同页可并行'],
 ['第一批·并行','H-07','首页Banner分层个性化','7天','2025-11-22~11-28','优先级第4；home页流量14,714/日，与前两者不同页可并行'],
 ['第二批·串行','H-05','评论评分前置','7天','2025-11-29~12-05','优先级第2；与H-04同pdp页须串行'],
 ['第二批·串行','H-03','结账表单字段精简','7天','2025-11-29~12-05','优先级第5；与H-01同checkout页须串行'],
 ['第三批·串行','H-02','Express支付按钮','7天','2025-12-06~12-12','优先级第7；与H-03同checkout页须串行，顺延至窗口外'],
 ['第四批·串行','H-06','移动端结账表单优化','9天','2025-12-13~12-21','优先级第6；checkout移动端流量507/日需9天，顺延'],
]
for row in rows5: ws5.append(row)
ws5.column_dimensions['A'].width=10; ws5.column_dimensions['B'].width=10; ws5.column_dimensions['C'].width=34
ws5.column_dimensions['D'].width=12; ws5.column_dimensions['E'].width=22; ws5.column_dimensions['F'].width=50
for row in ws5.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet6 口径与说明
ws6 = wb.create_sheet('口径与说明')
rows6=[['项目','内容'],
 ['数据窗','2025-10-04~10-31（28天），独立站Shopify US站'],
 ['判定规则','附件01 EXP-001~009；候选附件03；基线附件02；历史台账附件04'],
 ['门禁顺序','先G1单变量/G2预期提升≥MDE/G3非重复实验，不过直接不予立项；通过后按EXP-007评分分档'],
 ['基线口径','各环节CVR=下级UV÷上级UV（附件02环节定义）；移动端用设备分层数据'],
 ['样本量公式','n=⌈7.84×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉，p2=p1×1.10，MDE=10%相对提升；总样本=2n'],
 ['周期口径','周期=⌈总样本量÷日均合格流量⌉，夹取[7,21]天；本轮窗口2025-11-22~12-06共15天'],
 ['评分口径','影响面=目标环节日均流失人数分档；提升=预估中值分档；成本=人天分档；综合分=0.4/0.4/0.2加权'],
 ['分档阈值','立项≥3.50；暂缓3.00-3.49；不予立项<3.00或门禁不过'],
 ['复算方式','全部判定可由附件02漏斗+附件03候选+附件04台账+附件01规则独立复算'],
]
for row in rows6: ws6.append(row)
ws6.column_dimensions['A'].width=16; ws6.column_dimensions['B'].width=110
for row in ws6.iter_rows():
    for c in row: c.alignment=WRAP
wb.save(DEL/'Q4转化实验假设清单.xlsx')

# ============ derived.json ============
out = dict(
    funnel=dict(sessions=SESSIONS,pdp=PDP,atc=ATC,chk=CHK,ord=ORD),
    stage_cvr={k: round(v[0]/v[1],6) for k,v in STAGE.items()},
    daily={k: round(v,2) for k,v in DAILY.items()},
    daily_loss={k: round(v,2) for k,v in DAILY_LOSS.items()},
    results=results, ranked=[r['id'] for r in ranked],
    stand=[r['id'] for r in stand], shelf=[r['id'] for r in shelf], rej=[r['id'] for r in rej],
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1, default=str)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
