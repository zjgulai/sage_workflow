#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057661481619219 · 转化率优化工作流/制定转化实验假设（B3）
场景：棉朵BloomBaby独立站CRO团队，基准日2025-11-01，双11前为已识别转化障碍
制定结构化实验假设并按ICE评分+资源约束排定11月实验排期。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, math
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057661481619219')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

# ============ 附件01 页面转化障碍清单（诊断摘要，7日窗口2025-10-25~10-31） ============
# (障碍ID, 页面, 类型, 描述, 等级, 关联指标, 当前值, 健康基准, 分母日均流量, 分母口径)
# 当前值=附件01计数复算；分母日均流量=指标分母的日均量
OBST = [
 ('OB-01','PDP-TK100','漏斗断点','支付完成率仅31.67%，为基准55.0%的57.6%，全站最严重断点','P0','支付完成率',0.3167,0.55,120/7,'结算开始会话120÷7日'),
 ('OB-02','CHK-01','技术性能+体验缺失','结算页LCP4.4s/CLS0.28+表单步骤繁琐，支付成功率75.73%低于基准85%','P0','支付成功率',3120/4120,0.85,4120/7,'支付提交会话4120÷7日'),
 ('OB-03','PDP-BB1000','技术性能','LCP5.2s/CLS0.31/移动端6.1s，3D脚本过大；漏斗各阶段达标但加载流失隐性存在','P0','页面转化率',268/21400,0.01,21400/7,'会话21400÷7日'),
 ('OB-04','PDP-CS200','漏斗断点+移动端缺陷','加购率3.29%低于基准4.50%；移动端加购按钮被底部导航遮挡+运费前置缺失','P1','加购率',520/15800,0.045,15800/7,'会话15800÷7日'),
 ('OB-05','PDP-CM90','漏斗断点','加购率3.33%低于基准4.50%；无尺寸规格指南，规格不确定性高','P1','加购率',410/12300,0.045,12300/7,'会话12300÷7日'),
 ('OB-06','CART-01','体验缺失','运费到结算页才显示引发差评23条；结算发起率56.25%低于基准60%','P1','结算发起率',5400/9600,0.60,9600/7,'购物车会话9600÷7日'),
 ('OB-07','PDP-TK100','体验缺失','评价仅41条+支付方式图标缺失+无客服入口+双11促销信息未更新','P1','加购率',390/9800,0.045,9800/7,'会话9800÷7日'),
 ('OB-08','PDP-BF150','系统性轻度流失','四阶段率均为基准97.6%~99.6%，无单点断点，信任要素不足','P2','页面转化率',301/36600,0.01,36600/7,'会话36600÷7日'),
]
OB = {o[0]: dict(page=o[1],typ=o[2],desc=o[3],grade=o[4],metric=o[5],p1=o[6],base=o[7],flow=o[8],flow_note=o[9]) for o in OBST}
print('障碍清单:')
for o in OBST: print(' %s %s %s %s 当前%.4f 基准%.4f 日均流量%.1f' % (o[0],o[1],o[4],o[5],o[6],o[7],o[8]))

# ============ 附件02 实验假设质量标准（ICE锚点） ============
# Impact锚点：障碍等级×日均指标分母流量
def impact(grade, flow):
    if grade=='P0': return 10 if flow>=2000 else (9 if flow>=1000 else 8)
    if grade=='P1': return 8 if flow>=2000 else (7 if flow>=1000 else 6)
    return 5 if flow>=2000 else 4
# Ease锚点：变更类型
EASE = {'文案/图片替换':9,'组件显隐/按钮调整':8,'组件新增/交互':7,'性能优化':7,'表单字段调整':6,'支付链路改造':4,'页面重构':3,'外部供应商依赖':2}
TIER = lambda ice: 'P0' if ice>=600 else ('P1' if ice>=300 else 'P2')

# ============ 假设清单（10条） ============
# (H, OB, 目标页面, 指标, 变更, 机制, 变更类型, C)
# 第三轮DOCUMENTED口径切换：C锚点按"取适用情形中最高分值"字面取max（同页同指标不确定先例
# 不再从严覆盖跨页有效先例）→H-05/H-06 C=7；Ease按变更实质归类→H-02支付SDK异步加载=性能优化E7、
# H-07运费前置展示=组件新增/交互E7。
HYPO = [
 ('H-01','OB-01','PDP-TK100','支付完成率','商品页"立即购买"按钮前置+配送时效承诺前置','缩短决策路径、前置履约确定性以降低支付焦虑','组件显隐/按钮调整',4),
 ('H-02','OB-02','CHK-01','支付成功率','支付SDK改异步加载+支付按钮防重复提交','削减结算页阻塞时间、减少超时放弃','性能优化',9),
 ('H-03','OB-02','CHK-01','支付成功率','结算表单字段6→4+错误提示前置','减少填写步骤与错误返工','表单字段调整',9),
 ('H-04','OB-03','PDP-BB1000','页面转化率','首屏图片WebP压缩+懒加载','消除LCP5.2s加载阻断','性能优化',9),
 ('H-05','OB-04','PDP-CS200','加购率','移动端加购按钮遮挡修复+运费说明前置','消除移动端操作障碍与运费焦虑','组件显隐/按钮调整',7),
 ('H-06','OB-05','PDP-CM90','加购率','尺寸规格指南+床垫尺寸选择器','降低规格不确定性决策门槛','组件新增/交互',7),
 ('H-07','OB-06','CART-01','结算发起率','运费金额前置展示+结算进度提示','消除"运费到结算才显示"的信任损耗','组件新增/交互',9),
 ('H-08','OB-07','PDP-TK100','加购率','评价模块前置+在线客服悬浮入口','补齐信任与答疑通道','组件显隐/按钮调整',7),
 ('H-09','OB-08','PDP-BF150','页面转化率','安全认证徽章+评价模块+商品视频补齐','系统性补齐信任要素','组件显隐/按钮调整',7),
 ('H-10','OB-03','PDP-BB1000','页面转化率','3D展示脚本重构（模型压缩+按需加载）','根治大体积脚本导致的LCP/CLS','页面重构',8),
]

# ============ MDE与样本量（附件05公式） ============
Z_SUM = 1.96 + 0.84   # α=0.05双侧 + power=80%
def sample_size(p1, mde_rel=0.15):
    p2 = p1*(1+mde_rel)
    n = (Z_SUM**2)*(p1*(1-p1)+p2*(1-p2))/((p2-p1)**2)
    return math.ceil(n), p2
def weeks_needed(n, daily_flow):
    # 50/50分流：每组日流量=daily_flow*0.5；周期=ceil(n/日组流量/7)，最短2周最长6周
    if daily_flow < 30: return None  # 流量门槛
    w = math.ceil(n/(daily_flow*0.5)/7)
    return max(2, min(6, w)) if w<=6 else None  # >6周→None=流量不足

hypos = []
for hid, oid, page, metric, change, mech, vtype, conf in HYPO:
    ob = OB[oid]
    assert ob['metric']==metric, f'{hid} metric mismatch'
    p1 = ob['p1']; n, p2 = sample_size(p1); flow = ob['flow']; w = weeks_needed(n, flow)
    I = impact(ob['grade'], flow); E = EASE[vtype]; C = conf
    ice = I*C*E; tier = TIER(ice)
    feas = (w is not None)
    hypos.append(dict(hid=hid, ob=oid, ob_grade=ob['grade'], page=page, metric=metric,
        p1=round(p1,6), mde_rel=0.15, p2=round(p2,6), n=n, flow=round(flow,2),
        weeks=w, feasible=feas, change=change, mech=mech, vtype=vtype,
        I=I,C=C,E=E,ice=ice,tier=tier))
    print('%s %s %s %s I%d C%d E%d ICE%d %s n=%d flow=%.1f w=%s feas=%s' %
          (hid,oid,page,metric,I,C,E,ice,tier,n,flow,w,feas))

# ============ 排序与排期（附件04约束） ============
GORDER={'P0':0,'P1':1,'P2':2}
hypos_sorted = sorted(hypos, key=lambda h:(-h['ice'], GORDER[h['ob_grade']], -h['flow'], h['hid']))
CAP_MONTH, SAME_PAGE = 6, 1
FREEZE_NOTE = '价格/优惠/支付方式/结算表单字段变更'
scheduled, backlog = [], []
used_pages = set()
for h in hypos_sorted:
    if not h['feasible']:
        backlog.append((h,'流量不足：日均指标分母流量%.1f<30或预估周期>6周'%h['flow'])); continue
    if h['page'] in used_pages:
        # 同页已有更高ICE实验
        winner = [s for s in scheduled if s['page']==h['page']][0]
        backlog.append((h,'同页冲突：%s已排期ICE=%d，本假设ICE=%d降序落选'%(winner['hid'],winner['ice'],h['ice']))); continue
    if len(scheduled)>=CAP_MONTH:
        backlog.append((h,'月容量已满：每月新启动≤%d个'%CAP_MONTH)); continue
    scheduled.append(h); used_pages.add(h['page'])
print('\n排期:', [(h['hid'],h['page'],h['ice'],h['weeks']) for h in scheduled])
print('待启动:', [(h['hid'],r) for h,r in backlog])

# 启动日期：按ICE降序，每个实验取满足"同时在线≤4"的最早工作日。
# 第三轮口径：冻结期(11-06~12-02)仅限制冻结类变更（价格/优惠/支付方式/结算表单字段）新启动；
# 冻结豁免类型（性能优化/组件显隐/组件新增/运费说明前置/内容组件）依HS-06可在冻结期内启动，
# 故第二波实验顺延至有空位的工作日（11-17/11-18），不再强制挤在11-03~11-05窗口。
import datetime
d0 = datetime.date(2025,11,3)
FREEZE0 = datetime.date(2025,11,6)          # 冻结期起
LAST_PRE_FREEZE = datetime.date(2025,11,5)  # 冻结类变更最后可启动工作日
FROZEN_VTYPE = {'表单字段调整'}             # 结算表单字段类→冻结范围（本排期集内无）
MAX_ONLINE = 4

def is_workday(d): return d.weekday() < 5
def end_of(start, weeks): return start + datetime.timedelta(weeks=weeks)
def online_ok(existing, s, e):
    """[s,e)与已有区间两两不重叠计数，任一日同时在线≤MAX_ONLINE（结束日按排他口径）"""
    day = s
    while day < e:
        if not is_workday(day):
            day += datetime.timedelta(days=1); continue
        cnt = 1 + sum(1 for (s2,e2) in existing if s2 <= day < e2)
        if cnt > MAX_ONLINE: return False
        day += datetime.timedelta(days=1)
    return True

existing_iv = []
final_sched = []
for h in list(scheduled):  # 已按ICE降序
    d = d0
    placed = False
    while d < datetime.date(2025,12,31):
        if not is_workday(d):
            d += datetime.timedelta(days=1); continue
        if h['vtype'] in FROZEN_VTYPE and d > LAST_PRE_FREEZE:
            break  # 冻结类错过窗口→无法排入（落回待启动）
        e = end_of(d, h['weeks'])
        if online_ok(existing_iv, d, e):
            h['start'] = d.isoformat(); h['end'] = e.isoformat()
            existing_iv.append((d, e)); final_sched.append(h); placed = True
            break
        d += datetime.timedelta(days=1)
    if not placed:
        # 冻结类错过窗口或排不下→移回待启动池
        backlog.append((h, '冻结期约束：冻结类变更须在11-03~11-05窗口内启动，且同时在线≤4无空位' if h['vtype'] in FROZEN_VTYPE else '同时在线≤4约束下排期窗口内无可用档期'))
        scheduled.remove(h)
        used_pages.discard(h['page'])
print('\n排期:', [(h['hid'],h['page'],h['ice'],h['weeks'],h.get('start')) for h in final_sched])
print('待启动:', [(h['hid'],r) for h,r in backlog])

# ============ xlsx 样式 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows_data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
        r+=1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

PAGE_NAMES={'PDP-TK100':'早教积木100pcs','PDP-CS200':'提篮式安全座椅','PDP-CM90':'护脊婴儿床垫','PDP-BB1000':'轻便婴儿车','PDP-BF150':'防胀气奶瓶150ml','CART-01':'购物车页','CHK-01':'结算页'}

# ---------- 附件01 页面转化障碍清单 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='障碍清单'
hdr=['障碍ID','页面','页面名称','障碍类型','障碍描述','障碍等级','关联指标','当前值','健康基准','日均指标分母流量','分母口径']
data=[[o[0],o[1],PAGE_NAMES[o[1]],o[2],o[3],o[4],o[5],'%.4f'%o[6],'%.4f'%o[7],'%.1f'%o[8],o[9]] for o in OBST]
style_sheet(ws,hdr,data,[8,11,14,13,52,9,12,10,10,14,20],
 '棉朵BloomBaby · 独立站转化实验 · 附件01 页面转化障碍清单（诊断基准日2025-11-01，数据窗口2025-10-25~10-31）',
 notes=['口径说明：①当前值为七日窗口指标实测值（比率小数）；②健康基准=独立站漏斗基准/结算基准；③日均指标分母流量=该指标分母的日均量（会话类指标=页面日均会话，支付完成率=结算开始会话日均，支付成功率=支付提交会话日均，结算发起率=购物车会话日均），是实验分流与样本量估算的流量基数；④障碍等级沿用CRO诊断分级P0/P1/P2。'])
wb.save(ATT/'附件01_页面转化障碍清单.xlsx')

# ---------- 附件02 实验假设质量标准 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='假设质量标准'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('HS-01','假设结构','每条假设必须包含五要素：目标页面、关联指标、具体变更、作用机制、预期方向；缺机制说明或指标不可证伪的假设不合格，不进入评分'),
 ('HS-02','一假一变','每条假设只改变一个变量；同一页面同一关联指标的假设最多2条（备选方案），超过须合并或淘汰；同页同时仅允许1个实验进入排期'),
 ('HS-03','ICE评分','Impact按"关联障碍等级×日均指标分母流量"锚点表评分(1-10)；Confidence按附件03历史实验证据评分(1-10)；Ease按变更类型工作量锚点表评分(1-10)；ICE=I×C×E(1~1000)；分档：ICE≥600→P0优先、300~599→P1、<300→P2'),
 ('HS-04','排序与消解','假设按ICE降序排序；ICE相同按关联障碍等级(P0>P1>P2)降序、再按日均指标分母流量降序、再按假设编号升序；同页多假设仅ICE最高者可进入排期，其余列入待启动池'),
 ('HS-05','实验设计规范','对照组=现页50%、变体组=50%同时段分流；实验周期最短2周、最长6周；同一页面同一时段仅运行1个实验；大促期(2025-11-08~11-21)数据须单独标注分析'),
 ('HS-06','冻结期约束','2025-11-06~12-02为双11冻结期：价格、优惠机制、支付方式、结算表单字段类变更不得新启动实验；运费说明前置、图片性能优化、内容组件变更不在冻结范围，可在冻结期内启动'),
 ('HS-07','统计判定','实验达到样本量且运行≥2周后判定：p<0.05且方向与预期一致→"有效"；p<0.05且方向相反→"负向"；其余→"不确定"；不得提前终止实验（除非已达样本量且p<0.01）'),
 ('HS-08','交付要求','输出《转化实验假设清单与排期》含：假设清单（ICE降序，含I/C/E分解与分档）、11月排期表（启动/结束日期、周期、样本量）、待启动池（含落选原因）、口径说明；全部数字可由附件01~05复算'),
]
style_sheet(ws,hdr,rules,[10,16,110],
 '棉朵BloomBaby · 转化率优化工作流 · 附件02 实验假设质量标准（HS-01~08，2025-11-01版）',
 notes=['口径说明：①MDE默认值、样本量公式与周期计算见附件05 M-01~M-06；②测试资源容量约束见附件04；③历史实验证据见附件03；④本表为假设生成与评分的唯一质量标准。'])
ws2=wb.create_sheet('Impact评分锚点')
style_sheet(ws2,['关联障碍等级','日均指标分母流量','Impact分值'],
 [['P0','≥2000','10'],['P0','1000~2000','9'],['P0','<1000','8'],
  ['P1','≥2000','8'],['P1','1000~2000','7'],['P1','<1000','6'],
  ['P2','≥2000','5'],['P2','<2000','4']],
 [16,20,10],
 '棉朵BloomBaby · 附件02 Impact评分锚点表（HS-03）',
 notes=['说明：日均指标分母流量=附件01"日均指标分母流量"列；流量越大、等级越高，预期业务影响越大。'])
ws3=wb.create_sheet('Confidence评分锚点')
style_sheet(ws3,['历史证据情形','Confidence分值','判定依据'],
 [['同页面+同指标+同变更类型历史实验有效(p<0.05方向一致)','9','附件03中存在直接可比的成功实验'],
  ['同页面+同指标历史实验有效(变更类型不同)','8','同页同指标有成功先例但变更路径不同'],
  ['同指标跨页面历史实验有效','7','指标级方法已被验证'],
  ['无相关历史实验','5','无先例，按中性置信'],
  ['同页面+同指标历史实验不确定/无效','4','同位置同指标已有失败或不确定先例，须更强证据']],
 [56,10,44],
 '棉朵BloomBaby · 附件02 Confidence评分锚点表（HS-03）',
 notes=['说明：取适用情形中最高分值；附件03为唯一历史证据来源。'])
ws4=wb.create_sheet('Ease评分锚点')
style_sheet(ws4,['变更类型','Ease分值','典型工作量'],
 [[k,str(v),'—'] for k,v in EASE.items()],
 [24,10,30],
 '棉朵BloomBaby · 附件02 Ease评分锚点表（HS-03，1=最难10=最易）',
 notes=['说明：Ease按变更类型工作量评定，不考虑页面流量；页面重构与外部供应商依赖工作量最大。'])
wb.save(ATT/'附件02_实验假设质量标准.xlsx')

# ---------- 附件03 历史实验结果库 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史实验库'
hist=[
 ('E-01','2025-08','PDP-NB01','加购率','评价模块前置','0.052','2周','+12%','0.03','有效','评价数量展示前置后加购率显著提升'),
 ('E-02','2025-08','PDP-BF150','结算发起率','运费说明前置','0.58','2周','+9%','0.04','有效','运费前置减少结算前流失'),
 ('E-03','2025-09','CHK-01','支付成功率','表单字段6→4+错误提示','0.72','2周','+6%','0.02','有效','表单精简降低放弃率'),
 ('E-04','2025-09','PDP-CS200','加购率','首屏价格+评价前置','0.034','3周','+4%','0.21','不确定','方向为正但未达显著'),
 ('E-05','2025-09','PDP-TK100','支付完成率','支付方式图标前置','0.30','3周','-2%','0.40','不确定','轻微负向，样本不足'),
 ('E-06','2025-10','PDP-BB1000','页面转化率','图片压缩+懒加载','0.0105','4周','+18%','0.01','有效','性能优化显著提升转化'),
 ('E-07','2025-10','CART-01','结算发起率','运费前置+进度提示','0.55','2周','+11%','0.03','有效','运费透明度提升结算发起'),
 ('E-08','2025-10','PDP-CM90','加购率','规格指南新增','0.032','3周','+3%','0.30','不确定','方向为正但未达显著'),
 ('E-09','2025-07','PDP-TK100','支付完成率','客服入口悬浮按钮','0.31','2周','+1%','0.60','无效','对支付完成率无显著影响'),
 ('E-10','2025-10','CHK-01','支付成功率','支付SDK异步加载','0.74','2周','+8%','0.02','有效','阻塞时间削减见效'),
]
style_sheet(ws,['实验ID','启动月','页面','关联指标','变更类型','基线值','周期','相对提升','p值','结论','备注'],
 [[r[0],r[1],r[2],r[3],r[4],r[5],r[6],r[7],r[8],r[9],r[10]] for r in hist],
 [8,9,12,12,22,9,7,10,8,9,40],
 '棉朵BloomBaby · 附件03 独立站历史实验结果库（2025-07~10，共10个实验）',
 notes=['口径说明：①基线值为实验启动时该指标实测值；②相对提升=(变体-对照)÷对照；③p值为两比例z检验；④结论三档：有效=p<0.05且方向一致、无效=p≥0.05或方向相反、不确定=p≥0.05但方向为正；⑤本表为Confidence评分唯一证据来源（附件02锚点表）。'])
wb.save(ATT/'附件03_历史实验结果库.xlsx')

# ---------- 附件04 测试资源与约束 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='资源与约束'
hdr=['约束项','数值/规则','说明']
rows=[
 ['同时在线实验数','≤4个','全站范围内同时运行的实验总数上限'],
 ['每月新启动实验数','≤6个','2025-11月新启动上限，本排期周期=11月'],
 ['同页实验数','同时仅1个','同一页面同一时段仅允许1个实验；同页多假设按ICE降序消解'],
 ['流量门槛','日均指标分母流量<30→不进入实验','低于门槛的指标无法在6周内达到统计功效'],
 ['实验周期','最短2周、最长6周','达到样本量可提前结束但不得短于2周；超过6周判流量不足'],
 ['冻结期','2025-11-06~12-02','价格/优惠机制/支付方式/结算表单字段类变更不得新启动；运费说明、图片性能、内容组件不在冻结范围'],
 ['可用启动窗口','2025-11-03~11-05（工作日）','冻结期前最后一个完整工作周；冻结期后(12-03起)为下一窗口'],
 ['分流比例','对照50%/变体50%','同页面同时段均分流量'],
 ['大促影响','2025-11-08~11-21双11','实验周期覆盖大促，高峰流量结构变化须在判定时单独标注'],
]
style_sheet(ws,hdr,rows,[22,52,60],
 '棉朵BloomBaby · 附件04 测试资源与约束（2025-11排期周期）',
 notes=['口径说明：①本表为实验排期的硬约束，违反任一约束的排期无效；②冻结范围界定见附件02 HS-06；③日均指标分母流量定义见附件01口径说明。'])
wb.save(ATT/'附件04_测试资源与约束.xlsx')

# ---------- 附件05 指标与统计口径 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='指标口径'
hdr=['指标','计算公式','分母','当前基线(附件01)']
met=[
 ('支付完成率','支付完成订单÷结算开始会话×100%','结算开始会话','PDP-TK100: 38/120=31.67%'),
 ('支付成功率','支付完成订单÷支付提交会话×100%','支付提交会话','CHK-01: 3120/4120=75.73%'),
 ('页面转化率','支付完成订单÷会话×100%','会话','PDP-BB1000: 268/21400=1.25%；PDP-BF150: 301/36600=0.82%'),
 ('加购率','加购会话÷会话×100%','会话','PDP-CS200: 520/15800=3.29%；PDP-CM90: 410/12300=3.33%；PDP-TK100: 390/9800=3.98%'),
 ('结算发起率','结算开始会话÷购物车会话×100%','购物车会话','CART-01: 5400/9600=56.25%'),
]
style_sheet(ws,hdr,met,[14,40,14,52],
 '棉朵BloomBaby · 附件05 实验指标口径表（M-04）',
 notes=['口径说明：①分母即"日均指标分母流量"的统计基数；②比率以小数参与样本量计算；③同一指标在不同页面取各自基线值。'])
ws2=wb.create_sheet('MDE与样本量')
hdr2=['规则编号','规则名称','公式/数值']
rules2=[
 ('M-01','MDE默认值','MDE=当前值×15%（相对提升）；目标值p2=p1×1.15；当前值取附件01对应指标值；未单独指定MDE的假设一律适用'),
 ('M-02','样本量公式','n/组=⌈(Zα+Zβ)²×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉；Zα=1.96(α=0.05双侧)、Zβ=0.84(power=80%)；p1=当前值、p2=p1×1.15'),
 ('M-03','实验周期','预估周期(周)=⌈n/组÷(日均指标分母流量×50%)÷7⌉；最短执行2周、最长6周；周期>6周→判流量不足不排期；周期<2周→按2周执行（样本量提前达成）'),
 ('M-04','流量门槛','日均指标分母流量<30→直接判流量不足，不进入排期（统计功效无法在6周内达成）'),
 ('M-05','显著性判定','达到样本量且运行≥2周后判定：p<0.05且方向与预期一致→有效；p<0.05且方向相反→负向；其余→不确定；不得提前终止（除非已达样本量且p<0.01）；大促期(11-08~11-21)数据单独标注'),
]
style_sheet(ws2,hdr2,rules2,[10,16,100],
 '棉朵BloomBaby · 附件05 MDE与样本量计算规则（M-01~M-05，2025-11-01版）',
 notes=['口径说明：①样本量为每组所需最小量，对照/变体各一组；②分流50/50；③p值采用两比例z检验；④所有样本量与周期须可由本规则独立复算。'])
wb.save(ATT/'附件05_实验指标与统计口径.xlsx')

# ---------- deliverable ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='假设清单'
hdr=['ICE排序','假设ID','关联障碍','目标页面','关联指标','当前值','MDE(p2)','变更内容','作用机制','变更类型','I','C','E','ICE','分档','样本量n/组','日均分母流量','预估周期(周)','可行性']
data=[]
for i,h in enumerate(hypos_sorted,1):
    data.append([i,h['hid'],h['ob'],h['page'],h['metric'],'%.4f'%h['p1'],'%.4f'%h['p2'],h['change'],h['mech'],h['vtype'],
                 h['I'],h['C'],h['E'],h['ice'],h['tier'],'%d'%h['n'],'%.1f'%h['flow'],
                 ('%d'%h['weeks']) if h['feasible'] else '流量不足','可执行' if h['feasible'] else '否'])
style_sheet(ws,hdr,data,[8,8,9,12,11,9,9,40,36,14,5,5,5,8,7,11,12,12,9],
 '棉朵BloomBaby · 转化实验假设清单（ICE降序，基准日2025-11-01）',
 notes=['口径说明：①ICE=I×C×E，分档P0≥600/P1 300~599/P2<300（附件02 HS-03）；②I按障碍等级×日均指标分母流量锚点，C按附件03历史证据，E按变更类型工作量；③MDE=当前值×15%（附件05 M-01）；④样本量与周期按附件05 M-02~M-04计算；⑤可行性=日均指标分母流量≥30且预估周期≤6周。'])
ws2=wb.create_sheet('11月排期')
hdr2=['排期序','假设ID','目标页面','关联指标','启动日期','结束日期','周期(周)','样本量n/组','ICE','分档','排期理由']
data2=[]
for i,h in enumerate(scheduled,1):
    data2.append([i,h['hid'],h['page'],h['metric'],h['start'],h['end'],'%d'%h['weeks'],'%d'%h['n'],h['ice'],h['tier'],
                  'ICE第%d名；同页无冲突；容量内'%i])
style_sheet(ws2,hdr2,data2,[8,8,12,11,12,12,10,12,8,7,30],
 '棉朵BloomBaby · 2025年11月转化实验排期（6个，第一波11-03启动、第二波11-17启动）',
 notes=['口径说明：①排期按ICE降序+同时在线≤4硬约束消解：同页仅ICE最高者、月新启动≤6个、日均指标分母流量≥30且周期≤6周（附件04）；②第一波H-04/H-02/H-05/H-07于11-03启动，2周实验H-02/H-07于11-17结束后，第二波H-08/H-06于11-17启动，全程任一时点同时在线≤4；③本排期6个假设变更类型均属冻结豁免（性能优化/组件显隐/组件新增/运费说明前置/内容组件），依HS-06可在冻结期(11-06~12-02)内启动；④实验周期覆盖双11大促(11-08~11-21)，判定时大促数据单独标注。'])
ws3=wb.create_sheet('样本量估算')
hdr3=['假设ID','指标','p1当前值','p2目标值(MDE15%)','n/组','日均分母流量','每组日流量(50%)','预估周数','计算过程']
data3=[]
for h in hypos:
    n=h['n']; flow=h['flow']; perday=flow*0.5
    calc='n=⌈7.84×[%.4f×(1-%.4f)+%.4f×(1-%.4f)]/(%.4f)²⌉=%d'%(h['p1'],h['p1'],h['p2'],h['p2'],h['p2']-h['p1'],n)
    data3.append([h['hid'],h['metric'],'%.4f'%h['p1'],'%.4f'%h['p2'],'%d'%n,'%.1f'%flow,'%.1f'%perday,
                  ('%d'%h['weeks']) if h['feasible'] else '>6周',calc])
style_sheet(ws3,hdr3,data3,[8,12,10,13,10,14,14,10,72],
 '棉朵BloomBaby · 样本量与周期估算明细（附件05 M-02~M-04）',
 notes=['口径说明：①n/组=⌈(1.96+0.84)²×[p1(1-p1)+p2(1-p2)]/(p2-p1)²⌉，p2=p1×1.15；②每组日流量=日均指标分母流量×50%；③预估周数=⌈n/组÷每组日流量÷7⌉，最短2周最长6周；④H-01日均流量17.1<30判流量不足。'])
ws4=wb.create_sheet('待启动池')
hdr4=['假设ID','目标页面','关联指标','ICE','分档','落选原因']
data4=[[h['hid'],h['page'],h['metric'],h['ice'],h['tier'],reason] for h,reason in backlog]
style_sheet(ws4,hdr4,data4,[8,12,12,8,7,60],
 '棉朵BloomBaby · 待启动池（4个假设未进入11月排期）',
 notes=['口径说明：①同页冲突=该页已有ICE更高假设排期；②月容量已满=每月新启动≤6个；③流量不足=日均指标分母流量<30或预估周期>6周；④待启动池假设可在下月窗口(12-03起)重新参与排期。'])
ws5=wb.create_sheet('口径与规则说明')
rows5=[['项目','内容'],
 ['基准日','2025-11-01；数据窗口2025-10-25~10-31'],
 ['诊断输入','附件01八个转化障碍（P0×3/P1×4/P2×1）'],
 ['假设生成','每障碍至少1条结构化假设，共10条；每条含页面/指标/变更/机制/预期方向（HS-01）'],
 ['评分规则','ICE=I×C×E；I按障碍等级×日均指标分母流量（附件02锚点）；C按附件03历史证据取适用情形中最高分值（9/8/7/5/4五档）；E按变更类型工作量（性能优化/组件显隐归并实质归类，9~2）'],
 ['排期规则','ICE降序+同页唯一+月容量6+流量门槛30+周期≤6周+同时在线≤4+冻结期约束（附件04/HS-06）；第一波11-03×4个、第二波11-17×2个，峰值在线=4'],
 ['关键结论','11月排期6个：H-04婴儿车性能优化(ICE630,P0)、H-02结算页SDK异步(504,P1)、H-05安全座椅按钮修复(448,P1)、H-07购物车运费前置(441,P1)、H-08积木评价客服(392,P1)、H-06床垫规格指南(343,P1)；待启动4个：H-03同页落选、H-09容量满、H-01流量不足、H-10同页落选'],
 ['复算方式','ICE、样本量、周期、排期均可由附件01~05独立复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],[16,110],'棉朵BloomBaby · 口径与规则说明')
wb.save(DEL/'转化实验假设清单与排期.xlsx')

# ---------- derived.json ----------
out=dict(base_date='2025-11-01', obstacles={o[0]:{k:v for k,v in OB[o[0]].items()} for o in OBST},
 hypos=[{k:(round(v,6) if isinstance(v,float) else v) for k,v in h.items()} for h in hypos_sorted],
 scheduled=[h['hid'] for h in scheduled],
 backlog=[{'hid':h['hid'],'reason':r} for h,r in backlog],
 totals=dict(n_sched=len(scheduled),n_hypo=len(hypos)))
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('DONE')
