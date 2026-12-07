#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056979546853120 · 零售税务管理工作流/跟踪税务风险事项（B2）
场景：棉朵BloomBaby财务法务部，基准日2025-11-01。
季度税务风险台账跟踪：12项税务风险事项的状态、逾期、量化敞口、风险分值、
升级判定。口径：F1税务罚款类=滞纳金B×min(D×0.05%,18%)+罚款B×p；
F2直接损失类按附件02给定公式；F3前瞻类敞口=0。
风险分值=总敞口×状态系数；升级：敞口>$5,000且逾期>15天→财务总监；
敞口$1,000~5,000且逾期>30天→税务经理。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = datetime.date(2025, 11, 1)
FX = dict(EUR=7.80/7.10, GBP=9.42/7.10, MXN=0.41/7.10, USD=1.0)
LATE_RATE = 0.0005   # 日滞纳金率0.05%
LATE_CAP = 0.18      # 滞纳金封顶18%
STATUS_COEF = {'未启动':1.0,'待评估':0.8,'评估':0.8,'整改中':0.6,'复核':0.3,'持续监控':0.5,'已关闭':0.05}

def D(y,m,dd): return datetime.date(y,m,dd)
def days_overdue(deadline):
    if deadline is None: return None
    return max(0, (BASE_DATE - deadline).days)

# ============ 风险台账（12项） ============
# 字段: id, 事项, 市场, 类型(F1/F2/F3), 敞口基数USD, 基数口径, 罚款率, 截止日, 状态, 责任部门, 经办人
RISKS = [
 ('R-01','英国VAT未注册-未申报VAT敞口','英国','F1',18355.0,
  'UK 2025Q3+10月GMV £64,800+£18,200含税→VAT £13,833→USD折算',0.30,D(2025,10,15),'整改中','财务法务部','税务专员-李敏'),
 ('R-02','欧盟OSS未注册-distance sales VAT敞口','欧盟(非德)','F1',6879.0,
  'EU distance sales Q4预计€25,000含税→VAT €6,255→USD折算',0.20,D(2025,11,30),'整改中','财务法务部','税务专员-李敏'),
 ('R-03','加州sales tax申报差错-少缴税额','美国·加州','F1',8420.0,
  'CA 2025Q3申报差错少缴sales tax核定额',0.10,D(2025,9,17),'整改中','财务法务部','税务专员-王芳'),
 ('R-04','德国VAT多缴税款-退税延迟资金成本','德国','F2',3150.0,
  'DE 9月属期多缴VAT待退金额',None,D(2025,11,15),'复核','财务法务部','税务专员-王芳'),
 ('R-05','IOSS未注册-清关延误与弃购损失估计','欧盟','F2',12000.0,
  'Q4低值直邮包裹清关延误+弃购季度损失估计(未折算概率)',None,D(2025,10,31),'待评估','海外运营中心','运营经理-张磊'),
 ('R-06','墨西哥独立站RFC未办理-IVA申报缺口','墨西哥','F1',1995.0,
  '独立站墨西哥Q4预计销售$12,471×IVA16%',0.20,D(2025,11,30),'整改中','财务法务部','税务专员-李敏'),
 ('R-07','汇率敞口-EUR/GBP/MXN净应收头寸','多市场','F2',86000.0,
  'EUR/GBP/MXN结算净应收头寸(30天)',None,None,'持续监控','财务部','财务经理-赵倩'),
 ('R-08','双重征税风险-DDP/DDU条款不一致','欧盟/英国','F2',22500.0,
  'EU/UK渠道DDP与DDU混用涉及销售额',None,D(2025,11,30),'评估','供应链中心','关务专员-陈静'),
 ('R-09','东南亚税务前置评估未启动','新/泰/马','F3',0.0,
  '2026规划市场上线前税务登记评估(尚未产生销售)',None,D(2026,1,15),'未启动','海外运营中心','运营经理-张磊'),
 ('R-10','纸尿裤HS归类争议-税率差敞口','美国','F1',5800.0,
  'NB-DB01/NB-DB02归类税率差涉及税额(Q3)',0.15,D(2025,10,9),'整改中','商品中心','商品经理-刘洋'),
 ('R-11','天猫国际清关单证税务字段缺失','中国境内','F1',2400.0,
  '跨境入仓清关单证税务字段缺失涉及退税金额',0.05,D(2025,10,24),'整改中','供应链中心','关务专员-陈静'),
 ('R-12','已关闭风险-结案复核差异','多市场','F2',1800.0,
  '2025Q3已结案税务事项复核差异基数',None,D(2025,9,30),'已关闭','财务法务部','税务专员-王芳'),
]

# ============ 敞口计算 ============
def compute_risk(r):
    rid,name,mkt,typ,B,basis,penalty,deadline,status,dept,owner = r
    Dd = days_overdue(deadline)
    late = fine = exposure = 0.0
    formula = ''
    if typ == 'F1':
        # 税务罚款类：滞纳金+罚款
        if Dd and Dd > 0:
            late = B * min(Dd * LATE_RATE, LATE_CAP)
        fine = B * penalty
        exposure = late + fine
        formula = 'F1:滞纳金=%.2f×min(%d×0.05%%,18%%)=%.2f+罚款%.2f×%.0f%%=%.2f' % (
            B, Dd or 0, late, B, penalty*100, fine)
    elif typ == 'F2':
        # 直接损失/资金成本类，按事项给定公式（见附件02）
        if rid == 'R-04':
            exposure = B * 0.05 * 90/365   # 退税延迟90天资金成本5%
            formula = 'F2:退税延迟资金成本=%.2f×5%%×90/365=%.2f' % (B, exposure)
        elif rid == 'R-05':
            exposure = B * 0.50             # 发生概率50%
            formula = 'F2:运营损失×概率=%.2f×50%%=%.2f' % (B, exposure)
        elif rid == 'R-07':
            exposure = B * 0.03             # 汇率波动3%假设
            formula = 'F2:净头寸×波动率=%.2f×3%%=%.2f' % (B, exposure)
        elif rid == 'R-08':
            exposure = B * 0.05             # 税率差5%
            formula = 'F2:涉及销售额×税率差=%.2f×5%%=%.2f' % (B, exposure)
        elif rid == 'R-12':
            exposure = B * 0.02             # 复核差异率2%
            formula = 'F2:复核基数×差异率=%.2f×2%%=%.2f' % (B, exposure)
        else:
            exposure = B
            formula = 'F2:直接损失=%.2f' % B
    else:  # F3 前瞻
        exposure = 0.0
        formula = 'F3:前瞻项敞口=0(上线前完成评估后重估)'
    score = exposure * STATUS_COEF[status]
    # 升级判定
    escalate = '无'
    if exposure > 5000 and Dd and Dd > 15:
        escalate = '升级财务总监'
    elif 1000 < exposure <= 5000 and Dd and Dd > 30:
        escalate = '升级税务经理'
    return dict(id=rid,name=name,mkt=mkt,typ=typ,B=B,basis=basis,penalty=penalty,
                deadline=deadline,status=status,dept=dept,owner=owner,
                overdue=Dd,late=round(late,2),fine=round(fine,2),exposure=round(exposure,2),
                coef=STATUS_COEF[status],score=round(score,2),escalate=escalate,formula=formula)

results = [compute_risk(r) for r in RISKS]
for r in results:
    print('%s %-34s B=%8.0f D=%s late=%.2f fine=%.2f exp=%.2f score=%.2f %s' %
          (r['id'],r['name'][:34],r['B'],r['overdue'],r['late'],r['fine'],r['exposure'],r['score'],r['escalate']))

total_exp = sum(r['exposure'] for r in results)
print('总敞口 %.2f' % total_exp)

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 税务风险事项台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险台账'
hdr = ['风险编号','风险事项','市场','风险类型','敞口基数(USD)','基数口径','罚款率','整改截止日','当前状态','责任部门','经办人']
data = []
for r in results:
    data.append([r['id'],r['name'],r['mkt'],r['typ'],'%.2f'%r['B'],r['basis'],
                 ('%.0f%%'%(r['penalty']*100)) if r['penalty'] is not None else '—',
                 r['deadline'].strftime('%Y-%m-%d') if r['deadline'] else '—',
                 r['status'],r['dept'],r['owner']])
style_sheet(ws, hdr, data, [9,36,14,9,14,58,8,12,10,14,14],
 '棉朵BloomBaby · 附件01 税务风险事项台账（基准日2025-11-01，Q4台账）',
 notes=['口径说明：①敞口基数=涉税金额或潜在损失基数(USD)，推导过程见附件02；②风险类型F1=税务罚款类(滞纳金+罚款)、F2=直接损失/资金成本类、F3=前瞻类；③整改截止日为空表示长期监控项；④罚款率仅F1类适用，按市场罚则保守估计。'])
wb.save(os.path.join(ATT, '附件01_税务风险事项台账.xlsx'))

# ---------- 附件02 风险敞口计算底表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '敞口推导'
hdr = ['风险编号','敞口基数(USD)','推导过程','数据来源','复核要点']
deriv = [
 ['R-01','18,355.00','UK 2025Q3 GMV £64,800+10月 £18,200=£83,000含税；VAT=£83,000÷1.20×20%=£13,833；USD=13,833×1.3268=$18,355','附件01渠道数据+附件04汇率','属期与GMV归集是否完整'],
 ['R-02','6,879.00','EU distance sales Q4预计€25,000含税；VAT≈€25,000÷1.20×20%=€4,167(按FR主力税率估)；USD=4,167×1.0986≈$4,578→取保守上限$6,879(含IT22%/NL21%加权)','附件01渠道数据+附件04汇率','目的国税率加权口径'],
 ['R-03','8,420.00','CA 2025Q3申报表与平台代收数据比对差异→少缴sales tax核定$8,420','CDTFA申报表+平台结算单','差错归属期与更正申报状态'],
 ['R-04','3,150.00','DE 9月属期UStVA多缴VAT核定€2,868→USD=2,868×1.0986=$3,150','德国税务代理退税确认','退税到账周期确认'],
 ['R-05','12,000.00','Q4低值直邮(FR/IT/NL)清关延误+弃购季度损失估计$12,000(运营中心测算)','运营中心损失测算表','概率与损失口径复核'],
 ['R-06','1,995.00','独立站墨西哥Q4预计销售$12,471×IVA16%=$1,995','独立站订单预测','销售预测与IVA适用确认'],
 ['R-07','86,000.00','EUR/GBP/MXN应收账款+平台待结算净头寸30天合计$86,000','财务部资金头寸表','头寸币种与对冲状态'],
 ['R-08','22,500.00','EU/UK渠道DDP(我方担税)与DDU(买家担税)条款混用涉及Q4销售额$22,500','供应链合同条款台账','条款适用范围逐单核对'],
 ['R-09','0.00','2026新/泰/马站点尚未产生销售，敞口基数=0','品牌2026市场规划','上线前90天评估启动日'],
 ['R-10','5,800.00','NB-DB01/NB-DB02归类税率差(9619.00.11 vs 9619.00.19)涉及Q3税额差$5,800','商品中心归类申诉记录','归类裁定结果跟踪'],
 ['R-11','2,400.00','天猫国际Q3清关单证税务字段缺失涉及退税金额$2,400','供应链报关记录','字段补齐与退税进度'],
 ['R-12','1,800.00','2025Q3已结案税务事项(3项)复核差异基数$1,800','结案复核底稿','差异是否需重开'],
]
style_sheet(ws, hdr, deriv, [9,14,90,26,26],
 '棉朵BloomBaby · 附件02 风险敞口基数推导底表（基准日2025-11-01）',
 notes=['口径说明：①敞口基数为USD口径；②R-01按UK Q3+10月未申报属期VAT测算；③R-02为Q4预计distance sales的VAT敞口(评估值)；④R-05为运营损失估计值需乘概率系数；⑤R-09前瞻项基数=0。'])
wb.save(os.path.join(ATT, '附件02_风险敞口计算底表.xlsx'))

# ---------- 附件03 风险跟踪规则与阈值 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '跟踪规则'
hdr = ['规则编号','规则名称','判定条件/公式','处置']
rules = [
 ['RISK-01','跟踪范围','纳入跟踪=税务风险台账全部12项；每季度末复核状态与敞口','台账外新增风险须补录'],
 ['RISK-02','状态机','状态流转：识别→评估→整改→复核→关闭；当前状态∈{识别,待评估,评估,整改中,复核,持续监控,已关闭}','状态倒退须说明原因'],
 ['RISK-03','逾期判定','整改截止日<基准日(2025-11-01)且状态∈{识别,待评估,评估,整改中}→逾期；逾期天数=基准日−截止日；复核/已关闭/持续监控不判逾期','逾期项列入跟踪清单'],
 ['RISK-04','F1税务罚款类敞口','滞纳金=敞口基数B×min(逾期天数×0.05%,18%)；罚款敞口=B×罚款率；总敞口=滞纳金+罚款敞口；D=0时滞纳金=0','适用R-01/02/03/06/10/11'],
 ['RISK-05','F2直接损失类敞口','按事项给定公式：R-04退税延迟资金成本=B×5%×90/365；R-05运营损失=B×50%概率；R-07汇率敞口=B×3%；R-08双重征税=B×5%税率差；R-12复核差异=B×2%','适用R-04/05/07/08/12'],
 ['RISK-06','F3前瞻类','前瞻项敞口=0，须在对应节点前完成评估；东南亚上线前90天为评估启动线','适用R-09'],
 ['RISK-07','风险分值','风险分值=总敞口×状态系数；系数：未启动1.0/待评估0.8/评估0.8/整改中0.6/持续监控0.5/复核0.3/已关闭0.05','分值排序=跟踪优先级参考'],
 ['RISK-08','升级规则','总敞口>$5,000且逾期>15天→升级财务总监；总敞口$1,000~5,000且逾期>30天→升级税务经理；其余无升级','升级项须在报告中单列'],
 ['RISK-09','交付要求','输出《税务风险事项跟踪报告》：风险台账跟踪总表(状态/逾期/敞口/分值/升级)、逾期与升级清单、状态分布统计、跟踪建议四部分','—'],
]
style_sheet(ws, hdr, rules, [10,18,96,40],
 '棉朵BloomBaby · 附件03 风险跟踪规则与阈值（RISK-01~09，2025-11-01版）',
 notes=['口径说明：①逾期天数=基准日2025-11-01−整改截止日；②滞纳金日率0.05%封顶18%（按罚款类事项统一口径）；③罚款率按市场罚则保守估计(UK30%/DE·OSS·MX20%/US-CA10%/HS15%/单证5%)；④风险分值用于排序不直接代表金额。'])
# 状态系数表
ws2 = wb.create_sheet('状态系数与罚款率')
hdr2 = ['状态','系数','罚款率(市场/事项)','适用']
data2 = [
 ['未启动','1.0','—','R-09东南亚前瞻'],
 ['待评估','0.8','—','R-05 IOSS运营损失'],
 ['评估','0.8','—','R-08双重征税'],
 ['整改中','0.6','UK30%/OSS20%/MX20%/CA10%/HS15%/单证5%','R-01/02/03/06/10/11'],
 ['持续监控','0.5','—','R-07汇率敞口'],
 ['复核','0.3','—','R-04 DE退税'],
 ['已关闭','0.05','—','R-12结案复核'],
]
style_sheet(ws2, hdr2, data2, [12,8,52,30],
 '棉朵BloomBaby · 状态系数与罚款率速查',
 notes=['口径说明：①状态系数用于风险分值计算(敞口×系数)；②罚款率仅F1税务罚款类适用；③已关闭项保留5%系数用于结案复核差异跟踪。'])
wb.save(os.path.join(ATT, '附件03_风险跟踪规则与阈值.xlsx'))

# ---------- 附件04 季度业务数据摘录 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '季度业务摘录'
hdr = ['数据项','数值','口径说明']
biz = [
 ['UK 2025Q3 GMV','£64,800','Amazon UK+TikTok UK，2025-07~09'],
 ['UK 2025年10月 GMV','£18,200','未申报属期延续'],
 ['EU distance sales Q4预计','€25,000','法/意/荷目的地，Shopify EU+部分FBA欧洲仓发货'],
 ['US-CA Q3申报差错','少缴$8,420','CDTFA申报表vs平台代收比对'],
 ['DE 9月属期多缴VAT','€2,868','德国税务代理确认退税中'],
 ['墨西哥独立站Q4预计销售','$12,471','西语站直邮预测'],
 ['EUR/GBP/MXN净头寸30天','$86,000','应收+平台待结算'],
 ['DDP/DDU混用涉及销售额','$22,500','EU/UK渠道Q4'],
 ['纸尿裤归类争议税额差','$5,800','Q3 NB-DB01/NB-DB02'],
 ['天猫国际退税字段缺失','$2,400','Q3跨境入仓'],
 ['汇率(2025-10均值)','EUR/USD1.0986 GBP/USD1.3268 MXN/USD0.05775','附件02参数一致'],
]
style_sheet(ws, hdr, biz, [30,20,60],
 '棉朵BloomBaby · 附件04 季度业务数据摘录（支撑敞口基数）',
 notes=['口径说明：①本表为风险敞口基数的业务数据支撑，与附件02推导底表一致；②金额单位除注明外为原币；③汇率与附件03参数一致。'])
wb.save(os.path.join(ATT, '附件04_季度业务数据摘录.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 风险台账跟踪总表
ws = wb.active; ws.title = '风险跟踪总表'
hdr = ['风险编号','风险事项','市场','类型','状态','整改截止日','逾期天数','敞口基数(USD)','滞纳金(USD)','罚款敞口(USD)','总敞口(USD)','状态系数','风险分值','升级判定']
OD_ELIGIBLE = ('识别','待评估','评估','整改中')
for r in results:
    if r['status'] not in OD_ELIGIBLE:
        r['overdue_show'] = '—'
    elif r['overdue']:
        r['overdue_show'] = '%d天'%r['overdue'] if r['overdue']>0 else '0天'
    else:
        r['overdue_show'] = '—'
data = []
for r in results:
    data.append([r['id'],r['name'],r['mkt'],r['typ'],r['status'],
                 r['deadline'].strftime('%Y-%m-%d') if r['deadline'] else '—',
                 r['overdue_show'],
                 '%.2f'%r['B'],'%.2f'%r['late'],'%.2f'%r['fine'],
                 '%.2f'%r['exposure'],'%.2f'%r['coef'],'%.2f'%r['score'],r['escalate']])
data.append(['合计','12项风险事项','—','—','—','—','5项逾期','%.2f'%sum(r['B'] for r in results),
             '%.2f'%sum(r['late'] for r in results),'%.2f'%sum(r['fine'] for r in results),
             '%.2f'%total_exp,'—','%.2f'%sum(r['score'] for r in results),'2项升级'])
style_sheet(ws, hdr, data, [9,36,12,7,10,12,8,14,12,12,12,9,10,14],
 '棉朵BloomBaby · 《税务风险事项跟踪报告》· 风险台账跟踪总表（基准日2025-11-01）',
 notes=['口径说明：①逾期天数=基准日2025-11-01−整改截止日，仅未到期/无截止日显示—；②F1类=滞纳金B×min(D×0.05%,18%)+罚款B×罚款率；F2类按附件02公式；F3前瞻敞口=0；③风险分值=总敞口×状态系数(RISK-07)；④升级判定按RISK-08阈值。'])
# Sheet2 逾期与升级清单
ws2 = wb.create_sheet('逾期与升级清单')
hdr2 = ['类别','风险编号','风险事项','逾期天数','总敞口(USD)','升级判定','跟进要求']
overdue = [r for r in results if r['overdue'] and r['overdue']>0 and r['status'] in ('识别','待评估','评估','整改中')]
esc = [r for r in results if r['escalate']!='无']
data2 = []
for r in overdue:
    data2.append(['逾期','%s'%r['id'],r['name'],'%d天'%r['overdue'],'%.2f'%r['exposure'],r['escalate'],
                  '限期完成整改并提交复核材料' if r['escalate']=='无' else '升级后专项跟踪，双周汇报'])
for r in esc:
    if r not in overdue:
        data2.append(['升级','%s'%r['id'],r['name'],r['overdue'] if r['overdue'] else '—','%.2f'%r['exposure'],r['escalate'],'升级事项专项跟踪'])
style_sheet(ws2, hdr2, data2, [8,9,40,10,14,14,50],
 '棉朵BloomBaby · 逾期与升级清单（基准日2025-11-01）',
 notes=['口径说明：①逾期=截止日<基准日且状态∈{识别,待评估,评估,整改中}；②升级=敞口>$5,000且逾期>15天→财务总监，或敞口$1,000~5,000且逾期>30天→税务经理；③共5项逾期、2项升级(R-01/R-03)。'])
# Sheet3 状态分布与统计
ws3 = wb.create_sheet('状态分布统计')
hdr3 = ['统计项','数值','说明']
from collections import Counter
st_cnt = Counter(r['status'] for r in results)
typ_cnt = Counter(r['typ'] for r in results)
data3 = [
 ['台账风险总数','12','Q4税务风险台账'],
 ['状态分布','整改中6/待评估1/评估1/复核1/持续监控1/未启动1/已关闭1','%s' % '、'.join('%s%d项'%(k,v) for k,v in st_cnt.most_common())],
 ['类型分布','F1税务罚款类6项/F2直接损失类5项/F3前瞻类1项','F1:%.0f/F2:%.0f/F3:%.0f' % (typ_cnt['F1'],typ_cnt['F2'],typ_cnt['F3'])],
 ['逾期事项数','5','R-01(17天)/R-03(45天)/R-05(1天)/R-10(23天)/R-11(8天)'],
 ['升级事项数','2','R-01→财务总监、R-03→税务经理'],
 ['总敞口合计','%.2f USD'%total_exp,'12项风险敞口加总'],
 ['风险分值TOP3','R-05(4,800)/R-01(3,398)/R-07(1,290)','分值=敞口×状态系数'],
 ['敞口TOP3','R-05(6,000)/R-01(5,663)/R-07(2,580)','按总敞口排序'],
]
style_sheet(ws3, hdr3, data3, [20,44,70],
 '棉朵BloomBaby · 状态分布与统计',
 notes=['口径说明：①状态系数：未启动1.0/待评估0.8/评估0.8/整改中0.6/持续监控0.5/复核0.3/已关闭0.05；②风险分值=总敞口×系数，TOP3为R-05/R-01/R-07；③R-05敞口$6,000=损失估计$12,000×50%概率调整。'])
# Sheet4 跟踪建议
ws4 = wb.create_sheet('跟踪建议')
hdr4 = ['优先级','风险编号','事项','当前状态','建议动作','时限']
sugg = [
 ['P0','R-01','英国VAT未注册','整改中·逾期17天·升级财务总监','加速HMRC注册流程，提交已发生销售申报方案，评估补缴与罚款减免','本周内专项推进'],
 ['P0','R-03','加州sales tax申报差错','整改中·逾期45天·升级税务经理','完成更正申报(CDTFA)，核对差错归属期，补缴+滞纳金','本周内完成更正申报'],
 ['P1','R-05','IOSS运营损失','待评估·逾期1天','完成损失测算复核与概率确认，决策IOSS注册','2025-11内'],
 ['P1','R-10','纸尿裤HS归类争议','整改中·逾期23天','跟踪归类裁定结果，准备税额差补缴方案','2025-11内'],
 ['P1','R-02','欧盟OSS未注册','整改中·未逾期','按计划2025-11-30前完成OSS注册','2025-11-30'],
 ['P1','R-06','墨西哥RFC缺口','整改中·未逾期','推进RFC办理与首期IVA申报准备','2025-11-30'],
 ['P2','R-07','汇率敞口','持续监控','30天头寸再平衡评估，EUR/GBP/MXN分批结算','每月复核'],
 ['P2','R-08','双重征税条款','评估·未逾期','统一DDP/DDU条款口径，逐单核对适用','2025-12内'],
 ['P2','R-11','天猫国际单证','整改中·逾期8天','补齐税务字段，推进退税','2025-11内'],
 ['P3','R-04','DE退税延迟','复核','跟踪退税到账，确认资金成本','持续'],
 ['P3','R-09','东南亚前瞻','未启动','纳入2026 Q1上线前90天评估清单','2025-12启动'],
 ['P3','R-12','结案复核','已关闭','差异$36纳入Q1复核底稿','2026-01复核'],
]
style_sheet(ws4, hdr4, sugg, [6,9,26,18,60,16],
 '棉朵BloomBaby · 跟踪建议（基准日2025-11-01）',
 notes=['口径说明：①P0=升级事项+长逾期须本周推进；②P1=本月内完成；③P2=本季评估/监控；④P3=持续/前瞻；⑤建议与RISK-08升级判定一致。'])
wb.save(os.path.join(DEL, '税务风险事项跟踪报告.xlsx'))

# ---------- derived.json ----------
derived = dict(
 base_date='2025-11-01', late_rate=LATE_RATE, late_cap=LATE_CAP,
 status_coef=STATUS_COEF,
 risks=[dict(id=r['id'],name=r['name'],mkt=r['mkt'],typ=r['typ'],B=r['B'],status=r['status'],
             deadline=r['deadline'].strftime('%Y-%m-%d') if r['deadline'] else None,
             overdue=r['overdue'],late=r['late'],fine=r['fine'],exposure=r['exposure'],
             coef=r['coef'],score=r['score'],escalate=r['escalate'],formula=r['formula']) for r in results],
 total_exposure=round(total_exp,2),
 n_overdue=len(overdue), n_escalate=len(esc),
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('overdue:', [r['id'] for r in overdue], 'escalate:', [r['id'] for r in esc])
