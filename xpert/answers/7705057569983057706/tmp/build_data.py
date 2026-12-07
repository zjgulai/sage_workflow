#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057569983057706 · 内部控制与审计工作流/识别零售关键控制（Q4大促专项）
场景：双11启动日2025-11-01，内审部须识别2025-11-08~12-25大促窗口内必须高频
运行的"大促关键控制"，区分常规控制在大促期间的适用性（加频/停用/专项新增）。
按PK-R01~06规则输出《大促期间关键控制识别报告》。基准日2025-11-01。

判定规则（附件03）：
- PK-R02 三条件：①大促期间频率∈{实时,按单,日}；②覆盖风险中至少1项敞口≥US$500,000；
  ③执行方式有效（系统自动/人工双人/人工单人）
- PK-R03 分档：三条件全满足→大促关键控制；与大促相关但未达标→大促观察项；
  与大促无关→一般控制
- PK-R05 缺口：敞口≥US$500,000的大促风险无大促关键控制覆盖→覆盖缺口

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave73_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2

ASOF = '2025-11-01'
PROMO_START, PROMO_END = '2025-11-08', '2025-12-25'
EXPO_THRESHOLD = 500_000   # US$，PK-R02②敞口门槛

# ============ 附件01 大促专项风险清单 ============
# (风险编号, 风险名称, 风险描述, 涉及金额敞口USD, 发生概率, 固有风险等级, 责任部门)
RISKS = [
 ('PR-01','促销价错配/价格倒挂','大促SKU价格配置错误、秒杀价与详情页价不一致、跨店比价异常引发差评与平台处罚',1200000,'中','高','品牌营销中心'),
 ('PR-02','库存超卖/超配','大促流量峰值下FBA与海外仓库存分配失衡，超卖导致订单取消与账号绩效扣分',800000,'高','高','海外运营中心'),
 ('PR-03','退款率异常激增','大促期间退款率超渠道阈值触发平台风控，或恶意退款造成结算扣款',650000,'中','高','海外运营中心'),
 ('PR-04','平台结算延迟/账期拉长','大促平台账期顺延、结算批次合并，回款延迟造成现金流缺口',1500000,'中','高','财务法务部'),
 ('PR-05','广告费超支失控','大促期间广告日预算消耗异常加速，ACOS失控',450000,'中','中','品牌营销中心'),
 ('PR-06','达人佣金错付/重复结算','TikTok/INS达人坑位费与佣金结算差错、重复打款',380000,'中','中','品牌营销中心'),
 ('PR-07','大促库存效期/临期发货','大促备货批次效期管理失控，临期/过期产品发货引发投诉与下架',520000,'低','中','供应链中心'),
 ('PR-08','客服补偿超支','大促客服外包+50人期间补偿审批失控，客诉补偿金额超预算',700000,'中','中','海外运营中心'),
 ('PR-09','汇率波动利润侵蚀','大促期间USD/EUR/MXN汇率剧烈波动，结算与采购折算损失',900000,'中','中','财务法务部'),
 ('PR-10','平台账号权限/数据泄露','大促期间多账号运营权限混乱，离职/外包账号未及时回收导致数据泄露',1000000,'低','高','财务法务部'),
 ('PR-11','达人合作坑位费与样品超支','大促达人坑位费谈判与样品寄送审批失控，预算超支',550000,'中','中','品牌营销中心'),
]

# ============ 附件02 控制运行日历 ============
# (编号, 名称, 所属流程, 常规频率, 大促期间频率, 大促专项, 覆盖风险编号, 执行方式, 责任岗位, 备注)
CONTROLS = [
 ('OP-01','促销折扣审批','价格与促销运营','按单','按单','是','PR-01,PR-03','人工单人','品牌专员','折扣分级审批：<10%专员/<30%主管/≥30%总监'),
 ('OP-04','大促价格异常预警','价格与促销运营','实时','实时','是','PR-01','系统自动','系统','折扣偏离>15%自动预警'),
 ('OP-05','广告费预算日监控','价格与促销运营','周','日','是','PR-05','系统自动','品牌专员','大促期间由周监控提升为日监控'),
 ('OR-01','订单接收与库存锁定','订单履约与结算','实时','实时','否','PR-02','系统自动','系统','下单即锁库存'),
 ('OR-02','退款审批','订单履约与结算','按单','按单','否','PR-03','人工双人','客服主管','≥US$500双人复核'),
 ('OR-03','平台结算对账','订单履约与结算','月','日','否','PR-04','人工单人','结算专员','大促期间由月结提升为日结'),
 ('OR-04','售后工单SLA升级','订单履约与结算','实时','实时','否','PR-08','系统自动','系统','超时自动升级主管'),
 ('OR-06','库存月度盘点','订单履约与结算','月','停用','否','PR-02','人工单人','仓储主管','大促冻结窗内暂停全仓盘点，改用日巡检'),
 ('OR-07','客诉补偿审批','订单履约与结算','按单','按单','否','PR-08','人工单人','客服主管','≥US$200须审批'),
 ('INV-06','大促库存日巡检','库存与仓储','—（2025-11新增）','日','是','PR-02,PR-07','人工单人','仓储主管','大促专项控制：每日巡检FBA/海外仓库存与效期'),
 ('FS-01','平台回款到账核对','渠道资金与汇率','日','日','否','PR-04','人工单人','结算专员','T+1到账核对'),
 ('FS-02','汇率折算复核','渠道资金与汇率','月','周','否','PR-09','人工单人','财务共享','大促期间由月复核提升为周复核'),
 ('TT-01','达人佣金结算复核','价格与促销运营','月','按单','是','PR-06','人工双人','品牌专员','大促达人佣金按单复核'),
 ('IT-01','平台账号权限复核','客户数据与IT权限','季','月','否','PR-10','人工单人','IT管理员','大促期间由季复核提升为月复核'),
 ('IT-04','数据导出日志审计','客户数据与IT权限','日','日','否','PR-10','系统自动','系统','导出全量日志审计'),
 ('PM-02','供应商资质年审','采购与付款','年','年','否','—','人工单人','采购专员','与大促运营无直接关联'),
 ('RV-03','GMV与确认收入口径核对','销售与收入确认','日','日','否','PR-01','系统自动','系统','大促期间口径差异实时预警'),
]
assert len(CONTROLS) == 17

# ============ 附件03 判定规则 ============
RULES = [
 ['PK-R01','大促关键控制定义','大促关键控制=在大促窗口2025-11-08~2025-12-25内运行、单点失效将造成≥US$500,000损失或重大合规事件的内部控制；判定以大促期间运行频率而非常规频率为准','窗口=双11(11-08~11-21)+黑五(11-28~12-02)+圣诞(12-15~25)备货期'],
 ['PK-R02','三条件判定','大促关键控制须同时满足：①大促期间频率∈{实时,按单,日}（附件02"大促期间频率"列，"停用"视为不满足）；②覆盖风险编号（附件02）中至少1项在附件01敞口≥US$500,000；③执行方式∈{系统自动,人工双人,人工单人}','三条件缺一不可，按AND判定'],
 ['PK-R03','分档规则','①三条件全满足→大促关键控制；②与大促相关（覆盖≥1项敞口≥500k风险 或 大促专项=是）但未达PK-R02→大促观察项；③与大促无关（不覆盖任何大促风险且非专项）→一般控制，不列入大促清单','相关性判定先于频率判定'],
 ['PK-R04','专项控制适用','附件02"大促专项"=是的控制（含2025-11新增控制）虽不在年度关键控制清单，仍按PK-R02同一标准判定，不得因"新增"豁免','—'],
 ['PK-R05','覆盖缺口','附件01中敞口≥US$500,000的大促风险，若无任何大促关键控制覆盖→列入覆盖缺口清单，并给出整改建议（加频/新增控制/风险接受）','敞口门槛US$500,000=附件03 PK-R02②'],
 ['PK-R06','输出要求','输出三档清单（大促关键控制/大促观察项/一般控制）+风险-控制映射矩阵+覆盖缺口清单；每项判定须注明命中/未命中条件及对应数据','—'],
]

# ============ 附件04 大促渠道交易量预测 ============
# (渠道, 大促窗口预计GMV USD, 常规月均GMV USD, 备注)
FC = [
 ('Amazon US',6800000,3100000,'双11+黑五主力'),
 ('Amazon EU（DE/UK）',3200000,1450000,'圣诞季放量'),
 ('独立站Shopify',2900000,1250000,'独立站大促券叠加'),
 ('TikTok Shop US/UK',2400000,980000,'达人直播大促'),
 ('Mercado Libre墨西哥',1600000,720000,'西语市场年末'),
 ('天猫国际',1100000,860000,'国内年货节前置'),
]
PROMO_GMV = sum(int(x[1]) for x in FC)

# ============ 判定计算 ============
def classify(ctrl):
    cid, name, proc, freq_n, freq_p, special, risks, execu, owner, note = ctrl
    risk_expo = {}
    for rid in risks.split(',') if risks != '—' else []:
        r = next(x for x in RISKS if x[0] == rid)
        risk_expo[rid] = r[3]
    max_expo = max(risk_expo.values()) if risk_expo else 0
    # PK-R02 三条件
    c1 = freq_p in ('实时','按单','日')
    c2 = max_expo >= EXPO_THRESHOLD
    c3 = execu in ('系统自动','人工双人','人工单人')
    # PK-R03 相关性
    relevant = (max_expo >= EXPO_THRESHOLD) or (special == '是') or bool(risk_expo)
    # 注意：覆盖任何大促风险即相关；专项=是亦相关
    if relevant is False and risks == '—' and special == '否':
        relevant = False
    if c1 and c2 and c3:
        final = '大促关键控制'
    elif relevant:
        final = '大促观察项'
    else:
        final = '一般控制'
    # 未命中原因
    miss = []
    if not c1: miss.append(f'大促频率"{freq_p}"不在{{实时,按单,日}}')
    if not c2: miss.append(f'覆盖风险最大敞口US${max_expo:,}<500,000' if risk_expo else '未覆盖敞口≥US$500,000的大促风险')
    if not c3: miss.append('执行方式无效')
    return dict(id=cid, name=name, proc=proc, freq_n=freq_n, freq_p=freq_p, special=special,
                risks=risks, execu=execu, owner=owner, note=note, max_expo=max_expo,
                risk_expo=risk_expo, c1=c1, c2=c2, c3=c3, final=final,
                miss='；'.join(miss) if miss else '三条件全满足')

KC = [classify(c) for c in CONTROLS]
kc_rows = [c for c in KC if c['final'] == '大促关键控制']
obs_rows = [c for c in KC if c['final'] == '大促观察项']
gn_rows = [c for c in KC if c['final'] == '一般控制']
print('大促关键控制:', len(kc_rows), '观察项:', len(obs_rows), '一般:', len(gn_rows))
for c in KC:
    print(' ', c['id'], c['freq_p'], 'expo=', c['max_expo'], '->', c['final'], '|', c['miss'][:60])

# ============ PK-R05 覆盖缺口 ============
kc_covered = set()
for c in kc_rows:
    for rid in c['risk_expo']: kc_covered.add(rid)
gaps = []
cov_matrix = []
for r in RISKS:
    rid, rname, rdesc, expo, prob, lvl, dept = r
    kcs = [c['id'] for c in kc_rows if rid in c['risk_expo']]
    obs = [c['id'] for c in obs_rows if rid in c['risk_expo']]
    need = expo >= EXPO_THRESHOLD
    status = '已覆盖' if kcs else ('缺口' if need else '敞口不足500k')
    if need and not kcs:
        gaps.append(dict(rid=rid, rname=rname, expo=expo, obs=obs))
    cov_matrix.append(dict(rid=rid, rname=rname, expo=expo, prob=prob, lvl=lvl,
                           need=need, kc=kcs, obs=obs, status=status))
print('覆盖缺口:', [(g['rid'], g['rname'], g['expo']) for g in gaps])

# ============ 附件落盘 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '大促风险清单'
hdr = ['风险编号','风险名称','风险描述','涉及金额敞口(USD)','发生概率','固有风险等级','责任部门']
style_sheet(ws, hdr, [list(r) for r in RISKS], [10,26,60,16,10,12,14],
 f'棉朵BloomBaby · 附件01 大促专项风险清单（大促窗口{PROMO_START}~{PROMO_END}）',
 notes=['口径说明：①金额敞口=该风险单点失效的最大潜在损失测算（USD）；②发生概率=内审与业务部门联合评估；③固有风险等级在未考虑控制有效性前提下评定；④本表不含控制覆盖结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_大促专项风险清单.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制运行日历'
hdr = ['控制编号','控制名称','所属流程','常规运行频率','大促期间频率','大促专项','覆盖风险编号','执行方式','责任岗位','备注']
data = [list(c) for c in CONTROLS]
style_sheet(ws, hdr, data, [10,26,16,16,14,9,14,10,12,44],
 '棉朵BloomBaby · 附件02 控制运行日历（常规 vs 大促期间）',
 notes=['口径说明：①"大促期间频率"为2025-11-08~12-25窗口内的实际运行频率，"停用"表示该控制在窗口内暂停；②"大促专项"=是指为大促新设或大促专属的控制；③"覆盖风险编号"对应附件01；④本表不含大促关键控制分类结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_控制运行日历.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
hdr = ['规则编号','规则名称','口径','说明']
style_sheet(ws, hdr, RULES, [10,18,100,32],
 '棉朵BloomBaby · 附件03 大促关键控制识别判定规则 PK-R01~06',
 notes=['说明：①大促窗口=2025-11-08~12-25（双11+黑五+圣诞备货期）；②敞口门槛US$500,000为PK-R02②唯一阈值；③本规则经审计合伙人2025-10-31批准。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_大促关键控制判定规则.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '大促预测'
hdr = ['渠道','大促窗口预计GMV(USD)','常规月均GMV(USD)','备注']
data = [list(x) for x in FC] + [['合计', PROMO_GMV, '', '窗口=2025-11-08~12-25约48天']]
style_sheet(ws, hdr, data, [24,20,18,20],
 '棉朵BloomBaby · 附件04 大促渠道交易量预测（2025-11-08~12-25）',
 notes=[f'口径说明：①大促窗口预计GMV合计US${PROMO_GMV:,}；②敞口门槛US$500,000约占窗口GMV的{EXPO_THRESHOLD/PROMO_GMV*100:.1f}%；③数据为2025-10-31运营预测口径，供敞口重要性参照。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_大促渠道交易量预测.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '大促关键控制清单'
hdr = ['控制编号','控制名称','所属流程','大促期间频率','执行方式','覆盖风险','覆盖风险最大敞口(USD)','判定依据']
data = []
for c in kc_rows:
    cov = '、'.join(f'{rid}({c["risk_expo"][rid]:,})' for rid in c['risk_expo'])
    data.append([c['id'], c['name'], c['proc'], c['freq_p'], c['execu'], cov,
                 c['max_expo'], 'PK-R02三条件全满足（①大促频率达标②敞口≥US$500,000③执行方式有效）'])
style_sheet(ws, hdr, data, [10,28,16,12,10,40,18,52],
 f'棉朵BloomBaby · 大促期间关键控制清单（窗口{PROMO_START}~{PROMO_END}，共{len(kc_rows)}项）',
 notes=['口径：①判定依据=PK-R02三条件；②覆盖风险敞口取附件01；③本清单为大促期间内控运行与审计测试的强制范围。'], freeze=4)

ws = wb.create_sheet('大促观察项清单')
hdr = ['控制编号','控制名称','大促期间频率','覆盖风险/专项','未达标原因','整改建议']
data = []
for c in obs_rows:
    cov = c['risks'] if c['risks'] != '—' else '大促专项'
    data.append([c['id'], c['name'], c['freq_p'], cov, c['miss'],
                 {'OP-05':'大促期间维持日监控并设ACOS熔断阈值',
                  'TT-01':'达人佣金复核频次提升至按单已满足频率条件，建议将覆盖风险扩展至坑位费PR-11',
                  'FS-02':'大促期间汇率复核由周提升至日，或增设汇率波动自动预警控制',
                  'IT-01':'大促期间权限复核由月提升至周/日，或并入IT-04日志审计',
                  'OR-06':'大促停用期间以INV-06日巡检替代，建议恢复小范围抽盘或明确替代控制声明'}.get(c['id'],'按PK-R05整改')])
style_sheet(ws, hdr, data, [10,26,14,18,56,56],
 f'棉朵BloomBaby · 大促期间观察项清单（共{len(obs_rows)}项）',
 notes=['口径：观察项=与大促相关但未达PK-R02三条件；纳入大促期间监控关注，整改建议在大促前完成。'], freeze=4)

ws = wb.create_sheet('一般控制')
hdr = ['控制编号','控制名称','所属流程','常规频率','说明']
data = [[c['id'], c['name'], c['proc'], c['freq_n'], '与大促运营无直接关联，不列入大促清单（PK-R03③）'] for c in gn_rows]
style_sheet(ws, hdr, data, [10,26,16,12,60],
 '棉朵BloomBaby · 一般控制（非大促相关）', notes=['口径：按PK-R03③判定。'], freeze=4)

ws = wb.create_sheet('风险-控制映射')
hdr = ['风险编号','风险名称','金额敞口(USD)','是否需覆盖(≥500k)','大促关键控制','大促观察项','覆盖状态']
data = []
for cm in cov_matrix:
    data.append([cm['rid'], cm['rname'], cm['expo'], '是' if cm['need'] else '否',
                 '、'.join(cm['kc']) if cm['kc'] else '—',
                 '、'.join(cm['obs']) if cm['obs'] else '—', cm['status']])
style_sheet(ws, hdr, data, [10,26,14,14,30,20,14],
 '棉朵BloomBaby · 大促风险-控制映射矩阵（PK-R05）',
 notes=['口径：①敞口≥US$500,000的风险须至少1个大促关键控制覆盖；②"敞口不足500k"=低于门槛不强制覆盖但已有关联观察项；③缺口行见"覆盖缺口"sheet。'], freeze=4)

ws = wb.create_sheet('覆盖缺口')
hdr = ['风险编号','风险名称','金额敞口(USD)','现有观察项','整改建议']
data = []
FIX = {
 'PR-09':'将FS-02汇率折算复核大促期间由周提升至日，或新增汇率波动>2%自动预警控制（责任：财务法务部）',
 'PR-11':'将TT-01达人佣金结算复核的覆盖风险扩展至PR-11坑位费/样品，或新增达人合作费用大促专项审批控制（责任：品牌营销中心）',
}
for g in gaps:
    data.append([g['rid'], g['rname'], g['expo'], '、'.join(g['obs']) if g['obs'] else '无', FIX[g['rid']]])
style_sheet(ws, hdr, data, [10,26,14,20,80],
 f'棉朵BloomBaby · 大促风险覆盖缺口清单（共{len(gaps)}项）',
 notes=['口径：缺口=敞口≥US$500,000的大促风险无大促关键控制覆盖（PK-R05）；整改建议须在2025-11-07（双11前）完成。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 基准日{ASOF}；大促窗口{PROMO_START}~{PROMO_END}；判定规则PK-R01~06（附件03）；数据来源附件01~04。',
 f'2. 控制总数{len(KC)}：大促关键控制{len(kc_rows)}、大促观察项{len(obs_rows)}、一般控制{len(gn_rows)}。',
 f'3. 大促风险{len(RISKS)}项：敞口≥US$500,000共{sum(1 for r in RISKS if r[3]>=EXPO_THRESHOLD)}项（PR-01/02/03/04/07/08/09/10/11），低于门槛2项（PR-05=US$450,000、PR-06=US$380,000）。',
 f'4. 覆盖缺口{len(gaps)}项：PR-09汇率波动（US$900,000，仅FS-02周频观察项覆盖）、PR-11达人坑位费超支（US$550,000，无控制覆盖）。',
 f'5. 大促窗口预计GMV合计US${PROMO_GMV:,}（附件04），敞口门槛US$500,000约占{EXPO_THRESHOLD/PROMO_GMV*100:.1f}%。',
 '6. 全部判定可由附件01敞口+附件02频率/专项/覆盖风险+附件03规则机械复算。',
]
from openpyxl.styles import Alignment
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '大促期间关键控制识别报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, promo_start=PROMO_START, promo_end=PROMO_END, threshold=EXPO_THRESHOLD,
    promo_gmv=PROMO_GMV,
    cnt=dict(Counter(c['final'] for c in KC)),
    kc=[dict(id=c['id'], name=c['name'], freq_p=c['freq_p'], risks=c['risks'],
             max_expo=c['max_expo'], special=c['special']) for c in kc_rows],
    obs=[dict(id=c['id'], name=c['name'], freq_p=c['freq_p'], risks=c['risks'],
              special=c['special'], miss=c['miss']) for c in obs_rows],
    gen=[c['id'] for c in gn_rows],
    risks=[dict(rid=r[0], rname=r[1], expo=r[3], need=r[3]>=EXPO_THRESHOLD,
                kc=[c['id'] for c in kc_rows if r[0] in c['risk_expo']],
                obs=[c['id'] for c in obs_rows if r[0] in c['risk_expo']]) for r in RISKS],
    gaps=[dict(rid=g['rid'], rname=g['rname'], expo=g['expo'], obs=g['obs']) for g in gaps],
    n_risk_ge=len([r for r in RISKS if r[3]>=EXPO_THRESHOLD]),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('derived.json done; gaps=', len(gaps), 'promo_gmv=', PROMO_GMV)
