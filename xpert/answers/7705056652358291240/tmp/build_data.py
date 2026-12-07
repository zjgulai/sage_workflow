#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056652358291240 · 内部控制与审计工作流/制定控制整改计划
场景：内部审计部2025-11完成「海外仓与关务合规专项审计」（报告日2025-11-15），
覆盖海外仓库存管理/关务与合规/汇率与资金管理/平台费用与结算四领域，缺陷清单11项
（初评重大2/重要5/一般4，含财务影响估计与首次/重复标记）。财务法务部须按整改管理
办法OC-R01~09制定《海外仓与关务合规整改计划》，提交2025-11-28审计委员会。
基准日=审计报告日2025-11-15。

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
from datetime import date, timedelta
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave74_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet

AUDIT_DATE = date(2025, 11, 15)
COMMITTEE_DATE = '2025-11-28'
DEADLINE = {'重大': AUDIT_DATE + timedelta(days=30),
            '重要': AUDIT_DATE + timedelta(days=90),
            '一般': AUDIT_DATE + timedelta(days=180)}
DL_STR = {k: v.isoformat() for k, v in DEADLINE.items()}
print('deadlines:', DL_STR)

# ============ 附件01 缺陷清单 ============
# (编号, 审计领域, 涉及控制点, 缺陷描述, 初评严重度, 是否重复, 根因分类, 财务影响USD,
#  建议整改方向, 责任部门)
FINDINGS = [
 ('OC-2025-001','海外仓库存管理','WH-01','墨西哥海外仓循环盘点未执行，Q3仅一次全盘，账实差异无法及时发现','重要','首次','监督缺位',28000,'建立月度循环盘点计划与差异处理流程','供应链中心'),
 ('OC-2025-002','海外仓库存管理','WH-02','海外仓库龄>90天呆滞库存未建立预警，涉及金额US$41,000','重要','重复','监督缺位',41000,'库龄预警规则+滞销处置流程','供应链中心'),
 ('OC-2025-003','海外仓库存管理','WH-03','退货翻新品未单独库位管理，与在售品混放，影响良品率','一般','首次','流程缺失',6500,'独立库位管理+翻新流程','供应链中心'),
 ('OC-2025-004','关务与合规','CUS-01','欧盟站VAT税号年审逾期2家仍在销售，存在合规与罚款风险','重大','首次','监督缺位',95000,'税号台账+到期预警+销售冻结联动','财务法务部'),
 ('OC-2025-005','关务与合规','CUS-02','墨西哥站NOM认证到期未跟踪，3个SKU认证过期仍在售','重要','首次','流程缺失',52000,'认证台账+到期预警+下架联动','供应链中心'),
 ('OC-2025-006','关务与合规','CUS-03','进口报关单证与实际货值不符未复核，抽样4票差异','重要','首次','人员执行',33000,'报关单证双人复核+差异留痕','财务法务部'),
 ('OC-2025-007','汇率与资金管理','FX-01','MXN/BRL应收未执行远期锁汇，Q3汇兑损失US$76,000超预算','重要','首次','制度未更新',76000,'修订汇率风险管理制度+锁汇执行','财务法务部'),
 ('OC-2025-008','平台费用与结算','PS-01','平台回款未按账期T+15监控，逾期应收US$118,000未预警','重大','重复','系统控制',118000,'回款账期自动监控+逾期预警','财务法务部'),
 ('OC-2025-009','平台费用与结算','PS-02','平台佣金阶梯费率变更未同步ERP，Q3多计平台费用US$19,500','一般','首次','系统控制',19500,'费率主数据同步接口+月度核对','财务法务部'),
 ('OC-2025-010','平台费用与结算','PS-03','TikTok Shop达人佣金结算未与订单匹配核对，差异US$24,000','一般','首次','流程缺失',24000,'佣金-订单匹配核对流程','海外运营中心'),
 ('OC-2025-011','海外仓库存管理','WH-04','TikTok Shop样品寄送未登记审批，Q3样品成本US$8,200未纳入费用','一般','首次','流程缺失',8200,'样品寄送登记审批流程','海外运营中心'),
]

# ============ 附件02 现行控制矩阵 ============
# (控制编号, 控制名称, 所属流程, 控制频率, 责任岗位, 当前状态)
CONTROLS = [
 ('WH-01','海外仓循环盘点','海外仓库存管理','月度', '仓储主管', '存在缺陷'),
 ('WH-02','库龄预警','海外仓库存管理','月度', '仓储主管', '存在缺陷'),
 ('WH-03','退货翻新库位管理','海外仓库存管理','按件', '仓库班组长', '存在缺陷'),
 ('WH-04','样品寄送登记','海外仓库存管理','按次', '运营专员', '存在缺陷'),
 ('WH-05','海外仓出入库复核','海外仓库存管理','按单', '仓储主管', '有效'),
 ('CUS-01','税号资质年审','关务与合规','年审', '税务专员', '存在缺陷'),
 ('CUS-02','产品认证跟踪','关务与合规','季度', '商品合规专员', '存在缺陷'),
 ('CUS-03','报关单证复核','关务与合规','按票', '报关专员', '存在缺陷'),
 ('CUS-04','HS编码归类复核','关务与合规','按票', '报关专员', '有效'),
 ('FX-01','汇率风险管理','汇率与资金管理','按季', '资金经理', '存在缺陷'),
 ('FX-02','银行账户权限','汇率与资金管理','季度', '资金经理', '有效'),
 ('PS-01','平台回款账期监控','平台费用与结算','月结', '结算专员', '存在缺陷'),
 ('PS-02','佣金费率主数据','平台费用与结算','变更时', '结算专员', '存在缺陷'),
 ('PS-03','达人佣金结算核对','平台费用与结算','月结', '结算专员', '存在缺陷'),
 ('PS-04','平台促销费用分摊','平台费用与结算','月结', '结算专员', '有效'),
]

# ============ 附件03 整改管理办法 OC-R01~09 ============
RULES = [
 ['OC-R01','整改时限','以审计报告日2025-11-15为起算日：重大缺陷≤30天（2025-12-15）、重要缺陷≤90天（2026-02-13）、一般缺陷≤180天（2026-05-14）；逾期未完成须书面说明并升级审计委员会','截止日=报告日+对应天数'],
 ['OC-R02','整改措施分类','整改措施分五类：补充控制点/流程重设/系统改造/人员调整/制度修订；每项缺陷须明确措施类型','—'],
 ['OC-R03','严重度复核','财务影响估计≥US$200,000→不得低于重大；US$50,000~200,000→不得低于重要；审计初评与本规则冲突时以本规则上调','按附件01财务影响列复核'],
 ['OC-R04','重复缺陷升级','连续两期审计重复出现的缺陷，严重度上调一级（一般→重要、重要→重大）；已达重大不再上调','附件01"是否重复"列=重复者适用'],
 ['OC-R05','根因-措施匹配','整改措施类型须与根因分类对应：流程缺失→流程重设或补充控制点；系统控制→系统改造（可加补充控制点）；人员执行→人员调整/权限收紧+培训；监督缺位→补充监督控制点；制度未更新→制度修订','映射关系见本表'],
 ['OC-R06','责任上限','单一责任人同时主导整改≤3项；超过3项须拆分责任或授权副职承担','按责任人汇总整改项数'],
 ['OC-R07','验收要求','整改完成后经责任部门自查+内部审计复核；重大缺陷须CFO签字验收；涉及关务/税务/认证类缺陷（OC-004/005/006）整改措施须经法务合规岗复核；验收通过后方可销号','—'],
 ['OC-R08','里程碑汇报','每月5日前向审计委员会报整改进度；重大缺陷每两周一次；2025-11-08~12-25为大促冻结窗，系统改造类整改的上线排期须避开冻结窗（可在窗前完成开发测试、窗后上线验收）','—'],
 ['OC-R09','资源约束','整改资源以责任部门"本轮可用整改人天"为限；超出须申请追加或调整排期','部门人天见附件04'],
]

# ============ 附件04 责任部门与人力台账 ============
# (部门, 负责人, 副职/可授权人, 编制, 本轮可用整改人天/月, 当前在手整改数)
TEAMS = [
 ('供应链中心','赵鹏','孙立',26,35,1),
 ('财务法务部','周婷','郑楠',12,55,2),
 ('海外运营中心','陈默','高翔',34,15,1),
 ('商品中心','吴桐','—',18,15,3),
]
TEAM_MAP = {t[0]: t for t in TEAMS}

# ============ 整改计划计算 ============
SEV_ORDER = {'一般': 0, '重要': 1, '重大': 2}
MEASURE_MAP = {
 '流程缺失': '流程重设+补充控制点',
 '系统控制': '系统改造',
 '人员执行': '人员调整/权限收紧+岗前培训',
 '监督缺位': '补充监督控制点（月度复核/台账/预警）',
 '制度未更新': '制度修订',
}
# 责任人分配：财务法务部5项拆分 周婷3/郑楠2（OC-R06）；供应链4项全由赵鹏（≤3? 4>3→拆分孙立）
OWNER_ASSIGN = {
 'OC-2025-005': ('孙立',),   # 供应链4项：赵鹏3+孙立1
 'OC-2025-006': ('郑楠',),   # 财务5项：周婷3+郑楠2
 'OC-2025-009': ('郑楠',),
}
EFFORT = {'OC-2025-001':10,'OC-2025-002':8,'OC-2025-003':6,'OC-2025-004':7,
          'OC-2025-005':9,'OC-2025-006':5,'OC-2025-007':12,'OC-2025-008':16,
          'OC-2025-009':11,'OC-2025-010':6,'OC-2025-011':5}
MEASURE_DETAIL = {
 'OC-2025-001':'建立墨西哥海外仓月度循环盘点计划（A/B/C分类覆盖），差异>0.3%触发复盘',
 'OC-2025-002':'建立库龄>90天呆滞库存预警（月度推送）+滞销处置审批流程',
 'OC-2025-003':'退货翻新品设独立库位与标识，翻新入库单独登记',
 'OC-2025-004':'建立欧盟VAT税号台账，到期前60天预警，逾期自动冻结站点销售',
 'OC-2025-005':'建立NOM认证台账，季度复核到期项，认证过期自动下架并通知平台',
 'OC-2025-006':'进口报关单证执行双人复核（制单≠复核），货值差异>2%升级审批',
 'OC-2025-007':'修订汇率风险管理制度：MXN/BRL应收≥US$50,000强制远期锁汇',
 'OC-2025-008':'平台回款账期自动监控，逾期>7天预警、>15天升级财务法务部',
 'OC-2025-009':'平台佣金阶梯费率接入ERP主数据，费率变更双人确认+月度核对',
 'OC-2025-010':'达人佣金结算与订单明细逐笔匹配，差异>1%退回重算',
 'OC-2025-011':'TikTok样品寄送登记审批流程，样品成本月度汇总纳入费用台账',
}

def plan_severity(f):
    """OC-R03 + OC-R04 复核后严重度"""
    sev = f[4]; impact = f[7]; repeat = f[5] == '重复'
    if impact >= 200000: floor = '重大'
    elif impact >= 50000: floor = '重要'
    else: floor = '一般'
    if SEV_ORDER[floor] > SEV_ORDER[sev]:
        sev = floor; note = 'OC-R03'
    else:
        note = ''
    if repeat and SEV_ORDER[sev] < 2:
        sev = {0: '重要', 1: '重大'}[SEV_ORDER[sev]]
        note = (note + '+OC-R04').lstrip('+')
    return sev, note

rows = []
for f in FINDINGS:
    sev, esc = plan_severity(f)
    dept = f[9]
    owners = OWNER_ASSIGN.get(f[0], (TEAM_MAP[dept][1],))
    owner = '、'.join(owners)
    rows.append(dict(id=f[0], area=f[1], ctrl=f[2], desc=f[3], sev0=f[4], repeat=f[5],
                     root=f[6], impact=f[7], suggest=f[8], dept=dept,
                     sev=sev, esc=esc or '—', measure_type=MEASURE_MAP[f[6]],
                     measure=MEASURE_DETAIL[f[0]], owners=list(owners), owner=owner,
                     dl=DL_STR[sev], effort=EFFORT[f[0]],
                     accept='责任部门自查+内审复核' + ('+CFO签字验收' if sev == '重大' else '')
                            + ('+法务合规岗复核' if f[0] in ('OC-2025-004','OC-2025-005','OC-2025-006') else '')))

from collections import Counter as _C
own_cnt = _C()
for r in rows:
    for o in r['owners']: own_cnt[o] += 1
assert all(v <= 3 for v in own_cnt.values()), own_cnt
dept_eff = _C()
for r in rows: dept_eff[r['dept']] += r['effort']
dept_cap = {t[0]: t[4] for t in TEAMS}
for d, e in dept_eff.items():
    assert e <= dept_cap[d], (d, e, dept_cap[d])

# ============ 附件落盘 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺陷清单'
hdr = ['缺陷编号','审计领域','涉及控制点','缺陷描述','初评严重度','是否重复','根因分类','财务影响估计(USD)','建议整改方向','责任部门']
data = [list(f) for f in FINDINGS]
style_sheet(ws, hdr, data, [14,16,10,58,10,8,10,16,30,14],
 '棉朵BloomBaby · 附件01 海外仓与关务合规专项审计缺陷清单（报告日2025-11-15）',
 notes=['口径说明：①财务影响估计=审计测算的潜在损失敞口（USD）；②"是否重复"=连续两期审计是否重复出现；③初评严重度为审计初评，最终严重度按OC-R03/R04复核确定；④本表不含整改结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_海外仓与关务合规缺陷清单.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制矩阵'
hdr = ['控制编号','控制名称','所属流程','控制频率','责任岗位','当前状态']
data = [list(c) for c in CONTROLS]
style_sheet(ws, hdr, data, [10,26,16,10,14,10],
 '棉朵BloomBaby · 附件02 海外仓与关务合规现行内部控制矩阵（截至2025-11-15）',
 notes=['口径说明：①"存在缺陷"=本次审计识别缺陷的控制点；②"有效"=抽样测试未发现缺陷；③控制编号与附件01缺陷清单"涉及控制点"一一对应。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_现行控制矩阵.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改管理办法'
hdr = ['规则编号','规则名称','口径','说明']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,18,85,36],
 '棉朵BloomBaby · 附件03 海外仓与关务合规整改管理办法 OC-R01~09',
 notes=['说明：①整改时限以审计报告日2025-11-15为起算日；②严重度复核与重复升级为硬性规则；③本办法经审计委员会2025-11-15审议通过。'])
wb.save(os.path.join(ATT, '附件03_整改管理办法与验收标准.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '责任部门台账'
hdr = ['部门','负责人','副职/可授权人','编制','本轮可用整改人天/月','当前在手整改数']
data = [list(t) for t in TEAMS]
style_sheet(ws, hdr, data, [16,10,14,8,20,14],
 '棉朵BloomBaby · 附件04 责任部门与人力台账（截至2025-11-15）',
 notes=['口径说明：①"本轮可用整改人天"为本轮整改计划可分配的资源上限（OC-R09）；②当前在手整改数为既有整改事项，仅供参考不占用本轮额度；③单一责任人同时主导整改≤3项（OC-R06）。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_责任部门与人力台账.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '整改总表'
hdr = ['缺陷编号','审计领域','缺陷摘要','初评严重度','整改后严重度','升级依据','根因','整改措施类型','整改措施','责任部门','责任人','截止日期','预计人天','验收方式']
data = []
for r in rows:
    data.append([r['id'], r['area'], r['desc'][:40]+'…' if len(r['desc'])>40 else r['desc'],
                 r['sev0'], r['sev'], r['esc'], r['root'], r['measure_type'], r['measure'],
                 r['dept'], r['owner'], r['dl'], r['effort'], r['accept']])
style_sheet(ws, hdr, data, [14,16,44,10,10,12,10,16,44,12,10,12,10,30],
 '棉朵BloomBaby · 海外仓与关务合规整改计划总表（审计报告日2025-11-15，提交审计委员会2025-11-28）',
 notes=['口径：①整改后严重度按OC-R03（财务影响）与OC-R04（重复升级）复核；②截止日期=报告日+30/90/180天；③责任人按OC-R06拆分；④OC-004/005/006验收须加法务合规岗复核（OC-R07）。'], freeze=4)

ws = wb.create_sheet('里程碑与汇报')
hdr = ['事项','安排','依据']
sev_cnt = Counter(r['sev'] for r in rows)
data = [
 ['整改总体时限','重大3项→2025-12-15；重要4项→2026-02-13；一般4项→2026-05-14','OC-R01'],
 ['月度进度汇报','每月5日前向审计委员会报整改进度（2025-12-05/2026-01-05/02-05/03-05/04-05/05-05）','OC-R08'],
 ['重大缺陷专项汇报','重大缺陷每两周一次（2025-11-28/12-12/12-26起）','OC-R08'],
 ['大促冻结窗','2025-11-08~12-25冻结窗内系统改造类整改（OC-008/009）上线排期须避开：窗前完成开发测试、窗后上线验收','OC-R08'],
 ['关务专项复核','OC-004（VAT税号）/OC-005（NOM认证）/OC-006（报关单证）整改措施须经法务合规岗复核后方可验收','OC-R07'],
 ['验收销号','整改完成后责任部门自查+内审复核；重大缺陷须CFO签字验收后方可销号','OC-R07'],
 ['逾期处理','逾期未完成须书面说明并升级审计委员会','OC-R01'],
]
style_sheet(ws, hdr, data, [22,95,12],
 '棉朵BloomBaby · 整改里程碑与汇报计划',
 notes=[f'整改后严重度分布：重大{sev_cnt["重大"]}项/重要{sev_cnt["重要"]}项/一般{sev_cnt["一般"]}项（合计{len(rows)}项）。'], freeze=4)

ws = wb.create_sheet('资源汇总')
hdr = ['部门','本轮可用整改人天/月','本轮分配人天','占用率%','责任人','整改项数']
data = []
for t in TEAMS:
    d = t[0]
    items = [r for r in rows if r['dept'] == d]
    if not items: continue
    eff = sum(r['effort'] for r in items)
    owners = sorted(set(o for r in items for o in r['owners']))
    data.append([d, t[4], eff, round(eff/t[4]*100, 1), '、'.join(owners), len(items)])
tot_eff = sum(r['effort'] for r in rows)
data.append(['合计','—',tot_eff,'—','—',len(rows)])
style_sheet(ws, hdr, data, [16,20,14,10,20,10],
 '棉朵BloomBaby · 整改资源汇总（OC-R09口径）',
 notes=['口径：①分配人天=各缺陷预计整改人天合计；②占用率=分配/可用整改人天；③单一责任人主导整改≤3项（OC-R06已满足）。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 审计报告日{AUDIT_DATE.isoformat()}；整改计划提交审计委员会{COMMITTEE_DATE}；规则依据附件03 OC-R01~09。',
 f'2. 缺陷总数{len(rows)}项：初评重大{sum(1 for r in rows if r["sev0"]=="重大")}、重要{sum(1 for r in rows if r["sev0"]=="重要")}、一般{sum(1 for r in rows if r["sev0"]=="一般")}。',
 f'3. 整改后严重度：重大{sev_cnt["重大"]}、重要{sev_cnt["重要"]}、一般{sev_cnt["一般"]}。升级1项：OC-2025-002（重要+重复→重大，OC-R04）；OC-2025-008虽标记重复但已达重大，按OC-R04不再上调。',
 '4. 截止日期：重大2025-12-15/重要2026-02-13/一般2026-05-14（报告日+30/90/180天）。',
 '5. 责任分配：供应链中心4项拆分——赵鹏主导OC-001/002/003、孙立主导OC-005；财务法务部5项拆分——周婷主导OC-004/006/007、郑楠主导OC-008/009；海外运营中心2项由陈默主导；单一责任人≤3项（OC-R06）。',
 f'6. 资源：本轮分配合计{tot_eff}人天，三部门可用额度内（OC-R09）；大促冻结窗2025-11-08~12-25内系统改造类整改上线排期须避开（OC-R08）。',
 '7. 验收：责任部门自查+内审复核；重大缺陷须CFO签字验收；OC-004/005/006关务税务认证类整改须加法务合规岗复核（OC-R07）。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = __import__('openpyxl').styles.Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '海外仓与关务合规整改计划.xlsx'))

# ============ derived.json ============
sev_cnt = Counter(r['sev'] for r in rows)
json.dump(dict(
    audit_date=AUDIT_DATE.isoformat(), committee_date=COMMITTEE_DATE,
    deadlines=DL_STR, n_findings=len(rows),
    sev0_cnt=dict(Counter(r['sev0'] for r in rows)),
    sev_cnt=dict(sev_cnt),
    escalations=[dict(id=r['id'], sev0=r['sev0'], sev=r['sev'], esc=r['esc'], impact=r['impact'], repeat=r['repeat']) for r in rows if r['esc'] != '—'],
    rows=[dict(id=r['id'], area=r['area'], sev0=r['sev0'], sev=r['sev'], esc=r['esc'], root=r['root'],
               measure_type=r['measure_type'], dept=r['dept'], owners=r['owners'], owner=r['owner'],
               dl=r['dl'], effort=r['effort'], impact=r['impact'], repeat=r['repeat']) for r in rows],
    dept_effort={d: sum(r['effort'] for r in rows if r['dept']==d) for d in dept_eff},
    dept_cap={d: dept_cap[d] for d in dept_eff},
    owner_cnt=dict(own_cnt), total_effort=tot_eff,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('findings:', len(rows), 'sev0:', dict(Counter(r['sev0'] for r in rows)), 'sev:', dict(sev_cnt))
for r in rows: print(r['id'], r['sev0'],'->',r['sev'], r['esc'], r['dept'], r['owner'], r['dl'], r['effort'],'人天')
print('dept_effort:', dict(dept_eff), 'owner_cnt:', dict(own_cnt))
