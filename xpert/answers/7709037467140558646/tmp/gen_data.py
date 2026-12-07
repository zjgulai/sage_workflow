#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467140558646 配置战略资源预算（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 2027年度战略专项预算——14项战略举措争夺固定盘子
#   多维加权评分(35/30/20/15) → 边际产出(增量净利/需求)排序判例 → 顺序分配与部分满足
#   (min(需求,盘子剩余,部门预算剩余); 盘子耗尽按序截断) → 部门约束校验
#   (预算归口上限/执行人月产能上限/人效上限) → 预算分配表输出。
# 与同s3姊妹题T4(7709037456607399743,年度总预算编制+拨付计划)差异化：本题为举措级分配排序口径。
# 自包含：全部数据内联；样式复用 tmp/package_template/xlsx_common.py；数字全部由本脚本重算。
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE = '2026-11-02'   # 预算分配基准日（2026-10-29董事会批准2027年度战略专项预算框架）
YEAR = '2027'

# ============================================================
# 部门基线（6个归口部门）：战略项目组编制/利用率→年度可用产能人月
#   预算归口上限（万元/年）、人效上限（万元/人月）、2026年战略投入基线
# ============================================================
DEPTS = [
 # 编号, 部门, 战略项目组编制(人), 年利用率, 预算归口上限(万元), 人效上限(万元/人月), 2026战略投入(万元), 备注
 ('SP', '商品中心',     6, 0.85, 2400, 32, 1850, '奶粉/辅食/洗护新品与会员体系归口'),
 ('PP', '品牌营销中心', 5, 0.85, 1800, 32, 1620, '品牌 Campaign/联名/IP 与投放归口'),
 ('QY', '渠道运营中心', 6, 0.85, 1600, 32, 1480, '天猫/抖音/快手/线下门店渠道归口'),
 ('YS', '供应链中心',   5, 0.85, 1400, 32, 1290, '生产/仓储/物流改造归口'),
 ('SZ', '数字化中心',   4, 0.85,  900, 35,  760, '数据中台/客服AI/系统建设归口（人效上限放宽至35）'),
 ('HJ', '海外运营中心', 3, 0.85, 1200, 32, 1010, 'TikTok Shop/跨境本地化仓归口'),
]
DEPT = {d[0]: dict(code=d[0], name=d[1], head=d[2], util=d[3], bud_cap=d[4],
                  eff_cap=d[5], base26=d[6], note=d[7]) for d in DEPTS}
for d in DEPT.values():
    d['cap_pm'] = round(d['head'] * 12 * d['util'], 1)   # 年度可用产能（人月）=编制×12×利用率
print('部门产能(人月):', {k: v['cap_pm'] for k, v in DEPT.items()})

# ============================================================
# 战略举措申报清单（14项）：编号/名称/归口/战略方向/申报需求(万元)/
#   预计年度增量净利(万元)/执行人月需求(人月,刚性)/四维得分(0-100)/摘要/备注
# 四维得分为申报评审输入；综合得分、边际产出、排序均由本脚本计算，不内置结论列。
# ============================================================
INIT = [
 # 编号, 名称, 部门, 战略方向, 需求(万), 增量净利(万), 人月, 契合, 收益, 可行, 风控, 摘要, 备注
 ('ZC-01', '天猫双11年度大促全案战役',        'PP', '渠道增长',   600, 240, 20, 88, 82, 85, 78,
  '覆盖预售/开门红/狂欢节三波次，联动达人+会员券+直播', '历史大促ROI验证充分'),
 ('ZC-02', '抖音自播团队扩建与精准投流',      'QY', '渠道增长',   750, 300, 25, 85, 80, 75, 72,
  '自播团队扩至18人，投流账户矩阵化运营', '依赖达人资源稳定性'),
 ('ZC-03', '奶粉会员复购私域体系',            'SP', '品类深耕',   520, 208, 17, 82, 78, 80, 75,
  '会员分层+订阅制+唤醒召回，覆盖0-3岁奶粉用户', '复购数据基础已具备'),
 ('ZC-04', 'TikTok Shop东南亚三站点上线',     'HJ', '出海拓展',   900, 405, 30, 90, 88, 70, 68,
  '印尼/泰国/越南三站点冷启动，含本地仓对接', '海外运营团队仅3人，产能紧张'),
 ('ZC-05', '线下母婴集合店新开8家',           'QY', '渠道增长',  1100, 330, 37, 80, 72, 65, 70,
  '华东/华南核心商圈集合店，单店模型已验证', '选址与加盟商谈判周期长'),
 ('ZC-06', '纸尿裤产线柔性化改造',            'YS', '供应链',     980, 294, 33, 86, 76, 72, 74,
  '产线换型时间压缩50%，支撑多规格小批量', '改造期产能短期下降风险'),
 ('ZC-07', '全渠道数据中台二期建设',          'SZ', '数字化',     560, 168, 14, 78, 70, 80, 82,
  '打通天猫/抖音/线下会员数据，实时经营看板', '一期已上线，二期聚焦实时化'),
 ('ZC-08', '品牌联名IP年度合作3个',           'PP', '品牌建设',   420, 189, 14, 76, 84, 78, 76,
  '与母婴IP/童书IP联名，覆盖纸尿裤+辅食', 'IP授权费占比高'),
 ('ZC-09', '新品研发管线（辅食+洗护）',       'SP', '品类深耕',   680, 238, 23, 84, 74, 68, 70,
  '6款新品立项到试产，覆盖高端辅食与敏感肌洗护', '研发周期18个月'),
 ('ZC-10', '客服AI外呼与智能工单系统',        'SZ', '数字化',     380, 152, 13, 74, 80, 82, 80,
  'AI外呼挽回流失客户，工单自动分派降30%人力', '需与现有CRM对接'),
 ('ZC-11', 'KOL种草矩阵年度投放包',           'PP', '品牌建设',   480, 144, 16, 72, 68, 80, 78,
  '腰部KOL矩阵500+人，按GMV分成结算', '种草到转化链路较长'),
 ('ZC-12', '华北仓自动化立体库改造',          'YS', '供应链',     720, 216, 24, 82, 72, 66, 72,
  '华北仓立体库+分拣自动化，履约时效提升', '土建周期约8个月'),
 ('ZC-13', '私域社群年度精细化运营',          'QY', '渠道增长',   350, 140, 12, 70, 76, 85, 82,
  '500个垂类社群分层运营，月度活动SOP', '人力依赖度高但风险低'),
 ('ZC-14', '跨境美西本地化仓建设',            'HJ', '出海拓展',   850, 297, 28, 88, 82, 62, 66,
  '美西海外仓投入使用，北美站履约时效7→3天', '海外团队产能已被ZC-04占用'),
]
assert len(INIT) == 14
I = {r[0]: dict(no=r[0], name=r[1], dept=r[2], dir=r[3], ask=r[4], np=r[5],
               pm=r[6], s_fit=r[7], s_gain=r[8], s_exec=r[9], s_risk=r[10],
               desc=r[11], note=r[12]) for r in INIT}

# ============================================================
# 预算盘子与规则常量（与附件02 BR-01~10、附件04一致）
# ============================================================
POOL_TOTAL = 8000          # 战略专项预算总额（万元）
RESERVE_RATE = 0.20        # 预留比例20%
RESERVE = round(POOL_TOTAL * RESERVE_RATE)          # 1600
ALLOC_POOL = POOL_TOTAL - RESERVE                    # 可分配额度6400
W = dict(fit=0.35, gain=0.30, exec=0.20, risk=0.15)  # BR-03权重

# ---- BR-03 综合得分 / BR-04 边际产出 / BR-05 排序键 ----
for it in I.values():
    it['score'] = round(it['s_fit']*W['fit'] + it['s_gain']*W['gain']
                        + it['s_exec']*W['exec'] + it['s_risk']*W['risk'], 2)
    it['marginal'] = round(it['np'] / it['ask'], 4)   # 边际产出=增量净利/需求
order = sorted(I.values(), key=lambda x: (-x['score'], -x['marginal'], x['no']))
RANK = {it['no']: i+1 for i, it in enumerate(order)}
print('排序:', [(it['no'], it['score'], it['marginal']) for it in order])

# ---- BR-06/07/08 顺序分配与部门约束 ----
dept_used_bud = {c: 0 for c in DEPT}
dept_used_pm = {c: 0.0 for c in DEPT}
alloc = {}   # no -> dict(alloc, pm_used, status, reason)
pool = ALLOC_POOL
for it in order:
    no, dept = it['no'], it['dept']
    d = DEPT[dept]
    if pool <= 0:
        alloc[no] = dict(alloc=0, pm_used=0.0, status='顺延', reason='盘子耗尽·按序截断')
        continue
    # BR-07 产能硬约束：申报人月为刚性需求，部门剩余产能不足→整体顺延
    if it['pm'] > round(d['cap_pm'] - dept_used_pm[dept], 1) + 1e-9:
        alloc[no] = dict(alloc=0, pm_used=0.0, status='顺延',
                         reason='部门产能不足（需%d人月>剩余%.1f人月）' % (it['pm'], d['cap_pm']-dept_used_pm[dept]))
        continue
    # BR-06/08 分配额度=min(需求,盘子剩余,部门预算剩余)
    pool_before = pool
    dept_bud_before = d['bud_cap'] - dept_used_bud[dept]
    a = min(it['ask'], pool_before, dept_bud_before)
    pm_used = round(it['pm'] * a / it['ask'], 2) if a > 0 else 0.0
    dept_used_bud[dept] += a
    dept_used_pm[dept] = round(dept_used_pm[dept] + pm_used, 2)
    pool = round(pool - a, 2)
    if a >= it['ask']:
        alloc[no] = dict(alloc=a, pm_used=pm_used, status='全额', reason='')
        continue
    # 部分满足：判定绑定约束（盘子剩余/部门预算上限，孰小且<需求）
    bind = []
    if pool_before <= dept_bud_before and pool_before < it['ask']:
        bind.append('盘子剩余')
    if dept_bud_before <= pool_before and dept_bud_before < it['ask']:
        bind.append('部门预算上限')
    alloc[no] = dict(alloc=a, pm_used=pm_used, status='部分满足',
                     reason='；'.join(bind) + '不足' if bind else '约束截断')

ALLOC_SUM = round(sum(v['alloc'] for v in alloc.values()), 2)
N_FULL = sum(1 for v in alloc.values() if v['status'] == '全额')
N_PART = sum(1 for v in alloc.values() if v['status'] == '部分满足')
N_DEFER = sum(1 for v in alloc.values() if v['status'] == '顺延')
print('分配: 全额%d 部分%d 顺延%d 合计%.0f 剩余盘子%.0f' % (N_FULL, N_PART, N_DEFER, ALLOC_SUM, pool))
for no in [it['no'] for it in order]:
    v = alloc[no]
    print(' ', no, I[no]['dept'], 'ask=%d alloc=%s status=%s pm=%.2f %s' %
          (I[no]['ask'], v['alloc'], v['status'], v['pm_used'], v['reason']))

# ---- BR-09 部门约束校验 ----
DEPT_CHECK = []
for c, d in DEPT.items():
    bud_used = dept_used_bud[c]
    pm_used = round(dept_used_pm[c], 2)
    eff = round(bud_used / pm_used, 2) if pm_used > 0 else 0.0
    ok_bud = bud_used <= d['bud_cap']
    ok_pm = pm_used <= d['cap_pm'] + 1e-9
    ok_eff = eff <= d['eff_cap'] + 1e-9
    DEPT_CHECK.append(dict(code=c, name=d['name'], bud_used=bud_used, bud_cap=d['bud_cap'],
                           bud_rem=d['bud_cap']-bud_used, pm_used=pm_used, cap_pm=d['cap_pm'],
                           pm_rem=round(d['cap_pm']-pm_used, 2), eff=eff, eff_cap=d['eff_cap'],
                           ok=ok_bud and ok_pm and ok_eff,
                           concl='通过' if ok_bud and ok_pm and ok_eff else '超限'))
for r in DEPT_CHECK:
    print(' dept', r['code'], 'bud %d/%d pm %.1f/%.1f eff %.2f/%.0f -> %s' %
          (r['bud_used'], r['bud_cap'], r['pm_used'], r['cap_pm'], r['eff'], r['eff_cap'], r['concl']))

# ============================================================
# 附件01 战略举措申报清单（14项·不含得分/排序结论列）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '举措申报清单'
write_title(ws, '棉朵BloomBaby · 附件01 2027年度战略举措申报清单（14项·基准日%s）' % BASE, 13)
ws.append([])
hdr = ['举措编号', '举措名称', '归口部门', '战略方向', '申报需求（万元）', '预计年度增量净利（万元）',
       '执行人月需求（人月）', '战略契合度(0-100)', '收益潜力(0-100)', '执行可行性(0-100)',
       '风险可控度(0-100)', '举措摘要', '申报部门备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in INIT:
    ws.append(list(r))
autowidth(ws, [10, 30, 10, 10, 14, 20, 16, 14, 12, 14, 12, 52, 34]); wrap_all(ws, 4)
ws.append([])
ws.append(['口径', '申报需求=该举措2027年度一次性预算申报额；预计年度增量净利=首个完整年度预计增量净利润；'
           '执行人月需求=归口部门战略项目组刚性人力投入（人月），不足1个整月按0.5人月粒度申报；'
           '四维得分为评审打分（0-100），综合得分与边际产出由预算专员按附件02 BR-03/04计算，本表不含结论列'])
wb.save(os.path.join(ATT, '附件01_2027年度战略举措申报清单.xlsx')); print('att01 done')

# ============================================================
# 附件02 预算分配规则与约束口径（BR-01~10）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分配规则'
write_title(ws, '棉朵BloomBaby · 附件02 2027年度战略预算分配规则与约束口径（BR-01~10·基准日%s）' % BASE, 4)
ws.append([])
ws.append(['规则编号', '规则名称', '判定/处理口径', '输出口径']); style_header(ws, ws.max_row, 4)
for r in [
 ['BR-01', '战略预算盘子', '2027年度战略专项预算总额8,000万元，以附件04资金来源构成为准', '分配分母'],
 ['BR-02', '预留与可分配额度', '总额20%为不可分配预留（风险准备金1,000万+机动授权600万），可分配额度=总额×80%=6,400万元；预留不参与举措分配', '可分配额度'],
 ['BR-03', '多维评分', '综合得分=战略契合度×35%+收益潜力×30%+执行可行性×20%+风险可控度×15%（四维均为0-100分，权重和=100%）', '综合得分(0-100)'],
 ['BR-04', '边际产出', '边际产出=预计年度增量净利÷申报需求（万元/万元），保留4位小数；用于排序判例与效率参照', '边际产出'],
 ['BR-05', '排序键', '综合得分降序→边际产出降序→举措编号升序；综合得分相同必须启用边际产出判例', '举措排序'],
 ['BR-06', '顺序分配与部分满足', '按排序逐项分配：保障额度=min(申报需求,盘子剩余,部门预算剩余)；盘子剩余≤0时该项及后续各项保障0（按序截断）；保障率<100%记「部分满足」', '保障额度/状态'],
 ['BR-07', '部门产能约束', '执行人月为刚性需求：举措申报人月>部门剩余产能（人月）时该项整体顺延（保障0），不做比例核减；已分配项人月占用=申报人月×保障额度÷申报需求', '顺延/人月占用'],
 ['BR-08', '部门预算约束', '同一部门累计保障额度≤部门预算归口上限；部门剩余不足时按BR-06以部门剩余截断该项', '部门归口校验'],
 ['BR-09', '人效校验', '部门人效=Σ保障额度÷Σ占用人月≤部门人效上限（万元/人月）；超限须压缩预算规模或顺延举措', '人效校验'],
 ['BR-10', '输出与顺延', '输出=预算分配表+评分排序明细+部门约束校验表+顺延建议；保障0或部分满足项列入2028年度滚动评审，顺延处理按附件05', '交付物结构'],
]:
    ws.append(r)
autowidth(ws, [10, 20, 100, 20]); wrap_all(ws, 4)

ws2 = wb.create_sheet('判例对照')
ws2.append(['判例类型', '实例', '判定', '依据']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('综合得分平分', 'ZC-07与ZC-13综合得分同为76.60', '启用边际产出判例：ZC-13=0.4000>ZC-07=0.3000，ZC-13排前', 'BR-05'),
 ('部分满足-盘子截断', 'ZC-11申报480万，分配至其时盘子剩余300万', '保障300万（保障率62.5%），记部分满足；其后ZC-05保障0', 'BR-06'),
 ('部分满足-部门预算', 'ZC-07申报560万，数字化中心预算剩余520万', '保障520万（保障率92.9%），记部分满足', 'BR-06/08'),
 ('产能整体顺延', 'ZC-14申报28人月，海外中心剩余产能0.6人月', '保障0整体顺延，不按300万预算余额比例核减', 'BR-07'),
 ('产能整体顺延', 'ZC-12申报24人月，供应链剩余产能18人月', '保障0整体顺延', 'BR-07'),
 ('盘子耗尽截断', 'ZC-11分配后盘子剩余0', 'ZC-05（末位）保障0，按序截断', 'BR-06'),
 ('人效贴线通过', '数字化中心人效=900÷26=34.62万/人月', '≤人效上限35，通过（贴线判例）', 'BR-09'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [18, 50, 60, 10]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件02_预算分配规则与约束口径.xlsx')); print('att02 done')

# ============================================================
# 附件03 部门编制与产能基线
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '部门产能基线'
write_title(ws, '棉朵BloomBaby · 附件03 部门编制与产能基线（6部门·基准日%s）' % BASE, 8)
ws.append([])
ws.append(['部门编号', '归口部门', '战略项目组编制（人）', '年利用率', '年度可用产能（人月）',
           '预算归口上限（万元/年）', '人效上限（万元/人月）', '2026年战略投入（万元）', '备注'])
style_header(ws, ws.max_row, 9)
for d in DEPTS:
    dd = DEPT[d[0]]
    ws.append([d[0], d[1], d[2], '%.0f%%' % (d[3]*100), dd['cap_pm'], d[4], d[5], d[6], d[7]])
autowidth(ws, [10, 14, 18, 10, 18, 20, 18, 20, 52]); wrap_all(ws, 4)
ws.append([])
ws.append(['口径', '年度可用产能=战略项目组编制×12×年利用率（人月）；产能为战略举措刚性约束（BR-07）；'
           '人效上限=部门归口预算÷占用人月的上限值，数字化中心因系统建设人力密集放宽至35万/人月'])

ws2 = wb.create_sheet('2026执行回顾')
ws2.append(['部门', '2026战略投入（万元）', '2026占用人月', '2026人效（万元/人月）', '2027申报需求合计（万元）', '备注']); style_header(ws2, 1, 6)
for d in DEPTS:
    dd = DEPT[d[0]]
    asks = sum(I[r[0]]['ask'] for r in INIT if I[r[0]]['dept'] == d[0])
    ws2.append([d[1], d[6], '—', '—', asks, '2026占用人月/人效以年度决算为准，本表仅列申报口径'])
autowidth(ws2, [14, 20, 16, 22, 24, 50]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件03_部门编制与产能基线.xlsx')); print('att03 done')

# ============================================================
# 附件04 资金来源与盘子测算
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资金来源'
write_title(ws, '棉朵BloomBaby · 附件04 2027年度战略专项预算资金来源与盘子测算（基准日%s）' % BASE, 3)
ws.append([])
ws.append(['资金来源', '金额（万元）', '说明']); style_header(ws, ws.max_row, 3)
for r in [
 ['经营现金流结余', 4800, '2026年度经营性现金流净额结余测算（财务部口径）'],
 ['银行银团战略授信', 2200, '已签授信协议项下2027年度可用额度'],
 ['战略储备金', 1000, '董事会战略储备专户结余'],
 ['合计', 8000, '战略专项预算总额（BR-01）'],
]:
    ws.append(r)
ws.append([])
ws.append(['预留构成', '金额（万元）', '启用条件']); style_header(ws, ws.max_row, 3)
for r in [
 ['风险准备金', 1000, '仅用于汇率/关税/供应链等不可预见风险，启用须董事会备案'],
 ['机动授权金', 600, '季度滚动启用，CEO+CFO联签，单笔≤300万元，董事会备案'],
 ['预留合计', 1600, '占总额20%（BR-02），不参与举措分配'],
 ['可分配额度', 6400, '=总额8000×80%，为举措分配唯一盘子'],
]:
    ws.append(r)
ws.append([])
ws.append(['现金安全线校验', '数值', '结论'])
style_header(ws, ws.max_row, 3)
for r in [
 ['分配后2027年末预测现金余额（万元）', 2600, '—'],
 ['现金安全线（万元）', 2000, '—'],
 ['校验结论', '余额≥安全线', '通过'],
]:
    ws.append(r)
autowidth(ws, [24, 14, 80]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件04_资金来源与盘子测算.xlsx')); print('att04 done')

# ============================================================
# 附件05 顺延举措与滚动评审规则（DE-01~05）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '顺延与滚动评审'
write_title(ws, '棉朵BloomBaby · 附件05 顺延举措处理与滚动评审规则（DE-01~05·基准日%s）' % BASE, 4)
ws.append([])
ws.append(['规则编号', '规则名称', '处理口径', '输出口径']); style_header(ws, ws.max_row, 4)
for r in [
 ['DE-01', '顺延举措认定', '保障额度=0的举措为顺延项；保障率<100%的举措为部分满足项，差额部分视同顺延需求', '顺延清单'],
 ['DE-02', '滚动评审', '顺延/部分差额举措列入2028年度滚动评审，排序优先级继承本次排序结果，2028Q1重新申报', '2028评审队列'],
 ['DE-03', '顺延重报要求', '2028年重新申报须更新边际产出测算与四维得分，不得沿用本次申报值', '重报材料'],
 ['DE-04', '产能顺延专项', '因部门产能不足顺延的举措，优先评估项目组扩编或外包执行方案，评估结论随滚动评审一并提交', '产能评估'],
 ['DE-05', '预留启用审批', '风险准备金启用须董事会备案；机动授权金启用须CEO+CFO联签且单笔≤300万元、董事会备案；启用记录纳入年度审计', '启用台账'],
]:
    ws.append(r)
autowidth(ws, [10, 20, 90, 20]); wrap_all(ws, 4)

ws2 = wb.create_sheet('顺延情景说明')
ws2.append(['情景', '触发条件', '处理', '责任方']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('盘子截断顺延', '分配至该项时盘子剩余=0', '保障0，列入2028滚动评审首位候选', '战略规划部'),
 ('部门预算顺延', '部门预算剩余<申报需求', '按部门剩余部分满足，差额列入滚动评审', '归口部门+战略规划部'),
 ('产能顺延', '申报人月>部门剩余产能', '整体顺延，优先评估扩编/外包', '归口部门'),
 ('部分满足补足', '保障率<100%且年度内盘子有结余', '结余盘子按滚动评审顺序补足，须CEO+CFO联签', '战略规划部'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [18, 40, 60, 20]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件05_顺延举措与滚动评审规则.xlsx')); print('att05 done')

# ============================================================
# deliverable《2027年度战略举措预算分配表.xlsx》（6 sheets）
# ============================================================
wb = openpyxl.Workbook()

# Sheet1 分配总览
ws = wb.active; ws.title = '分配总览'
write_title(ws, '棉朵BloomBaby · 2027年度战略举措预算分配表 · 分配总览（基准日%s · 规则BR-01~10）' % BASE, 4)
ws.append([])
ws.append(['项目', '金额/数量', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['战略专项预算总额（万元）', POOL_TOTAL, 'BR-01/附件04', '资金来源：经营现金流4800+银团授信2200+战略储备金1000'],
 ['不可分配预留（万元）', RESERVE, 'BR-02', '风险准备金1000+机动授权金600，占总额20%'],
 ['可分配额度（万元）', ALLOC_POOL, 'BR-02', '=总额8000×80%=6400，为举措分配唯一盘子'],
 ['实际分配合计（万元）', ALLOC_SUM, 'BR-06顺序分配', '14项申报合计9290万，盘子6400万'],
 ['盘子剩余（万元）', round(ALLOC_POOL - ALLOC_SUM, 2), 'BR-06', '按序截断后剩余0万元，全部分完'],
 ['勾稽校验', '分配6400+预留1600=总额8000', 'BR-01/02', '差额=0，通过'],
 ['保障结构', '全额%d项 / 部分满足%d项 / 顺延%d项' % (N_FULL, N_PART, N_DEFER), 'BR-06/07', '顺延含产能顺延2项+盘子截断1项'],
 ['占用人月合计', round(sum(v['pm_used'] for v in alloc.values()), 2), 'BR-07', '6部门产能合计275.4人月'],
 ['预计增量净利合计（万元）', round(sum(I[n]['np'] * (alloc[n]['alloc']/I[n]['ask']) for n in alloc), 1), 'BR-04按保障率折算', '分配预算对应首年预计增量净利'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [26, 40, 30, 70]); wrap_all(ws, 4)

# Sheet2 评分与排序明细
ws = wb.create_sheet('评分与排序明细')
write_title(ws, '报告 · 多维评分与排序明细（14项·综合得分=契合35%+收益30%+可行20%+风控15%）', 11)
ws.append([])
ws.append(['排序', '举措编号', '举措名称', '归口部门', '战略契合度', '收益潜力', '执行可行性', '风险可控度',
           '综合得分', '边际产出', '申报需求（万元）']); style_header(ws, ws.max_row, 11)
for it in order:
    ws.append([RANK[it['no']], it['no'], it['name'], DEPT[it['dept']]['name'],
               it['s_fit'], it['s_gain'], it['s_exec'], it['s_risk'], it['score'],
               it['marginal'], it['ask']])
autowidth(ws, [8, 10, 30, 12, 10, 10, 12, 10, 10, 12, 16]); wrap_all(ws, 4)
ws.append([])
ws.append(['判例', 'ZC-07与ZC-13综合得分同为76.60→按BR-05启用边际产出判例：ZC-13=0.4000>ZC-07=0.3000，ZC-13列第9、ZC-07列第10'])

# Sheet3 预算分配明细
ws = wb.create_sheet('预算分配明细')
write_title(ws, '输出 · 预算分配明细（14项·按排序顺序分配·基准日%s）' % BASE, 11)
ws.append([])
ws.append(['排序', '举措编号', '举措名称', '归口部门', '申报需求（万元）', '保障额度（万元）',
           '保障率', '状态', '占用人月（人月）', '顺延/截断原因', '备注']); style_header(ws, ws.max_row, 11)
for it in order:
    v = alloc[it['no']]
    rate = round(v['alloc'] / it['ask'] * 100, 1) if it['ask'] else 0
    ws.append([RANK[it['no']], it['no'], it['name'], DEPT[it['dept']]['name'], it['ask'],
               v['alloc'], '%.1f%%' % rate, v['status'], v['pm_used'], v['reason'] or '—', it['note']])
autowidth(ws, [8, 10, 30, 12, 14, 16, 10, 10, 16, 44, 40]); wrap_all(ws, 4)
ws.append([])
ws.append(['合计', '', '', '', sum(I[n]['ask'] for n in I), ALLOC_SUM, '',
           '全额%d/部分%d/顺延%d' % (N_FULL, N_PART, N_DEFER),
           round(sum(v['pm_used'] for v in alloc.values()), 2), '', ''])

# Sheet4 部门约束校验
ws = wb.create_sheet('部门约束校验')
write_title(ws, '报告 · 部门约束校验（6部门·预算归口/产能人月/人效三上限·BR-08/07/09）', 10)
ws.append([])
ws.append(['部门', '预算归口（万元）', '预算上限（万元）', '预算余量（万元）',
           '占用人月（人月）', '产能上限（人月）', '产能余量（人月）',
           '人效（万元/人月）', '人效上限（万元/人月）', '校验结论']); style_header(ws, ws.max_row, 10)
for r in DEPT_CHECK:
    ws.append([r['name'], r['bud_used'], r['bud_cap'], r['bud_rem'], r['pm_used'], r['cap_pm'],
               r['pm_rem'], r['eff'], r['eff_cap'], r['concl']])
autowidth(ws, [14, 16, 16, 16, 16, 16, 16, 18, 18, 12]); wrap_all(ws, 4)
ws.append([])
ws.append(['说明', '数字化中心人效34.62万/人月≤上限35（贴线通过）；供应链/海外产能余量分别为18.0/0.6人月，'
           '导致ZC-12/ZC-14产能顺延；数字化预算归口900万已达上限，导致ZC-07部分满足'])

# Sheet5 顺延与管理建议
ws = wb.create_sheet('顺延与管理建议')
write_title(ws, '报告 · 顺延举措与管理建议（3项顺延+2项部分差额·DE-01~05）', 6)
ws.append([])
ws.append(['举措', '排序', '申报需求（万元）', '保障额度（万元）', '顺延/差额（万元）', '原因与建议']); style_header(ws, ws.max_row, 6)
for no in ['ZC-14', 'ZC-12', 'ZC-05', 'ZC-07', 'ZC-11']:
    it, v = I[no], alloc[no]
    gap = it['ask'] - v['alloc']
    if v['status'] == '顺延':
        tag = '顺延'
    else:
        tag = '部分差额'
    reason_map = {
        'ZC-14': '海外运营中心产能耗尽（ZC-04占用30/30.6人月），28人月刚性需求无法承接→整体顺延。建议：2028滚动评审优先评估海外项目组扩编至5人或美西仓外包运营方案（DE-04）',
        'ZC-12': '供应链中心产能余量18人月<申报24人月→整体顺延。建议：评估华北仓改造分两期实施（一期立体库二期分拣），或外包土建监理降低内部人月占用',
        'ZC-05': '排序末位且盘子在ZC-11处耗尽→按序截断保障0。建议：线下集合店扩张顺延至2028，届时以单店模型验证数据重新申报（DE-03）',
        'ZC-07': '数字化中心预算归口900万已达上限，本项获520/560万（差额40万）。建议：差额40万列入滚动评审，或由机动授权金按DE-05流程补足',
        'ZC-11': '盘子在本项处截断，仅获300/480万（差额180万）。建议：KOL种草按保障额度300万缩减投放规模，差额180万列入2028滚动评审',
    }
    ws.append([it['name'], RANK[no], it['ask'], v['alloc'], gap, '%s｜%s' % (tag, reason_map[no])])
autowidth(ws, [30, 8, 16, 16, 16, 90]); wrap_all(ws, 4)

# Sheet6 口径说明
ws = wb.create_sheet('口径说明')
write_title(ws, '口径说明（BR-01~10与数据来源）', 2)
ws.append([])
ws.append(['规则', '内容']); style_header(ws, ws.max_row, 2)
for r in [
 ['BR-01 预算盘子', '2027年度战略专项预算总额8,000万元'],
 ['BR-02 预留', '总额20%预留（风险准备1000+机动授权600）不可分配；可分配额度=总额×80%=6400万元'],
 ['BR-03 多维评分', '综合得分=战略契合×35%+收益潜力×30%+执行可行性×20%+风险可控×15%'],
 ['BR-04 边际产出', '边际产出=预计年度增量净利÷申报需求（万元/万元），保留4位小数'],
 ['BR-05 排序键', '综合得分降序→边际产出降序→举措编号升序；平分必须启用边际产出判例'],
 ['BR-06 顺序分配', '保障额度=min(需求,盘子剩余,部门预算剩余)；盘子耗尽按序截断；保障率<100%为部分满足'],
 ['BR-07 部门产能', '申报人月为刚性需求，部门剩余产能不足→整体顺延不核减；占用人月按保障率折算'],
 ['BR-08 部门预算', '部门累计保障额度≤预算归口上限，不足时按剩余截断'],
 ['BR-09 人效校验', '部门人效=Σ保障额度÷Σ占用人月≤人效上限（万元/人月）'],
 ['BR-10 输出与顺延', '分配表+排序明细+约束校验+顺延建议；顺延/差额列入2028滚动评审（附件05 DE-01~05）'],
 ['数据来源', '附件01举措申报/附件02规则口径/附件03部门产能/附件04资金来源/附件05顺延规则；全部数字可独立复算'],
 ['关键判例', 'ZC-07/ZC-13综合得分平分76.60→边际产出判例ZC-13优先；ZC-07部门预算截断520/560；ZC-11盘子截断300/480；ZC-14/ZC-12产能整体顺延；ZC-05末位截断0'],
]:
    ws.append(list(r))
autowidth(ws, [18, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '2027年度战略举措预算分配表.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE, year=YEAR,
    pool_total=POOL_TOTAL, reserve=RESERVE, reserve_rate=RESERVE_RATE, alloc_pool=ALLOC_POOL,
    weights=W,
    initiatives=[dict(no=it['no'], name=it['name'], dept=it['dept'], ask=it['ask'], np=it['np'],
                      pm=it['pm'], s_fit=it['s_fit'], s_gain=it['s_gain'], s_exec=it['s_exec'],
                      s_risk=it['s_risk'], score=it['score'], marginal=it['marginal']) for it in I.values()],
    ranking=[dict(rank=RANK[it['no']], no=it['no'], score=it['score'], marginal=it['marginal']) for it in order],
    alloc={no: dict(ask=I[no]['ask'], alloc=v['alloc'], rate=round(v['alloc']/I[no]['ask'],4),
                    status=v['status'], pm_used=v['pm_used'], reason=v['reason']) for no, v in alloc.items()},
    alloc_sum=ALLOC_SUM, pool_remain=round(ALLOC_POOL-ALLOC_SUM, 2),
    count=dict(full=N_FULL, part=N_PART, defer=N_DEFER),
    dept_check=DEPT_CHECK,
    dept_used_bud=dept_used_bud, dept_used_pm={k: round(v,2) for k,v in dept_used_pm.items()},
    total_pm_used=round(sum(v['pm_used'] for v in alloc.values()), 2),
    np_weighted=round(sum(I[n]['np'] * (alloc[n]['alloc']/I[n]['ask']) for n in alloc), 1),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
