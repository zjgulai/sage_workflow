#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037425339830052 测算战略方案价值（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 2026年度战略规划委员会——3个候选战略方案组合价值测算
#   A棉朵臻选高端线升级(品类纵深) / B内容电商与线下门店渠道升级(渠道升级) / C东南亚三国跨境出海(出海)
#   分年现金流→NPV/回收期/IRR + 乐观×1.20(25%)/基准×1.00(50%)/悲观×0.75(25%)三情景期望NPV
#   + YS-01~06约束下7组合枚举筛选最优解。单位CNY万元；估值期2026-2029共4年；折现率10%。
# 自包含：全部数据内联；样式复用 tmp/package_template/xlsx_common.py；数字全部由本脚本重算。
import json, os, sys, datetime as dt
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

BASE = dt.date(2025, 12, 15)     # 2026年度战略规划委员会决策基准日
YEARS = [2026, 2027, 2028, 2029] # 估值期4年
DISC = 0.10                      # 折现率10%/年（GZ-03）
SCEN = [('乐观', 1.20, 0.25), ('基准', 1.00, 0.50), ('悲观', 0.75, 0.25)]  # GZ-07

# ============================================================
# 战略方案清单（3个）：初始投资/年运营成本/毛利率/4年预测收入（CNY万元）
# ============================================================
PLANS = [
 dict(code='A', name='棉朵臻选高端线升级', direction='品类纵深', dept='商品中心',
      invest=4200.0, opex=1900.0, margin=0.54, rev=[2800.0, 6200.0, 10500.0, 14000.0],
      start='2026Q1',
      note='纸尿裤臻选高端线+有机奶粉提价与配方升级；依赖高端线配方注册(2026-02完成)'),
 dict(code='B', name='内容电商与线下门店渠道升级', direction='渠道升级', dept='品牌营销中心',
      invest=2600.0, opex=1400.0, margin=0.48, rev=[2600.0, 5000.0, 7800.0, 10500.0],
      start='2026Q1',
      note='天猫/抖音/快手内容电商矩阵+国内线下门店即时零售改造；依赖渠道授权与直播场地(2026-01)'),
 dict(code='C', name='东南亚三国跨境出海', direction='出海拓展', dept='海外运营中心',
      invest=3000.0, opex=1500.0, margin=0.43, rev=[2200.0, 5400.0, 8800.0, 12500.0],
      start='2026Q2',
      note='印尼/越南/泰国三国跨境（TikTok Shop+本地履约）；海外收入已按USD/CNY=7.10等预算汇率折算；依赖本地合规资质(2026-03)'),
]
PLAN = {p['code']: p for p in PLANS}
assert len(PLANS) == 3

# ============================================================
# 估值计算：CF=收入×毛利率−年运营成本；NPV=-投资+ΣCF_t/1.10^t
# ============================================================
def cf_series(p, mult=1.0):
    return [p['rev'][i] * mult * p['margin'] - p['opex'] for i in range(4)]

def npv_of(p, mult=1.0):
    cfs = cf_series(p, mult)
    return -p['invest'] + sum(cfs[t] / (1 + DISC) ** (t + 1) for t in range(4))

def payback(p):
    """未折现累计现金流首次≥0的年内线性插值（年）；CF0=-初始投资"""
    cum = -p['invest']
    for t, cf in enumerate(cf_series(p)):
        prev = cum
        cum += cf
        if cum >= 0:
            # 第t+1年内由prev升至cum，插值比例=(0-prev)/(cum-prev)
            frac = (0 - prev) / (cum - prev) if cum != prev else 0.0
            return t + frac
    return None

def irr_of(p):
    """年金流IRR：现金流序列[-invest, CF1..CF4]，二分法求NPV(r)=0"""
    cfs = [-p['invest']] + cf_series(p)
    def npv_r(r):
        return sum(cf / (1 + r) ** t for t, cf in enumerate(cfs))
    lo, hi = -0.5, 5.0
    flo, fhi = npv_r(lo), npv_r(hi)
    if flo * fhi > 0:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        fm = npv_r(mid)
        if flo * fm <= 0:
            hi, fhi = mid, fm
        else:
            lo, flo = mid, fm
    return (lo + hi) / 2

# 单方案指标
for p in PLANS:
    p['cf'] = cf_series(p)
    p['npv_base'] = npv_of(p)
    p['npv_opt'] = npv_of(p, 1.20)
    p['npv_pess'] = npv_of(p, 0.75)
    p['npv_exp'] = 0.25 * p['npv_opt'] + 0.50 * p['npv_base'] + 0.25 * p['npv_pess']
    p['payback'] = payback(p)
    p['irr'] = irr_of(p)
    p['cash26'] = p['invest'] + max(0.0, -p['cf'][0])   # 2026现金消耗=投资+首年经营净亏损
    p['roi5'] = sum(p['cf']) / p['invest']              # 未折现总回报/投资

print('=== 单方案指标（CNY万元）===')
for p in PLANS:
    print('%s %s: CF=%s NPV=%.2f 乐观=%.2f 悲观=%.2f 期望=%.2f 回收期=%.2f年 IRR=%.2f%% 现金26=%.0f ROI=%.1f%%' % (
        p['code'], p['name'], ['%.1f' % x for x in p['cf']], p['npv_base'], p['npv_opt'],
        p['npv_pess'], p['npv_exp'], p['payback'], p['irr'] * 100, p['cash26'], p['roi5'] * 100))

# ============================================================
# 组合约束（YS-01~06）与7组合枚举
# ============================================================
INV_CAP = 7500.0     # YS-01 投资上限
NPV_GATE = 0.0       # YS-02 正NPV门槛
CASH_CAP = 7600.0    # YS-06 2026现金消耗上限
SYNERGY = dict(pair=('A', 'B'), per_year=800.0)   # YS-05 A+B同选追加800万/年人力
ANNUITY4 = sum(1 / (1 + DISC) ** t for t in range(1, 5))   # 4年年金现值因子@10%
SYNERGY_PV = SYNERGY['per_year'] * ANNUITY4
print('YS-05 A+B扣减=800万/年×年金因子%.6f=%.2f万元' % (ANNUITY4, SYNERGY_PV))

def combo_eval(members):
    """members: 方案code元组（按PLANS顺序）。返回(dict含可行性判定与NPV)"""
    ms = [PLAN[c] for c in members]
    inv = sum(p['invest'] for p in ms)
    cash = sum(p['cash26'] for p in ms)
    npv_raw = sum(p['npv_base'] for p in ms)
    npv_adj = npv_raw
    notes = []
    # YS-05: A+B同选触发组合层面扣减（一次性）；含A+B的任意超集组合同样触发
    if SYNERGY['pair'][0] in members and SYNERGY['pair'][1] in members:
        npv_adj -= SYNERGY_PV
        notes.append('YS-05扣减%.2f万(800万/年×4年年金现值)' % SYNERGY_PV)
    feas = True
    if inv > INV_CAP + 1e-9:
        feas = False; notes.append('YS-01投资%.0f>%.0f' % (inv, INV_CAP))
    if cash > CASH_CAP + 1e-9:
        feas = False; notes.append('YS-06现金%.0f>%.0f' % (cash, CASH_CAP))
    if any(p['npv_base'] <= NPV_GATE for p in ms):
        feas = False; notes.append('YS-02存在基准NPV≤0方案')
    return dict(members=members, names='、'.join(p['name'] for p in ms), inv=inv, cash=cash,
                npv_raw=npv_raw, npv_adj=npv_adj, feas=feas, notes='；'.join(notes))

import itertools
COMBOS = []
for r in range(1, 4):
    for combo in itertools.combinations([p['code'] for p in PLANS], r):
        COMBOS.append(combo_eval(combo))
# 按规模降序、字典序排列展示（与参考包一致：大组合在前）
COMBOS.sort(key=lambda c: (-len(c['members']), c['members']))
FEAS = [c for c in COMBOS if c['feas']]
BEST = max(FEAS, key=lambda c: c['npv_adj'])
print('=== 组合枚举（7个）===')
for c in COMBOS:
    print('%s inv=%.0f cash=%.0f npv_raw=%.2f npv_adj=%.2f feas=%s %s' % (
        '+'.join(c['members']), c['inv'], c['cash'], c['npv_raw'], c['npv_adj'], c['feas'], c['notes']))
print('入选组合=%s NPV=%.2f' % ('+'.join(BEST['members']), BEST['npv_adj']))

# ============================================================
# 附件01 战略方案清单与投资测算
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '方案清单'
write_title(ws, '棉朵BloomBaby · 2026年度战略方案清单与投资测算（战略规划部%s版·单位：万元）' % BASE.isoformat(), 12)
ws.append([])
ws.append(['口径：①初始投资=2026年Q1~Q2一次性投入，含系统/渠道/首批营销建设；②年运营成本=2026-2029每年持续运营支出；③毛利率=方案收入对应的贡献毛利率；④预测收入=方案带来的新增收入（CNY万元/年），非公司总收入；海外收入已按预算汇率折算（USD/CNY=7.10锚点）；⑤估值期2026-2029共4年。'])
ws.append([])
hdr = ['方案代码', '方案名称', '战略方向', '责任部门', '初始投资(万元)', '年运营成本(万元/年)', '毛利率%',
       '预测收入2026', '预测收入2027', '预测收入2028', '预测收入2029', '启动时点', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for p in PLANS:
    ws.append([p['code'], p['name'], p['direction'], p['dept'], p['invest'], p['opex'],
               round(p['margin'] * 100, 1)] + p['rev'] + [p['start'], p['note']])
autowidth(ws, [10, 30, 10, 14, 14, 18, 10, 12, 12, 12, 12, 10, 60]); wrap_all(ws, 4)

ws2 = wb.create_sheet('收入假设摘要')
ws2.append(['方案代码', '方案名称', '4年累计收入(万元)', '4年累计毛利贡献(万元)', '4年总成本(万元)', '备注'])
style_header(ws2, 1, 6)
for p in PLANS:
    rev_sum = sum(p['rev']); gp_sum = sum(p['rev']) * p['margin']; cost_sum = p['invest'] + p['opex'] * 4
    ws2.append([p['code'], p['name'], round(rev_sum, 1), round(gp_sum, 1), round(cost_sum, 1),
                '毛利贡献=Σ收入×毛利率；总成本=初始投资+4年运营成本'])
autowidth(ws2, [10, 30, 18, 20, 16, 50]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_战略方案清单与投资测算.xlsx')); print('att01 done')

# ============================================================
# 附件02 方案依赖与约束（YS-01~06）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '依赖与约束'
write_title(ws, '棉朵BloomBaby · 2026年度战略方案依赖与约束（YS-01~06·决策基准日%s）' % BASE.isoformat(), 5)
ws.append([])
ws.append([f'说明：YS-05为组合约束——方案A与B同时入选时，品牌营销中心需追加800万元/年人力成本，价值测算须在组合层面按4年年金现值（折现率10%，因子{ANNUITY4:.6f}）一次性扣减，不重复计入各方案单体测算。'])
ws.append([])
hdr = ['约束编号', '约束类型', '约束内容', '影响方案', '约束来源']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['YS-01', '投资上限', '2026年度战略投入池初始投资合计≤7,500万元（不含各部门基线预算）；超出部分顺延至2027', '全部方案', '董事会2025-11年度战略会决议'],
 ['YS-02', '正NPV门槛', '入选方案基准情景NPV须>0，否则不予立项', '全部方案', '估值规则GZ-08'],
 ['YS-03', '启动时点', '方案A/B须2026Q1启动以赶上618与双11大促窗口；方案C允许2026Q2启动（海外合规周期）', 'A/B/C', '大促日历与合规计划'],
 ['YS-04', '资源依赖', '方案A依赖高端纸尿裤配方注册（计划2026-02完成）；方案B依赖天猫/抖音/快手渠道授权与直播场地（计划2026-01）；方案C依赖印尼/越南本地合规资质（计划2026-03）', 'A/B/C', '供应链与合规计划'],
 ['YS-05', '组合协同成本', '方案A与方案B共享品牌营销中心人力资源，若同时入选需追加800万元/年人力成本（组合层面一次性扣减，不重复计入各方案）', 'A+B组合', '人力资源部评估'],
 ['YS-06', '现金流约束', '入选方案2026年现金消耗=Σ初始投资+Σ2026年经营净亏损（经营现金流<0部分的绝对值）≤7,600万元（公司2026E自由现金流约7,600万元，见附件05）', '全部方案', '财务部2026预算'],
]:
    ws.append(r)
autowidth(ws, [10, 14, 90, 12, 30]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件02_方案依赖与约束.xlsx')); print('att02 done')

# ============================================================
# 附件03 估值规则与参数（GZ-01~08）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '估值规则'
write_title(ws, '棉朵BloomBaby · 2026年度战略方案估值规则与参数（GZ-01~08·基准日%s）' % BASE.isoformat(), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定/处理口径', '输出口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['GZ-01', '估值期', '估值期=2026-2029共4个年度；t0=2026年初（初始投资时点），t1~t4=2026~2029各年末', '全部方案'],
 ['GZ-02', '现金流口径', '各年经营现金流=预测收入×毛利率−年运营成本；初始投资在t0一次性发生不折现；不考虑残值与税盾', '全部方案'],
 ['GZ-03', '折现率', '折现率=10%/年（公司加权平均资本成本WACC口径，财务部2025-12版）', '全部方案'],
 ['GZ-04', 'NPV公式', 'NPV=Σ(CF_t÷(1+10%)^t)，t=0..4；CF_0=−初始投资，CF_t=第t年经营现金流', '全部方案'],
 ['GZ-05', '回收期', '投资回收期=未折现累计现金流首次≥0的时点，按年内线性插值计（年）', '全部方案'],
 ['GZ-06', 'IRR', '内部收益率IRR=使NPV=0的年金流折现率（IRR按年度现金流求解）', '全部方案'],
 ['GZ-07', '情景分析', '收入情景乘数：乐观×1.20(概率25%)、基准×1.00(概率50%)、悲观×0.75(概率25%)；情景仅缩放收入，成本与投资不变；期望NPV=Σ(情景NPV×概率)', '稳健性检验'],
 ['GZ-08', '入选门槛与交付', '方案基准情景NPV>0方可入选；组合须同时满足YS-01（初始投资≤7,500万元）、YS-06（2026现金消耗≤7,600万元）、YS-05（A+B同选时按800万元/年×4年年金现值≈%.2f万元一次性扣减），在可行组合中取基准NPV合计最大者；输出《2026年度战略方案组合价值测算表》' % SYNERGY_PV, '组合筛选'],
]:
    ws.append(r)
autowidth(ws, [10, 20, 110, 16]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件03_估值规则与参数.xlsx')); print('att03 done')

# ============================================================
# 附件04 市场与收入假设依据
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '假设依据'
write_title(ws, '棉朵BloomBaby · 2026年度战略方案市场与收入假设依据（基准日%s）' % BASE.isoformat(), 6)
ws.append([])
hdr = ['方案代码', '方案名称', '目标市场/渠道', '2025E可及市场基线(万元)', '收入爬坡逻辑', '依据与风险提示']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['A', '棉朵臻选高端线升级', '天猫/京东自营+抖音高端人群', '纸尿裤+奶粉高端价格带2025年公司GMV约18,500万元', '2026年高端线切换期收入2,800万→2029年14,000万，对应高端线渗透率由约15%提升至约38%；提价+配方升级驱动客单价提升约18%', '高端纸尿裤/有机奶粉行业CAGR约9%；我方纸尿裤复购率18%基线、臻选线复购目标24%；风险：高端线爬坡慢于预期'],
 ['B', '内容电商与线下门店渠道升级', '天猫/抖音/快手+国内体验店即时零售', '内容电商渠道2025年GMV约9,200万元，门店即时零售约1,600万元', '2026年渠道改造期收入2,600万→2029年10,500万，对应内容电商GMV占比由约22%提升至约35%；达人直播+门店到家双轮驱动', '直播电商母婴类目2025年增速约21%；达人合作成本占比约12%；风险：达人流量成本上涨、门店改造进度'],
 ['C', '东南亚三国跨境出海', '印尼/越南/泰国（TikTok Shop+本地履约）', '东南亚母婴电商2025年可及市场约420亿元人民币', '2026Q2启动爬坡期收入2,200万→2029年12,500万，对应SOM渗透率约0.3%；三国分阶段：泰国先行、印尼/越南2027跟进', '东南亚母婴电商CAGR约15%；USD/CNY=7.10预算汇率；本地合规资质周期约6个月；风险：汇率波动、本地竞品、物流时效'],
]:
    ws.append(r)
autowidth(ws, [10, 30, 40, 40, 70, 70]); wrap_all(ws, 4)
ws.append([])
ws.append(['口径', '收入预测为方案带来的新增收入（CNY万元/年），非公司总收入；海外收入已按预算汇率折算；可及市场基线为2025年口径估算'])
autowidth(ws, [8, 120])
wb.save(os.path.join(ATT, '附件04_市场与收入假设依据.xlsx')); print('att04 done')

# ============================================================
# 附件05 公司预算与现金流底稿（支撑YS-01/YS-06与收入假设）
# ============================================================
wb = openpyxl.Workbook()

ws = wb.active; ws.title = '自由现金流测算'
write_title(ws, '棉朵BloomBaby · 附件05-1 2026E自由现金流测算（万元·支撑YS-06）', 4)
ws.append([])
hdr = ['项目', '金额(万元)', '口径说明', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['2026E经营活动现金流净额', 9200.0, '净利润+折旧摊销−营运资金变动', '财务部2025-12预算版'],
 ['2026E资本开支（净流出）', -800.0, '杭州仓自动化改造+IT系统', '已在基线预算内'],
 ['2026E自由现金流（FCF）', 8400.0, '=经营净现金流9200−资本开支800', '财务部口径'],
 ['减：已承诺刚性现金支出', -800.0, '战略方案不可挤占的刚性安排', '租金/合规/人力刚性部分'],
 ['2026E战略方案可用现金消耗', 7600.0, '=FCF8400−刚性支出800', '=YS-06上限7,600万元'],
]:
    ws.append(r)
autowidth(ws, [30, 14, 44, 30]); wrap_all(ws, 3)
ws.append([])
ws.append(['口径', 'YS-06约束口径=Σ初始投资+Σ2026年经营净亏损≤7,600万元；该上限=2026E自由现金流8,400万−已承诺刚性支出800万，由财务部2025-12预算版给出'])
autowidth(ws, [8, 130])

ws2 = wb.create_sheet('战略投入池预算')
write_title(ws2, '棉朵BloomBaby · 附件05-2 2026年度战略投入池预算（万元·支撑YS-01）', 5)
ws2.append([])
hdr2 = ['预算项', '金额(万元)', '占比', '说明', '决策依据']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
 ['2026年度战略投入池总额', 7500.0, '100%', '董事会2025-11年度战略会批准', 'YS-01'],
 ['— 品类纵深类候选', 4200.0, '56%', '方案A初始投资申报额', '附件01'],
 ['— 渠道升级类候选', 2600.0, '35%', '方案B初始投资申报额', '附件01'],
 ['— 出海拓展类候选', 3000.0, '40%', '方案C初始投资申报额', '附件01'],
 ['机动预留（未分配）', 0.0, '0%', '本期候选方案申报额合计9,800万超池，须组合筛选', 'YS-01约束'],
]:
    ws2.append(r)
autowidth(ws2, [28, 14, 8, 56, 14]); wrap_all(ws2, 4)
ws2.append([])
ws2.append(['口径', '投入池=2026年度战略性初始投资总盘子（不含各部门基线预算与刚性运营成本）；候选方案申报额合计9,800万元>池7,500万元，故必须做组合筛选；占比为对池的申报口径'])
autowidth(ws2, [8, 130])

ws3 = wb.create_sheet('分渠道品类基线')
write_title(ws3, '棉朵BloomBaby · 附件05-3 2025年分渠道/分品类GMV基线（万元·支撑收入假设合理性）', 5)
ws3.append([])
hdr3 = ['维度', '项目', '2025年GMV(万元)', '同比增速', '备注', '']
ws3.append(hdr3); style_header(ws3, ws3.max_row, 6)
for r in [
 ['渠道', '天猫国际/京东国际自营', 38600.0, '+12%', '跨境自营主渠道', ''],
 ['渠道', 'Amazon US/EU自营+VC', 52400.0, '+23%', '2025Q3欧洲站放量', ''],
 ['渠道', 'TikTok Shop US/UK', 21800.0, '+31%', '达人直播+短视频', ''],
 ['渠道', 'Mercado Libre墨西哥站', 6400.0, '+18%', '西语市场', ''],
 ['渠道', '内容电商（抖音/快手/视频号）', 9200.0, '+21%', '国内内容电商矩阵', ''],
 ['渠道', '线下门店即时零售', 1600.0, '+9%', '国内2家体验店+北美3家', ''],
 ['品类', '纸尿裤', 31200.0, '+11%', '耗材复购基本盘', ''],
 ['品类', '奶粉', 18600.0, '+15%', '高客单复购品类', ''],
 ['品类', '辅食/喂养', 15400.0, '+19%', '开学季+辅食机带动', ''],
 ['品类', '洗护', 9800.0, '+8%', '低频复购', ''],
 ['品类', '玩具', 11200.0, '+14%', '季节性波动大', ''],
 ['品类', '出行装备', 8600.0, '+10%', '大件低频', ''],
]:
    ws3.append(r)
autowidth(ws3, [10, 30, 16, 10, 40, 4]); wrap_all(ws3, 3)
ws3.append([])
ws3.append(['口径', '2025年为经审计口径GMV（人民币万元，海外收入按年均预算汇率折算）；内容电商与门店即时零售为方案B目标渠道基线；纸尿裤+奶粉为方案A目标品类基线；东南亚为新增市场无基线'])
autowidth(ws3, [8, 130])
wb.save(os.path.join(ATT, '附件05_公司预算与现金流底稿.xlsx')); print('att05 done')

# ============================================================
# deliverable《2026年度战略方案组合价值测算表.xlsx》（5 sheets）
# ============================================================
wb = openpyxl.Workbook()

# Sheet1 估值口径
ws = wb.active; ws.title = '估值口径'
write_title(ws, '棉朵BloomBaby · 2026年度战略方案组合价值测算表（决策基准日%s·单位：万元）' % BASE.isoformat(), 2)
ws.append([])
ws.append(['项目', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ['估值方法', '4年期(2026-2029)DCF：t0初始投资，t1~t4经营现金流=收入×毛利率−运营成本，折现率10%（GZ-01~04）'],
 ['情景参数', '乐观×1.20(25%)/基准×1.00(50%)/悲观×0.75(25%)，仅缩放收入，成本与投资不变（GZ-07）'],
 ['回收期/IRR', '回收期=未折现累计现金流首次≥0年内插值；IRR=年金流内部收益率（GZ-05/06）'],
 ['组合约束', 'YS-01初始投资≤7,500万、YS-02基准NPV>0、YS-06首年现金消耗≤7,600万、YS-05 A+B组合扣800万/年×4年年金现值≈%.2f万' % SYNERGY_PV],
 ['数据来源', '附件01方案清单、附件02依赖约束、附件03估值规则、附件04假设依据、附件05预算现金流底稿'],
]:
    ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 4)

# Sheet2 方案现金流与NPV
ws = wb.create_sheet('方案现金流与NPV')
write_title(ws, '报告 · 各方案4年现金流与NPV（万元·基准情景）', 15)
ws.append([])
ws.append(['口径：CF=预测收入×毛利率−年运营成本；NPV=-初始投资+ΣCF_t/1.10^t；回收期为未折现口径年内插值；IRR为年金流内部收益率。'])
ws.append([])
hdr = ['方案', '初始投资', '年运营成本', '毛利率%', '2026CF', '2027CF', '2028CF', '2029CF',
       'NPV基准', 'NPV乐观', 'NPV悲观', '期望NPV', '回收期(年)', 'IRR%', '2026现金消耗']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for p in PLANS:
    ws.append([p['name'], p['invest'], p['opex'], round(p['margin'] * 100, 1)] +
              [round(x, 2) for x in p['cf']] +
              [round(p['npv_base'], 2), round(p['npv_opt'], 2), round(p['npv_pess'], 2),
               round(p['npv_exp'], 2), round(p['payback'], 2), round(p['irr'] * 100, 2),
               round(p['cash26'], 1)])
autowidth(ws, [26, 10, 12, 9, 10, 10, 10, 10, 10, 10, 10, 10, 11, 8, 13]); wrap_all(ws, 4)
ws.append([])
ws.append(['说明', '情景NPV仅缩放收入（乐观×1.20/悲观×0.75），成本与投资不变；期望NPV=0.25×乐观+0.50×基准+0.25×悲观；2026现金消耗=初始投资+首年经营净亏损绝对值'])

# Sheet3 情景分析
ws = wb.create_sheet('情景分析')
write_title(ws, '报告 · 乐观/基准/悲观三情景NPV与期望NPV（万元）', 8)
ws.append([])
ws.append(['口径：GZ-07——情景乘数仅作用于预测收入，毛利率/运营成本/初始投资不变；期望NPV=Σ情景NPV×概率(25/50/25)。'])
ws.append([])
hdr = ['方案', 'NPV乐观(×1.20,25%)', 'NPV基准(×1.00,50%)', 'NPV悲观(×0.75,25%)', '期望NPV', '悲观情景判定', '期望NPV/初始投资']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for p in PLANS:
    ws.append([p['name'], round(p['npv_opt'], 2), round(p['npv_base'], 2), round(p['npv_pess'], 2),
               round(p['npv_exp'], 2), '转负' if p['npv_pess'] < 0 else '为正',
               round(p['npv_exp'] / p['invest'], 3)])
autowidth(ws, [26, 20, 18, 20, 12, 12, 16]); wrap_all(ws, 4)
ws.append([])
ws.append(['说明', '悲观情景下%s转负；期望NPV排序与基准NPV排序一致但差距收窄' % '、'.join(p['name'] for p in PLANS if p['npv_pess'] < 0)])

# Sheet4 组合筛选
ws = wb.create_sheet('组合筛选')
write_title(ws, '报告 · 7个非空组合可行性判定与NPV排序（万元·基准情景）', 11)
ws.append([])
ws.append(['口径：枚举3方案全部2³−1=7个非空组合；判定YS-01(投资≤7,500)/YS-02(基准NPV>0)/YS-05(A+B扣减)/YS-06(现金≤7,600)；NPV合计=Σ单方案基准NPV−YS-05扣减（若触发）。'])
ws.append([])
hdr = ['组合', '成员方案', '初始投资合计', '2026现金消耗合计', 'NPV合计(扣减前)', 'YS-05扣减', 'NPV合计(扣减后)', 'YS-01', 'YS-06', '可行性', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in COMBOS:
    ws.append(['+'.join(c['members']), c['names'], round(c['inv'], 1), round(c['cash'], 1),
               round(c['npv_raw'], 2),
               round(SYNERGY_PV, 2) if (SYNERGY['pair'][0] in c['members'] and SYNERGY['pair'][1] in c['members']) else 0.0,
               round(c['npv_adj'], 2),
               '是' if c['inv'] <= INV_CAP else '否',
               '是' if c['cash'] <= CASH_CAP else '否',
               '可行' if c['feas'] else '不可行', c['notes'] or '—'])
autowidth(ws, [10, 50, 14, 16, 16, 12, 16, 8, 8, 10, 60]); wrap_all(ws, 4)
ws.append([])
star = '★入选组合'
ws.append([star, BEST['names'], round(BEST['inv'], 1), round(BEST['cash'], 1),
           round(BEST['npv_raw'], 2), round(SYNERGY_PV, 2) if (SYNERGY['pair'][0] in BEST['members'] and SYNERGY['pair'][1] in BEST['members']) else 0.0,
           round(BEST['npv_adj'], 2), '是', '是', '可行', '可行组合中基准NPV合计最大'])
style_header(ws, ws.max_row, 11)

# Sheet5 结论与建议
ws = wb.create_sheet('结论与建议')
write_title(ws, '报告 · 结论与建议', 3)
ws.append([])
hdr = ['项目', '结论', '依据']
ws.append(hdr); style_header(ws, ws.max_row, 3)
for p in PLANS:
    rank = sorted(PLANS, key=lambda x: -x['npv_base']).index(p) + 1
    in_best = p['code'] in BEST['members']
    ws.append(['方案%s %s' % (p['code'], p['name']),
               '基准NPV=%.2f万、期望NPV=%.2f万、回收期=%.2f年、IRR=%.2f%%、悲观NPV=%.2f万' % (
                   p['npv_base'], p['npv_exp'], p['payback'], p['irr'] * 100, p['npv_pess']),
               '%s；单方案NPV排名第%d' % ('入选' if in_best else '未入选', rank)])
ws.append(['入选组合', '%s（%s）' % ('+'.join(BEST['members']), BEST['names']),
           '初始投资%.0f万≤7,500万(YS-01)、2026现金消耗%.0f万≤7,600万(YS-06)、基准NPV>0(YS-02)；NPV合计=%.2f万为全部7个组合中可行解最大值' % (
               BEST['inv'], BEST['cash'], BEST['npv_adj'])])
# 未入选说明
ab = next(c for c in COMBOS if set(c['members']) == {'A', 'B'})
ac = next(c for c in COMBOS if set(c['members']) == {'A', 'C'})
ws.append(['未入选说明',
           '方案A单方案基准NPV最高(%.2f万)，但A+C组合2026现金消耗%.0f万>7,600万(YS-06)被否决；A+B组合虽通过投资与现金约束，触发YS-05人力协同成本扣减%.2f万后NPV降至%.2f万，反被B+C(%.2f万)反超；A+B+C初始投资%.0f万>7,500万(YS-01)且现金%.0f万超限' % (
               PLAN['A']['npv_base'], ac['cash'], SYNERGY_PV, ab['npv_adj'], BEST['npv_adj'],
               sum(p['invest'] for p in PLANS), sum(p['cash26'] for p in PLANS)),
           'YS-05扣减直接改变最优解排序；YS-06现金约束否决A+C；YS-01否决三方案全选'])
ws.append(['建议',
           '2026年优先启动方案B(渠道升级)+方案C(东南亚出海)组合；方案A(高端线)列为2027年首要追加项（待2026现金流回正后重评估）；方案C悲观情景NPV=%.2f万为负、期望NPV最低，建议按季度跟踪东南亚合规与首批动销，2027H1设置复核节点' % PLAN['C']['npv_pess'],
           'B+C组合基准NPV=%.2f万为可行解最大；覆盖渠道升级+出海两条增长曲线且2026现金消耗%.0f万处于可承受区间；C单体风险最高故设置阶段复核' % (BEST['npv_adj'], BEST['cash'])])
autowidth(ws, [12, 100, 90]); wrap_all(ws, 4)

wb.save(os.path.join(DEL, '2026年度战略方案组合价值测算表.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), years=YEARS, disc=DISC, unit='万元',
    scen=dict((n, dict(mult=m, prob=p)) for n, m, p in SCEN),
    annuity4=round(ANNUITY4, 6), synergy_pv=round(SYNERGY_PV, 4),
    plans=[dict(code=p['code'], name=p['name'], direction=p['direction'], dept=p['dept'],
                invest=p['invest'], opex=p['opex'], margin=p['margin'], rev=p['rev'],
                cf=[round(x, 4) for x in p['cf']], npv_base=round(p['npv_base'], 4),
                npv_opt=round(p['npv_opt'], 4), npv_pess=round(p['npv_pess'], 4),
                npv_exp=round(p['npv_exp'], 4), payback=round(p['payback'], 4),
                irr=round(p['irr'], 6), cash26=round(p['cash26'], 4),
                roi=round(p['roi5'], 4)) for p in PLANS],
    caps=dict(inv_cap=INV_CAP, cash_cap=CASH_CAP, npv_gate=NPV_GATE,
              synergy_pair=SYNERGY['pair'], synergy_per_year=SYNERGY['per_year']),
    combos=[dict(members=c['members'], inv=round(c['inv'], 4), cash=round(c['cash'], 4),
                 npv_raw=round(c['npv_raw'], 4), npv_adj=round(c['npv_adj'], 4),
                 feas=c['feas'], notes=c['notes']) for c in COMBOS],
    best_members=list(BEST['members']), best_npv=round(BEST['npv_adj'], 4),
    feas_members=[list(c['members']) for c in FEAS],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
