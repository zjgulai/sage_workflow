#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037476783132452 拉新与激活工作流 > 定义目标新客人群（P1，meta_hit=true）
场景：棉朵BloomBaby「滨江棉朵亲子生活馆」新店冷启动（2026-01-10开业，冷启动期30天
  2026-01-10~02-08，方案基准日2026-01-05）。开业前须完成人群定义：从6个人群池中筛出
  10个候选新客人群（H1~H10），按首购意向四维评分分层（S/A/B/观察/排除），合规冻结
  第三方DMP竞品人群，非新客老客回流不参与评分；按优先级排序+总预算¥280,000与四渠道
  预算上限做获客预算分配，输出《新店冷启动目标新客人群定义与获客优先级表》。
  与同 s3 参考题差异：
  - 7705056972723408675：Q4大促拉新五维加权评分（适配/规模/转化/成本/时效）+T1/T2/T3
    分层+预算核对；本题=新店冷启动首购意向四维评分（意向信号/适配/渠道效率/价值）
    +S/A/B分层+获客优先级排序+预算约束下整组纳入/延后分配。
输入：附件01商圈人群池来源与字段字典、附件02候选新客人群画像与指标（10组含可执行
  字段：年龄段/孕产阶段/消费力/渠道来源/行为特征）、附件03首购意向评分与分层规则
  IS-01~10、附件04冷启动目标与预算约束（TG/BX/CS）、附件05渠道成本与历史转化基准。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037476783132452")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)


def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


# ============ 场景常量 ============
STORE = '棉朵亲子生活馆（滨江店）'
AREA = '杭州滨江区3km商圈'
OPEN_DATE = '2026-01-10'
CS_START, CS_END = '2026-01-10', '2026-02-08'   # 冷启动期30天
BASE_DATE = '2026-01-05'                        # 方案基准日
BUDGET = 280000.0                               # 冷启动获客预算上限(元)
TARGET_NEW = 1000                               # 冷启动期预期首购新客目标(人)
MAX_PLAN_CAC = 320.0                            # 计划CAC上限(元/人)
PROFIT_RATE = 0.35                              # 首单毛利率
FREQ_MONTH = 0.8                                # 月均订单频次(单/月)
G_MONTH = PROFIT_RATE * FREQ_MONTH              # 月均毛利贡献系数 = 0.28
ACTION_BENCH = 12.0                             # 意向行为基准(人均次/月)
CONV_BENCH = 4.0                                # 首购转化率基准(%)
AOV_BENCH = 500.0                               # 人均首单金额基准(元)
S_SCORE, S_ACTIONS = 80.0, 8.0                  # S级：综合分≥80且意向行为≥8次
A_SCORE, A_SCALE = 65.0, 10000                  # A级：综合分≥65且规模≥10,000
B_SCORE = 50.0                                  # B级：综合分≥50
CHANNEL_CAP = {'本地生活': 200000.0, '小红书': 80000.0, '抖音': 60000.0, '社群转介绍': 40000.0}
FROZEN_NOTE = '第三方DMP竞品人群，法务确认中，冷启动窗口内不可用（BX-04/IS-09）'
NON_NEW_NOTE = '已产生首购订单的老客回流，非新客人群，按IS-09不参与评分不计算得分'

# ============ 人群池（附件01） ============
POOLS = [
 ('P1', '本地生活平台母婴人群池', '美团/大众点评3km商圈母婴兴趣人群',
  '去重约46万', '年龄段/商圈位置/品类兴趣标签/消费力分层', 'T+1每日', '正常，可用于本地推与短信触达'),
 ('P2', '小红书母婴种草互动池', '小红书母婴笔记互动/收藏/关注人群',
  '去重约38万', '互动笔记类目/账号垂直度/年龄段', 'T+3每周', '正常，广告投放需内容合规'),
 ('P3', '抖音本地生活信息流池', '抖音本地探店/母婴内容互动人群',
  '去重约92万', '视频互动类型/POI浏览/年龄段', 'T+1每日', '正常，本地推需门店POI认证'),
 ('P4', '门店周边3km住民画像池', '运营商+地图数据年龄/消费力/家庭结构画像',
  '覆盖约21万住民', '年龄段/家庭结构/消费力分层/居住位置', 'T+7每周', '正常，定向投放需人群授权'),
 ('P5', '第三方DMP竞品流失人群池', '外部数据管理平台竞品门店流失标签',
  '去重约6.4万', '竞品品牌关注/流失时间/消费力标签', 'T+1每日', '竞品人群法务确认中，冷启动窗口内不可用（BX-04）'),
 ('P6', '老客转介绍池', '老客推荐码/社群裂变沉淀人群',
  '去重约2.9万', '推荐人关系/注册时间/首购状态', 'T+1每日', '正常，转介绍奖励需财务备案'),
]

# ============ 候选人群（附件02，10组） ============
# (代码,名称,年龄段,孕产阶段,消费力,渠道来源,渠道键,行为特征,来源池,规模,覆盖率%,
#  搜索次数,加购次数,种草互动次数,适配度,首购转化率%,单客触达成本元,人均首单金额元,合规备注)
SEGS = [
 ('H1', '滨江孕晚期准妈妈', '28-35岁', '孕30-40周', '高（客单¥600+）',
  '本地生活（美团/点评）为主+小红书种草', '本地生活',
  '近30天高频搜索"待产包/纸尿裤/产检"类目、加购母婴清单、互动孕产笔记',
  'P1+P2', 42000, 10, 7.4, 2.8, 1.6, 94, 6.0, 15, 680, '正常'),
 ('H2', '0-6月新生儿父母', '25-32岁', '0-6月', '高（客单¥500+）',
  '本地生活+门店周边3km住民', '本地生活',
  '近30天搜索"纸尿裤/月子餐/奶粉"、加入新生儿社群、到店周边高频活动',
  'P1+P4', 58000, 9, 6.2, 2.9, 1.4, 90, 5.0, 13, 560, '正常'),
 ('H3', '6-12月辅食期家庭', '28-36岁', '6-12月', '中高（客单¥400-600）',
  '小红书种草', '小红书',
  '互动辅食制作/有机食材笔记、搜索"辅食/米粉/宝宝餐"',
  'P2', 36000, 12, 4.1, 1.9, 1.2, 86, 4.2, 12, 480, '正常'),
 ('H4', '1-3岁成长期家庭', '30-38岁', '1-3岁', '中（客单¥300-500）',
  '本地生活+门店周边3km住民', '本地生活',
  '搜索"童装/玩具/安全座椅"、到店周边3km内家庭密集',
  'P1+P4', 47000, 10, 6.0, 2.7, 1.5, 82, 4.6, 14, 420, '正常'),
 ('H5', '二胎/多孩家庭', '30-40岁', '二胎孕期~2岁', '高（客单¥600+）',
  '老客转介绍社群', '社群转介绍',
  '老客推荐码激活、社群内高互动、复购品类需求叠加',
  'P6', 19000, 16, 4.5, 1.8, 1.1, 88, 5.5, 11, 640, '正常'),
 ('H6', '小红书母婴KOC粉丝人群', '22-32岁', '孕期~3岁', '中（客单¥300-500）',
  '小红书种草', '小红书',
  '关注母婴垂类KOC、种草内容互动、搜索测评类笔记',
  'P2', 88000, 6, 3.8, 1.7, 1.0, 78, 2.6, 9, 380, '正常'),
 ('H7', '抖音本地探店人群', '24-34岁', '孕期~3岁', '中低（客单¥250-400）',
  '抖音本地生活', '抖音',
  '本地探店视频互动、门店POI浏览、母婴探店内容停留',
  'P3', 120000, 4, 4.0, 1.9, 1.1, 78, 3.4, 8, 350, '正常'),
 ('H8', '竞品母婴店流失人群', '28-38岁', '孕期~3岁', '高（客单¥600+）',
  '第三方DMP竞品标签', '第三方DMP',
  '竞品门店流失标签、品类高消费力、换购窗口期',
  'P5', 24000, 20, 5.2, 2.4, 1.4, 91, 5.8, 22, 720, FROZEN_NOTE),
 ('H9', '信息流低意向浏览人群', '25-40岁', '泛母婴', '低（客单¥200-350）',
  '抖音信息流', '抖音',
  '泛母婴内容浏览、无明确购买信号、加购率低',
  'P3', 150000, 5, 2.9, 1.4, 0.7, 68, 1.8, 7, 320, '正常'),
 ('H10', '已购老客回流人群', '28-38岁', '—', '高（客单¥600+）',
  '私域社群', '私域社群',
  '已产生首购订单的老客、复购唤醒信号强',
  'P6', 21000, 25, 7.8, 3.1, 1.6, 95, 8.0, 10, 750, NON_NEW_NOTE),
]
EXCLUDE = {'H10': NON_NEW_NOTE}
FROZEN = {'H8'}

# ============ 评分与测算（附件03 IS-01~10） ============
def is1(a): return min(a / ACTION_BENCH, 1) * 100          # 意向信号分
def ce(c): return min(c / CONV_BENCH, 1) * 100             # 渠道效率分
def vv(m): return min(m / AOV_BENCH, 1) * 100              # 价值分
def score_of(a, f, c, m):
    return 0.40 * is1(a) + 0.30 * f + 0.20 * ce(c) + 0.10 * vv(m)
def tier_of(s, a, scale):
    if s >= S_SCORE and a >= S_ACTIONS: return 'S级'
    if s >= A_SCORE and scale >= A_SCALE: return 'A级'
    if s >= B_SCORE: return 'B级'
    return '观察'

rows = []
for (code, name, age, stage, pay, chan, ckey, feat, pool, scale, cov,
     sea, cart, inter, fit, conv, cpc, aov, comp) in SEGS:
    actions = round(sea + cart + inter, 1)                 # 意向行为合计=搜索+加购+种草互动
    if code in EXCLUDE:
        rows.append(dict(code=code, name=name, age=age, stage=stage, pay=pay, chan=chan,
                         ckey=ckey, feat=feat, pool=pool, scale=scale, cov=cov, actions=actions,
                         fit=fit, conv=conv, cpc=cpc, aov=aov,
                         is1=is1(actions), ce=ce(conv), vv=vv(aov), score=None, tier='排除',
                         reach=None, new=None, cost=None, cac=None, g=None, ltv=None, payback=None,
                         comp=comp))
        continue
    s = score_of(actions, fit, conv, aov)
    t = tier_of(round(s, 1), actions, scale)
    reach = round(scale * cov / 100)
    new = round(reach * conv / 100)
    cost = round(reach * cpc, 2)
    cac = round(cost / new, 1) if new else None
    g = round(aov * G_MONTH, 2)                            # 月均毛利贡献=首单×0.28
    ltv = round(g * 12, 1)                                 # LTV(12月毛利口径)=月均毛利×12
    payback = round(cac / g, 2) if cac else None           # CAC回收期(月)=CAC÷月均毛利
    rows.append(dict(code=code, name=name, age=age, stage=stage, pay=pay, chan=chan,
                     ckey=ckey, feat=feat, pool=pool, scale=scale, cov=cov, actions=actions,
                     fit=fit, conv=conv, cpc=cpc, aov=aov,
                     is1=round(is1(actions), 1), ce=round(ce(conv), 1), vv=round(vv(aov), 1),
                     score=round(s, 1), tier=t,
                     reach=reach, new=new, cost=cost, cac=cac, g=g, ltv=ltv, payback=payback,
                     comp=comp))

def _dash(v): return '—' if v is None else v
def _fmt(v, spec): return '—' if v is None else format(v, spec)
for r in rows:
    print(f"{r['code']} {r['name'][:16]:18s} 意向{r['actions']:>4} 得分{_fmt(r['score'],'>5')} "
          f"{r['tier']:4s} 触达{_fmt(r['reach'],',>6')} 新客{_fmt(r['new'],',>5')} "
          f"成本¥{_fmt(r['cost'],',.0f')} CAC¥{_dash(r['cac'])} 回收{_dash(r['payback'])}月 {r['chan']}")

# ============ 优先级排序与预算分配（IS-10/BX-02） ============
def keyf(r):
    return (-(r['score'] or 0), -(r['conv'] / r['cpc']), -r['scale'])
cand = [r for r in rows if r['tier'] in ('S级', 'A级') and r['code'] not in FROZEN]
cand.sort(key=keyf)
for i, r in enumerate(cand, 1): r['rank'] = i
used = 0.0
uch = {k: 0.0 for k in CHANNEL_CAP}
for r in cand:
    ok = used + r['cost'] <= BUDGET and uch[r['ckey']] + r['cost'] <= CHANNEL_CAP[r['ckey']]
    r['alloc'] = '纳入' if ok else '延后'
    if ok:
        used += r['cost']; uch[r['ckey']] += r['cost']
    else:
        r['shortfall'] = round(r['cost'] - (BUDGET - used), 0)   # 判定时点预算缺口
plan = [r for r in cand if r['alloc'] == '纳入']
plan_cost = round(used, 2)
plan_new = sum(r['new'] for r in plan)
plan_cac = round(plan_cost / plan_new, 1) if plan_new else None
summary = dict(
    budget=BUDGET, target_new=TARGET_NEW, max_cac=MAX_PLAN_CAC,
    tiers=dict(S=[r['code'] for r in rows if r['tier'] == 'S级' and r['code'] not in FROZEN],
               A=[r['code'] for r in rows if r['tier'] == 'A级'],
               B=[r['code'] for r in rows if r['tier'] == 'B级'],
               frozen=[r['code'] for r in rows if r['code'] in FROZEN],
               excluded=[r['code'] for r in rows if r['tier'] == '排除']),
    priority=[(r['code'], r['score']) for r in cand],
    alloc=[(r['code'], r['alloc'], r.get('shortfall')) for r in cand],
    plan_cost=plan_cost, plan_new=plan_new, plan_cac=plan_cac,
    remain=round(BUDGET - plan_cost, 2),
    channel_used={k: round(v, 2) for k, v in uch.items()},
    deferred=[{'code': r['code'], 'cost': r['cost'], 'shortfall': r.get('shortfall')}
              for r in cand if r['alloc'] == '延后'],
)
print(json.dumps(summary, ensure_ascii=False))

# =====================================================
# 附件01 商圈人群池来源与字段字典
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '人群池来源'
sheet(ws, ['池代码', '人群池名称', '来源渠道', '池规模', '画像字段', '数据更新', '合规状态'],
      [list(p) for p in POOLS], [8, 22, 34, 14, 34, 10, 52],
      f'棉朵BloomBaby · {STORE}冷启动项目 · 附件01 商圈人群池来源',
      notes=['口径说明：①池规模为去重前可触达上限，实际可触达人数=人群规模×计划覆盖率；'
             '②各池数据质量与更新频率见上表；③P5第三方DMP竞品人群须法务书面确认后方可触达（BX-04）。'])
ws2 = wb.create_sheet('字段字典')
sheet(ws2, ['字段', '定义', '取值说明'], [
    ('人群规模', '该候选人群在对应池中的去重人数（3km商圈口径）', '与附件02一致'),
    ('年龄段', '人群母亲年龄分布主段', '如28-35岁'),
    ('孕产阶段', '孕期周数或宝宝月龄段', '孕30-40周/0-6月/6-12月/1-3岁/二胎孕期~2岁/泛母婴'),
    ('消费力分层', '人群客单价带评估', '低<¥300/中¥300-500/中高¥400-600/高¥600+'),
    ('渠道来源', '本次冷启动计划触达的主渠道', '本地生活/小红书/抖音/社群转介绍/第三方DMP/私域社群'),
    ('行为特征', '近30天人均意向行为次数构成（可执行口径）', '搜索+加购+种草互动三类次数，合计=意向行为合计'),
    ('意向行为合计', '近30天人均（搜索次数+加购次数+种草互动次数）', '次/月，IS-01分母口径'),
    ('画像适配度', '人群与门店品类结构/价格带/商圈位置的匹配度，0-100', '人工评估，越高越匹配'),
    ('首购转化率', '该渠道触达→到店/小程序首购转化率（近90天同类门店基准）', '%，分母=触达人数'),
    ('单客触达成本', '本次冷启动计划对单个可触达用户的综合触达成本（含频次摊薄）', '元/人'),
    ('人均首单金额', '该人群预估人均首单金额（元）', '用于价值分与LTV推导'),
    ('计划触达覆盖率', '本次冷启动计划触达的人群占其规模比例', '%'),
], [18, 66, 44], '棉朵BloomBaby · 字段字典（人群定义可执行字段口径）')
wb.save(os.path.join(ATT, '附件01_商圈人群池来源与字段字典.xlsx'))

# =====================================================
# 附件02 候选新客人群画像与指标
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选新客人群'
hdr = ['人群代码', '人群名称', '年龄段', '孕产阶段', '消费力分层', '渠道来源', '主渠道', '行为特征', '来源池',
       '人群规模(人)', '计划覆盖率%', '搜索次数', '加购次数', '种草互动次数', '意向行为合计(次/月)',
       '画像适配度(0-100)', '首购转化率%', '单客触达成本(元)', '人均首单金额(元)', '合规备注']
data = [[c, n, a, st, py, ch, ck, ft, p, sc, cv, sea, car, itc,
         round(sea + car + itc, 1), f, cvt, cpc, m, cp] for
        (c, n, a, st, py, ch, ck, ft, p, sc, cv, sea, car, itc, f, cvt, cpc, m, cp) in SEGS]
sheet(ws, hdr, data,
      [8, 20, 10, 12, 16, 24, 10, 46, 9, 12, 12, 9, 9, 11, 14, 13, 12, 14, 14, 52],
      f'棉朵BloomBaby · {STORE}冷启动项目 · 附件02 候选新客人群清单（10个，评分输入指标）',
      notes=['口径说明：①意向行为合计=搜索+加购+种草互动三类人均次数之和（近30天）；'
             '②首购转化率分母=该渠道计划触达人数，近90天同类门店基准；'
             '③H10已购老客回流非新客人群按IS-09不参与评分；④H8第三方DMP竞品人群合规冻结见备注。'])
wb.save(os.path.join(ATT, '附件02_候选新客人群画像与指标.xlsx'))

# =====================================================
# 附件03 首购意向评分与分层规则
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分分层规则'
rules = [
 ('IS-01', '意向信号分', '意向信号分=MIN(意向行为合计÷12次,1)×100；意向行为合计=近30天人均搜索+加购+种草互动次数合计（附件02）', '12次/月封顶'),
 ('IS-02', '画像适配分', '画像适配分=附件02"画像适配度"字段原值（0-100），依据品类结构/价格带/商圈位置匹配度人工评估', '直接取值'),
 ('IS-03', '渠道效率分', '渠道效率分=MIN(首购转化率÷4.0%,1)×100；4.0%及以上=100分', '4.0%封顶'),
 ('IS-04', '价值分', '价值分=MIN(人均首单金额÷¥500,1)×100；¥500及以上=100分', '¥500封顶'),
 ('IS-05', '首购意向综合分', '首购意向综合分=0.40×意向信号分+0.30×画像适配分+0.20×渠道效率分+0.10×价值分', '四维加权'),
 ('IS-06', 'S级高意向判定', '综合分≥80 且 意向行为合计≥8次（两条件同时满足）', '双条件'),
 ('IS-07', 'A级中高意向判定', '不满足S级但 综合分≥65 且 人群规模≥10,000人', '两条件'),
 ('IS-08', 'B级与观察判定', '不满足S/A但 综合分≥50 → B级观察不投入；综合分<50 → 观察不投入', '兜底'),
 ('IS-09', '新客口径与排除', '新客=未产生首购订单者；已购老客回流不算新客、不参与评分不计算得分单列排除；第三方DMP竞品人群合规冻结仍评分分层但不纳入计划', '口径+冻结'),
 ('IS-10', '测算与优先级口径', '可触达=规模×覆盖率；预期首购新客=可触达×转化率（四舍五入取整）；触达成本=可触达×单客成本；CAC=成本÷新客；月均毛利贡献=人均首单×35%×0.8=×0.28；LTV(12月毛利)=月均毛利×12；CAC回收期(月)=CAC÷月均毛利；优先级=综合分降序→每元预算新客产出(转化率÷单客成本)降序→规模降序', '测算公式'),
]
sheet(ws, ['规则编号', '规则名称', '规则内容', '数值/参数'], rules, [9, 18, 96, 22],
      '棉朵BloomBaby · 附件03 首购意向评分模型与分层规则（IS-01~IS-10，唯一判定依据）',
      notes=['说明：以上规则为人群评分、分层、测算与优先级排序的唯一判定依据；边界值按≥/≤含端点判定。'])
wb.save(os.path.join(ATT, '附件03_首购意向评分与分层规则.xlsx'))

# =====================================================
# 附件04 冷启动目标与预算约束
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '冷启动目标与约束'
rows4 = [
 ('CS-01', '冷启动窗口', f'{OPEN_DATE}开业，冷启动期{CS_START}~{CS_END}共30天；方案基准日{BASE_DATE}'),
 ('CS-02', '新客目标', f'冷启动期新增首购会员≥{TARGET_NEW:,}人（IS-10测算口径预期首购新客合计）'),
 ('CS-03', '预算与CAC目标', f'获客预算≤¥{BUDGET:,.0f}；计划CAC≤¥{MAX_PLAN_CAC:.0f}/人'),
 ('BX-01', '渠道预算上限', '本地生活¥200,000；小红书¥80,000；抖音¥60,000；社群转介绍¥40,000（四渠道合计¥380,000>总预算，渠道上限为次级约束）'),
 ('BX-02', '预算分配规则', 'S级全量优先占用；A级按IS-10优先级逐组判定——总预算与对应渠道上限同时满足则整组纳入，不满足整组延后并继续检查下一优先级人群；B级/观察不投入；合规冻结与排除人群不占预算'),
 ('BX-03', '新客口径', '未产生首购订单的注册用户/到店未购客计新客；已购老客不计入冷启动新客'),
 ('BX-04', '延后与追加', '延后人群须列明判定时点预算缺口金额；若管理层追加预算≥缺口可重新纳入评估'),
 ('EX-01', '合规约束', '竞品DMP人群法务确认中，冷启动窗口内不可触达；所有触达内容不得面向18岁以下人群定向投放'),
 ('EX-02', '频控约束', '同一用户冷启动期营销触达≤4次（开业周放宽至6次）'),
]
sheet(ws, ['编号', '约束/目标', '数值/内容'], rows4, [8, 20, 110],
      f'棉朵BloomBaby · {STORE}冷启动项目 · 附件04 冷启动目标与预算约束（CS-01~03 / BX-01~04 / EX-01~02）',
      notes=['说明：CS为验收目标，BX为预算分配规则，EX为合规硬约束；人群定义结果须同时满足三者。'])
wb.save(os.path.join(ATT, '附件04_冷启动目标与预算约束.xlsx'))

# =====================================================
# 附件05 渠道成本与历史转化基准
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道基准'
sheet(ws, ['渠道', '历史触达→首购转化率区间', '单客触达成本区间(元)', '月均毛利贡献系数', '冷启动适用性说明'],
      [
       ['本地生活（美团/点评）', '3.5%-6.5%', '¥10-20', '0.28', '3km商圈母婴刚需首选，覆盖率可控'],
       ['小红书种草', '2.0%-4.5%', '¥8-15', '0.28', '种草周期长，冷启动期转化偏慢'],
       ['抖音本地生活', '1.5%-3.5%', '¥6-12', '0.28', '曝光大但意向弱，适合大盘培育'],
       ['社群转介绍', '4.0%-6.5%', '¥9-15', '0.28', '老客背书信任度高，规模受老客盘限制'],
       ['第三方DMP', '4.5%-6.5%', '¥18-28', '0.28', '竞品人群法务确认中，本期冻结'],
       ['私域社群', '6.0%-9.0%', '¥8-14', '0.28', '老客唤醒口径，非新客拉新'],
      ], [20, 22, 20, 16, 52],
      '棉朵BloomBaby · 附件05 渠道成本与历史转化基准（近90天同城母婴门店）',
      notes=['口径说明：①转化率/成本区间为近90天同城母婴门店分渠道基准，用于校验附件02输入合理性；'
             '②月均毛利贡献系数=毛利率35%×月均订单频次0.8单=0.28（IS-10）；③各人群实际取值见附件02，须落在对应渠道区间内。'])
ws2 = wb.create_sheet('LTV口径说明')
sheet(ws2, ['项目', '口径'], [
    ('人均首单金额', '该人群预估人均首单金额（元），见附件02'),
    ('首单毛利率', '35%（母婴标品综合毛利口径）'),
    ('月均订单频次', '0.8单/月（新客12个月稳态口径，含首购当月）'),
    ('月均毛利贡献', '=人均首单金额×35%×0.8=人均首单金额×0.28'),
    ('LTV(12个月毛利口径)', '=月均毛利贡献×12=人均首单金额×3.36'),
    ('CAC回收期', '=CAC÷月均毛利贡献，单位月；≤3个月为健康回收线'),
], [20, 100], '棉朵BloomBaby · LTV与回收期推导口径')
wb.save(os.path.join(ATT, '附件05_渠道成本与历史转化基准.xlsx'))

# =====================================================
# 交付物 新店冷启动目标新客人群定义与获客优先级表
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '人群画像与意向评分'
hdr = ['人群代码', '人群名称', '年龄段', '孕产阶段', '消费力', '渠道来源', '行为特征',
       '意向行为合计', '意向信号分', '画像适配分', '渠道效率分', '价值分', '综合得分', '分层', '合规备注']
data = []
for r in rows:
    if r['code'] in EXCLUDE:
        data.append([r['code'], r['name'], r['age'], r['stage'], r['pay'], r['chan'], r['feat'],
                     r['actions'], '—', '—', '—', '—', '—', '排除', r['comp']])
    else:
        data.append([r['code'], r['name'], r['age'], r['stage'], r['pay'], r['chan'], r['feat'],
                     r['actions'], r['is1'], r['fit'], r['ce'], r['vv'], r['score'],
                     r['tier'] + ('（合规冻结）' if r['code'] in FROZEN else ''), r['comp']])
sheet(ws, hdr, data, [8, 20, 10, 12, 16, 22, 44, 12, 10, 11, 11, 9, 10, 12, 52],
      f'棉朵BloomBaby · {STORE}冷启动项目 · 新店冷启动目标新客人群定义与获客优先级表 · Sheet1 人群画像与意向评分',
      notes=['口径：意向信号分=MIN(意向行为合计÷12,1)×100；综合分=0.40意向信号+0.30适配+0.20渠道效率+0.10价值（IS-01~05）；'
             '分层=S级(≥80且意向行为≥8)/A级(≥65且规模≥10,000)/B级(≥50)/观察/排除（IS-06~09）。'])

ws2 = wb.create_sheet('获客优先级排序')
hdr2 = ['优先级', '人群代码', '人群名称', '分层', '综合得分', '每元预算新客产出', '可触达人数',
        '预期首购新客', '触达成本(元)', 'CAC(元)', '月均毛利贡献', 'LTV(12月毛利)', 'CAC回收期(月)', '纳入判定', '说明']
data2 = []
for r in cand:
    data2.append([r['rank'], r['code'], r['name'], r['tier'], r['score'],
                  round(r['conv'] / r['cpc'], 3), r['reach'], r['new'], r['cost'], r['cac'],
                  r['g'], r['ltv'], r['payback'], r['alloc'],
                  ('判定时点预算缺口¥' + format(r.get('shortfall', 0), ',.0f') + '，整组延后（BX-02）')
                   if r['alloc'] == '延后' else 'S级全量触达' if r['tier'] == 'S级' else 'A级按优先级纳入'])
for r in rows:
    if r['code'] in FROZEN:
        data2.append(['—', r['code'], r['name'], r['tier'] + '（合规冻结）', r['score'],
                      round(r['conv'] / r['cpc'], 3), r['reach'], r['new'], r['cost'], r['cac'],
                      r['g'], r['ltv'], r['payback'], '不纳入', '第三方DMP竞品人群法务确认中，冷启动窗口冻结（IS-09/BX-04）'])
    elif r['tier'] in ('B级', '观察', '排除'):
        data2.append(['—', r['code'], r['name'], r['tier'], r['score'],
                      round(r['conv'] / r['cpc'], 3), _dash(r['reach']), _dash(r['new']),
                      _dash(r['cost']), _dash(r['cac']), _dash(r['g']), _dash(r['ltv']),
                      _dash(r['payback']), '不纳入',
                      'B级观察不投入本期' if r['tier'] == 'B级' else
                      ('已购老客非新客，不参与评分（IS-09）' if r['code'] in EXCLUDE else '观察不投入本期')])
data2.append(['合计', '—', '纳入计划7组中5组', '—', '—', '—',
              sum(r['reach'] for r in plan), plan_new, plan_cost, plan_cac, '—', '—', '—', '—',
              f"预算¥{BUDGET:,.0f}内；结余¥{BUDGET - plan_cost:,.2f}留作冷启动中期追加"])
sheet(ws2, hdr2, data2, [8, 8, 20, 12, 10, 14, 11, 12, 13, 10, 12, 13, 12, 9, 52],
      '新店冷启动目标新客人群定义与获客优先级表 · Sheet2 获客优先级排序与测算',
      notes=['口径：优先级=综合分降序→每元预算新客产出降序→规模降序（IS-10）；可触达=规模×覆盖率；'
             '预期新客=可触达×转化率取整；CAC=成本÷新客；回收期=CAC÷月均毛利（附件05 LTV口径）。'])

ws3 = wb.create_sheet('预算分配与KPI核对')
sheet(ws3, ['项目', '内容'], [
    ('分层结果', f"S级3个（H1/H2/H4，另H8得分87.3达S线但合规冻结）；A级4个（H3/H5/H6/H7）；B级1个（H9）；冻结1个（H8）；排除1个（H10非新客）"),
    ('优先级排序', 'H1(97.5)→H2(92.0)→H4(87.0)→H5(81.1)→H3(79.4)→H7(70.7)→H6(65.7)；冻结H8与排除H10不参与排序'),
    ('预算分配', 'S级全量占用¥' + format(sum(r['cost'] for r in plan if r['tier'] == 'S级'), ',.0f') +
     '；A级按优先级逐组判定：' + '→'.join(
         (r['code'] + ('纳入¥' + format(r['cost'], ',.0f') if r['alloc'] == '纳入'
                       else '延后(缺口¥' + format(r['shortfall'], ',.0f') + ')'))
         for r in cand if r['tier'] == 'A级')),
    ('渠道占用', '；'.join(f"{k}¥{v:,.0f}/{CHANNEL_CAP[k]:,.0f}" for k, v in uch.items()) + '（BX-01上限内）'),
    ('KPI核对', f"CS-02新客{plan_new:,}≥{TARGET_NEW:,}：达标；CS-03预算¥{plan_cost:,.0f}≤¥{BUDGET:,.0f}、计划CAC¥{plan_cac}≤¥{MAX_PLAN_CAC:.0f}：达标；结余¥{BUDGET-plan_cost:,.2f}"),
    ('延后建议', 'H3判定时点剩余¥49,900<整组成本¥51,840（缺口¥'
     + format([r for r in cand if r['code'] == 'H3'][0]['shortfall'], ',.0f')
     + '）；追加≥¥1,940可使H3重新纳入（H7将顺延出计划），追加≥¥40,340可H3与H7同时纳入，'
       '追加≥¥87,860可H3+H6同时纳入；H7优先级末位以较低成本挤入计划，建议冷启动中期按实际转化复评'),
    ('合规与口径', 'H8第三方DMP竞品人群法务确认中冻结至复评；H10已购老客回流非新客不参与评分；新客口径=未产生首购订单者'),
    ('依据', f'{STORE}冷启动项目 · 附件01~05 / 规则IS-01~10 / 约束CS/BX/EX'),
], [16, 120], '新店冷启动目标新客人群定义与获客优先级表 · Sheet3 预算分配与KPI核对', notes=None)
wb.save(os.path.join(DEL, '新店冷启动目标新客人群定义与获客优先级表.xlsx'))

# ============ stats.json ============
stats = dict(
    store=STORE, area=AREA, open_date=OPEN_DATE, window=f'{CS_START}~{CS_END}',
    base_date=BASE_DATE, budget=BUDGET, target_new=TARGET_NEW, max_cac=MAX_PLAN_CAC,
    model=dict(intent_bench=ACTION_BENCH, conv_bench=CONV_BENCH, aov_bench=AOV_BENCH,
               weights='0.40意向信号+0.30适配+0.20渠道效率+0.10价值',
               tiers='S(≥80且意向≥8)/A(≥65且规模≥10,000)/B(≥50)/观察/排除'),
    ltv=dict(profit_rate=PROFIT_RATE, freq_month=FREQ_MONTH, g_month=G_MONTH,
             ltv12='人均首单×3.36', payback='CAC÷月均毛利'),
    groups=[{k: r[k] for k in ('code', 'name', 'age', 'stage', 'pay', 'chan', 'pool', 'scale',
                               'cov', 'actions', 'fit', 'conv', 'cpc', 'aov', 'is1', 'ce', 'vv',
                               'score', 'tier', 'reach', 'new', 'cost', 'cac', 'g', 'ltv',
                               'payback', 'comp')} | {'alloc': r.get('alloc'),
                                                      'rank': r.get('rank'),
                                                      'shortfall': r.get('shortfall')}
            for r in rows],
    plan=dict(included=[r['code'] for r in plan],
              deferred=[{'code': r['code'], 'shortfall': r.get('shortfall')}
                        for r in cand if r['alloc'] == '延后'],
              frozen=sorted(FROZEN), excluded=['H10'],
              cost=plan_cost, new=plan_new, cac=plan_cac,
              remain=round(BUDGET - plan_cost, 2),
              channel_used=uch, channel_cap=CHANNEL_CAP),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print(' KEY: plan', plan_cost, plan_new, plan_cac, '| deferred',
      [(r['code'], r.get('shortfall')) for r in cand if r['alloc'] == '延后'])
