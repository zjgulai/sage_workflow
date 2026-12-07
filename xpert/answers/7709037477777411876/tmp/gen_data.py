#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477777411876 拉新与激活工作流 > 配置新客触达规则（P1，meta_hit=true）
场景：棉朵BloomBaby 用户增长团队 CRM运营专员，2026-01-05 春节备货季。
注册后首单转化（注册后30天内完成首单）专项：为4个新客注册分群配置
T+0/1/3/7 自动化触达序列并叠加疲劳度控制（E-11 递推模型 F_d=0.7×F_{d-1}+当日值，
阈值2.0，超限顺延≤3天），输出《新客首单转化触达规则配置表》。
与同 s3 参考题差异：参考题=双11新客生命周期4阶段(A1注册未购/A2加购未购/B首单后激活/
C首单后沉睡唤醒)13条规则+DTC口径USD；本题=注册后首单转化专项、4个注册分群
(G1高意向加购/G2品类浏览深/G3渠道泛注册/G4沉默注册)、T+0/1/3/7时序+疲劳度递推控制、
CNY口径、备选处置理由不同（R-17撞CP-04每序列限1张券、R-18边际增量低列下期A/B）。
输入：附件01分群定义与画像字段、附件02首单转化漏斗基数与基准、附件03引擎参数E-01~11
+CP-01~05、附件04触达动作库与候选步骤(20条)、附件05目标与KPI。
产出：attachments 5份xlsx + deliverables 1份xlsx(4表) + tmp/stats.json
所有 golden/测算数字由本脚本重算，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from openpyxl.styles import Font
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037477777411876")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)


def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate
    return hr


# ============ 引擎参数常量（附件03 E-05/E-10/E-11 唯一口径） ============
FAT_W = {'邮件': 0.6, 'Push': 1.0, 'SMS': 1.5, '企微私信': 1.2, '短视频私信': 1.0}
CHAN_COST = {'邮件': 0.15, 'Push': 0.05, 'SMS': 0.60, '企微私信': 0.30, '短视频私信': 0.20}
CHAN_UNSUB = {'邮件': 0.0025, 'Push': 0.0, 'SMS': 0.006, '企微私信': 0.004, '短视频私信': 0.003}
DECAY = 0.7          # E-11 疲劳日衰减系数
F_LIMIT = 2.0        # E-11 触达后当日疲劳度上限
FREQ_CAP = 4         # E-01 任意7天滑动窗口营销触达上限
REDEEM = 0.55        # E-10/CP-05 券核销率
QUIET = '9:00-21:00' # E-02 静默时段（营销触达仅此时段）


def chan_fat(channel):
    return round(sum(FAT_W[c] for c in channel.split('+')), 2)


def chan_cost(channel):
    return round(sum(CHAN_COST[c] for c in channel.split('+')), 4)


def chan_unsub(channel):
    return round(sum(CHAN_UNSUB[c] for c in channel.split('+')), 6)


# ============ 分群定义（附件01/02 共用） ============
GROUPS = {
    'G1': dict(name='高意向加购组', seq='高意向首单转化序列', pool=4800, reach_rate=0.85,
               base=14.0, coef=1.35, aov=168.0,
               entry='注册后24h内加购≥1件（任意渠道）', judge='注册后24h批处理（T+1 09:00）',
               behavior='24h内加购≥1件',
               age='宝宝月龄0-12月或孕期≤28周', channel='任意（小程序/门店扫码/APP自然注册）',
               consume='同渠道历史AOV分位P60+', prio=1, note='高意向偏纸尿裤/辅食囤货'),
    'G2': dict(name='品类浏览深组', seq='品类深耕首单序列', pool=9600, reach_rate=0.78,
               base=7.5, coef=1.30, aov=152.0,
               entry='注册后24h内未加购，且注册后48h内同一三级品类浏览≥3次', judge='T+2批处理',
               behavior='24h未加购且48h内同品类浏览≥3次',
               age='宝宝月龄0-24月或孕期任意', channel='任意',
               consume='同渠道历史AOV分位P40~P60', prio=2, note='奶粉/喂养/洗护深度兴趣'),
    'G3': dict(name='渠道泛注册组', seq='泛注册培育首单序列', pool=11200, reach_rate=0.70,
               base=4.2, coef=1.20, aov=138.0,
               entry='注册来源∈{抖音直播,快手,公众号H5活动}且未达G1/G2', judge='T+3批处理',
               behavior='无加购无深度浏览（渠道泛注册）',
               age='孕产阶段未知/泛母婴', channel='抖音直播/快手/公众号H5活动',
               consume='同渠道历史AOV分位P20~P40', prio=3, note='直播/活动泛流量'),
    'G4': dict(name='沉默注册组', seq='沉默唤醒首单序列', pool=3400, reach_rate=0.60,
               base=1.8, coef=1.20, aov=128.0,
               entry='未达G1/G2/G3（其余注册来源，含注册满7天零有效行为）', judge='T+7批处理',
               behavior='注册满7天零有效行为/未达G1~G3',
               age='孕产阶段未知', channel='其余来源（APP/H5自然注册等）',
               consume='同渠道历史AOV分位<P20', prio=4, note='低行为长尾新客'),
}
GROUP_ORDER = ['G1', 'G2', 'G3', 'G4']

# ============ 候选步骤库：16可配置 + 2备选 + 2非新客域 ============
# (规则ID, 分群, 序列, 步骤名, 触发事件, 计划时点label, 计划日int|None, 渠道, 动作/模板,
#  券面额, 券门槛, 券有效期, 优先级, 状态, 内容要点)
RULES = [
    # ---- G1 高意向加购组（4步）----
    ('R-01', 'G1', '高意向首单转化序列', '注册欢迎', '完成注册', 'T+0', 0, '邮件',
     '欢迎信+落地品类指南', 0, '—', '—', 'P2', '可配置', '品牌故事+热销品类导览'),
    ('R-02', 'G1', '高意向首单转化序列', '加购专属提醒', '完成注册', 'T+1', 1, 'Push',
     '加购商品提醒', 0, '—', '—', 'P1', '可配置', '加购清单+库存/到货提示'),
    ('R-03', 'G1', '高意向首单转化序列', '限时加购券', '完成注册', 'T+3', 3, 'SMS',
     '限时优惠券短信', 10, '满¥129可用', '48h', 'P1', '可配置', '券面额¥10促成首单，48h限时'),
    ('R-04', 'G1', '高意向首单转化序列', '未转化收口', '完成注册', 'T+7', 7, 'Push',
     '最后机会提醒', 0, '—', '—', 'P2', '可配置', '注册后7天未首单收口'),
    # ---- G2 品类浏览深组（4步）----
    ('R-05', 'G2', '品类深耕首单序列', '品类指南', '完成注册', 'T+0', 0, '邮件',
     '浏览品类场景指南', 0, '—', '—', 'P3', '可配置', '按落地/浏览品类推送使用场景'),
    ('R-06', 'G2', '品类深耕首单序列', '品类推荐', '完成注册', 'T+1', 1, 'Push',
     '同品类热销推荐', 0, '—', '—', 'P1', '可配置', '浏览≥3次品类的关联商品'),
    ('R-07', 'G2', '品类深耕首单序列', '限时券', '完成注册', 'T+3', 3, '邮件',
     '品类限时券', 8, '满¥119可用', '7天', 'P1', '可配置', '券面额¥8锁定品类首单'),
    ('R-08', 'G2', '品类深耕首单序列', '未转化收口', '完成注册', 'T+7', 7, 'Push',
     '最后机会提醒', 0, '—', '—', 'P2', '可配置', '注册后7天未首单收口'),
    # ---- G3 渠道泛注册组（4步）----
    ('R-09', 'G3', '泛注册培育首单序列', '注册欢迎', '完成注册', 'T+0', 0, '邮件',
     '欢迎信+品牌导览', 0, '—', '—', 'P2', '可配置', '直播/活动来源新客欢迎'),
    ('R-10', 'G3', '泛注册培育首单序列', '母婴科普', '完成注册', 'T+1', 1, '邮件',
     '育儿知识内容', 0, '—', '—', 'P3', '可配置', '新生儿护理/喂养科普建立信任'),
    ('R-11', 'G3', '泛注册培育首单序列', '新品种草', '完成注册', 'T+3', 3, 'Push',
     '新品上市预告', 0, '—', '—', 'P2', '可配置', '春节礼盒/纸尿裤新品种草'),
    ('R-12', 'G3', '泛注册培育首单序列', '限时券收口', '完成注册', 'T+7', 7, 'SMS',
     '限时优惠券短信', 6, '满¥99可用', '7天', 'P1', '可配置', '券面额¥6低门槛收口'),
    # ---- G4 沉默注册组（4步）----
    ('R-13', 'G4', '沉默唤醒首单序列', '注册欢迎', '完成注册', 'T+0', 0, '邮件',
     '欢迎信+品牌导览', 0, '—', '—', 'P2', '可配置', '长尾新客低压力欢迎'),
    ('R-14', 'G4', '沉默唤醒首单序列', '育儿知识', '完成注册', 'T+1', 1, '邮件',
     '育儿知识内容', 0, '—', '—', 'P3', '可配置', '通用母婴科普唤醒兴趣'),
    ('R-15', 'G4', '沉默唤醒首单序列', '门店活动种草', '完成注册', 'T+3', 3, 'Push',
     '线下门店活动', 0, '—', '—', 'P2', '可配置', '就近门店体验/满减活动'),
    ('R-16', 'G4', '沉默唤醒首单序列', '内容收口', '完成注册', 'T+7', 7, '邮件',
     '新品与口碑合集', 0, '—', '—', 'P3', '可配置', '7天未首单内容收口'),
    # ---- 备选（待评估）----
    ('R-17', 'G1', '高意向首单转化序列', '二次券提醒', '完成注册', 'T+5', 5, 'Push',
     '二次限时券', 12, '满¥139可用', '48h', 'P1', '备选-待评估', 'G1加购未首单二次券挽回'),
    ('R-18', 'G4', '沉默唤醒首单序列', '门店探访预约', '完成注册', 'T+10', 10, 'Push',
     '门店探访预约', 0, '—', '—', 'P3', '备选-待评估', 'T+7收口后延长触达'),
    # ---- 非新客域（不纳入）----
    ('D-01', '复购域', '复购关怀序列', '复购感谢券', '第二单完成', 'D1', None, '邮件',
     '复购感谢券', 15, '满¥159可用', '7天', 'P2', '非新客域-不纳入', '首单后30天以上老客'),
    ('D-02', '流失域', '流失挽回序列', '流失召回券', '末次购买>180天', 'D0', None, '邮件+SMS',
     '流失召回券', 20, '满¥199可用', '7天', 'P1', '非新客域-不纳入', '生命周期后段客户'),
]
assert len(RULES) == 20
CONFIGURED = [r for r in RULES if r[13] == '可配置']
assert len(CONFIGURED) == 16

# ============ 疲劳度引擎（E-11）：逐日推演+顺延 ============
PRI_RANK = {'P1': 1, 'P2': 2, 'P3': 3}


def simulate(group, extra=None, horizon=14):
    """返回 (traj{day:{F,touches}}, send{rid:day}, peak, defer_log, freq_max)。
    步骤按计划日+优先级排序；触达后当日F=0.7*F_prev+fat≤2.0否则顺延次日重判(≤3天)。
    defer_log 元素=(rid, 被顺延的日, 触达后投影F)。"""
    steps = [r for r in CONFIGURED if r[1] == group]
    if extra:
        steps = steps + [extra]
    sched = {}
    for r in steps:
        if r[6] is None:
            continue
        sched.setdefault(r[6], []).append(r)
    for d in sched:
        sched[d].sort(key=lambda r: (PRI_RANK[r[12]], r[0]))
    F_prev = 0.0
    traj, send, defer_log = {}, {}, []
    defer_cnt = {}
    pending = []  # 顺延中的步骤
    for d in range(horizon):
        F = DECAY * F_prev
        todays = pending + sched.get(d, [])
        pending = []
        todays.sort(key=lambda r: (PRI_RANK[r[12]], r[0]))
        sent_today = []
        for r in todays:
            fat = chan_fat(r[7])
            if F + fat <= F_LIMIT + 1e-9:
                F += fat
                send[r[0]] = d
                sent_today.append((r[0], r[7], round(fat, 2)))
            else:
                defer_cnt[r[0]] = defer_cnt.get(r[0], 0) + 1
                assert defer_cnt[r[0]] <= 3, f'{r[0]} 顺延超3天仍超限(E-11)'
                defer_log.append((r[0], d, round(F + fat, 4)))
                pending.append(r)  # 顺延至次日重判
        traj[d] = dict(F=round(F, 6), touches=sent_today)
        F_prev = F
    days_sent = sorted(send.values())
    freq_max = 0
    for s in days_sent:
        freq_max = max(freq_max, sum(1 for x in days_sent if s - 6 <= x <= s))
    peak = max(t['F'] for t in traj.values())
    return traj, send, peak, defer_log, freq_max


# ============ 覆盖与成本测算 ============
G = {}
for gid in GROUP_ORDER:
    m = GROUPS[gid]
    reach = round(m['pool'] * m['reach_rate'])
    rate = round(m['base'] * m['coef'], 3)
    conv = round(reach * rate / 100)
    base_conv = round(reach * m['base'] / 100)
    steps = [r for r in CONFIGURED if r[1] == gid]
    touch = round(reach * sum(chan_cost(r[7]) for r in steps), 2)
    cpn_vals = [float(r[9]) for r in steps if float(r[9]) > 0]
    avg_cpn = round(sum(cpn_vals) / len(cpn_vals), 2) if cpn_vals else 0.0
    cpn_cost = round(conv * REDEEM * avg_cpn, 2)
    unsub = round(reach * sum(chan_unsub(r[7]) for r in steps), 2)
    gmv = round(conv * m['aov'], 2)
    traj, send, peak, defer_log, freq_max = simulate(gid)
    G[gid] = dict(meta=m, reach=reach, rate=rate, conv=conv, base_conv=base_conv,
                  incr=conv - base_conv, steps=steps, touch=touch, avg_cpn=avg_cpn,
                  cpn_cost=cpn_cost, total=round(touch + cpn_cost, 2), unsub=unsub,
                  gmv=gmv, traj=traj, send=send, peak=round(peak, 4),
                  defer_log=defer_log, freq_max=freq_max,
                  send_days=sorted(send.values()))
    print(f"{gid} {m['name']}: reach={reach:,} rate={rate}% conv={conv:,} "
          f"touch=¥{touch:,.2f} cpn=¥{cpn_cost:,.2f} total=¥{touch+cpn_cost:,.2f} "
          f"unsub={unsub} peakF={peak:.4f} send_days={sorted(send.values())} defer={defer_log}")

total_reach = sum(v['reach'] for v in G.values())
total_pool = sum(v['meta']['pool'] for v in G.values())
total_conv = sum(v['conv'] for v in G.values())
total_touch = round(sum(v['touch'] for v in G.values()), 2)
total_cpn = round(sum(v['cpn_cost'] for v in G.values()), 2)
total_cost = round(total_touch + total_cpn, 2)
total_unsub = round(sum(v['unsub'] for v in G.values()), 2)
total_gmv = round(sum(v['gmv'] for v in G.values()), 2)
total_incr = sum(v['incr'] for v in G.values())
total_incr_gmv = round(sum(v['incr'] * v['meta']['aov'] for v in G.values()), 2)
unsub_cap = round(total_reach * 0.015, 2)
KPI_COST_CAP = 25000.0

print(f"TOTAL: reach={total_reach:,} conv={total_conv:,} cost=¥{total_cost:,.2f} "
      f"unsub={total_unsub} cap={unsub_cap} gmv={total_gmv:,.0f} incr={total_incr} incr_gmv={total_incr_gmv:,.0f}")

# ============ 备选步骤评估（E-01/E-08/E-11/CP-04） ============
# R-17：G1 序列加 T+5 Push 二次券 —— 先按疲劳度顺延模拟，再查频控与券政策
r17 = next(r for r in RULES if r[0] == 'R-17')
traj17, send17, peak17, defer17, freq17 = simulate('G1', extra=r17, horizon=14)
# R-18：G4 序列加 T+10 Push 门店预约
r18 = next(r for r in RULES if r[0] == 'R-18')
traj18, send18, peak18, defer18, freq18 = simulate('G4', extra=r18, horizon=14)
print('R-17 sim:', 'send_days=', sorted(send17.values()), 'peakF=', round(peak17, 4),
      'freq_max=', freq17, 'defers=', defer17)
print('R-18 sim:', 'send_days=', sorted(send18.values()), 'peakF=', round(peak18, 4),
      'freq_max=', freq18, 'defers=', defer18)

# ============ stats.json ============
stats = dict(
    scenario=dict(biz_date='2026-01-05', window='春节备货季', currency='CNY',
                  conversion_window='注册后30天内首单', core_timing='T+0/1/3/7'),
    engine=dict(decay=DECAY, f_limit=F_LIMIT, freq_cap=f'{FREQ_CAP}次/7天滑动窗口',
                quiet_hours=QUIET, redeem=REDEEM,
                fat_weights=FAT_W, chan_cost=CHAN_COST, chan_unsub=CHAN_UNSUB),
    groups={gid: dict(name=v['meta']['name'], seq=v['meta']['seq'], pool=v['meta']['pool'],
                      reach_rate=v['meta']['reach_rate'], reach=v['reach'],
                      base=v['meta']['base'], coef=v['meta']['coef'], rate=v['rate'],
                      conv=v['conv'], base_conv=v['base_conv'], incr=v['incr'],
                      aov=v['meta']['aov'], gmv=v['gmv'], steps=len(v['steps']),
                      touch=v['touch'], avg_cpn=v['avg_cpn'], cpn_cost=v['cpn_cost'],
                      total=v['total'], unsub=v['unsub'], peak_f=v['peak'],
                      send_days=v['send_days'], freq_max=v['freq_max'],
                      defer=[{'rid': a, 'day': b, 'projected_f': c} for a, b, c in v['defer_log']])
            for gid, v in G.items()},
    totals=dict(pool=total_pool, reach=total_reach, conv=total_conv, incr=total_incr,
                touch=total_touch, cpn=total_cpn, cost=total_cost, unsub=total_unsub,
                unsub_cap=unsub_cap, gmv=total_gmv, incr_gmv=total_incr_gmv,
                cost_cap=KPI_COST_CAP),
    alternates=dict(
        R17=dict(plan='T+5', verdict='不纳入',
                 reason='T+5触达后F=2.39>2.0顺延至T+6(F=1.97)，连锁致T+7收口再顺延至T+8；'
                        '发送日{0,1,4,6,8}频控max=4≤4、峰值F=1.99——疲劳度/频控经顺延均可满足，'
                        '但与R-03同属G1序列且均为券步骤，违反CP-04同一序列限领1张券',
                 sim_send_days=sorted(send17.values()), sim_peak_f=round(peak17, 4),
                 sim_freq_max=freq17, sim_defers=defer17),
        R18=dict(plan='T+10', verdict='列入下期A/B测试',
                 reason='T+10触达后F=1.33≤2.0、发送日{0,1,3,7,10}频控max=3≤4均合规；'
                        '但与T+7内容收口定位重叠、边际增量低，本期不纳入',
                 sim_send_days=sorted(send18.values()), sim_peak_f=round(peak18, 4),
                 sim_freq_max=freq18, sim_defers=defer18)),
    rules=dict(configured=16, candidates=len(RULES), coupon_steps=['R-03', 'R-07', 'R-12']),
    kpi=dict(cost=f'¥{total_cost:,.2f}≤¥{KPI_COST_CAP:,.0f}',
             lift=[f'{v["rate"]/v["meta"]["base"]-1:.1%}' for v in G.values()],
             fatigue='100%（G1 R-03顺延1天后峰值1.99≤2.0）',
             freq='100%（各组任意7天窗口≤4次）',
             unsub=f'{total_unsub}≤{unsub_cap}（可触达×1.5%）', coverage='G1~G4全覆盖'),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 断言：关键数字自洽 ============
assert G['G1']['reach'] == 4080 and G['G1']['conv'] == 771
assert G['G2']['reach'] == 7488 and G['G2']['conv'] == 730
assert G['G3']['reach'] == 7840 and G['G3']['conv'] == 395
assert G['G4']['reach'] == 2040 and G['G4']['conv'] == 44
assert total_cost == 23687.20 and total_unsub == 173.66
assert abs(G['G1']['peak'] - 1.9871) < 0.001
assert G['G1']['send']['R-03'] == 4 and G['G1']['send']['R-01'] == 0
assert all(v['freq_max'] <= FREQ_CAP for v in G.values())
assert all(v['peak'] <= F_LIMIT for v in G.values())
assert len(G['G1']['defer_log']) == 1 and G['G1']['defer_log'][0][0] == 'R-03'
print('ASSERTIONS OK')

# ============ 附件01 新客注册分群定义与画像字段 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分群定义'
hdr = ['分群代码', '分群名称', '序列名称', '进入条件（可执行字段）', '判定时点', '宝宝月龄段',
       '渠道来源', '行为特征', '预估消费力', '归属优先级', '分群说明']
data = []
for gid in GROUP_ORDER:
    m = GROUPS[gid]
    data.append([gid, m['name'], m['seq'], m['entry'], m['judge'], m['age'], m['channel'],
                 m['behavior'], m['consume'], m['prio'], m['note']])
sheet(ws, hdr, data, [9, 14, 18, 52, 22, 22, 26, 20, 20, 10, 22],
      '棉朵BloomBaby · 2026-01春节备货季新客首单转化专项 · 附件01 新客注册分群定义与画像字段',
      notes=['口径说明：①分群互斥归属——按G1→G4优先级首个命中即归属，客户行为升级时按E-06重判切换；'
             '②判定时点为批处理时点，T+0触达按注册来源+落地页预分群发送个性化欢迎模板，判定后归属正式分群；'
             '③月龄段取自注册问卷自报字段，缺失按"未知"归入G3/G4；④预估消费力=同渠道历史AOV分位。',
             '⑤本专项覆盖注册后30天内未首单新客；已首单客户转入复购域不在本配置范围。'])
wb.save(os.path.join(ATT, '附件01_新客注册分群定义与画像字段.xlsx'))

# ============ 附件02 首单转化漏斗基数与基准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '漏斗基数'
hdr = ['分群', '序列', '月均池规模(人)', '可触达人数', '目标客单价(¥)', '基准首单转化率%',
       '序列系数', '预期转化率%', '预期转化人数/月', '预期GMV(¥/月)', '说明']
data = []
for gid in GROUP_ORDER:
    v = G[gid]; m = v['meta']
    data.append([gid + ' ' + m['name'], m['seq'], m['pool'], v['reach'], m['aov'], m['base'],
                 m['coef'], v['rate'], v['conv'], v['gmv'], m['note']])
data.append(['合计', '4序列16步骤', total_pool, total_reach, '—', '—', '—', '—',
             total_conv, total_gmv, '可触达=池规模×可触达率；预期转化率=基准×序列系数'])
sheet(ws, hdr, data, [16, 18, 13, 11, 14, 14, 9, 12, 14, 14, 26],
      '棉朵BloomBaby · 附件02 首单转化漏斗基数与基准数据（2026-01月度口径）',
      notes=['口径说明：①池=2026-01月新注册且截至月末未首单新客（国内主站+小程序+门店+抖音去重）；'
             '②可触达人数=月均池规模×可触达率；③预期转化率=基准×序列系数（E-07归因口径，触达后7天内首单last-touch）；'
             '④预期GMV=预期转化人数×目标客单价，仅作测算参考；⑤基准转化率=无专项序列时的历史同期首单转化率。'])
wb.save(os.path.join(ATT, '附件02_首单转化漏斗基数与基准.xlsx'))

# ============ 附件03 触达规则引擎参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '引擎参数'
hdr = ['规则编号', '规则名称', '规则内容', '数值/参数']
rules = [
 ('E-01', '频控上限', '同一客户任意7天滑动窗口营销触达≤4次（新客首单转化期T+0~T+30）；春节备货周(01-19~01-25)、年货节周(02-01~02-07)放宽至≤5次', '4次/7天'),
 ('E-02', '静默时段', '营销触达仅允许北京时间9:00-21:00；T+0注册当日触达若落入静默时段顺延至次日9:00；SMS/Push不受时段限制但建议同时段', QUIET),
 ('E-03', '退出条件', '①已首单→退出全部新客序列转入复购域；②退订→全渠道抑制；③投诉→升级人工+抑制7天；④退款/售后中→暂停促销类（券）步骤，内容类步骤继续', '四类退出'),
 ('E-04', '去重规则', '同一触发事件24h内不重复触发；同一模板30天内不重复发送', '24h/30天'),
 ('E-05', '渠道成本与退订', '邮件¥0.15/封(退订0.25%)、Push¥0.05/次(退订0%)、SMS¥0.60/条(退订0.6%)、企微私信¥0.30/条(退订0.4%)、短视频私信¥0.20/条(退订0.3%)；组合渠道按子渠道分别计', '成本表'),
 ('E-06', '分群切换', '客户行为升级（加购/首单）触发分群重判，旧序列未发送步骤取消，已发送步骤不回溯', '重判口径'),
 ('E-07', '归因口径', '步骤转化=触达后7天内首单归因该步骤（last-touch）；序列预期转化率=基准×序列系数', '归因窗口7天'),
 ('E-08', '频控冲突', '频控窗口超限时按优先级延后低优先级步骤（券步骤P1>提醒P2>内容P3），延后至窗口内可发送时点', '延后规则'),
 ('E-09', '覆盖口径', '各步骤默认全量覆盖本分群可触达人群，步骤间去重不重复计人', '覆盖口径'),
 ('E-10', '券核销率', '优惠券预计核销率=预期转化人数×55%', '核销率55%'),
 ('E-11', '疲劳度模型', '疲劳度F_d=0.7×F_{d-1}+当日触达疲劳值合计（F_{-1}=0）；渠道疲劳值：邮件0.6/Push1.0/SMS1.5/企微私信1.2/短视频私信1.0（组合渠道求和）；营销触达要求触达后当日F≤2.0，超限步骤顺延至次日重判（顺延≤3天），仍超限降级渠道重计（SMS→企微→Push），仍超限抑制', 'F≤2.0'),
]
sheet(ws, hdr, rules, [9, 18, 100, 24],
      '棉朵BloomBaby · 附件03 触达规则引擎参数（E-01~E-11，唯一判定依据）',
      notes=['说明：以上规则为触达频控、静默、退出、成本、归因与疲劳度的唯一判定依据；未定义口径不得自行假设。'])
ws2 = wb.create_sheet('优惠券政策')
hdr2 = ['规则编号', '规则名称', '规则内容', '适用范围']
cp = [
 ('CP-01', '券面额上限', '单券面额≤该分群目标客单价×15%', '全部优惠券'),
 ('CP-02', '券使用门槛', '券须设置最低消费门槛，门槛≥该分群目标客单价×70%', '全部优惠券'),
 ('CP-03', '券有效期', '新客首单转化期券有效期≤7天；加购未首单券≤72h', '全部优惠券'),
 ('CP-04', '每人限领', '同一客户同一序列限领1张券；首单转化期（注册后30天）累计营销券≤2张', '全部优惠券'),
 ('CP-05', '券成本口径', '券成本=序列预期转化人数×核销率55%×序列券面额均值（各券面额算术平均）', '成本测算'),
]
sheet(ws2, hdr2, cp, [10, 16, 70, 14], '棉朵BloomBaby · 优惠券政策（CP-01~CP-05）', notes=None)
wb.save(os.path.join(ATT, '附件03_触达规则引擎参数.xlsx'))

# ============ 附件04 触达动作库与候选步骤 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '触达动作库'
hdr = ['规则ID', '分群', '所属序列', '步骤名', '触发事件', '计划时点', '渠道', '动作/模板',
       '券面额(¥)', '券门槛', '券有效期', '优先级', '状态', '渠道疲劳值', '内容要点']
data = []
for r in RULES:
    rid, gid, seqn, step, ev, day_label, day_int, ch, act, cpn, thr, valid, pri, status, note = r
    data.append([rid, gid + ' ' + GROUPS.get(gid, {}).get('name', gid) if gid in GROUPS else gid,
                 seqn, step, ev, day_label, ch, act, cpn, thr, valid, pri, status,
                 chan_fat(ch) if ch else '—', note])
sheet(ws, hdr, data, [8, 22, 18, 14, 18, 9, 10, 18, 10, 12, 9, 8, 14, 10, 30],
      '棉朵BloomBaby · 附件04 触达动作库与候选步骤（20条：16可配置+2备选+2非新客域）',
      notes=['口径说明：①本库为候选步骤池，非全部步骤可纳入本期新客首单转化配置；'
             '②"备选-待评估"步骤须按E-01频控、E-08延后、E-11疲劳度与CP-01~05券政策评估后决定；'
             '③"非新客域"步骤属复购/流失生命周期，不在本任务配置范围；④券面额=0表示无券步骤；'
             '⑤渠道疲劳值按E-11口径（组合渠道求和），供疲劳度推演使用。'])
wb.save(os.path.join(ATT, '附件04_触达动作库与候选步骤.xlsx'))

# ============ 附件05 目标与KPI ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '目标与KPI'
hdr = ['指标', '目标值', '口径说明', '考核窗口']
lift_str = '、'.join(f'{gid} {v["rate"]/v["meta"]["base"]-1:.1%}' for gid, v in G.items())
kpi = [
 ('全序列月触达成本', f'≤¥{KPI_COST_CAP:,.0f}', 'Σ各分群(触达成本+券成本)，E-05/E-10口径', '2026-01月度'),
 ('各分群首单转化率提升', '较基准提升≥20%', f'序列预期转化率÷基准转化率-1；本期测算{lift_str}', '首单转化'),
 ('疲劳度合规', '100%步骤满足E-11', '任一营销触达触达后当日F≤2.0（顺延/降级后判定）', '持续'),
 ('频控合规', '100%步骤满足E-01', '任一7天滑动窗口触达≤4次（备货周≤5次）', '持续'),
 ('月退订人数', f'≤可触达总人数×1.5%（≈{unsub_cap}人）', 'E-05退订率累计估算', '2026-01月度'),
 ('分群覆盖', 'G1~G4四个新客分群全覆盖', '每组至少1个序列', '持续'),
]
sheet(ws, hdr, kpi, [22, 30, 60, 16],
      '棉朵BloomBaby · 附件05 新客首单转化触达规则验收目标与KPI',
      notes=['说明：KPI为本次规则配置的验收基准；测算值以附件02~04规则复算为准。'])
wb.save(os.path.join(ATT, '附件05_目标与KPI口径.xlsx'))

# ============ 交付物：新客首单转化触达规则配置表.xlsx（4表） ============
wb = openpyxl.Workbook()

# Sheet1 规则配置总表（16行）
ws = wb.active; ws.title = '规则配置总表'
hdr = ['规则ID', '分群', '所属序列', '步骤名', '触发事件', '计划时点', '实际时点', '渠道',
       '动作/模板', '券面额(¥)', '券门槛', '券有效期', '优先级', '渠道疲劳值', '频控组', '退出条件',
       '去重窗口', '内容要点']
data = []
for r in CONFIGURED:
    rid, gid, seqn, step, ev, day_label, day_int, ch, act, cpn, thr, valid, pri, status, note = r
    v = G[gid]
    actual = f'T+{v["send"][rid]}' + ('（疲劳顺延）' if v['send'][rid] != day_int else '')
    freq_grp = 'T+0/1/4/7共4次' if gid == 'G1' else 'T+0/1/3/7共4次'
    data.append([rid, gid + ' ' + GROUPS[gid]['name'], seqn, step, ev, day_label, actual, ch,
                 act, cpn, thr, valid, pri, chan_fat(ch), freq_grp, 'E-03①②③④（退款中仅暂停券步骤）',
                 '24h事件/30天模板(E-04)', note])
sheet(ws, hdr, data, [8, 20, 18, 13, 14, 8, 13, 8, 18, 9, 12, 9, 8, 9, 16, 22, 18, 26],
      '棉朵BloomBaby · 2026-01新客首单转化触达规则配置表 · Sheet1 规则配置总表（16条）',
      notes=['口径：本表为规则引擎配置导出格式；实际时点=疲劳度推演(E-11)后的发送日，'
             'G1 R-03因T+3触达后F=2.20>2.0顺延至T+4；备选步骤R-17/R-18与非新客域D-01/D-02未纳入（见合规校验表）。'])

# Sheet2 分群覆盖与成本测算
ws2 = wb.create_sheet('覆盖与成本测算')
hdr2 = ['分群', '序列', '月均池规模', '可触达人数', '配置步骤数', '触达成本(¥)', '序列券面额均值(¥)',
        '预期转化率%', '预期转化人数', '预期GMV(¥)', '券成本(¥)', '序列总成本(¥)', '月退订(人)', '疲劳峰值F']
data2 = []
for gid in GROUP_ORDER:
    v = G[gid]
    data2.append([gid + ' ' + v['meta']['name'], v['meta']['seq'], v['meta']['pool'], v['reach'],
                  len(v['steps']), v['touch'], v['avg_cpn'], v['rate'], v['conv'], v['gmv'],
                  v['cpn_cost'], v['total'], v['unsub'], round(v['peak'], 2)])
data2.append(['合计', '4序列16步骤', total_pool, total_reach, 16, total_touch, '—', '—',
              total_conv, total_gmv, total_cpn, total_cost, total_unsub, '—'])
sheet(ws2, hdr2, data2, [18, 18, 12, 11, 10, 12, 16, 12, 12, 13, 11, 13, 11, 10],
      '棉朵BloomBaby · 分群覆盖与成本测算（E-05/E-07/E-09/E-10口径）',
      notes=['口径：可触达=池规模×可触达率；预期转化率=基准×序列系数；预期转化=可触达×预期率取整；'
             '券成本=预期转化×55%×序列券面额均值；触达成本=Σ步骤覆盖×渠道单触成本；'
             'G4无券步骤故券成本为0、序列券面额均值记0。'])

# Sheet3 疲劳度推演（E-11）
ws3 = wb.create_sheet('疲劳度推演')
hdr3 = ['分群', '日偏移', '当日触达（渠道/疲劳值）', '当日疲劳度F_d', '备注']
data3 = []
for gid in GROUP_ORDER:
    v = G[gid]
    defer_info = {d: (rid, pf) for rid, d, pf in v['defer_log']}  # {被顺延日:(rid,投影F)}
    for d in range(8):
        t = v['traj'][d]
        touches = t['touches']
        desc = '；'.join(f"{rid} {ch}/{fat}" for rid, ch, fat in touches) if touches else '—（无触达，仅衰减）'
        notes = []
        if d in defer_info:
            rid, pf = defer_info[d]
            notes.append(f'{rid} 触达后F={pf:.2f}>2.0，顺延至次日重判')
        for rid, dd in v['send'].items():
            if dd == d:
                r = next(x for x in v['steps'] if x[0] == rid)
                if r[6] != d:
                    notes.append(f'{rid} 顺延自T+{r[6]}落地（触达后F={t["F"]:.2f}≤2.0）')
        data3.append([gid + ' ' + v['meta']['name'], f'T+{d}', desc, t['F'],
                      '；'.join(notes) if notes else '—'])
sheet(ws3, hdr3, data3, [20, 8, 40, 12, 56],
      '棉朵BloomBaby · 疲劳度推演（E-11：F_d=0.7×F_{d-1}+当日触达疲劳值；营销触达触达后当日F≤2.0）',
      notes=['口径：渠道疲劳值 邮件0.6/Push1.0/SMS1.5/企微私信1.2/短视频私信1.0；F_{-1}=0；'
             '超限步骤顺延至次日重判（≤3天），仍超限降级渠道重计，仍超限抑制；'
             'G1 R-03(T+3 SMS券)触达后F=2.20>2.0顺延至T+4落地（F=1.99）；其余15步一次通过。'])

# Sheet4 合规校验
ws4 = wb.create_sheet('合规校验')
hdr4 = ['校验项', '规则', '结果', '说明']
rows4 = [
 ['频控-序列内', 'E-01任一7天≤4次', '合规',
  'G1顺延后实际发送T+0/1/4/7、G2~G4各T+0/1/3/7；各组任意7天滑动窗口最大触达=3次≤4次；春节备货周放宽至5次亦合规'],
 ['频控-备选冲突', 'E-01/E-08', '评估见备选',
  'R-17若纳入G1：T+5疲劳度2.39>2.0顺延至T+6，连锁致T+7收口再顺延至T+8，发送日{0,1,4,6,8}任意7天窗口max=4≤4、峰值F=1.99——频控与疲劳度经顺延均可满足，最终因CP-04每序列限1张券不纳入'],
 ['静默时段', 'E-02', '合规',
  '营销触达安排北京时间9:00-21:00；T+0注册当日若落静默时段顺延至次日9:00；SMS/Push节点建议同时段'],
 ['退出条件', 'E-03', '合规',
  '已首单/退订/投诉/退款中四类退出均覆盖；退款中仅暂停券步骤（R-03/R-07/R-12），内容类步骤继续'],
 ['去重', 'E-04', '合规', '同一事件24h不重复触发；同模板30天不重复'],
 ['疲劳度', 'E-11', '合规(1项顺延)',
  f'16步全部满足触达后F≤2.0；G1 R-03顺延1天落地（2.20→1.99）；各组峰值F：G1 {G["G1"]["peak"]:.2f}/G2 {G["G2"]["peak"]:.2f}/G3 {G["G3"]["peak"]:.2f}/G4 {G["G4"]["peak"]:.2f}；顺延上限3天未触发降级/抑制'],
 ['券政策', 'CP-01~05', '合规',
  '券面额¥6~¥10均≤AOV×15%（AOV¥128~168→上限¥19.2~25.2）；门槛¥99/¥119/¥129≥AOV×70%（¥89.6~117.6）；有效期≤7天（加购券48h）；每序列限1张、首单转化期累计≤2张'],
 ['备选步骤评估', 'E-01/E-08/E-11/CP-04', '不纳入/下期A/B',
  'R-17（G1 T+5二次券）：T+5疲劳度2.39>2.0顺延至T+6、连锁致T+7收口顺延至T+8，频控max=4/峰值F=1.99经顺延均可满足，但与R-03同序列双券违反CP-04每序列限1张→不纳入；'
  'R-18（G4 T+10门店预约）：疲劳度1.33/频控max=3均合规，但与T+7内容收口定位重叠、边际增量低→列入下期A/B测试'],
 ['非新客域排除', '附件01', '不纳入', 'D-01复购域/D-02流失域步骤属生命周期后段，不在新客首单转化配置范围'],
 ['KPI核对', '附件05', '全部达标',
  f'月成本¥{total_cost:,.2f}≤¥{KPI_COST_CAP:,.0f}；各组转化提升'
  + '/'.join(f'{v["rate"]/v["meta"]["base"]-1:.1%}' for v in G.values())
  + '≥20%；疲劳度/频控100%合规；月退订'
  + f'{total_unsub}人≤{unsub_cap}人(可触达×1.5%)；G1~G4四分群全覆盖'],
]
sheet(ws4, hdr4, rows4, [16, 20, 16, 110],
      '棉朵BloomBaby · 规则配置合规校验（E-01~E-11/CP-01~CP-05）', notes=None)
wb.save(os.path.join(DEL, '新客首单转化触达规则配置表.xlsx'))
print('XLSX DONE')
