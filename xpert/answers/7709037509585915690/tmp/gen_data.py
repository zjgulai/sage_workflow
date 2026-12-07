#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037509585915690 · 客户生命周期运营工作流/优化客户触达频次
场景：棉朵BloomBaby 大促期（双11-黑五）触达频次动态调节方案。
基准日 2025-11-15：P1蓄水期(11-01~07)、P2双11爆发期(11-08~14)已执行并完成阶段监测；
P3返场回落期(11-15~21)、P4黑五爆发期(11-25~12-01)待按疲劳度/白名单/回退口径生效。
会员池=独立站+TikTok Shop+邮件订阅去重48,000人（与触达旅程题同宇宙），可触达32,279人。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 参数（附件02/03 口径） ============
BASE_CAP = 4            # FR-01 常规基线：任一7天窗口营销触达≤4次
HARD_TOP = 7            # 白名单硬顶
# (code, name, 定义, 人数, 可触达率%, 客单价USD, 阶段基准转化率%(4次核心触达), 白名单占比, 白名单依据)
SEGS = [
 ('S1',  '新客-注册未购', '注册≤30天且未产生首单',        8200, 62, 68, 0.55, 0.00, '无购买记录，不入白名单'),
 ('S2',  '弃购未购',     '近30天有加购未付款记录',        3600, 70, 72, 1.05, 0.00, '无成交记录，不入白名单'),
 ('S3',  '首购客户',     '首购后≤90天且仅1单',           9500, 66, 74, 1.45, 0.06, '近90天≥3单占6%'),
 ('S4',  '复购客户(2单)', '近12月内恰好2单',            11200, 70, 76, 0.85, 0.18, 'LTV≥$300占18%'),
 ('S4B', '复购客户(3单)', '近12月内恰好3单',             4000, 72, 80, 1.15, 0.45, '近90天≥3单或LTV≥$300占45%'),
 ('S5',  '忠诚客户',     '近12月≥4单或LTV≥$300',        6800, 75, 96, 0.65, 1.00, '忠诚分群全员白名单'),
 ('S6',  '流失客户',     '末次购买>180天',              4700, 55, 70, 0.28, 0.12, '历史LTV≥$300占12%'),
]
TOTAL = sum(s[3] for s in SEGS)
assert TOTAL == 48000

# 大促期阶段（每个阶段=1个7天频控窗口）
PHASES = [
 ('P1', '蓄水预热期',  '2025-11-01~11-07', 5, '已执行'),
 ('P2', '双11爆发期',  '2025-11-08~11-14', 6, '已执行'),
 ('P3', '返场回落期',  '2025-11-15~11-21', 4, '待生效（本方案调节对象）'),
 ('P4', '黑五爆发期',  '2025-11-25~12-01', 6, '待生效（本方案调节对象）'),
]
# 分群每阶段计划触达次数（附件04 营销排期）
PLANS = {
 'S1': [5, 6, 4, 6], 'S2': [5, 6, 4, 6], 'S3': [5, 7, 4, 7], 'S4': [5, 6, 4, 6],
 'S4B': [6, 7, 5, 7], 'S5': [5, 7, 4, 7], 'S6': [5, 6, 4, 6],
}
# 疲劳度原始输入（附件04）：近30天退订率%, 打开率环比降幅pp, 近30天投诉率%
FATIGUE = {
 'S1': (0.30, 5, 0.02), 'S2': (0.45, 12, 0.04), 'S3': (0.35, 8, 0.03),
 'S4': (0.60, 25, 0.08), 'S4B': (0.75, 30, 0.10), 'S5': (0.40, 10, 0.05),
 'S6': (1.20, 45, 0.18),
}
# 阶段执行监测（附件05）：P1/P2 已执行期的 (阶段退订率%, 阶段投诉率%, FS均值环比pp)
OBS = {
 'S1':  {'P1': (0.28, 0.03, 4.0),  'P2': (0.33, 0.05, 5.0)},
 'S2':  {'P1': (0.42, 0.06, 5.5),  'P2': (0.47, 0.11, 7.0)},
 'S3':  {'P1': (0.30, 0.04, 3.0),  'P2': (0.36, 0.05, 4.0)},
 'S4':  {'P1': (0.46, 0.07, 6.0),  'P2': (0.49, 0.08, 8.5)},
 'S4B': {'P1': (0.44, 0.08, 7.5),  'P2': (0.56, 0.09, 9.5)},
 'S5':  {'P1': (0.35, 0.05, 5.0),  'P2': (0.42, 0.06, 8.5)},
 'S6':  {'P1': (0.88, 0.15, 9.0),  'P2': (0.95, 0.18, 12.0)},
}
# 回退触发阈值（FR-06）
TH_UNSUB, TH_COMPLAINT, TH_FS = 0.5, 0.1, 10.0
# 边际系数（FR-08）：触达序号k → 边际转化系数 / 边际退订率%
M_CONV = {5: 0.20, 6: 0.10, 7: 0.05}
M_UNSUB = {5: 0.20, 6: 0.35, 7: 0.55}
CORE_UNSUB = 0.08        # 单次核心触达(1-4)综合退订率%
BLEND_COST = 0.0055      # 混合单触成本USD（邮件45%/Push30%/企微15%/SMS10%）
COUPON_USE, COUPON_FACE = 0.50, 8.0   # 增量转化券使用率50%、大促券面额$8

# ============ 疲劳度评分 ============
def fatigue(seg):
    unsub, open_drop, complaint = FATIGUE[seg]
    a = min(100.0, round(unsub * 80, 1))      # 退订倾向分
    b = min(100.0, round(open_drop * 2, 1))   # 打开衰减分
    c = min(100.0, round(complaint * 400, 1)) # 投诉倾向分
    fs = round(0.4 * a + 0.3 * b + 0.3 * c, 1)
    tier = '高' if fs >= 70 else ('中' if fs >= 40 else '低')
    return dict(unsub=unsub, open_drop=open_drop, complaint=complaint,
                a=a, b=b, c=c, fs=fs, tier=tier)

# ============ 频控上限 ============
def cap_nonwl(phase_cap, tier):
    if tier == '高':
        return 3
    if phase_cap > BASE_CAP:                      # 放宽阶段
        return phase_cap if tier == '低' else phase_cap - 1
    return BASE_CAP                                # 非放宽阶段维持基线

def cap_wl(phase_cap, tier):
    if tier == '高':
        return 3                                   # 高疲劳不豁免
    return min(HARD_TOP, phase_cap + 1)

# 回退触发判定：返回 (触发阶段列表, 触发原因)
def triggers(seg):
    hits = []
    for ph in ('P1', 'P2'):
        u, c, f = OBS[seg][ph]
        reasons = []
        if u > TH_UNSUB: reasons.append(f'退订率{u}%>{TH_UNSUB}%')
        if c > TH_COMPLAINT: reasons.append(f'投诉率{c}%>{TH_COMPLAINT}%')
        if f > TH_FS: reasons.append(f'FS环比+{f}pp>+{TH_FS:.0f}pp')
        if reasons: hits.append((ph, '、'.join(reasons)))
    return hits

# 回退生效：P1/P2触发的分群 → P3/P4 回退（非白名单→4，白名单→5）；高疲劳分群已处下限→维持3+观察名单
def rolled_back(seg, pi):
    """pi=阶段索引；返回该阶段是否回退生效"""
    if pi < 2: return False
    return any(ph == 'P2' or ph == 'P1' for ph, _ in triggers(seg)) and seg != 'S6'

def eff_caps(seg, tier):
    """返回非白名单/白名单 各阶段生效上限列表"""
    nw, wl = [], []
    trig = triggers(seg)
    rolled = bool(trig) and tier != '高'           # 高疲劳已处下限，无更低位可退
    for pi, (pc, _, _, phase_cap, _) in enumerate(PHASES):
        if rolled and pi >= 2:
            nw.append(BASE_CAP); wl.append(BASE_CAP + 1)
        else:
            nw.append(cap_nonwl(phase_cap, tier)); wl.append(cap_wl(phase_cap, tier))
    return nw, wl

# ============ 增量测算（FR-08） ============
def conv_phase(reach, base_pct, executed):
    core = min(executed, BASE_CAP)
    extra = sum(M_CONV[k] for k in range(5, executed + 1)) if executed > 4 else 0.0
    return reach * base_pct / 100.0 * (core / BASE_CAP + extra)

def unsub_phase(reach, executed):
    core = min(executed, BASE_CAP) * CORE_UNSUB
    extra = sum(M_UNSUB[k] for k in range(5, executed + 1)) if executed > 4 else 0.0
    return reach * (core + extra) / 100.0

def cost_phase(reach, executed):
    return reach * executed * BLEND_COST

# ============ 计算引擎 ============
rows_detail = []   # 分群×子群×阶段明细
seg_summary = {}
for code, name, define, num, tr, aov, base, wl_ratio, wl_note in SEGS:
    fat = fatigue(code)
    reach = round(num * tr / 100.0)
    wl_n = round(reach * wl_ratio)
    nw_n = reach - wl_n
    nw_caps, wl_caps = eff_caps(code, fat['tier'])
    subs = [('非白名单', nw_n, nw_caps)]
    if wl_n > 0:
        subs.append(('白名单', wl_n, wl_caps))
    seg = dict(code=code, name=name, num=num, tr=tr, aov=aov, base=base,
               reach=reach, wl_ratio=wl_ratio, wl_n=wl_n, nw_n=nw_n,
               fat=fat, nw_caps=nw_caps, wl_caps=wl_caps,
               triggers=triggers(code),
               inc_conv=0, inc_gmv=0.0, inc_touch_cost=0.0, inc_coupon=0.0,
               inc_unsub=0.0, inc_touches=0, suppressed=0, plan_total=sum(PLANS[code]),
               exec_dyn=0, exec_base=0, conv_dyn=0, conv_base=0)
    for sub_name, sub_reach, caps in subs:
        for pi, (pc, pname, window, phase_cap, st) in enumerate(PHASES):
            plan = PLANS[code][pi]
            cap = caps[pi]
            exe = min(plan, cap)
            exe0 = min(plan, BASE_CAP)
            c_dyn = round(conv_phase(sub_reach, base, exe))
            c_bas = round(conv_phase(sub_reach, base, exe0))
            u_dyn = unsub_phase(sub_reach, exe)
            u_bas = unsub_phase(sub_reach, exe0)
            cost_dyn = cost_phase(sub_reach, exe)
            cost_bas = cost_phase(sub_reach, exe0)
            inc_c = c_dyn - c_bas
            seg['inc_conv'] += inc_c
            seg['inc_gmv'] += inc_c * aov
            seg['inc_touch_cost'] += cost_dyn - cost_bas
            seg['inc_unsub'] += u_dyn - u_bas
            seg['inc_touches'] += (exe - exe0) * sub_reach
            seg['suppressed'] += (plan - exe) * sub_reach
            seg['exec_dyn'] += exe * sub_reach
            seg['exec_base'] += exe0 * sub_reach
            seg['conv_dyn'] += c_dyn
            seg['conv_base'] += c_bas
            rows_detail.append(dict(seg=code, sub=sub_name, reach=sub_reach, phase=pc,
                                    pname=pname, plan=plan, cap=cap, exe=exe, exe0=exe0,
                                    inc_t=exe - exe0, conv_d=c_dyn, conv_b=c_bas, inc_c=inc_c,
                                    inc_u=round(u_dyn - u_bas, 2), inc_cost=round(cost_dyn - cost_bas, 2)))
    seg['inc_coupon'] = seg['inc_conv'] * COUPON_USE * COUPON_FACE
    seg['inc_net'] = seg['inc_gmv'] - seg['inc_touch_cost'] - seg['inc_coupon']
    seg_summary[code] = seg

GT = dict(
    inc_conv=sum(s['inc_conv'] for s in seg_summary.values()),
    inc_gmv=round(sum(s['inc_gmv'] for s in seg_summary.values()), 0),
    inc_touch_cost=round(sum(s['inc_touch_cost'] for s in seg_summary.values()), 2),
    inc_coupon=round(sum(s['inc_coupon'] for s in seg_summary.values()), 2),
    inc_unsub=round(sum(s['inc_unsub'] for s in seg_summary.values()), 1),
    inc_touches=sum(s['inc_touches'] for s in seg_summary.values()),
    suppressed=sum(s['suppressed'] for s in seg_summary.values()),
    exec_dyn=sum(s['exec_dyn'] for s in seg_summary.values()),
    exec_base=sum(s['exec_base'] for s in seg_summary.values()),
    conv_dyn=sum(s['conv_dyn'] for s in seg_summary.values()),
    conv_base=sum(s['conv_base'] for s in seg_summary.values()),
    wl_total=sum(s['wl_n'] for s in seg_summary.values()),
)
GT['inc_net'] = round(GT['inc_gmv'] - GT['inc_touch_cost'] - GT['inc_coupon'], 2)
GT['roi'] = round(GT['inc_gmv'] / (GT['inc_touch_cost'] + GT['inc_coupon']), 1)
GT['s6_suppress_pct'] = round((seg_summary['S6']['exec_base'] - seg_summary['S6']['exec_dyn'])
                              / seg_summary['S6']['exec_base'] * 100, 1)

print(json.dumps(GT, ensure_ascii=False, indent=1))
for c, s in seg_summary.items():
    print(f"{c:4s} FS={s['fat']['fs']:5.1f}({s['fat']['tier']}) reach={s['reach']:5d} WL={s['wl_n']:5d} "
          f"nw_cap={s['nw_caps']} wl_cap={s['wl_caps']} trig={[t[0] for t in s['triggers']]} "
          f"exec={s['exec_dyn']} vs {s['exec_base']} inc_conv={s['inc_conv']:4d} inc_gmv=${s['inc_gmv']:>9,.0f} "
          f"inc_unsub={s['inc_unsub']:6.1f} inc_net=${s['inc_net']:>9,.0f}")

# ============ xlsx ============
def save_sheet(wb, ws, title, headers, rows, widths, notes=None):
    write_title(ws, title, len(headers))
    if notes:
        for n in notes:
            ws.append([n])
        ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for r in rows:
        ws.append(r)
    autowidth(ws, widths)
    wrap_all(ws, ws.max_row - len(rows) + 1)

# ---------- 附件01 客户分群与白名单口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分群与白名单'
hdr = ['分群代码', '分群', '定义', '人数(人)', '占比%', '可触达率%', '可触达人数', '客单价(USD)',
       '阶段基准转化率%', '白名单占比', '白名单人数', '白名单判定依据']
data = []
for code, name, define, num, tr, aov, base, wl_ratio, wl_note in SEGS:
    s = seg_summary[code]
    data.append([code, name, define, num, round(num / TOTAL * 100, 1), tr, s['reach'], aov,
                 base, f'{wl_ratio*100:.0f}%', s['wl_n'], wl_note])
data.append(['合计', '会员池', '7个互斥分群穷尽', TOTAL, 100.0, '—', GT['wl_total'] + sum(s['nw_n'] for s in seg_summary.values()), '—', '—', '—', GT['wl_total'], '—'])
save_sheet(wb, ws, '棉朵BloomBaby · 附件01 客户分群与白名单口径（基准2025-11-15）', hdr, data,
           [9, 15, 26, 10, 8, 9, 11, 11, 14, 10, 11, 26],
           notes=['口径：①7分群互斥穷尽会员池48,000人（独立站+TikTok Shop+邮件订阅去重，Amazon买家不可触达不在池内）；'
                  '②可触达人数=人数×可触达率（至少一个可触达渠道有效）；③阶段基准转化率=该分群在4次核心触达/阶段下的历史转化基准；'
                  '④白名单占比=分群中满足FR-05（LTV≥$300或忠诚分群或近90天≥3单）的可触达客户占比；⑤白名单人数=可触达×占比四舍五入取整。'])
wb.save(os.path.join(ATT, '附件01_客户分群与白名单口径.xlsx'))

# ---------- 附件02 渠道与触达参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道参数'
hdr = ['渠道', '单触成本(USD)', '单次触达退订率%', '计划渠道组合占比', '说明']
ch = [['邮件', 0.002, 0.30, '45%', '序列主力渠道'],
      ['Push', 0.004, 0.00, '30%', 'App/小程序推送'],
      ['企微', 0.006, 0.40, '15%', '企业微信社群/1v1'],
      ['SMS', 0.025, 0.80, '10%', '仅高优先级节点'],
      ['混合口径', BLEND_COST, 0.275, '100%', '按组合占比加权：0.45×0.002+0.30×0.004+0.15×0.006+0.10×0.025=$0.0055；退订加权0.275%仅参考，核心触达退订按FR-08口径0.08%']]
save_sheet(wb, ws, '棉朵BloomBaby · 附件02 渠道与触达参数', hdr, ch, [10, 13, 15, 14, 70],
           notes=['混合单触成本用于全部增量成本测算；退订率列用于核心触达/边际触达退订估算（FR-08）。'])
ws2 = wb.create_sheet('边际参数')
hdr2 = ['参数项', '数值', '口径说明']
mp = [['阶段基准转化率', '分群值见附件01', '4次核心触达/阶段下的阶段转化基准'],
      ['核心触达(1-4次)折算', 'executed/4线性折算', '实际触达≤4时阶段转化=基准×executed/4（计划未足额按比例损失）'],
      ['边际转化系数(第5次)', '+20%', '第5次触达在基准之上的边际转化=基准×20%'],
      ['边际转化系数(第6次)', '+10%', '第6次边际转化=基准×10%'],
      ['边际转化系数(第7次)', '+5%', '第7次边际转化=基准×5%'],
      ['核心触达单次退订率', '0.08%', '触达序号1-4每次的综合退订率（已购opt-in池）'],
      ['边际退订率(第5/6/7次)', '0.20%/0.35%/0.55%', '超出4次后每次触达的边际退订率'],
      ['混合单触成本', '$0.0055', '按渠道组合占比加权'],
      ['增量券成本', '增量转化×50%×$8', '大促券面额$8，增量转化中券使用率50%']]
save_sheet(wb, ws2, '棉朵BloomBaby · 附件02 边际转化/退订/成本参数（FR-08测算唯一依据）', hdr2, mp, [24, 18, 70])
ws3 = wb.create_sheet('分群转化基准')
hdr3 = ['分群', '阶段基准转化率%', '客单价(USD)', '说明']
base_rows = [[s['code'], s['base'], s['aov'], '4次核心触达/阶段历史基准'] for s in seg_summary.values()]
save_sheet(wb, ws3, '棉朵BloomBaby · 分群阶段基准转化率', hdr3, base_rows, [10, 16, 12, 36])
wb.save(os.path.join(ATT, '附件02_渠道与触达参数.xlsx'))

# ---------- 附件03 大促期频控调节规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '调节规则FR-01~08'
hdr = ['规则编号', '规则名称', '规则内容', '参数/判定']
rules = [
 ('FR-01', '常规频控基线', '任一7天滑动窗口内全渠道营销触达合计≤4次；事务性触达（订单/物流/售后通知）不计入', '基线=4次/7天'),
 ('FR-02', '大促期阶段频控矩阵', 'P1蓄水预热期(11-01~07)上限5次；P2双11爆发期(11-08~14)上限6次；P3返场回落期(11-15~21)不放宽=4次；P4黑五爆发期(11-25~12-01)上限6次；每阶段=1个7天频控窗口', '5/6/4/6'),
 ('FR-03', '疲劳度评分', 'FS=0.4×退订倾向分+0.3×打开衰减分+0.3×投诉倾向分；退订倾向分=近30天退订率%×80封顶100；打开衰减分=打开率环比降幅pp×2封顶100；投诉倾向分=近30天投诉率%×400封顶100', 'FS保留1位小数'),
 ('FR-04', '疲劳分层与频控定档', 'FS<40低疲劳→按FR-02阶段上限执行；40≤FS<70中疲劳→放宽阶段上限−1、非放宽阶段维持4次；FS≥70高疲劳→全阶段抑制至3次（低于基线）', '低/中/高三档'),
 ('FR-05', '高价值客户白名单', '白名单=LTV≥$300或忠诚分群(S5)或近90天≥3单；白名单客户频控上限=阶段上限+1且封顶7次；中疲劳−1对白名单豁免；高疲劳抑制不豁免；触发回退时白名单按基线+1=5次执行', '上限+1，硬顶7'),
 ('FR-06', '回退触发口径', '已执行阶段监测：阶段退订率>0.5%或阶段投诉率>0.1%或FS均值环比>+10pp→触发回退；触发分群在后续全部阶段回退至常规基线4次（白名单5次）；已处抑制下限3次仍触发的分群转「全停观察」评审名单（维持3次，营销全停需运营委员会审批）', '三阈值任一触发'),
 ('FR-07', '触达执行口径', '每阶段实际触达=min(营销计划触达次数, 生效频控上限)；被抑制触达=计划−实际；计划未达上限不补齐', 'executed=min(plan,cap)'),
 ('FR-08', '增量测算口径', '增量=动态方案−常规基线(各阶段4次)同口径测算；实际≤4次部分阶段转化=基准×executed/4线性折算；>4次部分按边际系数(+20%/+10%/+5%)加成；退订=核心0.08%/次+边际0.20%/0.35%/0.55%；成本=触达次数×混合单触$0.0055；增量券成本=增量转化×50%×$8；增量GMV=增量转化×分群客单价（转化人数逐阶段取整后求和）', '见附件02边际参数'),
]
save_sheet(wb, ws, '棉朵BloomBaby · 附件03 大促期触达频次动态调节规则（FR-01~08，唯一判定依据）',
           hdr, rules, [9, 18, 92, 18])
ws2 = wb.create_sheet('阶段频控矩阵')
hdr2 = ['阶段', '阶段名', '窗口', '阶段上限', '中疲劳调整', '高疲劳', '白名单', '状态']
ph_rows = [[pc, pn, w, cap,
            '上限−1' if cap > BASE_CAP else '维持4（不放宽阶段不调整）',
            '抑制至3', '上限+1(≤7)', st] for pc, pn, w, cap, st in PHASES]
save_sheet(wb, ws2, '棉朵BloomBaby · 阶段频控矩阵（FR-02/04/05）', hdr2, ph_rows, [7, 12, 18, 9, 26, 9, 12, 30])
wb.save(os.path.join(ATT, '附件03_大促期频控调节规则.xlsx'))

# ---------- 附件04 触达计划与疲劳监测输入 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分群触达计划'
hdr = ['分群', 'P1计划(11-01~07)', 'P2计划(11-08~14)', 'P3计划(11-15~21)', 'P4计划(11-25~12-01)', '计划合计', '说明']
plan_rows = []
plan_note = {'S1': '新客首单转化导向', 'S2': '弃购召回导向', 'S3': '二单引导+大促转化',
             'S4': '复购激活', 'S4B': '高频复购+优先购', 'S5': 'VIP权益+早鸟', 'S6': '流失挽回'}
for s in seg_summary.values():
    p = PLANS[s['code']]
    plan_rows.append([s['code'], p[0], p[1], p[2], p[3], sum(p), plan_note[s['code']]])
save_sheet(wb, ws, '棉朵BloomBaby · 附件04 大促期分群触达计划（营销排期申请，未经频控裁定）',
           hdr, plan_rows, [8, 15, 15, 15, 16, 9, 22],
           notes=['计划触达次数为运营排期申请的每阶段每人触达次数；实际执行须按FR-07=min(计划,生效上限)裁定。'])
ws2 = wb.create_sheet('疲劳度监测输入')
hdr2 = ['分群', '近30天退订率%', '打开率环比降幅(pp)', '近30天投诉率%', '数据窗口', '采集说明']
fat_rows = []
for s in seg_summary.values():
    f = FATIGUE[s['code']]
    fat_rows.append([s['code'], f[0], f[1], f[2], '2025-10-16~11-14', 'CRM触达日志+客服工单归集'])
save_sheet(wb, ws2, '棉朵BloomBaby · 疲劳度评分原始输入（评分基准日2025-11-15）', hdr2, fat_rows,
           [8, 14, 16, 14, 20, 30],
           notes=['三项输入按FR-03公式折算为子分并合成FS；评分在每阶段生效前刷新，本题以11-15快照为准。'])
wb.save(os.path.join(ATT, '附件04_触达计划与疲劳监测输入.xlsx'))

# ---------- 附件05 阶段执行监测与KPI口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '阶段执行监测'
hdr = ['分群', '阶段', '阶段退订率%', '阶段投诉率%', 'FS均值环比(pp)', '是否触发回退(FR-06)', '触发原因/说明']
obs_rows = []
for s in seg_summary.values():
    for ph in ('P1', 'P2'):
        u, c, f = OBS[s['code']][ph]
        hit = []
        if u > TH_UNSUB: hit.append(f'退订率{u}%>{TH_UNSUB}%')
        if c > TH_COMPLAINT: hit.append(f'投诉率{c}%>{TH_COMPLAINT}%')
        if f > TH_FS: hit.append(f'FS环比+{f}pp>+10pp')
        note = '、'.join(hit) if hit else '未触发'
        if s['code'] == 'S6' and hit:
            note += '；已处抑制下限3次，转全停观察评审名单'
        if s['code'] in ('S4', 'S5') and not hit:
            note = f'未触发（逼近阈值：退订率{u}%/FS环比+{f}pp，列入观察）' if (u > 0.4 or f > 8) else '未触发'
        obs_rows.append([s['code'], ph, u, c, f, '是' if hit else '否', note])
save_sheet(wb, ws, '棉朵BloomBaby · 附件05 大促期已执行阶段监测数据（P1/P2，2025-11-15复核）',
           hdr, obs_rows, [8, 7, 12, 12, 14, 16, 56],
           notes=['回退触发判定按FR-06三阈值；触发生效范围=后续全部阶段（P3/P4）；P3/P4无监测数据，按本方案生效上限执行并持续监测。'])
ws2 = wb.create_sheet('KPI口径')
hdr2 = ['指标', '目标值', '口径说明', '考核窗口']
kpi = [
 ('会员池/可触达规模', '48,000人 / 32,279人', '附件01口径', '2025-11-15基线'),
 ('增量触达次数', '记录值，不设目标', '动态方案较常规基线的触达次数差（可为负=S6抑制）', 'P1~P4全期'),
 ('增量转化人数', '≥150人', 'Σ分群增量转化（FR-08）', 'P1~P4全期'),
 ('增量GMV', '≥$12,000', '增量转化×分群客单价', 'P1~P4全期'),
 ('增量ROI', '≥2.0', '增量GMV÷(增量触达成本+增量券成本)', 'P1~P4全期'),
 ('增量退订人数', '≤400人', 'Σ分群增量退订（含S6抑制负值抵扣）', 'P1~P4全期'),
 ('高疲劳分群抑制率', '≥20%', '(基线执行触达−动态执行触达)÷基线执行触达，S6口径', 'P1~P4全期'),
 ('回退机制运转', '触发分群=P3/P4回退至基线', 'FR-06：S2/S4B回退；S6已下限转观察名单', 'P3/P4生效'),
]
save_sheet(wb, ws2, '棉朵BloomBaby · KPI目标与验收口径', hdr2, kpi, [20, 24, 52, 18])
wb.save(os.path.join(ATT, '附件05_阶段执行监测与KPI口径.xlsx'))

# ---------- 交付物 大促期触达频次动态调节方案 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '频控调节矩阵'
hdr = ['分群', '疲劳档', '子群', '人数', 'P1上限', 'P2上限', 'P3上限', 'P4上限', 'P3/P4依据', '回退标记']
mat = []
for s in seg_summary.values():
    rolled = bool(s['triggers']) and s['fat']['tier'] != '高'
    basis = '回退至基线' if rolled else ('FR-04疲劳定档' if s['fat']['tier'] != '低' else 'FR-02阶段上限')
    mark = '回退生效(' + '+'.join(t[0] for t in s['triggers']) + '触发)' if rolled else ('已下限,转观察名单' if s['code'] == 'S6' else '—')
    mat.append([s['code'], s['fat']['tier'], '非白名单', s['nw_n'], *s['nw_caps'], basis, mark])
    if s['wl_n'] > 0:
        mat.append([s['code'], s['fat']['tier'], '白名单', s['wl_n'], *s['wl_caps'],
                    'FR-05白名单+1(≤7)' + ('；回退阶段按基线+1=5' if rolled else ''), mark])
save_sheet(wb, ws, '棉朵BloomBaby · 大促期触达频次动态调节方案 · Sheet1 频控调节矩阵（生效上限）',
           hdr, mat, [7, 7, 9, 9, 8, 8, 8, 8, 34, 26],
           notes=['口径：非白名单按FR-02/04定档，白名单按FR-05+1封顶7；触发回退分群P3/P4=4(非白名单)/5(白名单)；S6高疲劳全档3次。'])

ws2 = wb.create_sheet('疲劳度评分与分层')
hdr2 = ['分群', '近30天退订率%', '打开率环比降幅pp', '近30天投诉率%', '退订倾向分', '打开衰减分', '投诉倾向分', 'FS综合分', '疲劳档', '频控定档结果']
fat_out = []
tier_doc = {'低': '按FR-02阶段上限5/6/4/6', '中': '放宽阶段−1，非放宽维持4', '高': '全阶段抑制至3'}
for s in seg_summary.values():
    f = s['fat']
    fat_out.append([s['code'], f['unsub'], f['open_drop'], f['complaint'], f['a'], f['b'], f['c'],
                    f['fs'], f['tier'], tier_doc[f['tier']]])
save_sheet(wb, ws2, 'Sheet2 疲劳度评分与分层（FR-03/04）', hdr2, fat_out,
           [7, 13, 15, 13, 10, 10, 10, 9, 7, 32],
           notes=['FS=0.4×退订倾向+0.3×打开衰减+0.3×投诉倾向；低档<40/中档40~<70/高档≥70。'])

ws3 = wb.create_sheet('触达执行与增量明细')
hdr3 = ['分群', '子群', '可触达人数', '阶段', '计划', '生效上限', '实际执行', '基线执行(4次档)', '增量触达/人', '动态转化', '基线转化', '增量转化', '增量退订(人)', '增量成本(USD)']
det = []
for r in rows_detail:
    det.append([r['seg'], r['sub'], r['reach'], r['phase'], r['plan'], r['cap'], r['exe'], r['exe0'],
                r['inc_t'], r['conv_d'], r['conv_b'], r['inc_c'], r['inc_u'], r['inc_cost']])
save_sheet(wb, ws3, 'Sheet3 触达执行与增量明细（分群×子群×阶段，FR-07/08）', hdr3, det,
           [7, 9, 11, 7, 7, 9, 9, 14, 11, 9, 9, 9, 12, 13],
           notes=['实际执行=min(计划,上限)；增量=动态−基线（各阶段4次）同口径；转化逐阶段取整后参与合计。'])

ws4 = wb.create_sheet('分群增量效果汇总')
hdr4 = ['分群', '可触达', '白名单', '动态执行触达', '基线执行触达', '增量触达', '被抑制触达', '增量转化(人)', '增量GMV(USD)', '增量触达成本(USD)', '增量券成本(USD)', '增量退订(人)', '增量净贡献(USD)']
sumrows = []
for s in seg_summary.values():
    sumrows.append([s['code'], s['reach'], s['wl_n'], s['exec_dyn'], s['exec_base'],
                    s['inc_touches'], s['suppressed'], s['inc_conv'], round(s['inc_gmv'], 0),
                    round(s['inc_touch_cost'], 2), round(s['inc_coupon'], 2),
                    round(s['inc_unsub'], 1), round(s['inc_net'], 2)])
sumrows.append(['合计', sum(s['reach'] for s in seg_summary.values()), GT['wl_total'],
                GT['exec_dyn'], GT['exec_base'], GT['inc_touches'], GT['suppressed'],
                GT['inc_conv'], GT['inc_gmv'], GT['inc_touch_cost'], GT['inc_coupon'],
                GT['inc_unsub'], GT['inc_net']])
save_sheet(wb, ws4, 'Sheet4 分群增量效果汇总（动态方案 vs 常规基线）', hdr4, sumrows,
           [7, 9, 9, 13, 13, 10, 12, 12, 14, 16, 14, 12, 15],
           notes=['增量触达/退订含S6抑制负值；增量券成本=增量转化×50%×$8；净贡献=增量GMV−触达成本−券成本。'])

ws5 = wb.create_sheet('回退触发与KPI核对')
hdr5 = ['分群', '触发阶段', '触发指标', '回退动作', '生效阶段', '备注']
rb = []
for s in seg_summary.values():
    if s['code'] == 'S6':
        rb.append(['S6', 'P1+P2', '退订0.88%/0.95%、投诉0.15%/0.18%、FS+9.0/+12.0pp均超阈',
                   '已处抑制下限3次→转「全停观察」评审名单，维持3次', 'P3/P4', '营销全停须运营委员会审批，本题不批'])
        continue
    for ph, reason in s['triggers']:
        rb.append([s['code'], ph, reason, '后续阶段回退至基线4次(白名单5次)', 'P3/P4', 'P1/P2已按放宽上限执行完毕'])
save_sheet(wb, ws5, 'Sheet5-1 回退触发与处置（FR-06）', hdr5, rb, [7, 10, 44, 38, 9, 36])
ws5.append([])
hdr5b = ['KPI', '目标', '测算值', '判定']
ws5.append(hdr5b); style_header(ws5, ws5.max_row, 4)
kpi_check = [
 ('增量转化人数', '≥150人', GT['inc_conv'], '达标' if GT['inc_conv'] >= 150 else '未达标'),
 ('增量GMV', '≥$12,000', f"${GT['inc_gmv']:,.0f}", '达标' if GT['inc_gmv'] >= 12000 else '未达标'),
 ('增量ROI', '≥2.0', GT['roi'], '达标' if GT['roi'] >= 2 else '未达标'),
 ('增量退订人数', '≤400人', GT['inc_unsub'], '达标' if GT['inc_unsub'] <= 400 else '未达标'),
 ('S6抑制率', '≥20%', f"{GT['s6_suppress_pct']}%", '达标' if GT['s6_suppress_pct'] >= 20 else '未达标'),
 ('回退机制', 'S2/S4B回退生效、S6转观察名单', 'S2 P3/P4→4/5；S4B P3/P4→4/5；S6维持3', '达标'),
]
for r in kpi_check:
    ws5.append(list(r))
autowidth(ws5, [22, 34, 44, 9])

ws6 = wb.create_sheet('口径说明')
ws6.append(['说明项', '内容']); style_header(ws6, 1, 2)
for a, b in [
 ('基准日', '2025-11-15：P1/P2已执行并复核，P3/P4按本方案生效上限执行'),
 ('频控窗口', '任一7天滑动窗口；四大促阶段各=1个窗口，阶段间不累计'),
 ('白名单口径', '可触达人数×白名单占比取整；白名单上限=阶段上限+1封顶7，高疲劳不豁免'),
 ('回退口径', 'FR-06三阈值任一触发→后续阶段回退基线4(白名单5)；下限3仍触发→全停观察名单'),
 ('增量口径', '动态方案−常规基线(各阶段4次)；转化逐阶段取整；边际系数+20%/+10%/+5%'),
 ('数据来源', '附件01分群、附件02边际参数、附件03规则FR-01~08、附件04计划+疲劳输入、附件05监测+KPI'),
]:
    ws6.append([a, b])
autowidth(ws6, [14, 110]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, '大促期触达频次动态调节方案.xlsx'))
print('deliverable done')

# ============ stats.json ============
stats = dict(
    total=TOTAL, reach_total=sum(s['reach'] for s in seg_summary.values()),
    wl_total=GT['wl_total'],
    fatigue={c: dict(unsub=FATIGUE[c][0], open_drop=FATIGUE[c][1], complaint=FATIGUE[c][2],
                     a=s['fat']['a'], b=s['fat']['b'], c=s['fat']['c'],
                     fs=s['fat']['fs'], tier=s['fat']['tier']) for c, s in seg_summary.items()},
    caps={c: dict(nw=s['nw_caps'], wl=s['wl_caps'], wl_n=s['wl_n'], nw_n=s['nw_n'])
          for c, s in seg_summary.items()},
    triggers={c: s['triggers'] for c, s in seg_summary.items() if s['triggers']},
    exec_dyn=GT['exec_dyn'], exec_base=GT['exec_base'],
    inc_touches=GT['inc_touches'], suppressed=GT['suppressed'],
    conv_dyn=GT['conv_dyn'], conv_base=GT['conv_base'],
    inc_conv=GT['inc_conv'], inc_gmv=GT['inc_gmv'],
    inc_touch_cost=GT['inc_touch_cost'], inc_coupon=GT['inc_coupon'],
    inc_unsub=GT['inc_unsub'], inc_net=GT['inc_net'], roi=GT['roi'],
    s6_suppress_pct=GT['s6_suppress_pct'],
    per_seg={c: dict(exec_dyn=s['exec_dyn'], exec_base=s['exec_base'], inc_t=s['inc_touches'],
                     supp=s['suppressed'], inc_conv=s['inc_conv'], inc_gmv=round(s['inc_gmv'], 0),
                     inc_cost=round(s['inc_touch_cost'], 2), inc_coupon=round(s['inc_coupon'], 2),
                     inc_unsub=round(s['inc_unsub'], 1), inc_net=round(s['inc_net'], 2))
             for c, s in seg_summary.items()},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
