#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056475899006730 · 订单履约监控工作流/更新履约异常状态
场景：棉朵BloomBaby 全渠道订单履约异常台账，评估时点2025-11-01 18:00，
     按FU-01~08状态机规则对72条异常重估目标状态并输出更新台账。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
状态机逻辑与规则附件完全一致，golden 数字由本脚本实际计算。
"""
import json, math, os, sys, random, datetime
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsxutil import style_sheet
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)
rng = random.Random(20251101)

T = datetime.datetime(2025,11,1,18,0)   # 评估时点
AUTO_CLOSE_H = 24
SLA = {'P0':(2,24),'P1':(4,72),'P2':(8,120)}   # (响应时限h, 处理时限h)
ACK_A={'受理'}; PROC_A={'方案确认','执行中'}; VER_A={'处理完成','客户通知完成'}
PASS_A={'验证通过'}; COMP_A={'客户投诉','复发确认'}; ESC_A={'升级申请'}
STATES=['NEW','ACK','PROC','VERIFY','CLOSED','ESC']
CN_STATE={'NEW':'新建','ACK':'已响应','PROC':'处理中','VERIFY':'待验证','CLOSED':'已关闭','ESC':'已升级'}
LIFE_ORDER={'NEW':0,'ACK':1,'PROC':2,'VERIFY':3,'CLOSED':4,'ESC':5}

CHANNELS=['Amazon US','Amazon EU','Shopify独立站','TikTok Shop US','Mercado Libre MX']
ETYPES=['拣货延迟','缺货待补','破损复检','地址异常','承运商丢件','清关延误','超区配送失败','签收争议','库存调拨延误']
OWNERS=['履约运营-张敏','履约运营-李伟','客服组-王芳','仓储组-陈静','国际物流-刘洋','履约主管-赵磊']
SKUS=['NB-DB01','NB-DB02','FW-80','BF-150','SC-250','MP-60','BS-300','TK-100','CM-50','SW-60']

def fmt(d): return d.strftime('%Y-%m-%d %H:%M')

# ============ 1. 状态机目标状态计算（与附件03 FU-01~08一致） ============
def compute_target(rec):
    t0=rec['discover']; lvl=rec['level']; sla_r,sla_p=SLA[lvl]
    resp_dl=t0+datetime.timedelta(hours=sla_r)
    proc_dl=t0+datetime.timedelta(hours=sla_p)
    acts=sorted([a for a in rec['actions'] if a[0]<=T], key=lambda x:x[0])
    def first(types,after=None):
        for t,ty in acts:
            if ty in types and (after is None or t>after): return t
        return None
    t_ack=first(ACK_A)
    compls=[t for t,ty in acts if ty in COMP_A]
    t_compl=compls[-1] if compls else None
    t_esc=first(ESC_A)
    # 复发：投诉/复发晚于最近解决里程碑（处理完成或验证通过）
    resolve_marks=[x for x in [first(VER_A),first(PASS_A)] if x]
    last_resolve=max(resolve_marks) if resolve_marks else None
    reopen = t_compl is not None and (last_resolve is None or t_compl>last_resolve)
    proc_dl_eff=(t_compl+datetime.timedelta(hours=sla_p)) if reopen else proc_dl
    # 各里程碑（复发后仅统计投诉之后的）
    v_time=first(VER_A,after=t_compl) if reopen else first(VER_A)
    p_time=first(PASS_A,after=t_compl) if reopen else first(PASS_A)
    proc_time=first(PROC_A,after=t_compl) if reopen else first(PROC_A)
    # 基础阶段
    if p_time is not None:
        base='CLOSED'
    elif reopen:
        if v_time is not None:
            base='VERIFY' if T<=v_time+datetime.timedelta(hours=AUTO_CLOSE_H) else 'CLOSED'
        else:
            base='PROC'
    elif v_time is not None:
        base='VERIFY' if T<=v_time+datetime.timedelta(hours=AUTO_CLOSE_H) else 'CLOSED'
    elif proc_time is not None or (not reopen and first(PROC_A) is not None):
        base='PROC'
    elif t_ack is not None:
        base='ACK'
    else:
        base='NEW'
    # SLA 违约：受理存在但超时，或评估时点已过响应时限仍无受理
    resp_late=(t_ack is not None and t_ack>resp_dl) or (t_ack is None and T>resp_dl)
    verify_reached=v_time is not None
    proc_late=(not verify_reached and T>proc_dl_eff) or (verify_reached and v_time>proc_dl_eff)
    reason=[]
    # ESC 判定
    if base=='CLOSED':
        target='CLOSED'
        if resp_late: reason.append('响应超时(已迟到解决)')
        if proc_late: reason.append('处理超时(已迟到解决)')
    elif base=='VERIFY':
        if proc_late: target='ESC'; reason.append('处理超时(迟到达VERIFY)')
        else: target='VERIFY'
    else:
        if reopen:
            target='ESC' if T>proc_dl_eff else 'PROC'
            if T>proc_dl_eff: reason.append('处理超时(复发后)')
            else: reason.append('复发处理中')
        elif resp_late:
            target='ESC'; reason.append('响应超时' if t_ack is None else '响应超时(受理迟)')
        elif proc_late:
            target='ESC'; reason.append('处理超时')
        else:
            target=base
    # 手动升级申请（CLOSED除外）
    if t_esc is not None and target!='CLOSED':
        target='ESC'; reason.append('人工升级申请')
    # ESC不回退：当前ESC且目标非CLOSED/VERIFY→保持ESC
    if rec['current']=='ESC' and target not in ('CLOSED','VERIFY') and target!='ESC':
        target='ESC'; reason.append('维持已升级')
    # 状态纠错：目标阶段低于当前阶段且无复发依据（ESC为侧状态不参与回退比较）
    if (not reopen and rec['current'] in ('NEW','ACK','PROC','VERIFY','CLOSED')
            and target in ('NEW','ACK','PROC','VERIFY','CLOSED')
            and LIFE_ORDER[target] < LIFE_ORDER[rec['current']]
            and '状态纠错' not in reason):
        reason.append('状态纠错(原状态无流水支持)')
    overdue = target=='ESC' or resp_late or proc_late
    return target, reopen, '；'.join(reason) if reason else '—', bool(overdue)

# ============ 2. 生成72条异常台账 ============
records=[]; rid=0
def mk_rec(level,etype,channel,discover,actions,current,note=''):
    global rid; rid+=1
    rec=dict(id=f'EX-{rid:04d}',level=level,etype=etype,channel=channel,
             discover=discover,actions=actions,current=current,
             order_no=f'PO-{90000+rid}',
             sku=rng.choice(SKUS),owner=rng.choice(OWNERS),note=note)
    records.append(rec); return rec

def disc_h(hours): return T-datetime.timedelta(hours=hours)
def disc_d(days,hours=0): return T-datetime.timedelta(days=days,hours=hours)
def acts(*pairs,base): return [(base+datetime.timedelta(hours=h),ty) for h,ty in pairs]

LEVELS=['P0','P1','P2']
def pick_lev(): return rng.choice(LEVELS)

# --- T1 CLOSED 正常闭环（14） ---
def t_closed():
    lvl=pick_lev(); base=disc_d(rng.uniform(2,4),rng.uniform(0,8))
    a=acts((1,'受理'),(3,'方案确认'),(5,'执行中'),(10,'处理完成'),(30,'验证通过'),base=base)
    cur=rng.choice(['CLOSED','CLOSED','VERIFY','PROC','CLOSED','CLOSED'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='常规闭环')
for _ in range(15): t_closed()

# --- T2 VERIFY 待验证（9）：处理完成在24h内、无验证通过 ---
def t_verify():
    lvl=pick_lev(); base=disc_h(rng.uniform(26,44))   # 处理完成+16h → 距今10~28h? 需T-v<24h
    # v=base+16h; T-v = (T-base)-16 = 26~44-16 = 10~28h；>24h的会自动CLOSED——收紧
    base=disc_h(rng.uniform(26,38))
    a=acts((1,'受理'),(4,'方案确认'),(8,'执行中'),(16,'处理完成'),base=base)
    cur=rng.choice(['VERIFY','VERIFY','PROC','PROC','CLOSED','ACK','NEW'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='待客户确认')
for _ in range(9): t_verify()

# --- T3 PROC 正常处理中（11）：按级别给发现时间 ---
def t_proc():
    lvl=pick_lev()
    if lvl=='P0': base=disc_h(rng.uniform(14,22))     # proc_dl=24h内
    elif lvl=='P1': base=disc_h(rng.uniform(20,60))
    else: base=disc_h(rng.uniform(30,110))
    a=acts((1,'受理'),(5,'方案确认'),(12,'执行中'),base=base)
    cur=rng.choice(['PROC','PROC','PROC','ACK','NEW','VERIFY','CLOSED'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='处理中')
for _ in range(10): t_proc()

# --- T4 PROC 复发（5）：闭环后投诉，投诉后新处理动作 ---
def t_reopen():
    lvl=rng.choice(['P1','P2'])
    if lvl=='P1': base=disc_d(rng.uniform(3,4.2),rng.uniform(0,8))  # proc_dl_eff=投诉+72h>T
    else: base=disc_d(rng.uniform(3,5),rng.uniform(0,8))
    a=acts((1,'受理'),(4,'方案确认'),(10,'处理完成'),(40,'客户投诉'),(50,'方案确认'),(60,'执行中'),base=base)
    cur=rng.choice(['PROC','VERIFY','CLOSED','PROC','PROC','ACK'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='客户投诉复发')
for _ in range(5): t_reopen()

# --- T5 ACK 已响应（5） ---
def t_ack():
    lvl=pick_lev()
    if lvl=='P0': base=disc_h(rng.uniform(14,22))
    elif lvl=='P1': base=disc_h(rng.uniform(20,60))
    else: base=disc_h(rng.uniform(30,110))
    a=acts((1,'受理'),base=base)
    cur=rng.choice(['ACK','ACK','NEW','PROC','VERIFY'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='已受理待方案')
for _ in range(5): t_ack()

# --- T6 NEW→ESC 响应超时（3）：无受理，超过响应时限 ---
def t_noresp():
    lvl=rng.choice(['P1','P2'])
    base=disc_h(rng.uniform(14,48))
    a=[]
    cur=rng.choice(['NEW','NEW','NEW','ACK','PROC','VERIFY'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='未响应')
for _ in range(3): t_noresp()

# --- T6b NEW 新建未超时（3）：无动作但仍在响应时限内 ---
def t_fresh():
    lvl=rng.choice(['P1','P2'])
    # 发现时间距今 < 响应时限(P1 4h / P2 8h)
    base=disc_h(rng.uniform(1,3) if lvl=='P1' else rng.uniform(2,6))
    a=[]
    cur=rng.choice(['NEW','NEW','NEW','ACK'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='新建待响应')
for _ in range(3): t_fresh()

# --- T6c 受理迟到→ESC（2）：有受理但超过响应时限 ---
def t_lateack():
    lvl=rng.choice(['P0','P1'])
    if lvl=='P0':
        base=disc_h(rng.uniform(16,22)); ack_h=3.0    # P0响应2h，受理于+3h迟到
        offs=[(3.0,'受理'),(6,'方案确认'),(15,'执行中')]
    else:
        base=disc_h(rng.uniform(50,65)); ack_h=5.0    # P1响应4h，受理于+5h迟到
        offs=[(5.0,'受理'),(10,'方案确认'),(25,'执行中')]
    a=acts(*offs,base=base)
    cur=rng.choice(['PROC','ACK','NEW','ESC'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='受理迟到')
for _ in range(2): t_lateack()

# --- T1b CLOSED但响应迟到（1）：闭环完成但受理超时，仅作超期标记 ---
def t_closed_late():
    lvl='P1'; base=disc_d(rng.uniform(2.5,3.5),rng.uniform(0,8))
    a=acts((5.0,'受理'),(8,'方案确认'),(12,'执行中'),(20,'处理完成'),(45,'验证通过'),base=base)  # P1响应4h，受理+5h迟到
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,'CLOSED',note='闭环但受理迟到')
t_closed_late()

# --- T7 PROC→ESC 处理超时（7）：有处理动作未达VERIFY且超处理时限 ---
def t_proc_late():
    lvl=rng.choice(['P0','P1'])
    if lvl=='P0': base=disc_h(rng.uniform(26,50)); offs=[(1,'受理'),(3,'方案确认'),(10,'执行中')]
    else: base=disc_h(rng.uniform(76,110)); offs=[(1,'受理'),(5,'方案确认'),(20,'执行中')]
    a=acts(*offs,base=base)
    cur=rng.choice(['PROC','PROC','ACK','NEW','VERIFY'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='处理超时')
for _ in range(7): t_proc_late()

# --- T8 VERIFY→CLOSED 自动关闭（5）：处理完成>24h前 ---
def t_autoclose():
    lvl=rng.choice(['P1','P2'])
    base=disc_d(rng.uniform(4,6),rng.uniform(0,8))
    a=acts((1,'受理'),(4,'方案确认'),(15,'处理完成'),base=base)
    cur=rng.choice(['VERIFY','VERIFY','CLOSED','PROC','ACK'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='待自动关闭')
for _ in range(5): t_autoclose()

# --- T9 ESC 已升级（7）：含升级申请或SLA已超时 ---
def t_esc():
    lvl=rng.choice(['P0','P1'])
    base=disc_h(rng.uniform(20,70))
    a=acts((1,'受理'),(5,'方案确认'),(15,'升级申请'),base=base)
    cur=rng.choice(['ESC','ESC','PROC','VERIFY','ESC','CLOSED'])
    mk_rec(lvl,rng.choice(ETYPES),rng.choice(CHANNELS),base,a,cur,note='已升级')
for _ in range(7): t_esc()

assert len(records)==72, len(records)

# ============ 3. 计算目标状态 ============
for rec in records:
    tgt,reopen,reason,overdue=compute_target(rec)
    rec['target']=tgt; rec['reopen']=reopen; rec['reason']=reason; rec['overdue']=overdue
    rec['need_update']=(tgt!=rec['current'])

from collections import Counter
cur_cnt=Counter(r['current'] for r in records)
tgt_cnt=Counter(r['target'] for r in records)
need_n=sum(1 for r in records if r['need_update'])
reopen_n=sum(1 for r in records if r['reopen'])
upd_pairs=Counter((r['current'],r['target']) for r in records if r['need_update'])
print('records',len(records))
print('current',dict(cur_cnt))
print('target',dict(tgt_cnt))
print('need_update',need_n,'reopen',reopen_n)
print('update pairs',dict(upd_pairs))
# 分布校验：按模板意图应大致符合
for r in records:
    if r['reopen'] or r['target']=='ESC' or r['need_update']:
        pass
# 打印全部记录的 current->target 一览（调试）
for r in records:
    print(r['id'],r['level'],r['current'],'->',r['target'],'|',r['reason'][:30],'|',fmt(r['discover']),'|',len(r['actions']),'acts')

json.dump(dict(records=[{**r,'discover':fmt(r['discover']),
             'actions':[(fmt(t),ty) for t,ty in r['actions']]} for r in records],
               summary=dict(total=len(records),need_update=need_n,
                            cur=dict(cur_cnt),tgt=dict(tgt_cnt),
                            pairs={f'{k[0]}->{k[1]}':v for k,v in upd_pairs.items()},
                            reopen=reopen_n,T=fmt(T))),
          open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)


# ============ 4. 生成附件 xlsx ============
OPS=['履约运营-张敏','履约运营-李伟','客服组-王芳','仓储组-陈静','国际物流-刘洋','履约主管-赵磊','系统自动','值班经理-孙强']
ACT_NOTE={'受理':'已受理，评估处理方案','方案确认':'处理方案已确认','执行中':'正在执行处理动作','处理完成':'处理动作完成，待客户确认','客户通知完成':'已通知客户结果','验证通过':'客户确认无误','客户投诉':'客户反馈问题仍存在','复发确认':'复检确认问题复发','升级申请':'申请升级处理'}
CN={'NEW':'新建','ACK':'已响应','PROC':'处理中','VERIFY':'待验证','CLOSED':'已关闭','ESC':'已升级'}

# ---------- 附件01 履约异常台账 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='异常台账'
hdr=['异常编号','订单号','SKU','渠道','异常类型','等级','发现时间','当前状态','责任人','备注']
data=[[r['id'],r['order_no'],r['sku'],r['channel'],r['etype'],r['level'],
       fmt(r['discover']),r['current'],r['owner'],r['note']] for r in records]
style_sheet(ws,hdr,data,[11,11,10,17,12,7,17,10,14,14],
 '棉朵BloomBaby · 附件01 全渠道订单履约异常台账（截至2025-11-01 18:00，%d条）'%len(records),
 notes=['口径说明：①当前状态=台账登记状态，可能滞后于实际处理进度，须按附件03 FU-01~08结合附件02流水重估；②发现时间=异常首次登记时间；③等级取值P0/P1/P2；④备注为登记时原始标注。'])
wb.save(os.path.join(ATT,'附件01_履约异常台账.xlsx'))

# ---------- 附件02 异常处理记录流水 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='处理记录流水'
hdr=['异常编号','动作时间','动作类型','操作人','备注']
data=[]; n_act=0
for r in records:
    for t,ty in sorted(r['actions']):
        n_act+=1
        data.append([r['id'],fmt(t),ty,rng.choice(OPS),ACT_NOTE.get(ty,'')])
style_sheet(ws,hdr,data,[11,17,14,16,34],
 '棉朵BloomBaby · 附件02 异常处理记录流水（%d条动作）'%n_act,
 notes=['口径说明：①动作类型取值：受理/方案确认/执行中/处理完成/客户通知完成/验证通过/客户投诉/复发确认/升级申请；②同一异常可有多条动作，按动作时间排序即为处理时间线；③无流水记录的异常表示自发现以来无任何处理动作。'])
wb.save(os.path.join(ATT,'附件02_异常处理记录流水.xlsx'))
print('action rows',n_act)

# ---------- 附件03 状态流转与SLA规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='状态流转规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['FU-01','状态定义','NEW=新建未受理；ACK=已响应未启动处理；PROC=处理中未完成；VERIFY=处理完成待客户确认/验证期；CLOSED=验证通过或验证期满自动关闭（终态）；ESC=已升级（SLA违约或人工升级，侧状态）'],
 ['FU-02','动作-阶段映射','受理→ACK里程碑；方案确认/执行中→PROC里程碑；处理完成/客户通知完成→VERIFY里程碑；验证通过→CLOSED里程碑；客户投诉/复发确认→复发触发；升级申请→ESC触发。判定仅统计评估时点2025-11-01 18:00之前的动作'],
 ['FU-03','SLA时限','自发现时间起算：P0响应2h/处理24h；P1响应4h/处理72h；P2响应8h/处理120h。处理时限=须达VERIFY状态的期限'],
 ['FU-04','复发规则','客户投诉/复发确认时间晚于最近解决里程碑（处理完成或验证通过）→回退PROC复发处理中，处理期限自投诉时间重起算（时限同FU-03）'],
 ['FU-05','状态约束','CLOSED为终态仅复发可回退PROC；当前ESC未达CLOSED/VERIFY前保持ESC不自动回退；目标阶段低于当前阶段且无复发依据→标记「状态纠错」仍以目标为准更新'],
 ['FU-06','超时判定','响应违约：受理不存在且评估时点>发现+响应时限，或受理时间>发现+响应时限。处理违约：未达VERIFY且评估时点>处理期限，或首次达VERIFY时间>处理期限。VERIFY→CLOSED：达VERIFY后24h无新投诉/复发自动关闭'],
 ['FU-07','目标状态判定','优先级从高到低：①存在验证通过（复发单取投诉之后）→CLOSED；②复发处理中：有新VERIFY→VERIFY（满24h→CLOSED），无→PROC（超处理期限→ESC）；③存在升级申请且非CLOSED→ESC；④按里程碑定基础阶段后叠加SLA：NEW/ACK/PROC阶段响应违约→ESC（响应超时，优先于处理违约）否则处理违约→ESC（处理超时）否则保持；VERIFY阶段处理违约（含迟到达VERIFY）→ESC（处理超时）否则VERIFY；CLOSED保持CLOSED违约仅作超期标记；⑤当前ESC且目标非CLOSED/VERIFY→保持ESC'],
 ['FU-08','输出要求','每条异常输出：现状态→目标状态、是否更新、复发标记、超期标记、判定依据（规则编号+关键时间戳）；汇总按目标状态分布、更新对照、复发清单、超期清单输出'],
]
style_sheet(ws,hdr,rules,[10,16,120],
 '棉朵BloomBaby · 附件03 异常状态流转与SLA规则（FU-01~08）',
 notes=['评估时点统一为2025-11-01 18:00；所有时间比较以附件02动作时间与附件01发现时间为准。'])
ws2=wb.create_sheet('SLA参数表')
hdr2=['等级','响应时限(h)','处理时限(h)','VERIFY自动关闭(h)']
data2=[[k,SLA[k][0],SLA[k][1],AUTO_CLOSE_H] for k in ['P0','P1','P2']]
data2+=[[],['动作类型','对应里程碑'],
       ['受理','ACK'],['方案确认/执行中','PROC'],['处理完成/客户通知完成','VERIFY'],
       ['验证通过','CLOSED'],['客户投诉/复发确认','复发触发'],['升级申请','ESC触发']]
style_sheet(ws2,hdr2,data2,[8,14,14,20],
 '棉朵BloomBaby · 附件03 SLA参数与动作映射',notes=None)
wb.save(os.path.join(ATT,'附件03_异常状态流转与SLA规则.xlsx'))

# ---------- 附件04 异常类型与等级标准 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='异常类型与等级'
hdr=['项目','说明']
data=[['异常类型',e] for e in ETYPES]
data+=[[],['等级','定义'],
       ['P0','重大：影响订单履约承诺或造成资损风险（如清关扣关超48h、批量错发）'],
       ['P1','严重：明显延误履约节点（如拣货延迟超24h、承运商丢件）'],
       ['P2','一般：局部异常可控（如地址信息待补、签收争议待核实）']]
style_sheet(ws,hdr,data,[16,90],
 '棉朵BloomBaby · 附件04 异常类型与等级标准',
 notes=['异常类型共9类，本台账实际出现类型以附件01为准；等级决定FU-03 SLA时限。'])
wb.save(os.path.join(ATT,'附件04_异常类型与等级标准.xlsx'))

# ---------- 附件05 渠道与责任域参数 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道与责任域'
hdr=['项目','取值','说明']
data=[]
ch_map={'Amazon US':'北美站','Amazon EU':'欧洲站','Shopify独立站':'独立站','TikTok Shop US':'TikTok美区','Mercado Libre MX':'拉美墨西哥'}
for c in CHANNELS: data.append(['渠道',c,ch_map[c]])
data.append([])
for o in OWNERS: data.append(['责任人',o,o.split('-')[0]+'组'])
style_sheet(ws,hdr,data,[10,18,20],
 '棉朵BloomBaby · 附件05 渠道与责任域参数',notes=None)
wb.save(os.path.join(ATT,'附件05_渠道与责任域参数.xlsx'))

# ============ 5. 生成交付物 ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='状态更新明细'
hdr=['异常编号','订单号','SKU','渠道','异常类型','等级','发现时间','当前状态','目标状态','是否更新','复发标记','超期标记','判定依据']
data=[[r['id'],r['order_no'],r['sku'],r['channel'],r['etype'],r['level'],
       fmt(r['discover']),CN[r['current']],CN[r['target']],
       '是' if r['need_update'] else '否','是' if r['reopen'] else '否','是' if r['overdue'] else '否',
       'FU-07；'+r['reason']] for r in records]
style_sheet(ws,hdr,data,[11,11,10,17,12,7,17,10,10,9,9,9,40],
 '棉朵BloomBaby · 履约异常状态更新明细（评估时点2025-11-01 18:00，%d条）'%len(records),
 notes=['判定依据列标注触发规则与原因；复发标记=投诉/复发晚于最近解决里程碑；超期标记=目标ESC或任一SLA违约。'])

ws2=wb.create_sheet('目标状态分布')
hdr2=['目标状态','条数','占比(分母=72条台账)']
data2=[[CN[s],tgt_cnt.get(s,0),f"{tgt_cnt.get(s,0)}/72={round(tgt_cnt.get(s,0)/72*100,1)}%"] for s in STATES]
style_sheet(ws2,hdr2,data2,[12,8,26],'棉朵BloomBaby · 目标状态分布',notes=None)

ws3=wb.create_sheet('更新对照')
hdr3=['现状态→目标状态','条数']
data3=[[f'{CN[a]}→{CN[b]}',c] for (a,b),c in sorted(upd_pairs.items(),key=lambda x:-x[1])]
data3.append(['无需更新合计',72-need_n])
style_sheet(ws3,hdr3,data3,[24,8],'棉朵BloomBaby · 状态更新对照（需更新%d条）'%need_n,notes=None)

ws4=wb.create_sheet('复发与超期清单')
hdr4=['异常编号','异常类型','复发标记','超期标记','判定依据']
data4=[[r['id'],r['etype'],'是' if r['reopen'] else '否','是' if r['overdue'] else '否',r['reason']]
      for r in records if r['reopen'] or r['overdue']]
style_sheet(ws4,hdr4,data4,[11,14,9,9,50],'棉朵BloomBaby · 复发与超期清单（%d条）'%len(data4),notes=None)

ws5=wb.create_sheet('汇总指标')
hdr5=['指标','数值','口径']
data5=[['台账总数',72,'附件01全部异常'],
       ['需更新状态',need_n,'目标状态≠当前状态'],
       ['复发处理中',reopen_n,'投诉/复发晚于最近解决里程碑'],
       ['超期记录',sum(1 for r in records if r['overdue']),'目标ESC或任一SLA违约'],
       ['评估时点',fmt(T),'FU-06统一基准']]
style_sheet(ws5,hdr5,data5,[16,12,44],'棉朵BloomBaby · 汇总指标',notes=None)
wb.save(os.path.join(DEL,'履约异常状态更新台账.xlsx'))
print('deliverable saved')
