#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056285294055218 · 商家清退工作流/生成商家清退方案
场景：朵芽母婴跨境平台 Dooya 风控与平台治理委员会，2025-11-01，
对28家在管商家池执行XT-01~08清退条件核查，生成《商家清退方案》。
商家池复用 tmp/merchant_pool.py 28家；经营/结算/保证金数据为本任务新增。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp'))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
from merchant_pool import MERCHANTS, M, VT_NAMES, hist_str
from wave33_common import style_sheet, save_wb
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PLATFORM = '朵芽母婴跨境平台 Dooya'
ASOF = '2025-11-01'
ASOF_D = datetime.date(2025, 11, 1)
CATS_EXIT = {'健康监测', '家居清洁'}          # Q4退出类目（附件04公告）
FEE_RATE, RESERVE_RATE = 0.015, 0.02          # 交易手续费1.5%+售后准备金2%
PENALTY_CAP_IMM, PENALTY_RATE_IMM = 3000, 0.30   # 立即清退违约金=余额×30%上限$3,000
PENALTY_CAP_LIM, PENALTY_RATE_LIM = 1000, 0.10   # 限期整改逾期清退违约金=余额×10%上限$1,000
GRACE_DAYS = 30                                # C5逾期阈值
C3_GMV_TH, C3_AGE_D = 30000, 90                 # C3：入驻≥90天且近90天GMV<$30,000
C1_PTS = 40                                     # C1：违规积分≥40或店铺冻结
OBS_PTS_LO, OBS_PTS_HI = 30, 40                 # 观察：积分[30,40)

# ============ 附件04 类目费率与保证金标准 ============
# 主营类目文本 -> (保证金下限USD, 佣金率)
CAT_FEE = {
 '纸尿裤/湿巾': (3000, 0.08), '奶粉/辅食': (4000, 0.10), '奶粉': (4000, 0.10), '孕产用品': (4000, 0.10),
 '喂养': (3000, 0.08), '家居': (5000, 0.10), '玩具': (3000, 0.10),
 '早教玩具': (3000, 0.10), '孕产/母婴': (4000, 0.10), '床品/睡袋': (5000, 0.10),
 '洗护': (3000, 0.12), '健康监测': (4000, 0.12), '服饰': (4000, 0.12),
 '服饰/寝具': (4000, 0.12), '洗护/护肤': (3000, 0.12), '日用品': (2000, 0.08),
 '综合母婴': (3000, 0.10), '辅食/喂养': (4000, 0.10), '孕产': (4000, 0.10),
 '综合': (3000, 0.10), '家居清洁': (2000, 0.10), '床品': (5000, 0.10),
}
def settle_coeff(cat):
    dep, comm = CAT_FEE[cat]
    return round(1 - comm - FEE_RATE - RESERVE_RATE, 4)

# ============ 附件02/03/04 补充数据 ============
# join 精确到日（沿用池中月份，按月中15日口径）
JOIN_DAY = {m[0]: m[4] + '-15' for m in MERCHANTS}
# 近90天GMV：Aug/Sep 月度（Oct=gmv30d），90天=08+09+10合计
AUG = {'M-1001':365000,'M-1002':498000,'M-1003':285000,'M-1004':92000,'M-1005':40000,
 'M-1006':84000,'M-1007':128000,'M-1008':17000,'M-1009':5800,'M-1010':64000,
 'M-1011':51000,'M-1012':8000,'M-1013':37000,'M-1014':21000,'M-1015':7800,
 'M-1016':430000,'M-1017':55000,'M-1018':29500,'M-1019':44000,'M-1020':25500,
 'M-1021':49000,'M-1022':69000,'M-1023':148000,'M-1024':18500,'M-1025':46000,
 'M-1026':22500,'M-1027':10500,'M-1028':61000}
SEP = {'M-1001':372000,'M-1002':505000,'M-1003':290000,'M-1004':94000,'M-1005':41000,
 'M-1006':86000,'M-1007':130000,'M-1008':17500,'M-1009':6000,'M-1010':65000,
 'M-1011':52000,'M-1012':8500,'M-1013':38000,'M-1014':21500,'M-1015':7500,
 'M-1016':438000,'M-1017':56000,'M-1018':30000,'M-1019':45000,'M-1020':26000,
 'M-1021':50000,'M-1022':70500,'M-1023':152000,'M-1024':19000,'M-1025':47000,
 'M-1026':23000,'M-1027':10800,'M-1028':62000}
# 财务主体状态（沿用商家风险治理任务口径值）
FIN = {
 'M-1001':(10422,'正常',0,80,'无','正常'),'M-1002':(19968,'正常',0,210,'无','正常'),
 'M-1003':(9834,'正常',0,150,'无','正常'),'M-1004':(2074,'正常',1,120,'无','正常'),
 'M-1005':(1449,'正常',0,95,'无','正常'),'M-1006':(2772,'正常',0,140,'无','正常'),
 'M-1007':(3819,'正常',0,110,'无','正常'),'M-1008':(472,'在途结算占比>30%',0,60,'无','限流'),
 'M-1009':(260,'正常',0,200,'无','正常'),'M-1010':(1045,'在途结算占比>30%',1,45,'无','限流'),
 'M-1011':(1102,'正常',0,100,'无','正常'),'M-1012':(422,'正常',0,220,'无','正常'),
 'M-1013':(1170,'正常',0,160,'无','正常'),'M-1014':(515,'正常',0,25,'无','清库'),
 'M-1015':(339,'正常',0,240,'无','正常'),'M-1016':(16020,'正常',0,180,'无','正常'),
 'M-1017':(957,'在途结算占比>30%',0,50,'无','正常'),'M-1018':(818,'正常',0,55,'无','正常'),
 'M-1019':(1518,'正常',0,130,'无','正常'),'M-1020':(535,'正常',1,35,'无','清库'),
 'M-1021':(1836,'正常',0,190,'无','正常'),'M-1022':(2160,'正常',0,105,'无','正常'),
 'M-1023':(1544,'提现冻结',3,-5,'本平台关联店铺处罚','冻结'),
 'M-1024':(421,'正常',0,40,'无','正常'),'M-1025':(1152,'正常',0,60,'无','限流'),
 'M-1026':(446,'在途结算占比>30%',0,45,'无','限流'),'M-1027':(403,'正常',0,230,'无','正常'),
 'M-1028':(2208,'正常',0,170,'无','正常')}
# 经营与结算数据：未完结结算GMV/未完结订单/未发货订单/罚款未扣/保证金缴纳截止日/在售SKU/平台仓库存
OPS = {
 'M-1001':(23160,47,6,0,'2025-12-31',62,380),'M-1002':(30720,61,8,0,'2025-12-31',85,520),
 'M-1003':(17880,36,5,0,'2025-12-31',55,290),'M-1004':(5760,12,2,350,'2025-10-15',28,140),
 'M-1005':(2520,6,1,0,'2025-10-22',15,60),'M-1006':(5280,11,2,0,'2025-09-27',22,110),
 'M-1007':(8040,17,3,120,'2025-12-31',35,180),'M-1008':(1110,3,1,0,'2025-10-20',9,25),
 'M-1009':(1500,4,1,0,'2025-09-22',5,9),'M-1010':(4020,9,2,200,'2025-10-08',24,95),
 'M-1011':(3240,7,1,0,'2025-10-12',18,75),'M-1012':(3600,9,2,150,'2025-10-04',8,18),
 'M-1013':(2340,5,1,0,'2025-10-18',16,70),'M-1014':(6800,15,3,300,'2025-11-05',22,45),
 'M-1015':(2400,6,1,0,'2025-10-10',11,26),'M-1016':(26700,53,7,0,'2025-12-31',78,460),
 'M-1017':(3480,8,2,0,'2025-10-09',19,88),'M-1018':(1860,4,1,0,'2025-10-25',13,42),
 'M-1019':(5200,11,2,200,'2025-07-25',14,33),'M-1020':(1620,4,1,0,'2025-10-11',10,30),
 'M-1021':(7800,17,3,250,'2025-06-20',19,41),'M-1022':(4320,9,2,0,'2025-12-31',30,150),
 'M-1023':(42000,86,12,800,'2025-12-31',45,320),'M-1024':(1170,3,1,0,'2025-10-05',8,20),
 'M-1025':(6100,13,2,180,'2025-06-25',16,28),'M-1026':(2900,7,1,100,'2025-09-26',12,21),
 'M-1027':(3100,8,2,120,'2025-09-24',9,15),'M-1028':(3840,8,2,0,'2025-10-14',26,120),
}
assert set(OPS) == set(M)

# ============ 工具函数 ============
def days_since(date_str):
    y, mo, dd = map(int, date_str.split('-'))
    return (ASOF_D - datetime.date(y, mo, dd)).days

def gmv90(mid): return AUG[mid] + SEP[mid] + M[mid][6]   # 08+09+10合计
def age_days(mid): return days_since(JOIN_DAY[mid])
def dep_required(mid):
    """应缴标准=类目保证金下限×(入驻满365天→100%,未满→50%)"""
    base = CAT_FEE[M[mid][2]][0]
    return base if age_days(mid) >= 365 else base / 2
def overdue_days(mid):
    """保证金逾期天数=max(基准日-缴纳截止日,0)；'—'/未来日→0"""
    dl = OPS[mid][4]
    if dl in ('—', ''): return 0
    d = days_since(dl)
    return max(d, 0)

def triggers(mid):
    """返回命中触发条件列表 [(code, detail)]"""
    m = M[mid]; pts = m[5]; cat = m[2]
    dep_bal = FIN[mid][0]; dep_req = dep_required(mid); od = overdue_days(mid)
    t = []
    if pts >= C1_PTS or FIN[mid][5] == '冻结':
        t.append(('C1', f"违规积分{pts}≥{C1_PTS}" + ('且店铺冻结' if FIN[mid][5]=='冻结' else '')))
    if FIN[mid][3] <= 0:
        t.append(('C2', f"核心资质剩余天数{FIN[mid][3]}≤0已过期"))
    if age_days(mid) >= C3_AGE_D and gmv90(mid) < C3_GMV_TH:
        t.append(('C3', f"入驻{age_days(mid)}天≥{C3_AGE_D}且近90天GMV${gmv90(mid):,}<{C3_GMV_TH:,}"))
    if cat in CATS_EXIT:
        t.append(('C4', f"主营类目'{cat}'在Q4退出类目清单"))
    if dep_bal < dep_req and od >= GRACE_DAYS:
        t.append(('C5', f"保证金余额${dep_bal:,}<应缴${dep_req:,.0f}且逾期{od}天≥{GRACE_DAYS}天"))
    return t

def level(mid):
    """清退级别：立即清退/限期整改清退/观察/留池"""
    t = triggers(mid); codes = {c for c, _ in t}
    if 'C1' in codes: return '立即清退', t
    if codes & {'C2','C3','C4','C5'}: return '限期整改清退', t
    if OBS_PTS_LO <= M[mid][5] < OBS_PTS_HI: return '观察', t
    return '留池', t

LEVELS = {m[0]: level(m[0]) for m in MERCHANTS}

# ============ 结算测算（仅清退候选） ============
def settle(mid, kind):
    """kind='立即清退'|'限期整改逾期清退'；返回应结货款/应扣/净待结/违约金/应退保证金/合计"""
    coeff = settle_coeff(M[mid][2])
    gmv_un = OPS[mid][0]; pen = OPS[mid][3]
    pay_gmv = round(gmv_un * coeff, 2)
    net = round(pay_gmv - pen, 2)
    bal = FIN[mid][0]
    has_v05 = any(v == 'V-05' for _, v, _ in M[mid][7])
    if has_v05:
        penalty, refund = bal, 0.0          # 全额没收
    elif kind == '立即清退':
        penalty = round(min(bal * PENALTY_RATE_IMM, PENALTY_CAP_IMM), 2)
        refund = round(bal - penalty, 2)
    else:
        penalty = round(min(bal * PENALTY_RATE_LIM, PENALTY_CAP_LIM), 2)
        refund = round(bal - penalty, 2)
    total = round(net + refund, 2)
    return dict(coeff=coeff, pay_gmv=pay_gmv, pen=pen, net=net,
                penalty=penalty, refund=refund, total=total, confiscate=has_v05)

CANDS = [m for m in MERCHANTS if LEVELS[m[0]][0] in ('立即清退', '限期整改清退')]
OBS = [m for m in MERCHANTS if LEVELS[m[0]][0] == '观察']
POOL = [m for m in MERCHANTS if LEVELS[m[0]][0] == '留池']
for m in CANDS:
    kind = '立即清退' if LEVELS[m[0]][0] == '立即清退' else '限期整改逾期清退'
    LEVELS[m[0]] = (LEVELS[m[0]][0], LEVELS[m[0]][1], settle(m[0], kind))

# ============ 流程节点 ============
# 立即清退：D0=11-01方案 → D+3=11-04通知+停售 → D+10=11-11未完结订单履约截止 → D+15=11-16款项结算+关闭
# 限期整改：D+7=11-08整改通知 → 整改截止12-08 → 达标转观察/逾期12-09转清退（节点同立即清退顺延）
NODES = {
 '立即清退': [('方案出具','2025-11-01'),('商家通知+全店停售下架','2025-11-04'),
              ('未完结订单履约截止','2025-11-11'),('款项结算+店铺关闭','2025-11-16')],
 '限期整改清退': [('方案出具','2025-11-01'),('整改通知下发','2025-11-08'),
                  ('整改期（30天）','2025-11-08~2025-12-08'),
                  ('达标→转观察/逾期→12-09转清退流程','2025-12-09')],
}

# ============ derived.json ============
derived = dict(
    n_total=len(MERCHANTS),
    counts={k: sum(1 for m in MERCHANTS if LEVELS[m[0]][0]==k) for k in ('立即清退','限期整改清退','观察','留池')},
    candidates=[dict(mid=m[0], name=m[1], cat=m[2], tier=m[3], join=m[4], gmv30=m[6],
                     pts=m[5], level=LEVELS[m[0]][0], triggers=[{'code':c,'detail':dd} for c,dd in LEVELS[m[0]][1]],
                     dep_bal=FIN[m[0]][0], dep_req=dep_required(m[0]), dep_overdue=overdue_days(m[0]),
                     gmv90=gmv90(m[0]), age=age_days(m[0]), coeff=settle_coeff(m[2]),
                     un_gmv=OPS[m[0]][0], un_orders=OPS[m[0]][1], un_unshipped=OPS[m[0]][2],
                     penalty_unpaid=OPS[m[0]][3], settle=LEVELS[m[0]][2] if len(LEVELS[m[0]])>2 else None,
                     shop_status=FIN[m[0]][5], qual_days=FIN[m[0]][3],
                     sku_live=OPS[m[0]][5], wh_stock=OPS[m[0]][6]) for m in CANDS],
    observers=[dict(mid=m[0], name=m[1], cat=m[2], pts=m[5], gmv30=m[6],
                    dep_bal=FIN[m[0]][0], dep_req=dep_required(m[0]), dep_overdue=overdue_days(m[0])) for m in OBS],
    pool_mids=[m[0] for m in POOL],
    exit_cats=sorted(CATS_EXIT),
)
# 统计合计
tot = dict(un_orders=sum(c['un_orders'] for c in derived['candidates']),
           un_gmv=sum(c['un_gmv'] for c in derived['candidates']),
           pay=sum(c['settle']['pay_gmv'] for c in derived['candidates']),
           pen=sum(c['settle']['pen'] for c in derived['candidates']),
           net=sum(c['settle']['net'] for c in derived['candidates']),
           dep_pen=sum(c['settle']['penalty'] for c in derived['candidates']),
           refund=sum(c['settle']['refund'] for c in derived['candidates']),
           total=sum(c['settle']['total'] for c in derived['candidates']),
           confiscate=sum(1 for c in derived['candidates'] if c['settle']['confiscate']))
derived['totals'] = tot
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 清退规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清退规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['XT-01','清退触发条件','命中任一即进入清退评估：C1严重违规=违规积分≥40或店铺状态=冻结；C2资质缺失=核心资质剩余天数≤0；C3僵尸经营=入驻≥90天且近90天GMV<$30,000；C4类目退出=主营类目∈Q4退出类目清单（健康监测/家居清洁，见附件04）；C5保证金不足=保证金余额<应缴标准且逾期未补缴≥30天','应缴标准=类目保证金下限×（入驻满365天→100%，未满365天→50%新商家优惠）；逾期天数=基准日−保证金缴纳截止日（负值按0计）；近90天=2025-08~10月GMV合计'],
 ['XT-02','清退级别','命中C1→立即清退；命中C2/C3/C4/C5且未命中C1→限期整改清退（30天整改期）；未命中C1~C5但违规积分∈[30,40)→观察名单（不清退）；其余→留池','观察名单不出具清退方案，列入重点观察'],
 ['XT-03','清退流程节点','立即清退：D0方案出具(11-01)→D+3商家通知+全店停售下架(11-04)→D+10未完结订单履约截止(11-11)→D+15款项结算+店铺关闭(11-16)；限期整改：D+7整改通知(11-08)→整改期30天至12-08→达标转观察/逾期12-09转清退流程（节点同立即清退顺延）','未完结订单继续履约至妥投或退款完成'],
 ['XT-04','未结订单处理','清退商家未完结订单（当前结算周期已成交未完结）继续履约；未发货订单在履约截止日前可发货，逾期未发货订单取消并退款','未完结订单数与未发货订单数见附件03'],
 ['XT-05','待结款项计算','应结货款=未完结结算GMV×类目结算系数；类目结算系数=1−类目佣金率−交易手续费1.5%−售后准备金2%（费率见附件04）；应扣款项=违规罚款未扣；净待结=应结货款−应扣款项（正=平台应付，负=商家应补缴）','结算系数保留4位小数'],
 ['XT-06','保证金处置','立即清退：近12月违规含V-05站外导流→保证金全额没收；其他立即清退→违约金=余额×30%（上限$3,000）后余额退还；限期整改逾期清退→违约金=余额×10%（上限$1,000）后余额退还；限期整改达标→保证金不动','违约金从保证金扣除，不再计入净待结；应退保证金与净待结分别于结算节点支付'],
 ['XT-07','库存处理','在售SKU全部下架；平台仓在库库存件数见附件03，商家自店铺关闭起30天内自提或授权平台折价处理（折价率按成本价70%），逾期未处理库存归平台所有','在售SKU数/平台仓库存件数为清退时点快照'],
 ['XT-08','统计口径','家数为整数；金额USD保留2位小数；占比分母按表头标注（清退评估分母=28家，在管池分母=28家）；百分比保留1位小数','同一商家多触发条件合并列示，不重复计家数'],
]
style_sheet(ws, hdr, rules, [10,16,95,50],
 f'{PLATFORM} · 附件01 商家清退规则 XT-01~08',
 notes=[f'说明：①本规则集为清退方案唯一口径依据；②基准日={ASOF}；③近90天=2025-08~10月；④退出类目清单见附件04。'])
wb.save(os.path.join(ATT, '附件01_商家清退规则.xlsx'))

# ============ 附件02 在管商家池主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家池主数据'
hdr = ['商家ID','商家名称','主营类目','商家层级','入驻日期','违规积分','近30天GMV(USD)','近12月违规次数','店铺状态','核心资质剩余天数(天)','历史违规明细']
data = [[m[0],m[1],m[2],m[3],JOIN_DAY[m[0]],m[5],m[6],len(m[7]),
         FIN[m[0]][5],FIN[m[0]][3],
         '；'.join(f"{d} {VT_NAMES[v]}({a})" for d,v,a in m[7]) if m[7] else '无'] for m in MERCHANTS]
style_sheet(ws, hdr, data, [9,18,12,9,12,9,15,13,9,17,60],
 f'{PLATFORM} · 附件02 在管商家池主数据（{len(MERCHANTS)}家，基准日{ASOF}）',
 notes=['口径说明：①入驻日期按月中15日口径（原始入驻月份精确到月）；②违规积分=处罚系统实时值；③近30天GMV=2025-10-02~10-31全店成交GMV（USD）；④历史违规明细=近12个月已结案处罚记录（不含在办案件）；⑤店铺状态=基准日店铺运营状态快照（正常/限流/清库/冻结）；⑥核心资质剩余天数=核心经营资质有效期距基准日剩余天数，负值=已过期。'])
wb.save(os.path.join(ATT, '附件02_在管商家池主数据.xlsx'))

# ============ 附件03 经营与结算数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '经营与结算数据'
hdr = ['商家ID','商家名称','2025-08月GMV','2025-09月GMV','2025-10月GMV','未完结结算GMV(USD)','未完结订单数','其中未发货订单数','违规罚款未扣(USD)','保证金缴纳截止日','保证金余额(USD)','在售SKU数','平台仓库存件数']
data = [[m[0],m[1],AUG[m[0]],SEP[m[0]],m[6],OPS[m[0]][0],OPS[m[0]][1],OPS[m[0]][2],OPS[m[0]][3],
         OPS[m[0]][4],FIN[m[0]][0],OPS[m[0]][5],OPS[m[0]][6]] for m in MERCHANTS]
style_sheet(ws, hdr, data, [9,18,13,13,13,18,13,16,16,14,14,11,14],
 f'{PLATFORM} · 附件03 近90天经营与结算数据（{len(MERCHANTS)}家，基准日{ASOF}）',
 notes=['口径说明：①近90天=2025-08~10月，近90天GMV=08+09+10月GMV合计；②未完结结算GMV=当前结算周期已成交未完结金额（USD）；③未完结订单数=已成交未完结订单；未发货订单数=其中尚未出库订单；④违规罚款未扣=已处罚未从货款/保证金扣除金额；⑤保证金缴纳截止日=足额缴纳义务截止日，逾期天数=基准日−截止日；⑥在售SKU数/平台仓库存件数=清退评估时点快照；⑦保证金余额=基准日保证金账户余额（USD）。'])
wb.save(os.path.join(ATT, '附件03_近90天经营与结算数据.xlsx'))

# ============ 附件04 类目费率与保证金标准 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目费率与保证金'
hdr = ['主营类目','类目保证金下限(USD)','类目佣金率','应缴保证金(入驻<365天)','应缴保证金(入驻≥365天)','结算系数']
data = []
for cat,(dep,comm) in CAT_FEE.items():
    data.append([cat, dep, f'{comm*100:.0f}%', dep//2, dep, settle_coeff(cat)])
style_sheet(ws, hdr, data, [12,18,11,22,20,10],
 f'{PLATFORM} · 附件04 类目保证金与费率标准（{len(data)}个主营类目）',
 notes=['口径说明：①应缴保证金=保证金下限×（入驻满365天→100%，未满→50%新商家优惠），365天按入驻日+365≤基准日判定；②结算系数=1−佣金率−交易手续费1.5%−售后准备金2%（XT-05）；③保证金余额见附件03保证金余额列（基准日快照）。'])
ws2 = wb.create_sheet('Q4退出类目公告')
hdr2 = ['类目','退出决定','生效时间','说明']
data2 = [
 ['健康监测','平台Q4退出该类目','2025-12-31','类目GMV体量小、商品同质化高，平台停止招商并清退在营商家'],
 ['家居清洁','平台Q4退出该类目','2025-12-31','类目与母婴主业关联度低，平台停止招商并清退在营商家'],
]
style_sheet(ws2, hdr2, data2, [12,24,14,70], 'Q4类目退出公告（XT-01 C4依据）')
wb.save(os.path.join(ATT, '附件04_类目费率与保证金标准.xlsx'))

# ============ 附件05 流程节点与模板 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清退流程节点'
hdr = ['级别','节点','日期','动作','说明']
data = [
 ['立即清退','方案出具','2025-11-01','风控与治理委员会审议通过','本方案'],
 ['立即清退','商家通知+全店停售下架','2025-11-04','站内信+邮件通知，店铺立即停售','未完结订单不受影响继续履约'],
 ['立即清退','未完结订单履约截止','2025-11-11','未发货订单逾期取消退款','XT-04'],
 ['立即清退','款项结算+店铺关闭','2025-11-16','净待结+应退保证金同批支付/追缴，店铺关闭','XT-05/06'],
 ['限期整改清退','方案出具','2025-11-01','整改要求与达标标准告知','本方案'],
 ['限期整改清退','整改通知下发','2025-11-08','整改期开始','整改期30天'],
 ['限期整改清退','整改截止','2025-12-08','达标→转观察名单；逾期→转清退流程','达标标准按触发条件分别认定'],
 ['限期整改清退','逾期转清退','2025-12-09','停售下架+结算+关闭（节点同立即清退顺延）','XT-03'],
]
style_sheet(ws, hdr, data, [14,22,14,60,30],
 f'{PLATFORM} · 附件05 清退流程节点与模板',
 notes=['口径说明：①立即清退节点=D0+3/+10/+15；②限期整改节点=D0+7通知、整改期30天、逾期顺延清退流程；③申诉渠道：商家可在通知后5个工作日内向治理委员会申诉一次。'])
ws2 = wb.create_sheet('通知要点')
hdr2 = ['要点','内容']
data2 = [
 ['通知内容','清退/整改级别、触发条件、整改或结算要求、节点时间、申诉渠道'],
 ['款项结算','应结货款、罚款扣除、违约金、应退保证金、净额与支付/追缴方式'],
 ['库存处理','在售SKU下架时点、平台仓库存自提/折价处理时限与折价率'],
 ['数据口径','未完结订单继续履约、结算系数构成、保证金处置规则引用XT-05/06'],
]
style_sheet(ws2, hdr2, data2, [14,110], '商家通知要点')
wb.save(os.path.join(ATT, '附件05_清退流程节点与模板.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '清退方案明细'
hdr = ['商家ID','商家名称','主营类目','清退级别','触发条件','未完结订单数','未完结订单中未发货','未完结结算GMV','类目结算系数','应结货款','违规罚款未扣','净待结款项','保证金余额','违约金/没收','应退保证金','商家合计应收付','在售SKU','平台仓库存件数','流程节点']
data = []
NODE_TXT = {'立即清退':'通知11-04→履约截止11-11→结算关闭11-16',
            '限期整改清退':'通知11-08→整改至12-08→逾期12-09转清退'}
for c in derived['candidates']:
    s = c['settle']
    trig = '；'.join(f"{t['code']}({t['detail']})" for t in c['triggers'])
    dep_desc = '全额没收' if s['confiscate'] else f"违约金${s['penalty']:,.2f}"
    data.append([c['mid'],c['name'],c['cat'],c['level'],trig,c['un_orders'],c['un_unshipped'],
                 c['un_gmv'],c['coeff'],s['pay_gmv'],s['pen'],s['net'],c['dep_bal'],dep_desc,
                 s['refund'],s['total'],c['sku_live'],c['wh_stock'],NODE_TXT[c['level']]])
style_sheet(ws, hdr, data, [9,18,12,12,52,12,16,16,11,13,13,13,12,16,12,14,10,13,40],
 f'{PLATFORM} · 商家清退方案明细（基准日{ASOF}，清退评估{len(CANDS)}家）',
 notes=[f'口径：触发条件=XT-01（C1积分≥{C1_PTS}/C2资质≤0/C3入驻≥{C3_AGE_D}天且90天GMV<${C3_GMV_TH:,}/C4退出类目/C5余额<应缴且逾期≥{GRACE_DAYS}天）；级别=XT-02；应结货款=未完结GMV×结算系数（XT-05）；净待结=应结货款−罚款未扣；保证金处置=XT-06；合计应收付=净待结+应退保证金（正=平台应付商家）。限期整改商家数值为"逾期清退执行"情形测算，整改达标则不执行。'])
ws2 = wb.create_sheet('观察与留池名单')
hdr2 = ['商家ID','商家名称','主营类目','处置','违规积分','近30天GMV','保证金余额','保证金应缴','保证金逾期天数','说明']
data2 = []
for c in derived['observers']:
    data2.append([c['mid'],c['name'],c['cat'],'观察',c['pts'],c['gmv30'],c['dep_bal'],
                  f"${c['dep_req']:,.0f}",c['dep_overdue'],'积分∈[30,40)未命中其他触发条件（XT-02）'])
for mid in derived['pool_mids']:
    m = M[mid]
    data2.append([mid,m[1],m[2],'留池',m[5],m[6],FIN[mid][0],f"${dep_required(mid):,.0f}",
                  overdue_days(mid),'未命中C1~C5且积分<30（XT-02）'])
data2.sort(key=lambda r: (r[3]!='观察', r[0]))
style_sheet(ws2, hdr2, data2, [9,18,12,8,9,14,12,12,12,50],
 '观察与留池名单（分母=在管商家池28家）',
 notes=['口径：观察=积分∈[30,40)未命中触发条件；留池=未命中任何条件；两者均不出具清退方案。'])
ws3 = wb.create_sheet('流程节点')
hdr3 = ['级别','节点','日期','动作']
data3 = []
for lv, nodes in NODES.items():
    for n, dt in nodes: data3.append([lv, n, dt, ''])
style_sheet(ws3, hdr3, data3, [14,30,16,60], '清退流程节点（XT-03，详见附件05）')
ws4 = wb.create_sheet('统计汇总')
hdr4 = ['统计项','数值','口径']
t = derived['totals']
data4 = [
 ['清退评估商家数', len(CANDS), '命中C1~C5任一触发条件（XT-01），分母=28家'],
 ['立即清退', derived['counts']['立即清退'], '命中C1（积分≥40或冻结）'],
 ['限期整改清退', derived['counts']['限期整改清退'], '命中C2/C3/C4/C5未命中C1，30天整改期'],
 ['观察名单', derived['counts']['观察'], '积分∈[30,40)未命中触发'],
 ['留池商家数', derived['counts']['留池'], '未命中任何条件'],
 ['未完结订单合计', t['un_orders'], 'Σ清退评估商家未完结订单数'],
 ['未完结结算GMV合计(USD)', t['un_gmv'], 'Σ未完结结算GMV'],
 ['应结货款合计(USD)', t['pay'], 'Σ未完结GMV×结算系数'],
 ['违规罚款未扣合计(USD)', t['pen'], 'Σ罚款未扣'],
 ['净待结款项合计(USD)', t['net'], 'Σ(应结货款−罚款未扣)，正=平台应付'],
 ['违约金/没收合计(USD)', t['dep_pen'], 'Σ保证金违约金（没收按全额计）'],
 ['应退保证金合计(USD)', t['refund'], 'Σ(余额−违约金)，没收户=0'],
 ['商家合计应收付(USD)', t['total'], 'Σ(净待结+应退保证金)'],
 ['保证金全额没收商家数', t['confiscate'], '近12月违规含V-05的立即清退商家'],
]
style_sheet(ws4, hdr4, data4, [26,16,70], '统计汇总')
ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目','口径']
data5 = [
 ['数据基准','2025-11-01；近30天=2025-10-02~10-31；近90天=2025-08~10月'],
 ['触发条件','C1积分≥40或冻结/C2资质≤0/C3入驻≥90天且90天GMV<$30,000/C4退出类目(健康监测/家居清洁)/C5余额<应缴且逾期≥30天（XT-01）'],
 ['应缴保证金','类目保证金下限×（入驻满365天→100%，未满→50%）；365天按入驻日+365≤2025-11-01判定（XT-01）'],
 ['级别','C1→立即清退；C2~C5未命中C1→限期整改清退(30天)；积分[30,40)未命中→观察；其余留池（XT-02）'],
 ['结算','应结货款=未完结GMV×(1−佣金率−1.5%−2%)；净待结=应结货款−罚款未扣（XT-05）'],
 ['保证金','V-05立即清退→全额没收；其他立即清退→违约金30%上限$3,000；限期整改逾期→10%上限$1,000；余额−违约金=应退（XT-06）'],
 ['统计','家数整数；金额USD 2位小数；分母按表头标注（XT-08）'],
]
style_sheet(ws5, hdr5, data5, [14,110], '口径说明')
wb.save(os.path.join(DEL, '商家清退方案表.xlsx'))

# ============ 打印核对 ============
print('counts:', derived['counts'], 'total:', len(MERCHANTS))
print('totals:', {k: (round(v,2) if isinstance(v,float) else v) for k,v in t.items()})
for c in derived['candidates']:
    s = c['settle']
    print(f"  {c['level']} {c['mid']} {c['name']} {c['cat']} trig={[x['code'] for x in c['triggers']]} "
          f"net={s['net']} pen={s['penalty']} refund={s['refund']} total={s['total']} conf={s['confiscate']}")
for c in derived['observers']:
    print(f"  OBS {c['mid']} {c['name']} pts={c['pts']} dep={c['dep_bal']}/{c['dep_req']:.0f} od={c['dep_overdue']}")
