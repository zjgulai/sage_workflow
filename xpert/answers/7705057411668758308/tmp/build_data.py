#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057411668758308 · 商家入驻与开店工作流/创建商家账户
场景：朵芽母婴跨境平台 Dooya 商家入驻组，2025-11-04，首批14家前置条件
核验通过商家进入账户开通批次B1，按AC-01~08规则开通商家账户/店铺/子账号。
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
from wave33_common import style_sheet, save_wb
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PLATFORM = '朵芽母婴跨境平台 Dooya'
ASOF = '2025-11-04'
BATCH_DATE = '2025-11-04'
OPEN_DEADLINE = '2025-11-07'
GMV_TIER_THRESHOLD = 40000   # AC-03：预计月GMV≥$40,000→成长，<→新店
SUB_CAP = {'新店': 3, '成长': 6, '头部': 10}   # AC-05
ROLE_SEQ = ['运营专员', '客服专员', '财务专员', '仓储专员', '美工专员']  # AC-06

# 类目保证金下限（USD，新商家首年=下限×50%，沿用招商口径）
DEP_MIN = {'CAT-02': 3000, 'CAT-03': 4000, 'CAT-04': 3000, 'CAT-05': 5000,
           'CAT-06': 8000, 'CAT-07': 8000, 'CAT-09': 4000}
CAT_NAME = {'CAT-02': '喂养用品', 'CAT-03': '辅食营养', 'CAT-04': '婴儿洗护',
            'CAT-05': '床品家居', 'CAT-06': '出行大件', 'CAT-07': '安全座椅',
            'CAT-09': '童装服饰'}

# (mid, name, cat, mtype, gmv_m, dep_paid, contract, qual, sub_req, sku_plan, phone)
MCH = [
 ('AP-2025-001','优哺屋 Youbu','CAT-02','企业',46000,1600,'已生效','通过',5,12,'138****2201'),
 ('AP-2025-002','奶星人 Naixing','CAT-02','企业',42000,1500,'已生效','通过',8,9,'137****8834'),
 ('AP-2025-004','喂养研究所 Feedlab','CAT-02','企业',34000,1600,'已生效','通过',2,8,'139****5567'),
 ('AP-2025-007','辅食小馆 Fushi','CAT-03','企业',40000,2100,'已生效','通过',6,15,'136****0912'),
 ('AP-2025-008','谷宝宝谷 Gubao','CAT-03','企业',34000,2000,'已生效','通过',4,10,'135****7745'),
 ('AP-2025-012','泡泡小象 Paopao','CAT-04','企业',22000,1600,'已生效','通过',3,9,'158****3318'),
 ('AP-2025-013','植护宝宝 Zhiho','CAT-04','企业',20000,1200,'已生效','通过',7,6,'150****6629'),
 ('AP-2025-017','安睡窝 Anyi','CAT-05','企业',30000,2600,'已生效','通过',1,18,'186****1180'),
 ('AP-2025-018','云朵家居 Yunduo','CAT-05','企业',28000,2600,'待签署','通过',5,11,'187****4456'),
 ('AP-2025-022','遛娃神器 Louwa','CAT-06','企业',65000,4200,'已生效','通过',6,7,'189****9923'),
 ('AP-2025-025','安坐宝 Anzuo','CAT-07','企业',55000,4100,'已生效','通过',4,5,'133****2276'),
 ('AP-2025-026','童行座椅 Tongxing','CAT-07','企业',48000,4000,'已生效','通过',9,6,'138****5541'),
 ('AP-2025-029','小果衣裳 Guoyi','CAT-09','个体工商户',26000,2100,'已生效','通过',2,14,'155****8830'),
 ('AP-2025-031','棉朵童装 Mengduo','CAT-09','企业',22000,2000,'已生效','退回补件中',3,12,'156****1197'),
]
assert len(MCH) == 14

def tier(gmv): return '成长' if gmv >= GMV_TIER_THRESHOLD else '新店'
def dep_req(cat): return DEP_MIN[cat] // 2   # 新商家首年50%

def blockers(m):
    """AC-01前置条件核验，返回阻塞项列表"""
    b = []
    if m[5] < dep_req(m[2]): b.append(f"保证金未达标（到账${m[5]:,}＜要求${dep_req(m[2]):,}）")
    if m[6] != '已生效': b.append(f"合同未生效（{m[6]}）")
    if m[7] != '通过': b.append(f"资料核验未通过（{m[7]}）")
    return b

# 判定：无阻塞→可开通
OPENED, SUSP = [], []
for m in MCH:
    b = blockers(m)
    (SUSP if b else OPENED).append((m, b))

# 编号：MCH-<CAT>-<3位序号> 类目内顺序；S202511-<4位> 全局顺序（均按附件02清单顺序、仅可开通）
mch_no, shop_no = {}, {}
seq_cat, seq_all = {}, 0
for m, _ in OPENED:
    cat = m[2]
    seq_cat[cat] = seq_cat.get(cat, 0) + 1
    seq_all += 1
    mch_no[m[0]] = f"MCH-{cat}-{seq_cat[cat]:03d}"
    shop_no[m[0]] = f"S202511-{seq_all:04d}"

# 子账号与角色
ACCT = {}
role_tot = {r: 0 for r in ROLE_SEQ}
sub_total = rej_total = 0
for m, _ in OPENED:
    cap = SUB_CAP[tier(m[4])]
    k = min(m[8], cap)
    rej = m[8] - k
    roles = [ROLE_SEQ[(i) % len(ROLE_SEQ)] for i in range(k)]
    ACCT[m[0]] = dict(k=k, rej=rej, roles=roles, tier=tier(m[4]))
    sub_total += k; rej_total += rej
    for r in roles: role_tot[r] += 1

gmv_open = sum(m[4] for m, _ in OPENED)
gmv_susp = sum(m[4] for m, _ in SUSP)

# ============ derived.json ============
derived = dict(
    n_total=len(MCH), n_open=len(OPENED), n_susp=len(SUSP),
    dep_min=DEP_MIN, dep_req_map={c: dep_req(c) for c in DEP_MIN},
    opened=[dict(mid=m[0], name=m[1], cat=m[2], cat_name=CAT_NAME[m[2]], mtype=m[3],
                 gmv_m=m[4], dep_paid=m[5], dep_req=dep_req(m[2]), contract=m[6], qual=m[7],
                 sub_req=m[8], sub_approved=ACCT[m[0]]['k'], sub_rejected=ACCT[m[0]]['rej'],
                 roles=ACCT[m[0]]['roles'], sku_plan=m[9], phone=m[10],
                 tier=ACCT[m[0]]['tier'], cap=SUB_CAP[ACCT[m[0]]['tier']],
                 mch_no=mch_no[m[0]], shop_no=shop_no[m[0]], batch=BATCH_DATE) for m, _ in OPENED],
    suspended=[dict(mid=m[0], name=m[1], cat=m[2], cat_name=CAT_NAME[m[2]], mtype=m[3],
                    gmv_m=m[4], dep_paid=m[5], dep_req=dep_req(m[2]), contract=m[6], qual=m[7],
                    sub_req=m[8], sku_plan=m[9], blockers=b) for m, b in SUSP],
    sub_total=sub_total, rej_total=rej_total, role_tot=role_tot,
    gmv_open=gmv_open, gmv_susp=gmv_susp,
    tier_count={'成长': sum(1 for m,_ in OPENED if tier(m[4])=='成长'),
                '新店': sum(1 for m,_ in OPENED if tier(m[4])=='新店')},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 账户开通规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '开通规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['AC-01','开通前置条件','保证金到账≥类目保证金下限×50%（新商家首年优惠，标准见附件04）且合同状态=已生效且资料核验=通过，三项同时满足方可开通','任一不满足→挂起，不分配账户编号，列入挂起清单'],
 ['AC-02','账户编号','MCH-<招商类目编码>-<3位序号>；序号为该类目内本批次可开通商家的开通顺序，从001起','挂起商家不占用序号'],
 ['AC-03','店铺编号','S<YYYYMM>-<4位序号>，YYYYMM=开通年月（202511），序号为本批次可开通商家全局顺序，从0001起','与账户开通顺序一致'],
 ['AC-04','商家层级','预计月GMV≥$40,000→成长；<$40,000→新店','层级决定子账号上限（AC-05）'],
 ['AC-05','子账号上限','申请子账号数>0时开通；实际开通数=min(申请数,层级上限)：新店3/成长6/头部10；超限部分驳回并记录','主账号不占子账号额度'],
 ['AC-06','角色配置','子账号按角色序列[运营专员,客服专员,财务专员,仓储专员,美工专员]循环分配，第i个子账号角色=序列[(i-1) mod 5]','子账号登录名=<账户编号>-sub<2位序号>'],
 ['AC-07','主账号与开通','主账号=店铺超级管理员，登录名=账户编号，绑定法人手机号（附件02脱敏号）与商家邮箱；初始密码由系统随机生成12位（含大小写字母/数字/符号），首次登录强制修改','开通当日完成，开通后1个工作日内发送开通通知'],
 ['AC-08','开通排期与统计','批次B1=2025-11-04当日开通全部可开通商家；全部账户开通完成截止2025-11-07，为11-08开店预留；家数为整数，金额USD','挂起商家条件满足后并入下一开通批次'],
]
style_sheet(ws, hdr, rules, [10,16,95,50],
 f'{PLATFORM} · 附件01 商家账户开通规则 AC-01~08',
 notes=[f'说明：①本规则集为账户开通唯一口径依据；②开通顺序=附件02清单顺序（按申请编号升序）；③开通完成截止={OPEN_DEADLINE}。'])
wb.save(os.path.join(ATT, '附件01_商家账户开通规则.xlsx'))

# ============ 附件02 待开通商家清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待开通商家清单'
hdr = ['序号','申请编号','商家名称','主营类目','招商类目编码','商家类型','预计月GMV(USD)','保证金到账(USD)','合同状态','资料核验','申请子账号数','计划上架SKU数','法人手机号(脱敏)']
data = [[i+1, m[0], m[1], CAT_NAME[m[2]], m[2], m[3], m[4], m[5], m[6], m[7], m[8], m[9], m[10]] for i, m in enumerate(MCH)]
style_sheet(ws, hdr, data, [6,12,18,10,12,12,15,14,10,10,13,13,15],
 f'{PLATFORM} · 附件02 待开通商家清单（{len(MCH)}家，批次B1，基准日{ASOF}）',
 notes=['口径说明：①清单顺序=开通顺序（AC-02/03序号依据）；②保证金到账=商家实缴金额（USD），要求=类目保证金下限×50%（附件04）；③资料核验=入驻组材料核验结论；④申请子账号数=商家申请的子账号数量，实际开通按AC-05封顶。'])
wb.save(os.path.join(ATT, '附件02_待开通商家清单.xlsx'))

# ============ 附件03 角色与权限模板 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '角色权限模板'
hdr = ['角色编码','角色名称','权限范围','适用说明']
data = [
 ['R-01','店铺超级管理员（主账号）','全部权限：店铺设置/商品/订单/资金/子账号管理/数据看板','每店1个，登录名=账户编号，不占子账号额度'],
 ['R-02','运营专员','商品管理/活动报名/推广计划/店铺装修','子账号角色序列第1位'],
 ['R-03','客服专员','订单管理/售后处理/评价回复/客服数据','子账号角色序列第2位'],
 ['R-04','财务专员','对账单/提现申请/发票管理/财务报表（只读为主）','子账号角色序列第3位'],
 ['R-05','仓储专员','库存管理/发货处理/退货入库/仓储报表','子账号角色序列第4位'],
 ['R-06','美工专员','主图/详情页素材/活动 banner 上传','子账号角色序列第5位'],
]
style_sheet(ws, hdr, data, [10,20,60,30],
 f'{PLATFORM} · 附件03 账户角色与权限模板',
 notes=['口径说明：①子账号角色按AC-06序列循环分配；②主账号权限高于全部子账号角色；③子账号初始密码同主账号规则（AC-07），开通通知逐账号下发。'])
ws2 = wb.create_sheet('子账号上限')
hdr2 = ['商家层级','子账号上限','判定依据','适用说明']
data2 = [
 ['新店','3','预计月GMV<$40,000（AC-04）','首批大促新商家主要层级'],
 ['成长','6','预计月GMV≥$40,000（AC-04）','预计月GMV达标商家'],
 ['头部','10','预计月GMV≥$80,000或平台认定','本批次无头部商家，规则保留'],
]
style_sheet(ws2, hdr2, data2, [10,12,40,40], '子账号上限（AC-05）')
wb.save(os.path.join(ATT, '附件03_账户角色与权限模板.xlsx'))

# ============ 附件04 保证金标准与批次 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '保证金标准'
hdr = ['招商类目编码','类目名称','类目保证金下限(USD)','新商家首年缴纳(50%)','备注']
data = [[c, CAT_NAME[c], DEP_MIN[c], DEP_MIN[c]//2, '新商家首年优惠=下限×50%'] for c in DEP_MIN]
style_sheet(ws, hdr, data, [12,12,18,18,40],
 f'{PLATFORM} · 附件04 类目保证金标准（{len(data)}个招商类目）',
 notes=['口径说明：①保证金下限为类目准入门槛；②新商家首年按50%缴纳（招商扶持政策）；③开通前置条件按到账金额≥首年缴纳额判定（AC-01）。'])
ws2 = wb.create_sheet('开通批次排期')
hdr2 = ['批次','开通日期','范围','完成截止','说明']
data2 = [
 ['B1','2025-11-04','首批前置条件满足商家（本任务14家中可开通部分）','2025-11-07','当日开通，开通后1个工作日内发开通通知'],
 ['B2','条件满足后并入','挂起商家（保证金补足/合同生效/资料通过后）','2025-11-11','第二批次，为11-08开店后顺延商家'],
]
style_sheet(ws2, hdr2, data2, [8,16,60,14,50], '开通批次排期（AC-08）')
wb.save(os.path.join(ATT, '附件04_保证金标准与开通批次.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '账户开通清单'
hdr = ['开通顺序','申请编号','商家名称','主营类目','商家层级','账户编号(MCH)','店铺编号','预计月GMV(USD)','主账号登录名','子账号数','子账号角色配置','计划上架SKU数','开通日期','状态']
data = []
for idx, (m, _) in enumerate(OPENED, 1):
    a = ACCT[m[0]]
    role_str = '、'.join(f"{r}×{a['roles'].count(r)}" for r in ROLE_SEQ if a['roles'].count(r) > 0)
    data.append([idx, m[0], m[1], CAT_NAME[m[2]], a['tier'], mch_no[m[0]], shop_no[m[0]],
                 m[4], mch_no[m[0]], a['k'], role_str, m[9], BATCH_DATE, '已开通'])
style_sheet(ws, hdr, data, [9,12,18,10,9,14,13,14,16,9,34,13,12,8],
 f'{PLATFORM} · 首批商家账户开通清单（批次B1，{BATCH_DATE}）',
 notes=[f'口径：账户编号MCH-<类目>-<类目内序号>（AC-02）；店铺编号S202511-<全局序号>（AC-03）；层级=预计月GMV≥$40,000→成长（AC-04）；子账号数=min(申请数,层级上限)（AC-05）；角色按AC-06序列循环；开通{len(OPENED)}家/挂起{len(SUSP)}家。'])
ws2 = wb.create_sheet('挂起清单')
hdr2 = ['申请编号','商家名称','主营类目','预计月GMV(USD)','保证金到账(USD)','保证金要求(USD)','合同状态','资料核验','申请子账号数','阻塞项','预计解锁条件']
data2 = []
for m, b in SUSP:
    data2.append([m[0], m[1], CAT_NAME[m[2]], m[4], m[5], dep_req(m[2]), m[6], m[7], m[8],
                  '；'.join(b), '条件满足后并入B2批次（2025-11-11前）'])
style_sheet(ws2, hdr2, data2, [12,18,10,15,14,14,10,10,13,50,30],
 '挂起商家清单（前置条件未满足，不分配账户编号）',
 notes=['口径：挂起=AC-01三项前置条件任一不满足；保证金要求=类目保证金下限×50%（附件04）；挂起商家不占用MCH/店铺序号。'])
ws3 = wb.create_sheet('子账号与角色统计')
hdr3 = ['统计项','数值','口径']
data3 = [
 ['可开通商家数', len(OPENED), 'AC-01三项前置条件全满足'],
 ['挂起商家数', len(SUSP), '任一前置条件不满足'],
 ['子账号开通总数', sub_total, 'Σmin(申请数,层级上限)'],
 ['子账号驳回总数', rej_total, 'Σ(申请数−开通数)，超层级上限部分'],
 ['运营专员', role_tot['运营专员'], 'AC-06序列循环分配'],
 ['客服专员', role_tot['客服专员'], 'AC-06序列循环分配'],
 ['财务专员', role_tot['财务专员'], 'AC-06序列循环分配'],
 ['仓储专员', role_tot['仓储专员'], 'AC-06序列循环分配'],
 ['美工专员', role_tot['美工专员'], 'AC-06序列循环分配'],
 ['开通商家预计月GMV合计(USD)', gmv_open, 'Σ可开通商家预计月GMV'],
 ['商家层级分布', f"成长{derived['tier_count']['成长']}家/新店{derived['tier_count']['新店']}家", 'AC-04，分母=可开通商家数'],
]
style_sheet(ws3, hdr3, data3, [24,16,60], '子账号与角色统计')
ws4 = wb.create_sheet('口径说明')
hdr4 = ['项目','口径']
data4 = [
 ['数据基准','2025-11-04；开通完成截止2025-11-07；开店日2025-11-08'],
 ['前置条件','保证金到账≥类目下限×50% 且 合同=已生效 且 资料核验=通过（AC-01）'],
 ['账户编号','MCH-<招商类目编码>-<类目内开通顺序3位>（AC-02）'],
 ['店铺编号','S202511-<全局开通顺序4位>（AC-03）'],
 ['商家层级','预计月GMV≥$40,000→成长，否则新店（AC-04）'],
 ['子账号','min(申请数,上限)：新店3/成长6/头部10；角色按[运营,客服,财务,仓储,美工]循环（AC-05/06）'],
 ['统计','家数整数；金额USD；占比分母=可开通或总商家数，按表头标注'],
]
style_sheet(ws4, hdr4, data4, [14,110], '口径说明')
wb.save(os.path.join(DEL, '首批商家账户开通清单.xlsx'))

# ============ 打印核对 ============
print('total:', len(MCH), 'open:', len(OPENED), 'susp:', len(SUSP))
for m, b in SUSP: print('  SUSP', m[0], m[1], b)
print('sub_total:', sub_total, 'rej:', rej_total, 'roles:', role_tot)
print('gmv_open:', gmv_open, 'gmv_susp:', gmv_susp, 'tier:', derived['tier_count'])
for m, _ in OPENED:
    a = ACCT[m[0]]
    print(f"  {m[0]} {m[1]} {a['tier']} {mch_no[m[0]]} {shop_no[m[0]]} sub={a['k']}/{m[8]} rej={a['rej']} roles={a['roles']}")
