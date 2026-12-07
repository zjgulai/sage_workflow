#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055584965512970 · 商家入驻与开店工作流/激活商家店铺
场景：朵芽母婴跨境平台 Dooya 店铺激活组，2025-11-07，双11大促启动日11-08，
对18家进入激活流程的店铺执行G1~G6六项门禁核验与批次排期，输出《店铺激活执行表》。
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
ASOF = '2025-11-07'
B1_DATE, B1_CAP = '2025-11-08', 12     # 双11首批
B2_DATE, B2_CAP = '2025-11-11', 15     # 第二批
B3_DATE = '2025-11-14'                  # 第三批（兜底）
SUPPORT_DAYS = 30                        # AG-06 流量扶持=激活日起30天

# 类目保证金下限（USD，新商家首年=下限×50%，与招商/账户任务同口径）
DEP_MIN = {'CAT-01':3000,'CAT-02':3000,'CAT-03':4000,'CAT-04':3000,'CAT-05':5000,
           'CAT-06':8000,'CAT-07':8000,'CAT-08':3000,'CAT-09':4000,'CAT-10':4000,
           'CAT-11':2000,'CAT-12':3000}
CAT_NAME = {'CAT-02':'喂养用品','CAT-03':'辅食营养','CAT-04':'婴儿洗护','CAT-05':'床品家居',
            'CAT-06':'出行大件','CAT-07':'安全座椅','CAT-09':'童装服饰','CAT-10':'孕产用品','CAT-11':'家居收纳'}

def dep_req(cat): return DEP_MIN[cat] // 2

# (mid, name, cat, gmv_m, dep_paid, contract, mch_no|None, sku_sub, sku_pass, sku_rej, sku_rev,
#  decor, risk)   risk ∈ 通过/复核中/不通过
MCH = [
 # ---- 可激活候选（13家，全绿） ----
 ('AP-2025-022','遛娃神器 Louwa','CAT-06',65000,4200,'已生效','MCH-CAT06-001',6,6,0,0,'已提交','通过'),
 ('AP-2025-025','安坐宝 Anzuo','CAT-07',55000,4100,'已生效','MCH-CAT07-001',5,5,0,0,'已提交','通过'),
 ('AP-2025-026','童行座椅 Tongxing','CAT-07',48000,4000,'已生效','MCH-CAT07-002',6,5,1,0,'已提交','通过'),
 ('AP-2025-001','优哺屋 Youbu','CAT-02',46000,1600,'已生效','MCH-CAT02-001',8,8,0,0,'已提交','通过'),
 ('AP-2025-002','奶星人 Naixing','CAT-02',42000,1500,'已生效','MCH-CAT02-002',6,6,0,0,'已提交','通过'),
 ('AP-2025-007','辅食小馆 Fushi','CAT-03',40000,2100,'已生效','MCH-CAT03-001',10,9,1,0,'已提交','通过'),
 ('AP-2025-008','谷宝宝谷 Gubao','CAT-03',34000,2000,'已生效','MCH-CAT03-002',7,7,0,0,'已提交','通过'),
 ('AP-2025-004','喂养研究所 Feedlab','CAT-02',34000,1600,'已生效','MCH-CAT02-003',5,5,0,0,'已提交','通过'),
 ('AP-2025-017','安睡窝 Anyi','CAT-05',30000,2600,'已生效','MCH-CAT05-001',12,11,1,0,'已提交','通过'),
 ('AP-2025-029','小果衣裳 Guoyi','CAT-09',26000,2100,'已生效','MCH-CAT09-001',11,10,1,0,'已提交','通过'),
 ('AP-2025-012','泡泡小象 Paopao','CAT-04',22000,1600,'已生效','MCH-CAT04-001',9,8,1,0,'已提交','通过'),
 ('AP-2025-033','孕贝研究所 Yunbei','CAT-10',22000,2200,'已生效','MCH-CAT10-001',9,9,0,0,'已提交','通过'),
 ('AP-2025-015','柔护屋 Rouhu','CAT-04',16000,1600,'已生效','MCH-CAT04-002',8,8,0,0,'已提交','通过'),
 # ---- 待激活（4家） ----
 ('AP-2025-013','植护宝宝 Zhiho','CAT-04',20000,1200,'已生效',None,6,6,0,0,'已提交','通过'),
 ('AP-2025-018','云朵家居 Yunduo','CAT-05',28000,2600,'待签署',None,7,7,0,0,'已提交','通过'),
 ('AP-2025-030','童栖 Tongqi','CAT-09',24000,2100,'已生效','MCH-CAT09-002',5,2,2,1,'已提交','通过'),
 ('AP-2025-035','准妈用品 Zhunma','CAT-10',14000,2100,'已生效','MCH-CAT10-002',8,8,0,0,'未提交','复核中'),
 # ---- 不予激活（1家） ----
 ('AP-2025-040','宜家收纳 Yijia','CAT-11',14000,1200,'已生效','MCH-CAT11-001',10,10,0,0,'已提交','不通过'),
]
assert len(MCH) == 18

def gates(m):
    """返回6门禁状态 dict"""
    mid,name,cat,gmv,dep,contract,mch,sub,pas,rej,rev,decor,risk = m
    return {
        'G1': '通过' if contract == '已生效' else '未通过',
        'G2': '通过' if dep >= dep_req(cat) else '未通过',
        'G3': '通过' if mch else '未通过',
        'G4': '通过' if pas >= 3 else '未通过',
        'G5': '通过' if decor == '已提交' else '未通过',
        'G6': risk,
    }

def classify(m):
    g = gates(m)
    if g['G6'] == '不通过': return '不予激活', g
    fails = [k for k in ('G1','G2','G3','G4','G5') if g[k] == '未通过']
    if g['G6'] == '复核中': fails.append('G6复核中')
    if fails: return '待激活', g
    return '可激活', g

# 预计解除时间与预计批次
EXPECT_BATCH = {
 'AP-2025-013': '预计11-11批（若11-07 18:00前补足可保11-08批）',
 'AP-2025-018': '预计11-11批（若11-07 20:00前补齐可保11-08批）',
 'AP-2025-030': '商品审核出结果后并入最近批次，预计11-11批',
 'AP-2025-035': '风控复核+装修补齐后并入最近批次，预计11-11批',
}
EXPECT_TIME = {
 'AP-2025-013': '保证金补足截止11-07 18:00；账户B2批次开通',
 'AP-2025-018': '合同签署+账户开通截止11-07 20:00',
 'AP-2025-030': '审核中SKU预计11-09出结果，自动重检',
 'AP-2025-035': '风控复核2个工作日（预计11-11前）+装修提交截止11-07 20:00',
}

# 分类
ELIGIBLE, PENDING, REJECTED = [], [], []
for m in MCH:
    v, g = classify(m)
    if v == '可激活': ELIGIBLE.append((m, g))
    elif v == '待激活': PENDING.append((m, g))
    else: REJECTED.append((m, g))

# 批次排期：可激活按预计月GMV降序（同GMV按申请编号升序），11-08批≤12，溢出11-11批≤15，再溢出11-14批
ELIGIBLE.sort(key=lambda x: (-x[0][3], x[0][0]))
batch_of = {}
rem = list(ELIGIBLE)
for batch, cap, dt in (('11-08批', B1_CAP, B1_DATE), ('11-11批', B2_CAP, B2_DATE), ('11-14批', 999, B3_DATE)):
    take = rem[:cap]; rem = rem[cap:]
    for m, g in take:
        batch_of[m[0]] = (batch, dt)

# 扶持期=激活日起30天
def add_days(dstr, n):
    import datetime
    y,mo,dd = map(int, dstr.split('-'))
    return (datetime.date(y,mo,dd)+datetime.timedelta(days=n)).isoformat()

# 门禁统计（分母=18家）
gate_pass = {k: sum(1 for m in MCH if gates(m)[k] == '通过') for k in ('G1','G2','G3','G4','G5')}
gate_pass['G6'] = sum(1 for m in MCH if gates(m)['G6'] == '通过')
N = len(MCH)
eligible_gmv = sum(m[3] for m,_ in ELIGIBLE)

# ============ derived.json ============
derived = dict(
    n_total=N, n_eligible=len(ELIGIBLE), n_pending=len(PENDING), n_rejected=len(REJECTED),
    dep_min=DEP_MIN, dep_req_map={c: dep_req(c) for c in DEP_MIN},
    eligible=[dict(mid=m[0], name=m[1], cat=m[2], cat_name=CAT_NAME[m[2]], gmv_m=m[3],
                   dep_paid=m[4], dep_req=dep_req(m[2]), contract=m[5], mch_no=m[6],
                   sku_sub=m[7], sku_pass=m[8], sku_rej=m[9], sku_rev=m[10],
                   decor=m[11], risk=m[12], batch=batch_of[m[0]][0], act_date=batch_of[m[0]][1],
                   support_end=add_days(batch_of[m[0]][1], SUPPORT_DAYS)) for m, _ in ELIGIBLE],
    pending=[dict(mid=m[0], name=m[1], cat=m[2], cat_name=CAT_NAME[m[2]], gmv_m=m[3],
                  dep_paid=m[4], dep_req=dep_req(m[2]), contract=m[5], mch_no=m[6],
                  sku_sub=m[7], sku_pass=m[8], sku_rej=m[9], sku_rev=m[10],
                  decor=m[11], risk=m[12],
                  fails=[k for k in ('G1','G2','G3','G4','G5') if gates(m)[k]=='未通过'] + (['G6复核中'] if m[12]=='复核中' else []),
                  expect=EXPECT_BATCH[m[0]]) for m, _ in PENDING],
    rejected=[dict(mid=m[0], name=m[1], cat=m[2], cat_name=CAT_NAME[m[2]], gmv_m=m[3],
                   risk=m[12]) for m, _ in REJECTED],
    gate_pass=gate_pass, batch_count={'11-08批': sum(1 for m,_ in ELIGIBLE if batch_of[m[0]][0]=='11-08批'),
                                      '11-11批': sum(1 for m,_ in ELIGIBLE if batch_of[m[0]][0]=='11-11批'),
                                      '11-14批': sum(1 for m,_ in ELIGIBLE if batch_of[m[0]][0]=='11-14批')},
    eligible_gmv=eligible_gmv,
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 激活门禁规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '激活门禁规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['AG-01','六项激活门禁','G1合同状态=已生效；G2保证金到账≥类目保证金下限×50%（标准见附件04）；G3商家账户=已开通；G4首批商品审核通过SKU数≥3；G5店铺装修=已提交；G6风控初审=通过','门禁状态以附件02/03原始字段为准，不得预判'],
 ['AG-02','激活判定','G6=不通过→不予激活（转违规处置流程，不进入任何批次）；G6=复核中→待激活（风控复核）；G1~G5任一未过或G6复核中→待激活；G1~G6全部通过→可激活','待激活店铺列示全部未过门禁'],
 ['AG-03','激活批次与上限','11-08批（双11首批）上限12家；11-11批上限15家；11-14批兜底不限；可激活店铺按预计月GMV降序填充批次，同GMV按申请编号升序','流量扶持期=激活日起30天（AG-06）'],
 ['AG-04','待激活处理','待激活店铺不进入批次排期；预计激活批次=各阻塞项预计解除日所在最近批次；阻塞项逾期解除顺延下一批次','预计解除时间见附件02备注与AG-05时限'],
 ['AG-05','催办时限','保证金未达标：财务催缴截止2025-11-07 18:00，逾期顺延11-11批；合同/账户/装修未完成：运营催办截止2025-11-07 20:00，逾期顺延11-11批；商品审核完成即自动重检；风控复核2个工作日出结果','时限均为开店日（11-08）前'],
 ['AG-06','流量扶持','激活店铺自激活日起30天享自然流量加权+活动位倾斜；批次不同则扶持期不同','扶持起止日=激活日~激活日+30天'],
 ['AG-07','门禁统计口径','门禁通过率按门禁维度计算=该门禁通过店铺数÷18家（分母=激活申请池总数）；批次占比分母=可激活店铺数','家数为整数，金额USD'],
 ['AG-08','交付口径','输出激活排期总表（可激活店铺批次/日期/扶持期）、待激活清单（阻塞门禁+处置路径+预计批次）、不予激活清单、门禁统计四类信息','所有结论可由附件数据独立复算'],
]
style_sheet(ws, hdr, rules, [10,16,95,50],
 f'{PLATFORM} · 附件01 店铺激活门禁规则 AG-01~08',
 notes=[f'说明：①本规则集为激活判定唯一口径依据；②双11启动日={B1_DATE}，第二批={B2_DATE}，第三批={B3_DATE}；③首批商品门禁=审核通过SKU≥3。'])
wb.save(os.path.join(ATT, '附件01_店铺激活门禁规则.xlsx'))

# ============ 附件02 激活申请池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '激活申请池'
hdr = ['申请编号','商家名称','主营类目','预计月GMV(USD)','保证金到账(USD)','合同状态','商家账户编号','首批商品提交SKU','审核通过SKU','驳回SKU','审核中SKU','店铺装修','风控初审']
data = [[m[0],m[1],CAT_NAME[m[2]],m[3],m[4],m[5],m[6] or '未开通',m[7],m[8],m[9],m[10],m[11],m[12]] for m in MCH]
style_sheet(ws, hdr, data, [12,18,10,15,14,10,15,14,12,10,12,10,10],
 f'{PLATFORM} · 附件02 店铺激活申请池（{len(MCH)}家，基准日{ASOF}）',
 notes=['口径说明：①首批商品四列之和=提交SKU数；②审核通过SKU=首批商品审核已通过数（G4门禁=通过数≥3）；③商家账户编号=账户开通批次分配的MCH编号，"未开通"=账户尚未开通；④风控初审=风控组初审结论（通过/复核中/不通过）。'])
wb.save(os.path.join(ATT, '附件02_店铺激活申请池.xlsx'))

# ============ 附件03 首批商品审核结果 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '首批商品审核'
hdr = ['申请编号','商家名称','提交SKU数','审核通过','驳回','审核中','通过率(%)','备注']
data = []
for m in MCH:
    rate = round(m[8]/m[7]*100,1) if m[7] else 0
    note = ''
    if m[0]=='AP-2025-030': note='驳回2个SKU可补报，审核中1个预计11-09出结果'
    if m[0]=='AP-2025-040': note='风控初审不通过，商品审核结果仅供参考'
    data.append([m[0],m[1],m[7],m[8],m[9],m[10],rate,note])
style_sheet(ws, hdr, data, [12,18,12,10,8,10,10,50],
 f'{PLATFORM} · 附件03 首批商品审核结果（{len(MCH)}家，基准日{ASOF}）',
 notes=['口径说明：①通过率=审核通过÷提交SKU数×100%（保留1位小数，分母=提交SKU数）；②审核中SKU未出结果不计入通过数；③G4门禁判定以审核通过SKU≥3为准（AG-01）。'])
wb.save(os.path.join(ATT, '附件03_首批商品审核结果.xlsx'))

# ============ 附件04 保证金标准与批次 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '保证金标准'
hdr = ['招商类目编码','类目名称','类目保证金下限(USD)','新商家首年缴纳(50%)']
data = [[c, CAT_NAME.get(c, f'类目{c}'), DEP_MIN[c], DEP_MIN[c]//2] for c in DEP_MIN]
style_sheet(ws, hdr, data, [12,14,20,20],
 f'{PLATFORM} · 附件04 类目保证金标准（{len(data)}个招商类目）',
 notes=['口径说明：①G2门禁=保证金到账≥类目保证金下限×50%（新商家首年优惠）；②标准与账户开通任务同口径。'])
ws2 = wb.create_sheet('激活批次排期')
hdr2 = ['批次','激活日期','上限','定位','流量扶持期']
data2 = [
 ['11-08批', B1_DATE, '12家', '双11首批（大促启动日）', '激活日起30天'],
 ['11-11批', B2_DATE, '15家', '第二批（首批溢出+待激活解除商家）', '激活日起30天'],
 ['11-14批', B3_DATE, '不限', '第三批兜底', '激活日起30天'],
]
style_sheet(ws2, hdr2, data2, [10,14,8,44,16], '激活批次排期（AG-03/06）')
wb.save(os.path.join(ATT, '附件04_保证金标准与批次排期.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '激活排期总表'
hdr = ['排期','申请编号','商家名称','主营类目','预计月GMV(USD)','商家账户编号','审核通过SKU','激活批次','激活日期','扶持期','门禁核验']
data = []
for idx, (m, g) in enumerate(ELIGIBLE, 1):
    b, dt = batch_of[m[0]]
    data.append([idx, m[0], m[1], CAT_NAME[m[2]], m[3], m[6], m[8], b, dt,
                 f'{dt}~{add_days(dt, SUPPORT_DAYS)}', 'G1~G6全部通过'])
style_sheet(ws, hdr, data, [6,12,18,10,15,15,12,10,12,24,14],
 f'{PLATFORM} · 店铺激活排期总表（可激活{len(ELIGIBLE)}家，基准日{ASOF}）',
 notes=[f'口径：可激活=G1~G6全部通过（AG-01/02）；批次按预计月GMV降序填充，11-08批≤12家（AG-03）；扶持期=激活日起30天（AG-06）。批次分布：11-08批{derived["batch_count"]["11-08批"]}家/11-11批{derived["batch_count"]["11-11批"]}家/11-14批{derived["batch_count"]["11-14批"]}家。'])
ws2 = wb.create_sheet('待激活清单')
hdr2 = ['申请编号','商家名称','主营类目','预计月GMV(USD)','未过门禁','处置路径','预计解除时间','预计激活批次']
data2 = []
for m, g in PENDING:
    fails = [k for k in ('G1','G2','G3','G4','G5') if g[k]=='未通过'] + (['G6复核中'] if m[12]=='复核中' else [])
    fail_names = {'G1':'G1合同未生效','G2':'G2保证金未达标','G3':'G3账户未开通','G4':'G4商品审核未达标','G5':'G5装修未提交','G6复核中':'G6风控复核中'}
    path = '；'.join(fail_names[f] for f in fails)
    data2.append([m[0], m[1], CAT_NAME[m[2]], m[3], '；'.join(fails), path,
                  EXPECT_TIME[m[0]], EXPECT_BATCH[m[0]]])
style_sheet(ws2, hdr2, data2, [12,18,10,15,30,50,50,40],
 '待激活清单（阻塞门禁+处置路径+预计批次）',
 notes=['口径：待激活=G6非不通过且存在未过门禁（AG-02/04）；预计解除时间按AG-05催办时限与备注推断；预计批次=阻塞项解除后最近批次。'])
ws3 = wb.create_sheet('不予激活清单')
hdr3 = ['申请编号','商家名称','主营类目','预计月GMV(USD)','不予激活原因','后续流程']
data3 = [[m[0],m[1],CAT_NAME[m[2]],m[3],'G6风控初审=不通过','转违规处置流程，不进入激活批次（AG-02）'] for m,_ in REJECTED]
style_sheet(ws3, hdr3, data3, [12,18,10,15,24,44], '不予激活清单')
ws4 = wb.create_sheet('门禁统计')
hdr4 = ['门禁','通过店铺数','未通过/未完成','通过率(%)','分母','说明']
GATE_NAME = {'G1':'合同生效','G2':'保证金达标','G3':'账户开通','G4':'商品审核≥3','G5':'装修提交','G6':'风控初审通过'}
data4 = []
for k in ('G1','G2','G3','G4','G5','G6'):
    p = gate_pass[k]
    data4.append([k, GATE_NAME[k], p, N-p, round(p/N*100,1), N, '分母=激活申请池18家（AG-07）'])
data4 += [
 ['—','可激活店铺', len(ELIGIBLE), N-len(ELIGIBLE), round(len(ELIGIBLE)/N*100,1), N, 'G1~G6全部通过'],
 ['—','待激活店铺', len(PENDING), N-len(PENDING), round(len(PENDING)/N*100,1), N, '存在未过门禁且G6非不通过'],
 ['—','不予激活店铺', len(REJECTED), N-len(REJECTED), round(len(REJECTED)/N*100,1), N, 'G6=不通过'],
 ['—','11-08批占比', derived['batch_count']['11-08批'], len(ELIGIBLE)-derived['batch_count']['11-08批'], round(derived['batch_count']['11-08批']/len(ELIGIBLE)*100,1), len(ELIGIBLE), '分母=可激活店铺数（AG-07）'],
]
style_sheet(ws4, hdr4, data4, [6,16,12,14,8,44], '门禁统计（AG-07）')
ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目','口径']
data5 = [
 ['数据基准','2025-11-07；双11启动日2025-11-08；第二批2025-11-11；第三批2025-11-14'],
 ['门禁','G1合同已生效/G2保证金≥下限×50%/G3账户已开通/G4审核通过SKU≥3/G5装修已提交/G6风控初审通过（AG-01）'],
 ['判定','G6不通过→不予激活；存在未过门禁或G6复核中→待激活；全过→可激活（AG-02）'],
 ['批次','可激活按预计月GMV降序填充：11-08批≤12、11-11批≤15、11-14批兜底（AG-03）'],
 ['催办','保证金11-07 18:00/合同账户装修11-07 20:00截止；商品审核完成自动重检；风控复核2工作日（AG-05）'],
 ['扶持','激活日起30天自然流量加权+活动位倾斜（AG-06）'],
 ['统计','门禁通过率分母=18家；批次占比分母=可激活店铺数；金额USD（AG-07）'],
]
style_sheet(ws5, hdr5, data5, [14,110], '口径说明')
wb.save(os.path.join(DEL, '店铺激活执行表.xlsx'))

# ============ 打印核对 ============
print('total:', N, 'eligible:', len(ELIGIBLE), 'pending:', len(PENDING), 'rejected:', len(REJECTED))
print('batch:', derived['batch_count'], 'eligible_gmv:', eligible_gmv)
print('gate_pass:', gate_pass)
for m, g in ELIGIBLE:
    print(f"  ELIG {m[0]} {m[1]} gmv={m[3]} batch={batch_of[m[0]]}")
for m, g in PENDING:
    print(f"  PEND {m[0]} {m[1]} fails={[k for k in ('G1','G2','G3','G4','G5') if g[k]=='未通过']}+{m[12]}")
for m, g in REJECTED:
    print(f"  REJ  {m[0]} {m[1]} risk={m[12]}")
