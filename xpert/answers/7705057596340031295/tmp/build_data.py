#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057596340031295 · 内部控制与审计工作流/识别零售关键控制（渠道资金循环专项）
场景：财务法务部为2026年度审计规划"渠道资金循环"专项，须识别覆盖6大渠道
（Amazon US/EU、独立站、TikTok Shop、Mercado Libre、天猫国际）订单→回款
全链路7环节的关键控制。按ST-R01~07规则输出《渠道资金循环关键控制识别报告》。
基准日2025-11-01。

判定规则（附件03）：
- ST-R02 三条件：①覆盖环节数≥3 或 覆盖环节中最大单环节敞口≥US$1,000,000；
  ②运行频率∈{实时,按单,日,半月,月结}（不低于结算周期）；③独立复核=是
- ST-R03 分档：全满足→关键控制；覆盖≥1环节但未达标→辅助控制；不覆盖环节→一般控制
- ST-R05 缺口：资金循环环节无关键控制覆盖→覆盖缺口

生成 attachments(4份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave73_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2

ASOF = '2025-11-01'
EXPO_SINGLE = 1_000_000   # ST-R02①单环节敞口门槛
BREADTH = 3               # ST-R02①环节数门槛
OK_FREQ = {'实时','按单','日','半月','月结'}

# ============ 附件01 资金循环环节与敞口 ============
# (环节编号, 环节名称, 环节说明, 金额敞口USD, 关键断言, 责任部门)
STAGES = [
 ('ST-01','订单产生与库存锁定','全渠道订单接收、库存锁定、超卖控制',2500000,'存在性、准确性','海外运营中心'),
 ('ST-02','平台扣点/佣金/履约费计算','各平台佣金率、履约费、支付手续费、达人佣金的计提与扣减',1800000,'准确性、完整性','财务法务部'),
 ('ST-03','结算账单生成与核对','平台结算账单接收、与ERP订单核对、差异处理',900000,'准确性、完整性','财务法务部'),
 ('ST-04','回款到账核对','平台回款到账与ERP应收核对、在途资金跟踪',2200000,'存在性、准确性','财务法务部'),
 ('ST-05','汇率折算与资金归集','多币种（USD/EUR/MXN/CNY）折算、跨境资金归集审批、FX重估',800000,'准确性、截止性','财务法务部'),
 ('ST-06','收入确认与退款扣款','收入确认时点、退款/chargeback扣款、销售折让',1600000,'存在性、准确性、截止性','财务法务部'),
 ('ST-07','跨境资金合规与税务','外汇申报、跨境税务合规、资金跨境流动审批',600000,'权利义务、完整性','财务法务部'),
]
STAGE = {s[0]: s for s in STAGES}
STAGE_NAME = {s[0]: s[1] for s in STAGES}

# ============ 附件02 渠道资金循环控制清单 ============
# (编号, 名称, 覆盖环节(逗号分隔或—), 频率, 执行方式, 独立复核, 金额阈值, 断言, 责任岗位, 当前状态)
CONTROLS = [
 ('OR-01','订单接收与库存锁定','ST-01','实时','系统自动','是','—','存在性、准确性','海外运营','有效'),
 ('OR-03','平台结算对账','ST-02,ST-03','月结','人工单人','是','差异>0.5%预警','准确性、完整性','结算专员','存在缺陷'),
 ('OR-02','退款审批','ST-06','按单','人工双人','是','单笔≥US$500','存在性、准确性','客服主管','存在缺陷'),
 ('OR-07','客诉补偿审批','ST-06','按单','人工单人','是','单笔≥US$200','准确性','客服主管','有效'),
 ('CH-01','渠道账单三级复核','ST-02,ST-04','半月','人工双人','是','—','准确性、存在性','结算主管','有效'),
 ('CH-02','回款台账日记账复核','ST-04','日','人工单人','否','—','准确性','出纳','有效'),
 ('FS-01','平台回款到账核对','ST-04','日','人工单人','是','单笔差异≥US$500预警','存在性、准确性','结算专员','有效'),
 ('RV-03','GMV与确认收入口径核对','ST-02,ST-06','日','系统自动','是','—','准确性、截止性','财务共享','有效'),
 ('RV-04','大额订单收入确认审批','ST-06','按单','人工双人','是','单笔≥US$20,000','存在性、准确性','财务共享','有效'),
 ('TT-01','达人佣金结算复核','ST-02','月结','人工双人','是','单笔≥US$1,000','准确性','品牌专员','有效'),
 ('CH-03','月度资金循环联查','ST-03,ST-05','月结','人工双人','是','—','准确性、完整性','财务共享','有效'),
 ('FS-03','跨境资金归集审批','ST-05','按单','人工双人','是','单笔≥US$50,000','准确性、权利义务','财务共享','有效'),
 ('FS-02','汇率折算复核','ST-05','季','人工单人','是','—','准确性','财务共享','有效'),
 ('FS-05','跨境合规申报复核','ST-07','月结','人工单人','是','—','权利义务、完整性','法务专员','有效'),
 ('IT-04','数据导出日志审计','—','日','系统自动','是','—','完整性','IT管理员','有效'),
 ('PM-05','采购询价比价留存','—','按单','人工单人','是','—','准确性','采购专员','有效'),
]
assert len(CONTROLS) == 16

# ============ 附件03 判定规则 ============
RULES = [
 ['ST-R01','专项范围','渠道资金循环=订单产生→平台扣点计算→结算账单→回款到账→汇率折算与资金归集→收入确认与退款扣款→跨境资金合规，覆盖附件01全部7个环节','环节编号ST-01~ST-07'],
 ['ST-R02','关键控制判定','渠道资金循环关键控制须同时满足：①覆盖环节数≥3 或 覆盖环节中最大单环节金额敞口≥US$1,000,000（取附件01敞口列）；②运行频率∈{实时,按单,日,半月,月结}（不低于结算周期，周/季/年/月均不满足）；③独立复核=是（执行人为经办人以外的复核人）','三条件缺一不可，按AND判定'],
 ['ST-R03','分档规则','①三条件全满足→渠道资金循环关键控制；②覆盖≥1个资金循环环节但未达ST-R02→辅助控制；③不覆盖任何环节→一般控制，不列入专项清单','相关性判定先于条件判定'],
 ['ST-R04','断言参考','各环节关键断言见附件01；控制断言覆盖以附件02"断言"列为准，用于报告列示，不作为ST-R02判定条件','—'],
 ['ST-R05','缺口判定','资金循环7环节中，无任何渠道资金循环关键控制覆盖的环节列入覆盖缺口清单，并给出整改建议（提升频率/增强独立复核/扩大环节覆盖）','—'],
 ['ST-R06','输出要求','输出三档清单+环节覆盖矩阵+覆盖缺口清单；每项判定注明命中/未命中条件及对应数据','—'],
 ['ST-R07','口径声明','金额敞口为环节级最大潜在损失测算（USD）；独立复核=执行结果由非经办人复核确认；本规则经财务法务部与内审部2025-10-31联合审定','—'],
]

# ============ 附件04 渠道结算参数 ============
# (渠道, 结算币种, 平台扣点/佣金率, 结算账期, 2025年月均GMV USD等值, 备注)
CH = [
 ('Amazon US','USD','15%佣金+FBA履约费','14天',2480000,'自营+VC混合'),
 ('Amazon EU（DE/UK）','EUR','15%佣金+EFN/Pan-EU履约费','14天',1160000,'EUR结算需折算'),
 ('独立站Shopify','USD','支付通道费2.9%+0.3USD/笔','T+2结算',1180000,'无平台佣金'),
 ('TikTok Shop US/UK','USD','6%佣金+达人佣金另计','15天',820000,'达人佣金单独结算'),
 ('Mercado Libre墨西哥','MXN','11%~16%佣金+物流费', '30天',590000,'MXN结算汇率波动大'),
 ('天猫国际','CNY','3%~8%类目佣金+支付费','T+15结算',620000,'CNY结算'),
]
CH_GMV = sum(x[4] for x in CH)

# ============ 判定计算 ============
def classify(ctrl):
    cid, name, stages, freq, execu, indep, thr, asserts, owner, status = ctrl
    st_list = [] if stages == '—' else stages.split(',')
    expos = [STAGE[s][3] for s in st_list]
    max_expo = max(expos) if expos else 0
    n_stages = len(st_list)
    c1 = (n_stages >= BREADTH) or (max_expo >= EXPO_SINGLE)
    c2 = freq in OK_FREQ
    c3 = indep == '是'
    relevant = bool(st_list)
    if c1 and c2 and c3:
        final = '渠道资金循环关键控制'
    elif relevant:
        final = '辅助控制'
    else:
        final = '一般控制'
    miss = []
    if not c1:
        miss.append(f'环节数{n_stages}<3且最大单环节敞口US${max_expo:,}<1,000,000' if st_list else '未覆盖资金循环环节')
    if not c2: miss.append(f'频率"{freq}"低于结算周期')
    if not c3: miss.append('独立复核=否（经办自查）')
    return dict(id=cid, name=name, stages=st_list, st_names=[STAGE_NAME[s] for s in st_list],
                freq=freq, execu=execu, indep=indep, thr=thr, asserts=asserts,
                owner=owner, status=status, max_expo=max_expo, n_stages=n_stages,
                c1=c1, c2=c2, c3=c3, final=final, miss='；'.join(miss) if miss else 'ST-R02三条件全满足')

KC = [classify(c) for c in CONTROLS]
kc_rows = [c for c in KC if c['final'] == '渠道资金循环关键控制']
as_rows = [c for c in KC if c['final'] == '辅助控制']
gn_rows = [c for c in KC if c['final'] == '一般控制']
print('关键控制:', len(kc_rows), '辅助:', len(as_rows), '一般:', len(gn_rows))
for c in KC:
    print(' ', c['id'], c['stages'], c['freq'], 'indep=', c['indep'], '->', c['final'], '|', c['miss'][:70])

# ============ ST-R05 环节覆盖缺口 ============
stage_kc = {s[0]: [] for s in STAGES}
stage_as = {s[0]: [] for s in STAGES}
for c in kc_rows:
    for s in c['stages']: stage_kc[s].append(c['id'])
for c in as_rows:
    for s in c['stages']: stage_as[s].append(c['id'])
gaps = []
for s in STAGES:
    sid, sname, sdesc, expo, asserts, dept = s
    if not stage_kc[sid]:
        gaps.append(dict(sid=sid, sname=sname, expo=expo, aux=stage_as[sid], dept=dept))
print('环节缺口:', [(g['sid'], g['sname'], g['expo']) for g in gaps])

# ============ 附件落盘 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资金循环环节'
hdr = ['环节编号','环节名称','环节说明','涉及金额敞口(USD)','关键断言','责任部门']
style_sheet(ws, hdr, [list(s) for s in STAGES], [10,26,50,16,22,14],
 '棉朵BloomBaby · 附件01 渠道资金循环环节与金额敞口（基准日2025-11-01）',
 notes=['口径说明：①金额敞口=该环节单点失效的最大潜在损失测算（USD），按2025年1-10月渠道资金流水测算；②覆盖6大渠道：Amazon US/EU、独立站、TikTok Shop、Mercado Libre、天猫国际；③本表不含控制覆盖结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_资金循环环节与敞口.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '控制清单'
hdr = ['控制编号','控制名称','覆盖环节','运行频率','执行方式','独立复核','金额阈值','断言','责任岗位','当前状态']
data = []
for c in CONTROLS:
    st_names = '、'.join(STAGE_NAME[s] for s in c[2].split(',')) if c[2] != '—' else '—'
    data.append([c[0], c[1], st_names, c[3], c[4], c[5], c[6], c[7], c[8], c[9]])
style_sheet(ws, hdr, data, [10,26,34,10,10,10,20,20,12,10],
 '棉朵BloomBaby · 附件02 渠道资金循环控制清单（截至2025-10-31）',
 notes=['口径说明：①"覆盖环节"对应附件01环节名称，一控可覆盖多环节；②"独立复核"=执行结果由非经办人复核确认（是/否）；③"当前状态"引自2025年度内控审计；④本表不含关键/辅助分类结论。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_渠道资金循环控制清单.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
hdr = ['规则编号','规则名称','口径','说明']
style_sheet(ws, hdr, RULES, [10,16,100,30],
 '棉朵BloomBaby · 附件03 渠道资金循环关键控制识别规则 ST-R01~07',
 notes=['说明：①本规则经财务法务部与内审部2025-10-31联合审定；②判定矩阵为唯一判定依据；③环节敞口以附件01为准。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_渠道资金循环判定规则.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道结算参数'
hdr = ['渠道','结算币种','平台扣点/佣金','结算账期','2025年月均GMV(USD等值)','备注']
data = [list(x) for x in CH]
style_sheet(ws, hdr, data, [24,10,30,12,20,24],
 '棉朵BloomBaby · 附件04 渠道结算参数（2025年1-10月均值）',
 notes=[f'口径说明：①月均GMV合计US${CH_GMV:,}；②EUR/MXN/CNY结算需按2025-10均值汇率折算（USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41）；③账期为平台结算账期，影响ST-04回款敞口。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_渠道结算参数.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '关键控制清单'
hdr = ['控制编号','控制名称','覆盖环节','运行频率','执行方式','独立复核','判定依据']
data = []
for c in kc_rows:
    basis = []
    if c['n_stages'] >= BREADTH: basis.append(f"环节数{c['n_stages']}≥3")
    else: basis.append(f"单环节敞口US${c['max_expo']:,}≥1,000,000")
    basis.append(f"频率{c['freq']}达标")
    basis.append('独立复核=是')
    data.append([c['id'], c['name'], '、'.join(c['st_names']), c['freq'], c['execu'], c['indep'], 'ST-R02：' + '；'.join(basis)])
style_sheet(ws, hdr, data, [10,28,40,10,10,10,60],
 f'棉朵BloomBaby · 渠道资金循环关键控制清单（基准日{ASOF}，共{len(kc_rows)}项）',
 notes=['口径：判定依据=ST-R02三条件；覆盖环节敞口取附件01。'], freeze=4)

ws = wb.create_sheet('辅助控制清单')
hdr = ['控制编号','控制名称','覆盖环节','运行频率','独立复核','未达标条件','当前状态']
data = [[c['id'], c['name'], '、'.join(c['st_names']), c['freq'], c['indep'], c['miss'], c['status']] for c in as_rows]
style_sheet(ws, hdr, data, [10,28,34,10,10,60,10],
 f'棉朵BloomBaby · 辅助控制清单（共{len(as_rows)}项）',
 notes=['口径：辅助控制=覆盖≥1资金循环环节但未达ST-R02三条件；纳入内控评价，可按风险轮换抽查（ST-R03②）。'], freeze=4)

ws = wb.create_sheet('一般控制')
hdr = ['控制编号','控制名称','所属领域','运行频率','说明']
data = [[c['id'], c['name'], 'IT权限' if c['id'].startswith('IT') else ('采购' if c['id'].startswith('PM') else '固定资产'),
         c['freq'], '不覆盖渠道资金循环环节，按ST-R03③判定为一般控制'] for c in gn_rows]
style_sheet(ws, hdr, data, [10,28,14,10,60],
 '棉朵BloomBaby · 一般控制（不覆盖资金循环环节）', notes=['口径：按ST-R03③判定。'], freeze=4)

ws = wb.create_sheet('环节覆盖矩阵')
hdr = ['环节编号','环节名称','金额敞口(USD)','覆盖关键控制','覆盖辅助控制','覆盖状态']
data = []
for s in STAGES:
    sid, sname, sdesc, expo, asserts, dept = s
    data.append([sid, sname, expo,
                 '、'.join(stage_kc[sid]) if stage_kc[sid] else '—',
                 '、'.join(stage_as[sid]) if stage_as[sid] else '—',
                 '已覆盖' if stage_kc[sid] else '缺口'])
style_sheet(ws, hdr, data, [10,26,14,34,30,10],
 '棉朵BloomBaby · 资金循环环节关键控制覆盖矩阵（ST-R05）',
 notes=['口径：覆盖状态=该环节是否至少1个渠道资金循环关键控制覆盖。'], freeze=4)

ws = wb.create_sheet('覆盖缺口')
hdr = ['环节编号','环节名称','金额敞口(USD)','现有辅助控制','整改建议']
data = []
FIX = {
 'ST-05':'将FS-03资金归集审批与FS-02汇率复核整合为"汇率折算与资金归集"环节关键控制（覆盖ST-05，频率提升至按单/日，独立复核保留），或将CH-03联查环节扩展至ST-05（责任：财务法务部）',
 'ST-07':'将FS-05跨境合规申报复核提升为关键控制：扩展覆盖至ST-07+ST-05（环节≥2仍不足，建议同时纳入ST-06收入确认环节凑足3环节，或论证单环节敞口重估）并保持月频以上+独立复核（责任：财务法务部/法务专员）',
}
for g in gaps:
    data.append([g['sid'], g['sname'], g['expo'], '、'.join(g['aux']) if g['aux'] else '无', FIX[g['sid']]])
style_sheet(ws, hdr, data, [10,26,14,26,90],
 f'棉朵BloomBaby · 资金循环环节覆盖缺口清单（共{len(gaps)}项）',
 notes=['口径：缺口=无渠道资金循环关键控制覆盖的环节（ST-R05）；整改建议须在2026-01-31前完成。'], freeze=4)

ws = wb.create_sheet('口径说明')
notes = [
 f'1. 基准日{ASOF}；判定规则ST-R01~07（附件03）；数据来源附件01~04；覆盖渠道=Amazon US/EU、独立站、TikTok Shop、Mercado Libre、天猫国际。',
 f'2. 控制总数{len(KC)}：渠道资金循环关键控制{len(kc_rows)}、辅助控制{len(as_rows)}、一般控制{len(gn_rows)}。',
 f'3. 资金循环环节{len(STAGES)}个：已覆盖{len(STAGES)-len(gaps)}个、缺口{len(gaps)}个（ST-05汇率折算与资金归集US$800,000、ST-07跨境资金合规与税务US$600,000）。',
 '4. 判定要点：CH-03月度资金循环联查覆盖ST-03/ST-05两个环节、最大单环节敞口US$900,000<1,000,000且环节数<3→辅助控制（ST-R02①未命中）；FS-03/ST-05单环节敞口US$800,000<门槛→辅助；CH-02独立复核=否→辅助。',
 f'5. 渠道月均GMV合计US${CH_GMV:,}（附件04）；单环节敞口门槛US$1,000,000约占月均GMV的{EXPO_SINGLE/CH_GMV*100:.1f}%。',
 '6. 全部判定可由附件01环节敞口+附件02控制属性按ST-R02机械复算。',
]
from openpyxl.styles import Alignment
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '渠道资金循环关键控制识别报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, ch_gmv=CH_GMV,
    cnt=dict(Counter(c['final'] for c in KC)),
    kc=[dict(id=c['id'], name=c['name'], stages=c['stages'], st_names=c['st_names'],
             freq=c['freq'], max_expo=c['max_expo'], n_stages=c['n_stages']) for c in kc_rows],
    asst=[dict(id=c['id'], name=c['name'], stages=c['stages'], freq=c['freq'],
               indep=c['indep'], miss=c['miss']) for c in as_rows],
    gen=[c['id'] for c in gn_rows],
    stages=[dict(sid=s[0], sname=s[1], expo=s[3], kc=stage_kc[s[0]], aux=stage_as[s[0]]) for s in STAGES],
    gaps=[dict(sid=g['sid'], sname=g['sname'], expo=g['expo'], aux=g['aux']) for g in gaps],
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('derived.json done; gaps=', len(gaps), 'ch_gmv=', CH_GMV)
