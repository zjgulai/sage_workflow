#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037461356662569 核验商品检验报告（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby市场抽检第三方报告核验。2026-02-10~02-11从7个销售渠道抽10件在售样品，
# 4家第三方检测机构出具报告，核验基准日2026-03-06。
# 核验链：报告要素13项 + CMA/CNAS资质有效性与授权范围 + 43个检测项目限值比对 +
# 判定结论复核 + 样品代表性（渠道/批次/在售批号） + 四级结论与真实性判例。
# 自包含：报告/机构/项目/抽样点/批次台账全部内联；样式复用 tmp/package_template/xlsx_common.py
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

BASE = '2026-03-06'      # 核验基准日
SAMPLE_D1 = '2026-02-10' # 抽样开始日
SAMPLE_D2 = '2026-02-11' # 抽样结束日
SEND = '2026-02-12'      # 送样日

# ============================================================
# 附件03 检测机构资质台账（4家）
# cma_exp/cna_exp: 证书有效期至；scope_cat: CMA授权检测范围覆盖的品类集合
# ============================================================
CATS = ['纸尿裤', '奶粉', '湿巾', '洗护', '辅食', '玩具', '出行']
ALL_CATS = set(CATS)
AGENCIES = {
 'JG-A': dict(name='华测检测（深圳）有限公司华东分公司', addr='上海市浦东新区张江高科技园区博云路2号',
              cma_no='2023C024-0188', cma_org='市场监管总局', cma_exp='2027-06-30',
              cna_no='L13502', cna_exp='2027-03-31',
              scope='纺织品/日化产品/食品/玩具/婴幼儿用品（含GB/T 28005、GB 10765、GB/T 27728、GB 10770、GB 31888、GB 6675.1全项目）',
              scope_cat=ALL_CATS),
 'JG-B': dict(name='中检华汇检验检测（北京）有限公司', addr='北京市海淀区北四环西路甲18号',
              cma_no='2021C024-0566', cma_org='市场监管总局', cma_exp='2026-02-28',
              cna_no='L08931', cna_exp='2026-08-31',
              scope='纺织品/日化产品（含婴儿纸尿裤、婴儿湿巾、婴儿沐浴露）',
              scope_cat={'纸尿裤', '湿巾', '洗护'}),
 'JG-C': dict(name='广检集团检测中心（广州）', addr='广州市天河区黄埔大道西平云路163号',
              cma_no='2024C033-0120', cma_org='市场监管总局', cma_exp='2027-01-15',
              cna_no='L15678', cna_exp='2026-12-31',
              scope='日化产品/纺织服装/建筑材料（不含婴幼儿卫生用品/婴幼儿食品/婴幼儿用品）',
              scope_cat={'洗护', '服装', '建材'}),
 'JG-D': dict(name='国检（上海）质量检测中心', addr='上海市黄浦区南京西路1717号',
              cma_no='2022C034-0442', cma_org='市场监管总局', cma_exp='2026-11-30',
              cna_no='L04567', cna_exp='2027-05-31',
              scope='食品/日化产品/纺织品/玩具/婴幼儿用品全项目（含GB 10765、GB 10770、GB 31888）',
              scope_cat=ALL_CATS),
}
assert len(AGENCIES) == 4

# ============================================================
# 附件02 待核验抽检报告清单（10份）
# (rid, 产品, 品类, 机构, 报告编号, 签发日期, 抽样点/渠道, 批号, 报告结论, 结论理由)
# ============================================================
REPORTS = [
 ('R-01','NB-DB03云感纸尿裤M码','纸尿裤','JG-A','JC-2026-03128','2026-03-01','天猫旗舰店自营仓','NB20260118-M3','合格','全部项目符合GB/T 28005-2011限值要求'),
 ('R-02','NB-DB02云感纸尿裤S码','纸尿裤','JG-B','JC-2026-02987','2026-03-02','上海静安万象城门店','NB20260120-S1','合格','全部项目符合GB/T 28005-2011限值要求'),
 ('R-03','FM-100婴儿配方乳粉1段','奶粉','JG-A','JC-2026-03045','2026-02-27','京东自营旗舰店','FM20251215-1','不合格','菌落总数超出限值'),
 ('R-04','FM-200婴儿配方奶粉3段','奶粉','JG-D','JC-2026-03102','2026-03-03','拼多多百亿补贴频道','FM20260105-3','合格','全部项目符合GB 10765-2021限值要求'),
 ('R-05','FW-80婴儿湿巾','湿巾','JG-A','JC-2026-03156','2026-03-01','天猫旗舰店自营仓','FW20260110-A','合格','全部项目符合GB/T 27728-2011及化妆品安全技术规范限值要求'),
 ('R-06','XP-60婴儿沐浴露','洗护','JG-B','JC-2026-02876','2026-02-27','孩子王母婴连锁（五角场店）','XP20260112-W','不合格','甲醛（游离）超出限值'),
 ('R-07','BF-160婴儿辅食米糊','辅食','JG-D','JC-2026-03098','2026-03-02','京东自营旗舰店','BF20260115-R','合格','全部项目符合GB 10770-2021限值要求'),
 ('R-08','NB-DB01云感纸尿裤L码','纸尿裤','JG-C','JC-2026-02754','2026-02-26','华东经销商（苏州仓）','NB20251230-L2','不合格','吸水倍率低于限值'),
 ('R-09','WJ-300益智积木玩具','玩具','JG-A','JC-2026-03177','2026-03-04','天猫旗舰店自营仓','WJ20260115-T','不合格','增塑剂含量超出限值'),
 ('R-10','BB-50婴儿背带','出行','JG-D','JC-2026-03120','2026-03-02','乐友母婴生活馆（徐汇店）','BB20260120-C','合格','全部项目符合GB 31888-2015限值要求'),
]
assert len(REPORTS) == 10
RD = {r[0]: r for r in REPORTS}   # rid -> tuple

# ============================================================
# 附件04 检测项目与限值明细（43项）
# (item, method, op, limit, value, unit, note)
# op: le=实测≤限值 / ge=实测≥限值 / range=限值区间(tuple) / nd=不得检出 / qual=定性通过
# ============================================================
ITEMS = {
 'R-01': [
   ('重金属（铅）','GB/T 28005-2011 附录A 原子吸收法','le',10,3.2,'mg/kg',''),
   ('吸水倍率','GB/T 28005-2011 5.4.1 称重法','ge',400,512,'%',''),
   ('渗漏量','GB/T 28005-2011 5.4.2 渗漏量测试','le',2.0,0.8,'g',''),
   ('色牢度（干摩擦）','GB/T 3920-2008 干摩擦','ge',4,4.5,'级',''),
   ('甲醛','GB/T 2912.3-2009 比色法','le',75,12,'mg/kg',''),
 ],
 'R-02': [
   ('重金属（铅）','GB/T 28005-2011 附录A 原子吸收法','le',10,8.7,'mg/kg',''),
   ('吸水倍率','GB/T 28005-2011 5.4.1 称重法','ge',400,430,'%',''),
   ('渗漏量','GB/T 28005-2011 5.4.2 渗漏量测试','le',2.0,1.6,'g',''),
   ('色牢度（干摩擦）','GB/T 3920-2008 干摩擦','ge',4,4,'级',''),
 ],
 'R-03': [
   ('蛋白质含量','GB 10765-2021 凯氏定氮法','ge',12.0,13.8,'g/100g',''),
   ('脂肪含量','GB 5009.6-2016 索氏抽提法','ge',16.0,22.5,'g/100g',''),
   ('菌落总数','GB 4789.2-2022 平板菌落计数','le',30000,26000,'CFU/g',''),
   ('大肠菌群','GB 4789.3-2016 大肠菌群MPN','nd',None,'未检出','/g',''),
   ('三聚氰胺','GB 5009.33-2016 液相色谱-串联质谱','le',2.5,0.8,'mg/kg',''),
 ],
 'R-04': [
   ('蛋白质含量','GB 10765-2021 凯氏定氮法','ge',12.0,11.2,'g/100g','不达标'),
   ('脂肪含量','GB 5009.6-2016 索氏抽提法','ge',16.0,20.1,'g/100g',''),
   ('菌落总数','GB 4789.2-2022 平板菌落计数','le',30000,18000,'CFU/g',''),
   ('大肠菌群','GB 4789.3-2016 大肠菌群MPN','nd',None,'未检出','/g',''),
   ('三聚氰胺','GB 5009.33-2016 液相色谱-串联质谱','le',2.5,1.5,'mg/kg',''),
 ],
 'R-05': [
   ('pH值','GB/T 27728-2011 5.3 pH计法','range',(3.5,8.5),6.2,'',''),
   ('菌落总数','GB 15979-2007 菌落计数','le',500,320,'CFU/g',''),
   ('甲醛','GB/T 2912.3-2009 比色法','nd',None,'未检出','mg/kg',''),
   ('可迁移荧光增白剂','GB/T 27728-2011 荧光分光光度法','nd',None,'未检出','',''),
 ],
 'R-06': [
   ('甲醛（游离）','化妆品安全技术规范 限量表','le',0.2,0.28,'%','不达标'),
   ('阴离子表面活性物','GB/T 24855-2010 滴定法','ge',5.0,8.5,'%',''),
   ('菌落总数','GB 15979-2007 菌落计数','le',500,380,'CFU/g',''),
   ('pH值','GB/T 7573-2008 pH计法','range',(4.0,8.5),6.8,'',''),
 ],
 'R-07': [
   ('水分','GB 5009.3-2016 直接干燥法','le',7.0,6.2,'%',''),
   ('菌落总数','GB 4789.2-2022 平板菌落计数','le',100000,85000,'CFU/g',''),
   ('大肠菌群','GB 4789.3-2016 大肠菌群MPN','nd',None,'未检出','/g',''),
   ('黄曲霉毒素B1','GB 5009.22-2016 液相色谱-串联质谱','nd',None,'未检出','μg/kg',''),
 ],
 'R-08': [
   ('重金属（铅）','GB/T 28005-2011 附录A 原子吸收法','le',10,9.8,'mg/kg',''),
   ('吸水倍率','GB/T 28005-2011 5.4.1 称重法','ge',400,380,'%','不达标'),
   ('渗漏量','GB/T 28005-2011 5.4.2 渗漏量测试','le',2.0,1.9,'g',''),
   ('色牢度（干摩擦）','GB/T 3920-2008 干摩擦','ge',4,4,'级',''),
 ],
 'R-09': [
   ('增塑剂（DBP+DEHP+BBP）','GB 6675.1-2014 附录C 气相色谱法','le',0.1,0.18,'%','不达标'),
   ('可溶性铅（涂层）','GB 6675.1-2014 附录C 原子吸收法','le',90,62,'mg/kg',''),
   ('可溶性镉（涂层）','GB 6675.1-2014 附录C 原子吸收法','le',75,3.5,'mg/kg',''),
   ('小零件警示（≤36月龄）','GB 6675.1-2014 5.5 小零件警示','qual',None,'符合','/','对≤36月龄已标注警示'),
 ],
 'R-10': [
   ('静态承重','GB 31888-2015 承重测试','qual',None,'通过','/','静载50kg保持1h无破损'),
   ('甲醛','GB 31701-2015 甲醛测定','le',75,28,'mg/kg',''),
   ('五点式安全扣有效性','GB 31888-2015 安全扣测试','qual',None,'有效','/',''),
   ('走线强度','GB 31888-2015 走线强度测试','qual',None,'通过','/',''),
 ],
}
assert set(ITEMS.keys()) == set(RD.keys())
ITEM_N = sum(len(v) for v in ITEMS.values())
assert ITEM_N == 43, ITEM_N

# ============================================================
# 附件04 报告要素核验（13项要素；抽样地点/抽样日期合并为「抽样信息」）
# ============================================================
ELEMENTS = ['报告编号', '委托单位', '样品信息（名称/规格/批号）', '抽样信息（地点/日期）',
            '抽样见证人', '检测依据（标准编号）', '检测项目与方法', '检测结果数据',
            '判定结论', '检测机构及地址', '签发日期', 'CMA检验检测专用章', '授权签字人']
assert len(ELEMENTS) == 13
# 每份报告缺失的要素（其余13项齐全）
MISSING_ELEM = {
 'R-02': ['授权签字人'],
 'R-08': ['抽样见证人'],
}

def elem_missing(rid):
    return MISSING_ELEM.get(rid, [])

# ============================================================
# 附件05 抽样点/渠道覆盖 + 在售批次台账
# ============================================================
# (点号, 抽样点, 渠道类型, 抽样日期, 抽样人, 样品数, 对应报告)
SAMPLE_POINTS = [
 ('SP-01','天猫旗舰店自营仓','电商自营','2026-02-10','张明','3','R-01/R-05/R-09'),
 ('SP-02','上海静安万象城门店','线下门店','2026-02-10','李芳','1','R-02'),
 ('SP-03','京东自营旗舰店','电商自营','2026-02-10','王强','2','R-03/R-07'),
 ('SP-04','拼多多百亿补贴频道','电商平台','2026-02-10','赵敏','1','R-04'),
 ('SP-05','孩子王母婴连锁（五角场店）','线下连锁','2026-02-11','孙丽','1','R-06'),
 ('SP-06','华东经销商（苏州仓）','经销渠道','2026-02-11','周杰','1','R-08'),
 ('SP-07','乐友母婴生活馆（徐汇店）','线下门店','2026-02-11','吴婷','1','R-10'),
]
assert sum(int(p[5]) for p in SAMPLE_POINTS) == 10

# (产品, 批号, 渠道, 状态, 生产日期)
BATCH_LEDGER = {
 'NB-DB03云感纸尿裤M码': [('NB20260118-M3','天猫旗舰店自营仓','在售','2026-01-18')],
 'NB-DB02云感纸尿裤S码': [('NB20260120-S1','上海静安万象城门店','在售','2026-01-20')],
 'FM-100婴儿配方乳粉1段': [('FM20251215-1','京东自营旗舰店','在售','2025-12-15')],
 'FM-200婴儿配方奶粉3段': [('FM20260105-3','拼多多百亿补贴频道','在售','2026-01-05')],
 'FW-80婴儿湿巾': [('FW20260110-A','天猫旗舰店自营仓','在售','2026-01-10')],
 'XP-60婴儿沐浴露': [('XP20260112-W','孩子王母婴连锁（五角场店）','在售','2026-01-12')],
 'BF-160婴儿辅食米糊': [('BF20260115-R','京东自营旗舰店','在售','2026-01-15')],
 'NB-DB01云感纸尿裤L码': [('NB20260102-L3','华东经销商（苏州仓）','在售','2026-01-02'),
                          ('NB20251230-L2','华东经销商（苏州仓）','已退市','2025-12-30')],
 'WJ-300益智积木玩具': [('WJ20260115-T','天猫旗舰店自营仓','在售','2026-01-15')],
 'BB-50婴儿背带': [('BB20260120-C','乐友母婴生活馆（徐汇店）','在售','2026-01-20')],
}
assert len(BATCH_LEDGER) == 10

# ============================================================
# 判定函数
# ============================================================
def item_pass(it):
    item, method, op, limit, value, unit, note = it
    if op == 'le':
        return value <= limit
    if op == 'ge':
        return value >= limit
    if op == 'range':
        return limit[0] <= value <= limit[1]
    if op == 'nd':
        return value == '未检出'
    if op == 'qual':
        return value in ('通过', '有效', '符合')
    raise ValueError(op)

def limit_str(it):
    item, method, op, limit, value, unit, note = it
    if op == 'le':
        return '≤%s %s' % (limit, unit)
    if op == 'ge':
        return '≥%s %s' % (limit, unit)
    if op == 'range':
        return '%s~%s %s' % (limit[0], limit[1], unit)
    if op == 'nd':
        return '不得检出'
    if op == 'qual':
        return '定性判定（通过/不通过）'
    return ''

def data_verdict(rid):
    """数据判定：全部项目合格→合格；任一不合格→不合格"""
    fails = [it[0] for it in ITEMS[rid] if not item_pass(it)]
    return ('合格' if not fails else '不合格'), fails

def inst_status(rid):
    """机构资质状态：返回(是否满足采信条件, 原因列表)"""
    r = RD[rid]
    ag = AGENCIES[r[3]]
    reasons = []
    cma_ok = BASE <= ag['cma_exp']
    cna_ok = BASE <= ag['cna_exp']
    scope_ok = r[2] in ag['scope_cat']
    if not cma_ok:
        reasons.append('CMA过期（%s到期，基准日%s）' % (ag['cma_exp'], BASE))
    if not cna_ok:
        reasons.append('CNAS过期（%s到期）' % ag['cna_exp'])
    if not scope_ok:
        reasons.append('受检品类「%s」不在授权范围' % r[2])
    return (cma_ok and cna_ok and scope_ok), reasons

def batch_status(rid):
    """批号与在售批次台账比对：返回(是否在售批次一致, 台账记录说明)"""
    r = RD[rid]
    prod, batch = r[1], r[7]
    for b, ch, st, pd in BATCH_LEDGER.get(prod, []):
        if b == batch:
            if st == '在售' and ch == r[6]:
                return True, '批号%s在售（%s/%s）' % (batch, ch, pd)
            return False, '批号%s台账状态=%s（在售批为%s）' % (batch, st,
                       next((x[0] for x in BATCH_LEDGER[prod] if x[2] == '在售'), '—'))
    return False, '批号%s不在批次台账' % batch

def final_concl(rid):
    """四级结论：A采信·合格 / B采信·不合格 / C存疑·须复核 / D不予采信"""
    r = RD[rid]
    dv, fails = data_verdict(rid)
    inst_ok, inst_reasons = inst_status(rid)
    elem_ok = len(elem_missing(rid)) == 0
    batch_ok, batch_note = batch_status(rid)
    contradiction = (dv != r[8])
    if contradiction or not inst_ok or not elem_ok or not batch_ok:
        reasons = []
        if contradiction:
            reasons.append('结论与数据矛盾（数据%s/报告%s）' % (dv, r[8]))
        reasons += inst_reasons
        if not elem_ok:
            reasons.append('要素缺失：%s' % '、'.join(elem_missing(rid)))
        if not batch_ok:
            reasons.append('批次不符：%s' % batch_note)
        return 'C 存疑·须复核', reasons
    return ('A 采信·合格' if dv == '合格' else 'B 采信·不合格'), []

# ============ 汇总计算 ============
DV = {r[0]: data_verdict(r[0]) for r in REPORTS}
INST = {r[0]: inst_status(r[0]) for r in REPORTS}
BATCH = {r[0]: batch_status(r[0]) for r in REPORTS}
FC = {r[0]: final_concl(r[0]) for r in REPORTS}
CONCL_LEVELS = ['A 采信·合格', 'B 采信·不合格', 'C 存疑·须复核', 'D 不予采信']

print('=== 数据判定 ===')
for rid in sorted(DV):
    dv, fails = DV[rid]
    inst_ok, inst_reasons = INST[rid]
    b_ok, b_note = BATCH[rid]
    fc, fc_reasons = FC[rid]
    print('%s 数据=%s 不合格项=%s | 报告结论=%s | 机构=%s | 批次=%s | → %s %s' % (
        rid, dv, fails or '—', RD[rid][8], 'OK' if inst_ok else 'NG:' + ';'.join(inst_reasons),
        'OK' if b_ok else 'NG', fc, ('| ' + '; '.join(fc_reasons)) if fc_reasons else ''))

concl_count = {c: [k for k in FC if FC[k][0] == c] for c in CONCL_LEVELS}
data_ng = {k: DV[k][1] for k in DV if DV[k][0] == '不合格'}
CONTRA_LIST = [k for k in RD if DV[k][0] != RD[k][8]]
print('四级分布:', {c: len(v) for c, v in concl_count.items()})
print('数据不合格:', data_ng)
print('结论矛盾:', CONTRA_LIST)
print('要素缺失:', {k: elem_missing(k) for k in RD if elem_missing(k)})
print('批次不符:', [k for k in RD if not BATCH[k][0]])

# ============================================================
# 附件01 抽检报告核验规则 REPT-01~10
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
write_title(ws, '棉朵BloomBaby · 附件01 市场抽检报告核验规则（REPT-01~10，核验基准日%s）' % BASE, 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/口径', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['REPT-01', '核验范围与基准日', '本次核验=附件02清单10份抽检报告（R-01~R-10）×附件03检测机构4家；抽样日%s~%s，送样日%s，核验基准日%s；全部判定以基准日为准' % (SAMPLE_D1, SAMPLE_D2, SEND, BASE), '全量核验，不得抽样'],
 ['REPT-02', '报告要素完整性（13项）', '逐份核验13项要素：报告编号/委托单位/样品信息（名称规格批号）/抽样信息（地点日期）/抽样见证人/检测依据（标准编号）/检测项目与方法/检测结果数据/判定结论/检测机构及地址/签发日期/CMA检验检测专用章/授权签字人；缺任一项→要素不完整', '缺项列明并影响采信条件'],
 ['REPT-03', '机构资质核验', '①CMA证书须在核验基准日有效（有效期至≥基准日）；②受检品类须在CMA授权检测范围（附件03授权范围列）；③CNAS证书有效期并列核验（认可范围佐证）；④CMA为采信法定前提，CNAS为认可佐证；三项任一不满足→资质判例', '资质过期→换证补证或有效机构复检；超范围→换授权机构复检'],
 ['REPT-04', '检测数据比对', '43个检测项目逐一与附件01适用标准限值表比对：le实测≤限值/ge实测≥限值/range区间内/nd不得检出/qual定性通过；任一项目不合格→该样品数据判定不合格并列明不合格项目', '数据判定=合格/不合格+不合格项目清单'],
 ['REPT-05', '判定结论复核', '报告自带结论须与数据判定一致：数据合格判合格/数据不合格判不合格；不一致→结论与数据矛盾判例（假阴性/假阳性均须识别）', '矛盾→存疑，要求原机构书面说明并复核/复检'],
 ['REPT-06', '样品代表性', '①抽样点覆盖电商自营+线下门店+经销渠道；②重点品类（纸尿裤/奶粉）渠道覆盖≥2渠道、批次≥2批；③样品批号须与附件05在售批次台账一致且状态=在售；已退市/不在台账批号→代表性不成立', '代表性不成立→存疑，追溯真实在售批次'],
 ['REPT-07', '四级结论分级', 'A采信·合格（资质有效+要素齐全+批号在售+数据合格+结论一致）/B采信·不合格（同上但数据不合格且结论一致）/C存疑·须复核（任一条件不满足）/D不予采信（要素严重缺失/查无此报告/机构无资质）', '逐报告输出结论+判例原因'],
 ['REPT-08', '真实性判例处置', '判例类型：①资质过期→机构换发证书后补证，或由资质有效机构复检；②项目超范围→换授权范围匹配机构复检；③结论与数据矛盾→原机构书面说明+数据复核，重大矛盾安排复检；④批次不符→追溯在售批次并换样复检', '每类判例给出处置路径与时限'],
 ['REPT-09', '处置时限与跟踪', '存疑报告建立跟踪台账，复检/补证结果回填归档；采信·不合格报告即日启动下架/召回评估与供应商整改；复检确认不合格后48h内完成下架处置', '处置清单≥6项含时限'],
 ['REPT-10', '数据口径', '限值判定含等号（≥/≤）；菌落等计数限值单位CFU/g；定性项目（承重/安全扣/走线）按通过/不通过判定；报告结论仅为待复核对象，不直接采信', '全部数字可由附件01~05独立复算'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 22, 96, 34]); wrap_all(ws, 4)

ws2 = wb.create_sheet('四级结论与判例类型')
ws2.append(['结论级别', '定义', '处置']); style_header(ws2, 1, 3)
for a, b, c in [
 ['A 采信·合格', '机构资质有效+要素齐全+批号在售+数据判定合格+报告结论一致', '维持合格结论归档'],
 ['B 采信·不合格', '机构资质有效+要素齐全+批号在售+数据判定不合格+报告结论一致', '即日下架在售+召回评估+供应商整改'],
 ['C 存疑·须复核', '任一采信条件不满足（资质/要素/批次/结论一致性）', '按判例类型补证/复检/书面说明后重核'],
 ['D 不予采信', '要素严重缺失/查无此报告/机构无任何有效资质', '报告作废，不得作为抽检依据'],
]:
    ws2.append([a, b, c])
autowidth(ws2, [16, 62, 52]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('适用标准限值表')
write_title(ws3, '附件01 适用标准限值表（由附件04检测项目去重生成，判定方式le/ge/range/nd/qual）', 6)
ws3.append([])
hdr3 = ['品类', '适用标准', '检测项目', '限值口径', '判定方式', '检测方法']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
seen = set()
for rid in sorted(ITEMS):
    cat = RD[rid][2]
    for it in ITEMS[rid]:
        key = (cat, it[0], it[2], str(it[3]), it[1])
        if key in seen:
            continue
        seen.add(key)
        op_code = {'le': '实测值≤限值', 'ge': '实测值≥限值', 'range': '实测值在区间内',
                   'nd': '不得检出', 'qual': '定性判定'}[it[2]]
        parts = it[1].split(' ')
        std = (parts[0] + ' ' + parts[1]) if parts[0].startswith('GB') and len(parts) > 1 else parts[0]
        ws3.append([cat, std, it[0], limit_str(it), op_code, it[1]])
autowidth(ws3, [8, 22, 24, 30, 16, 52]); wrap_all(ws3, 4)
wb.save(os.path.join(ATT, '附件01_抽检报告核验规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 待核验抽检报告清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '抽检报告清单'
write_title(ws, '棉朵BloomBaby · 附件02 待核验抽检报告清单（10份，抽样日%s~%s，核验基准日%s）' % (SAMPLE_D1, SAMPLE_D2, BASE), 11)
ws.append([])
hdr = ['报告号', '产品', '品类', '检测机构', '报告编号', '签发日期', '抽样点/渠道', '样品批号', '报告结论', '结论理由', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NOTE = {
 'R-02': '机构JG-B CMA已于2026-02-28到期，签发日2026-03-02系过期后签发；报告缺授权签字人',
 'R-03': '报告判不合格但理由「菌落总数超限值」与实测26000≤30000存疑',
 'R-04': '蛋白质实测11.2低于限值12.0，报告却判合格',
 'R-06': '机构JG-B CMA已于2026-02-28到期',
 'R-08': '机构JG-C授权范围不含婴儿纸尿裤；批号NB20251230-L2已退市；报告缺抽样见证人',
}
for rid, prod, cat, ag, no, iss, sp, batch, concl, reason in REPORTS:
    ws.append([rid, prod, cat, ag, no, iss, sp, batch, concl, reason, NOTE.get(rid, '')])
autowidth(ws, [8, 24, 8, 8, 16, 11, 24, 14, 8, 34, 52]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('清单口径', '本表为市场抽检送检的10份第三方检验报告（R-01~R-10），覆盖7个销售渠道、7个品类、10个样品批号'),
 ('报告结论口径', '「报告结论」为检测机构自带判定（合格/不合格），仅为待复核对象，不直接采信；须与附件04数据判定比对'),
 ('机构口径', '机构代码JG-A~JG-D对应附件03资质台账；资质有效性以核验基准日2026-03-06判定'),
 ('抽样口径', '抽样点/渠道与批号对应关系见附件05抽样点与在售批次台账'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_待核验抽检报告清单.xlsx')); print('att02 done')

# ============================================================
# 附件03 检测机构资质台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '机构资质台账'
write_title(ws, '棉朵BloomBaby · 附件03 检测机构资质台账（4家，核验基准日%s）' % BASE, 10)
ws.append([])
hdr = ['机构代码', '机构名称', '地址', 'CMA证书编号', '发证机关', 'CMA有效期至', 'CNAS证书编号', 'CNAS有效期至', 'CMA授权检测范围', '承接报告']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
AG_REPORTS = {k: [] for k in AGENCIES}
for rid, prod, cat, ag, no, iss, sp, batch, concl, reason in REPORTS:
    AG_REPORTS[ag].append(rid)
for code, ag in AGENCIES.items():
    cma_state = '有效' if BASE <= ag['cma_exp'] else '已过期'
    cna_state = '有效' if BASE <= ag['cna_exp'] else '已过期'
    ws.append([code, ag['name'], ag['addr'], ag['cma_no'], ag['cma_org'],
               '%s（%s）' % (ag['cma_exp'], cma_state), ag['cna_no'],
               '%s（%s）' % (ag['cna_exp'], cna_state), ag['scope'],
               '/'.join(sorted(AG_REPORTS[code]))])
autowidth(ws, [9, 30, 30, 15, 11, 18, 12, 18, 56, 16]); wrap_all(ws, 4)

ws2 = wb.create_sheet('范围匹配核验')
write_title(ws2, '附件03 受检品类与机构授权范围匹配核验（品类×机构）', 6)
ws2.append([])
hdr2 = ['报告号', '品类', '机构', 'CMA授权范围含品类', 'CNAS认可范围含品类', '范围判定']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for rid, prod, cat, ag, no, iss, sp, batch, concl, reason in REPORTS:
    in_scope = cat in AGENCIES[ag]['scope_cat']
    ws2.append([rid, cat, ag, '是' if in_scope else '否', '是' if in_scope else '否',
                '匹配' if in_scope else '超范围'])
autowidth(ws2, [8, 10, 8, 20, 20, 10]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('资质口径', 'CMA=检验检测机构资质认定（计量认证），为报告采信法定前提；CNAS=实验室认可，为认可范围佐证；两证有效期均以核验基准日%s判定' % BASE),
 ('JG-B过期判例', 'CMA 2021C024-0566有效期至2026-02-28，基准日%s已过期6天→R-02/R-06采信条件不满足；R-02签发日2026-03-02系过期后签发，判例加重；CNAS L08931至2026-08-31仍有效' % BASE),
 ('JG-C超范围判例', 'CMA 2024C033-0120/CNAS L15678均在有效期，但授权范围仅日化产品/纺织服装/建筑材料，不含婴儿纸尿裤（GB/T 28005属婴幼儿卫生用品）→R-08项目超范围'),
 ('范围判定口径', '品类在CMA授权检测范围集合内→匹配；否则→超范围。JG-A/JG-D范围覆盖全部7个受检品类；JG-B覆盖纸尿裤/湿巾/洗护；JG-C覆盖洗护/服装/建材'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_检测机构资质台账.xlsx')); print('att03 done')

# ============================================================
# 附件04 检测报告要素与项目明细
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '报告要素核验'
write_title(ws, '棉朵BloomBaby · 附件04 报告要素核验（10份×13项要素，核验基准日%s）' % BASE, len(ELEMENTS) + 3)
ws.append([])
hdr = ['报告号'] + ELEMENTS + ['缺失项', '要素结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for rid, prod, cat, ag, no, iss, sp, batch, concl, reason in REPORTS:
    miss = elem_missing(rid)
    vals = ['✓' if e not in miss else '✗' for e in ELEMENTS]
    ws.append([rid] + vals + ['、'.join(miss) if miss else '无',
               '齐全' if not miss else '不完整（缺%s项）' % len(miss)])
autowidth(ws, [8] + [10] * len(ELEMENTS) + [16, 16]); wrap_all(ws, 3)

ws2 = wb.create_sheet('检测项目与限值比对')
write_title(ws2, '附件04 检测项目与适用标准限值比对（43项，数据判定合格6/不合格4）', 11)
ws2.append([])
hdr2 = ['报告号', '产品', '品类', '检测项目', '检测方法/标准', '限值口径', '实测值', '单位', '判定', '备注', '报告结论']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for rid in sorted(ITEMS):
    prod, cat = RD[rid][1], RD[rid][2]
    for it in ITEMS[rid]:
        ok = item_pass(it)
        ws2.append([rid, prod, cat, it[0], it[1], limit_str(it), it[4], it[5],
                    '合格' if ok else '不合格', it[6], RD[rid][8]])
autowidth(ws2, [8, 22, 8, 22, 34, 22, 10, 8, 8, 10, 8]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('要素口径', '13项要素缺任一项→要素不完整：R-02缺授权签字人、R-08缺抽样见证人；要素不完整影响采信条件（REPT-02/07）'),
 ('比对口径', 'le=实测≤限值、ge=实测≥限值、range=区间内、nd=不得检出、qual=定性通过；数据判定=全部项目合格→合格，任一不合格→不合格并列明项目'),
 ('数据判定结果', '合格6份（R-01/02/03/05/07/10）；不合格4份（R-04蛋白质、R-06甲醛、R-08吸水倍率、R-09增塑剂）'),
 ('矛盾提示', 'R-03数据合格但报告判不合格；R-04数据不合格但报告判合格——两份均为结论与数据矛盾判例（REPT-05）'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_检测报告要素与项目明细.xlsx')); print('att04 done')

# ============================================================
# 附件05 抽样点渠道与批次台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '抽样点与渠道覆盖'
write_title(ws, '棉朵BloomBaby · 附件05 抽样点与渠道覆盖（抽样日%s~%s，10件样品/7抽样点）' % (SAMPLE_D1, SAMPLE_D2), 7)
ws.append([])
hdr = ['抽样点号', '抽样点', '渠道类型', '抽样日期', '抽样人', '样品数', '对应报告']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for p in SAMPLE_POINTS:
    ws.append(list(p))
autowidth(ws, [10, 30, 12, 12, 8, 9, 16]); wrap_all(ws, 4)

ws2 = wb.create_sheet('在售批次台账')
write_title(ws2, '附件05 在售批次台账（10个SKU，批号状态以%s为准）' % BASE, 5)
ws2.append([])
hdr2 = ['产品', '批号', '销售渠道', '状态', '生产日期']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for prod in sorted(BATCH_LEDGER):
    for b, ch, st, pd in BATCH_LEDGER[prod]:
        ws2.append([prod, b, ch, st, pd])
autowidth(ws2, [26, 16, 26, 8, 12]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('代表性判定口径')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('渠道覆盖', '7个抽样点覆盖电商自营（天猫/京东）、电商平台（拼多多）、线下门店（静安万象城/乐友母婴）、线下连锁（孩子王）、经销渠道（华东经销商）——电商+线下+经销三渠道形态齐备'),
 ('品类覆盖', '7个品类：纸尿裤3件（R-01/02/08）、奶粉2件（R-03/04）、湿巾1件（R-05）、洗护1件（R-06）、辅食1件（R-07）、玩具1件（R-09）、出行1件（R-10）'),
 ('重点品类口径', '纸尿裤3渠道3批次（天猫自营仓/静安门店/经销商）≥2渠道2批次达标；奶粉2渠道2批次（京东/拼多多）达标'),
 ('批号口径', '样品批号须与在售批次台账一致且状态=在售：9份一致；R-08报告批号NB20251230-L2台账状态=已退市（在售批NB20260102-L3）→代表性不成立判例'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_抽样点渠道与批次台账.xlsx')); print('att05 done')

# ============================================================
# deliverable《市场抽检报告核验报告.xlsx》（8 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验总览'
write_title(ws, '棉朵BloomBaby · 市场抽检报告核验报告 · 核验总览（核验基准日%s）' % BASE, 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['待核验对象', '10份抽检报告 + 4家检测机构', '附件02/03，REPT-01', '抽样日2026-02-10~02-11，10件样品'],
 ['四级结论分布', '采信·合格4 / 采信·不合格1 / 存疑·须复核5 / 不予采信0', 'REPT-07', 'R-09采信不合格；R-02/03/04/06/08存疑'],
 ['机构资质核验', 'CMA有效3家（JG-A/JG-C/JG-D）/过期1家（JG-B）；范围匹配3家/超范围1家（JG-C）', 'REPT-03', 'JG-B CMA 2026-02-28到期；JG-C不含纸尿裤'],
 ['要素完整性', '齐全8份 / 不完整2份（R-02缺授权签字人、R-08缺抽样见证人）', 'REPT-02', '13项要素逐份核验'],
 ['检测数据判定', '合格6份 / 不合格4份（43个项目）', 'REPT-04', '不合格：R-04蛋白质、R-06甲醛、R-08吸水倍率、R-09增塑剂'],
 ['结论复核', '一致8份 / 矛盾2份（R-03假阴性、R-04假阳性）', 'REPT-05', '矛盾均列存疑'],
 ['样品代表性', '渠道7个/品类7个/批号10个；批次不符1份（R-08已退市批）', 'REPT-06', '纸尿裤3渠道3批次、奶粉2渠道2批次达标'],
 ['核验结论', '4份维持合格、1份维持不合格（下架+召回评估）、5份存疑待复核/补证', 'REPT-07/08/09', '8项处置含时限'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 62, 22, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('报告要素核验')
write_title(ws, '报告 · 要素完整性核验（10份×13项，要素齐全8/不完整2）', len(ELEMENTS) + 3)
ws.append([])
hdr = ['报告号', '产品', '机构'] + ELEMENTS + ['缺失项', '要素结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for rid, prod, cat, ag, no, iss, sp, batch, concl, reason in REPORTS:
    miss = elem_missing(rid)
    vals = ['✓' if e not in miss else '✗' for e in ELEMENTS]
    ws.append([rid, prod, ag] + vals + ['、'.join(miss) if miss else '无',
               '齐全' if not miss else '不完整'])
autowidth(ws, [8, 22, 8] + [9] * len(ELEMENTS) + [18, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('机构资质核验')
write_title(ws, '报告 · 检测机构资质核验（4家：CMA有效3/过期1，范围匹配3/超范围1）', 8)
ws.append([])
hdr = ['机构', '名称', 'CMA编号/有效期', 'CNAS编号/有效期', 'CMA范围含受检品类', '承接报告', '资质判定', '判例说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for code, ag in AGENCIES.items():
    cma_ok = BASE <= ag['cma_exp']; cna_ok = BASE <= ag['cna_exp']
    cats_used = sorted({RD[k][2] for k in AG_REPORTS[code]})
    scope_ng = [c for c in cats_used if c not in ag['scope_cat']]
    verdict = '有效' if (cma_ok and cna_ok and not scope_ng) else '判例'
    note = {'JG-B': 'CMA已于2026-02-28到期（过期6天），R-02系过期后签发；CNAS仍有效',
            'JG-C': '双证有效但授权范围不含婴儿纸尿裤→R-08超范围',
           }.get(code, '双证有效、范围全覆盖')
    ws.append([code, ag['name'], '%s 至%s' % (ag['cma_no'], ag['cma_exp']),
               '%s 至%s' % (ag['cna_no'], ag['cna_exp']),
               '是（%s）' % '/'.join(cats_used) if not scope_ng else '否（%s不在范围）' % '/'.join(scope_ng),
               '/'.join(sorted(AG_REPORTS[code])), verdict, note])
autowidth(ws, [8, 32, 26, 26, 30, 18, 10, 56]); wrap_all(ws, 4)

ws = wb.create_sheet('检测数据比对')
write_title(ws, '报告 · 检测数据比对（43项：合格39/不合格4，数据判定合格6份/不合格4份）', 9)
ws.append([])
hdr = ['报告号', '产品', '检测项目', '限值口径', '实测值', '判定', '报告结论', '结论复核', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NG_ITEMS = {k: DV[k][1] for k in DV if DV[k][1]}
for rid in sorted(ITEMS):
    for it in ITEMS[rid]:
        ok = item_pass(it)
        contra = DV[rid][0] != RD[rid][8]
        ws.append([rid, RD[rid][1], it[0], limit_str(it), '%s %s' % (it[4], it[5]),
                   '合格' if ok else '不合格', RD[rid][8],
                   '矛盾' if contra else '一致', it[6] or ('不合格项目' if not ok else '')])
autowidth(ws, [8, 22, 22, 26, 14, 8, 8, 8, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('判定结论复核')
write_title(ws, '报告 · 判定结论复核（报告结论vs数据判定：一致8/矛盾2）', 8)
ws.append([])
hdr = ['报告号', '产品', '数据判定', '不合格项目', '报告结论', '结论理由', '复核结果', '判例类型']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for rid in sorted(RD):
    dv, fails = DV[rid]
    contra = dv != RD[rid][8]
    ptype = {'R-03': '结论与数据矛盾（假阴性）', 'R-04': '结论与数据矛盾（假阳性/重大）'}.get(rid, '')
    ws.append([rid, RD[rid][1], dv, '、'.join(fails) if fails else '无',
               RD[rid][8], RD[rid][9], '矛盾' if contra else '一致', ptype])
autowidth(ws, [8, 22, 8, 26, 8, 26, 8, 30]); wrap_all(ws, 4)

ws = wb.create_sheet('样品代表性核验')
write_title(ws, '报告 · 样品代表性核验（7渠道/7品类/10批号，批次不符1份）', 7)
ws.append([])
hdr = ['报告号', '产品', '抽样点/渠道', '样品批号', '渠道覆盖判定', '批号台账判定', '代表性结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
CAT_CH = {}
for rid in sorted(RD):
    cat = RD[rid][2]
    CAT_CH.setdefault(cat, set()).add(RD[rid][6])
for rid in sorted(RD):
    cat = RD[rid][2]
    ch_n = len(CAT_CH[cat])
    cat_ok = ch_n >= 2 if cat in ('纸尿裤', '奶粉') else True
    b_ok, b_note = BATCH[rid]
    rep = '成立' if (cat_ok and b_ok) else '不成立'
    ws.append([rid, RD[rid][1], RD[rid][6], RD[rid][7],
               '%s（%d渠道）' % ('达标' if cat_ok else '不足', ch_n),
               '一致（在售）' if b_ok else '不符', rep])
autowidth(ws, [8, 22, 26, 16, 16, 26, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('真实性判例与处置')
write_title(ws, '报告 · 真实性判例与处置清单（存疑5份/8项处置）', 5)
ws.append([])
ws.append(['序号', '报告/判例', '判例类型与依据', '处置动作', '时限']); style_header(ws, ws.max_row, 5)
ACTIONS = [
 ('1', 'R-02（JG-B过期+缺签字）', '资质过期判例：CMA 2026-02-28到期且系过期后签发；要素缺授权签字人', 'JG-B换发CMA后补证，或由JG-A/JG-D复检确认数据合格结论', '2026-03-20'),
 ('2', 'R-06（JG-B过期+甲醛超标）', '资质过期判例+数据不合格待确认', '由有效机构复检甲醛项目；确认不合格后48h内下架+供应商整改', '复检后48h'),
 ('3', 'R-03（结论矛盾）', '结论与数据矛盾：数据5项合格判不合格，理由「菌落超限值」与实测26000≤30000矛盾', 'JG-A出具书面说明；数据复核确认合格后更正报告结论', '2026-03-18'),
 ('4', 'R-04（结论矛盾·重大）', '结论与数据矛盾：蛋白质11.2<12.0判合格', 'JG-D书面说明+安排复检；复检确认不达标→判不合格并启动下架/召回评估', '2026-03-20'),
 ('5', 'R-08（超范围+批次不符+数据不合格）', '项目超范围（JG-C不含纸尿裤）+批号NB20251230-L2已退市+吸水倍率380%<400%', '换JG-A/JG-D复检吸水倍率；追溯经销商在售批NB20260102-L3供货批次', '2026-03-22'),
 ('6', 'R-09（采信·不合格）', '增塑剂0.18%>0.10%数据不合格且JG-A有效、结论一致', '即日下架在售+召回评估+供应商整改', '即日'),
 ('7', '存疑5份跟踪', 'R-02/03/04/06/08复检与补证结果须回填', '建立存疑跟踪台账，复检结果归档', '持续'),
 ('8', '抽样与批号台账修正', 'R-08缺抽样见证人、批号错录已退市批', '更正抽样见证记录与批号台账，归档备查', '2026-03-15'),
]
for a in ACTIONS:
    ws.append(list(a))
ws.append([])
ws.append(['说明项', '内容', '', '', '']); style_header(ws, ws.max_row, 5)
for a, b in [
 ('判例口径', '判例类型=资质过期/项目超范围/结论与数据矛盾/批次不符（REPT-08）；每类判例对应补证/复检/说明/追溯路径'),
 ('复核口径', '存疑报告复检/补证完成后按REPT-07重新判定；复检确认不合格→48h内下架处置（REPT-09）'),
 ('数据来源', '全部数字可由附件01~05按REPT-01~10独立复算'),
]:
    ws.append([a, b, '', '', ''])
autowidth(ws, [7, 24, 56, 56, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('口径说明')
write_title(ws, '报告 · 口径说明', 2)
ws.append([])
ws.append(['说明项', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('核验口径', '基准日%s；CMA/CNAS有效期以基准日判定（含等号）；受检品类须在CMA授权范围；报告要素13项缺一即不完整' % BASE),
 ('数据口径', 'le=实测≤限值、ge=实测≥限值、range=区间内、nd=不得检出、qual=定性通过；数据判定=全部项目合格→合格'),
 ('结论口径', '报告自带结论仅为待复核对象；数据判定≠报告结论→矛盾判例；四级结论=采信·合格/采信·不合格/存疑·须复核/不予采信'),
 ('代表性口径', '重点品类（纸尿裤/奶粉）渠道≥2、批次≥2；样品批号须与在售批次台账一致且状态=在售'),
 ('数据来源', '全部数字可由附件01~05按REPT-01~10独立复算'),
]:
    ws.append([a, b])
autowidth(ws, [14, 110]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '市场抽检报告核验报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE, sample_dates=[SAMPLE_D1, SAMPLE_D2], send_date=SEND,
    report_n=len(REPORTS), agency_n=len(AGENCIES), item_n=ITEM_N,
    channel_n=len({RD[r][6] for r in RD}), cat_n=len({RD[r][2] for r in RD}),
    concl_level={c: dict(n=len(concl_count[c]), reports=concl_count[c]) for c in CONCL_LEVELS},
    data_verdict={k: dict(verdict=DV[k][0], fail_items=DV[k][1]) for k in DV},
    report_conclusion={k: RD[k][8] for k in RD},
    contradictions=CONTRA_LIST,
    elem_missing={k: elem_missing(k) for k in RD if elem_missing(k)},
    inst={k: dict(ok=INST[k][0], reasons=INST[k][1]) for k in INST},
    batch={k: dict(ok=BATCH[k][0], note=BATCH[k][1]) for k in BATCH},
    agency_reports={k: sorted(v) for k, v in AG_REPORTS.items()},
    agency_cma={k: dict(no=v['cma_no'], exp=v['cma_exp'], ok=BASE <= v['cma_exp']) for k, v in AGENCIES.items()},
    agency_cna={k: dict(no=v['cna_no'], exp=v['cna_exp'], ok=BASE <= v['cna_exp']) for k, v in AGENCIES.items()},
    sample_points=[list(p) for p in SAMPLE_POINTS],
    batch_ledger={k: [list(x) for x in v] for k, v in BATCH_LEDGER.items()},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
