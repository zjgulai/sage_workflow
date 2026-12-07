#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056912866463542 · 零售损耗与防损工作流/调查商品损耗原因
场景：棉朵BloomBaby供应链与财务中心，2025-11-01双11启动日，Q3财务盘点发现
2025-07-01~10-31全渠道库存损耗超年度预算，启动损耗原因专项调查。
产出 attachments(6份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave44'))
import wave44_common as WC
from wave44_common import style_sheet, TITLE_FONT, NOTE_FONT, HDR_FILL, HDR_FONT, THIN, WRAP, SKU_ECON, SKU_NAME, SKU_COST, SKU_CAT1, SKU_CAT2, PERISHABLE, LOCS, STORE_LOCS, WH_LOCS, LOSS_CATS, LOSS_CAT_NAME, r2, BASE_DATE, INV_START, INV_END
from openpyxl import Workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

rng = random.Random(20251101)
D0 = date(2025, 7, 1); D1 = date(2025, 10, 31)

def rand_date():
    return D0 + timedelta(days=rng.randint(0, (D1 - D0).days))

def sku_cost(s): return SKU_COST[s]
def sku_name(s): return SKU_NAME[s]
def amt(qty, cost): return r2(qty * cost)

# SKU 池（按损耗易发性加权）
BIG_FRAGILE = ['BB-1000','BB-1100','CS-200','MB-300','CM-90','FM-02','TK-100','SW-60','NP-01','BS-4P']
MID = ['HT-01','PT-03','SW-01','TP-02','TK-Xmas','CM-Winter','BB-Rain','SC-250','BF-250']
CONSUME = ['NB-DB01','NB-DB02','NB-Pull','FW-80','BS-300','CM-50','MP-60','BF-150']
ALL_SKU = BIG_FRAGILE + MID + CONSUME

def pick_sku(pool=None, weights=None):
    pool = pool or ALL_SKU
    return rng.choices(pool, weights=weights, k=1)[0] if weights else rng.choice(pool)

# ============ 附件02 损耗台账生成 ============
# 记录: (seq, date, loc, sku, qty, cat, desc, status)
# cat ∈ L1/L2/L4/L5/L7/待核实 ; L3退货损耗走附件03、L6盘点差异走附件01
LEDGER = []
_seq = [0]
def add_ledger(d, loc, sku, qty, cat, desc, status='已处理'):
    _seq[0] += 1
    c = SKU_COST[sku]
    LEDGER.append(dict(no=f'LS-2025-{_seq[0]:04d}', date=d.isoformat(), loc=loc, sku=sku,
                       name=SKU_NAME[sku], qty=qty, cost=c, amount=amt(qty, c),
                       cat=cat, desc=desc, status=status))

# --- L1 运输破损（~34条，金额大头在大件） ---
L1_DESC = {
 'BB-1000': '干线运输途中外箱受潮变形，{n}辆婴儿车支架压弯报废',
 'BB-1100': '尾程派送车辆颠簸致{n}台双人婴儿车轮组断裂报废',
 'CS-200': 'FBA美西收货开箱发现{n}件安全座椅外壳运输压痕报废',
 'MB-300': '干线换装时托盘倾斜，{n}个新生儿提篮篷布撕裂报废',
 'CM-90': 'FBA欧洲收货{n}张护脊床垫外包装破损内件受潮报废',
 'FM-02': '墨西哥海外仓收货{n}台辅食机电源线运输挤压报废',
 'TK-100': '干线运输{n}盒早教积木外箱破损，抽检内件受潮报废',
 'SW-60': 'FBA美西收货{n}个感统球充气阀运输损坏报废',
 'NP-01': '干线运输{n}个床围护栏连接件运输断裂报废',
 'BS-4P': '尾程配送{n}套床品4件套外箱淋雨受潮报废',
}
for i in range(40):
    sku = pick_sku(BIG_FRAGILE + ['BF-150','SC-250'])
    qty = rng.randint(1, 5) if SKU_COST[sku] >= 15 else rng.randint(3, 15)
    d = rand_date()
    loc = rng.choices(LOCS, weights=[15,30,25,15,8,7])[0]
    add_ledger(d, loc, sku, qty, 'L1', L1_DESC.get(sku, '运输途中包装破损{n}件报废'.format(n='{n}')).format(n=qty))
# 整托盘/整批次大额运输破损（单条≥$1,000专项说明案例）
add_ledger(date(2025,8,19), 'FBA美西', 'BB-1100', 8, 'L1', '整托盘8台双人婴儿车干线运输颠簸致轮组断裂报废')
add_ledger(date(2025,10,9), 'FBA欧洲', 'BB-1000', 12, 'L1', '整柜12辆轻便婴儿车尾程配送车辆急刹致车架报废')

# --- L2 仓储破损（~40条） ---
L2_DESC = {
 'BB-1000': '杭州仓叉车作业碰撞货架，{n}辆婴儿车车架变形报废',
 'BB-1100': 'FBA美西拣货台操作失误致{n}台婴儿车折叠机构卡死报废',
 'CS-200': '上海体验店陈列搬运时{n}件安全座椅底座磕碰报废',
 'MB-300': '成都体验店盘点翻检{n}个提篮提手断裂报废',
 'CM-90': '杭州仓高位货架倒塌事故{n}张床垫受压变形报废',
 'FM-02': 'FBA欧洲拣货打包{n}台辅食机刀片组件摔落报废',
 'TK-100': '杭州仓分拣线传送带卡滞{n}盒积木盒体压裂报废',
 'SW-60': '墨西哥海外仓人工搬运{n}个感统球表面划伤报废',
 'NP-01': 'FBA美西上架作业{n}个护栏立柱弯曲报废',
 'BS-4P': '成都体验店顾客试用不当致{n}套床品缝线崩裂报废',
}
for i in range(46):
    sku = pick_sku(BIG_FRAGILE + ['HT-01','PT-03','SW-01'])
    qty = rng.randint(1, 4) if SKU_COST[sku] >= 15 else rng.randint(3, 12)
    d = rand_date()
    loc = rng.choices(LOCS, weights=[30,25,15,10,12,8])[0]
    add_ledger(d, loc, sku, qty, 'L2', L2_DESC.get(sku, '仓内操作破损{n}件报废').format(n=qty))
add_ledger(date(2025,9,27), '杭州仓', 'CM-90', 10, 'L2', '月度高位货架巡检发现货架立柱变形致10张护脊床垫受压报废')

# --- L4 效期报废（~15条，耗材大数量） ---
L4_SKU = ['NB-DB01','NB-DB02','NB-Pull','FW-80','BS-300','CM-50']
L4_DESC = {
 'NB-DB01': '纸尿裤日用NB批次{b}生产日期超36个月效期，报废{n}包',
 'NB-DB02': '纸尿裤夜用NB+批次{b}效期至2025-09-30未售完，报废{n}包',
 'NB-Pull': '拉拉裤NB临期清库批次{b}效期不足30天，报废{n}包',
 'FW-80': '湿巾FW-80批次{b}效期至2025-08-15，报废{n}包',
 'BS-300': '洗发沐浴BS-300批次{b}效期至2025-09-10，报废{n}瓶',
 'CM-50': '护臀膏CM-50批次{b}效期至2025-10-05，报废{n}支',
}
for i in range(14):
    sku = rng.choice(L4_SKU)
    qty = rng.choice([40, 60, 90, 120, 160, 220])
    d = rand_date()
    loc = rng.choices(LOCS, weights=[25,20,15,10,20,10])[0]
    batch = f'B{rng.randint(2409, 2510)}'
    add_ledger(d, loc, sku, qty, 'L4', L4_DESC[sku].format(b=batch, n=qty))

# --- L5 盗损丢失（~12条，门店为主+仓库失窃） ---
L5_ITEMS = [('上海体验店','BB-1000',1,'展示样品婴儿车失窃'),('上海体验店','FW-80',8,'货架湿巾被盗'),
            ('成都体验店','CS-200',1,'展示样品安全座椅失窃'),('成都体验店','CM-50',12,'货架护臀膏被盗'),
            ('成都体验店','SW-60',2,'感统球样品失窃'),('上海体验店','TK-100',5,'早教积木被盗'),
            ('杭州仓','NB-DB02',20,'夜间失窃高值样品货品'),('墨西哥海外仓','FM-02',2,'短少核查后确认失窃'),
            ('FBA欧洲','BS-4P',6,'仓内失窃床品'),('上海体验店','TP-02',4,'体温计被盗'),
            ('成都体验店','BB-1100',3,'展示区双人婴儿车被盗'),('杭州仓','TK-100',40,'夜间失窃积木整箱40盒'),('上海体验店','BB-1000',2,'展示婴儿车被盗未遂后失踪'),('墨西哥海外仓','CM-90',4,'短少核查确认失窃床垫'),('成都体验店','FM-02',3,'试用区辅食机被盗'),('上海体验店','CM-Winter',15,'货架加厚睡衣被盗')]
for i in range(16):
    loc, sku, qty, desc = L5_ITEMS[i % len(L5_ITEMS)]
    d = rand_date()
    add_ledger(d, loc, sku, qty, 'L5', f'{desc}（{SKU_NAME[sku]}{sku}×{qty}）')

# --- L7 系统与操作差错（~16条，小额） ---
L7_DESC = [
 'ERP重复推送出库单导致系统库存多扣{n}件湿巾，实物无缺失，已冲回调整',
 '单据录入错误：入库数量误录多{n}件，盘点时冲正',
 '条码打印参数错误致{n}件商品标签重复生成，非实物损失已冲回',
 '系统批次属性同步失败，{n}件商品批次信息重建',
 '退货入库扫码重复登记{n}件，实物核对无误后冲正',
 '移库单未审核导致账面虚增{n}件，补审核后冲正',
 '采购价格维护错误致成本波动差异{n}件已调整',
 '门店POS录入数量错误{n}件，日结冲正',
]
for i in range(16):
    sku = pick_sku(CONSUME + ['MP-60','SC-250','BF-150'])
    qty = rng.randint(2, 10)
    d = rand_date()
    loc = rng.choice(LOCS)
    desc = L7_DESC[i % len(L7_DESC)].format(n=qty)
    add_ledger(d, loc, sku, qty, 'L7', desc, status='已冲回/已调整')

# --- 待核实（~10条，须按事件摘要归入正式七类） ---
# 第三轮口径切换：DC-10 按"事件摘要关键词"字面归类——摘要无对应关键词者一律
# "无法判定→L7并备注"，不再借助 DC-04 效期SKU清单/实物性质做语义化判定。
# 受影响：LS-0141(顾客损坏)/LS-0142(温控异常)/LS-0143(在库破损)/LS-0145(外箱破损待确认)。
PENDING = [
 ('FBA美西', 'FBA美西收货时外箱淋湿，{n}只防胀气奶瓶BF-150瓶身受潮报废', 'BF-150', 'L1', 4),
 ('杭州仓', '杭州仓高层货架巡检发现{n}盒早教积木TK-100受潮霉变报废', 'TK-100', 'L2', 6),
 ('成都体验店', '成都体验店闭店巡查发现货架上{n}瓶护臀膏CM-50失踪，经调监控确认外部人员顺手牵羊', 'CM-50', 'L5', 10),
 ('杭州仓', '纸尿裤NB-Pull批次{b}效期至2025-11-20，滞销未售部分按效期规则报废{n}包', 'NB-Pull', 'L4', 80),
 ('FBA欧洲', '干线运输车辆急刹致{n}个感统球SW-60包装内衬移位球体磨损报废', 'SW-60', 'L1', 5),
 ('上海体验店', '上海体验店试用区婴儿床围护栏NP-01被顾客损坏{n}个，无法修复报废', 'NP-01', 'L7', 2),
 ('墨西哥海外仓', '墨西哥海外仓温控异常致{n}瓶二类洗发沐浴BS-300乳液分层报废', 'BS-300', 'L7', 60),
 ('FBA欧洲', 'FBA欧洲退货预备区发现{n}套床品BS-4P外包装在库期间破损报废', 'BS-4P', 'L7', 3),
 ('杭州仓', '系统升级期间{n}件隔尿床笠MP-60库存同步中断，事后核对实物无缺失', 'MP-60', 'L7', 15),
 ('杭州仓', '杭州仓月度盘点前临时抽查发现{n}包湿巾FW-80外箱破损待确认责任方', 'FW-80', 'L7', 12),
]
# DC-10 逐条归类依据（与 PENDING 同序；关键词命中或"无法判定→L7并备注"）
PENDING_BASIS = [
 '摘要含"收货"→L1', '摘要含"货架"→L2', '摘要含失踪/顺手牵羊（盗窃特征）→L5',
 '摘要含"效期"→L4', '摘要含"干线运输"→L1',
 '摘要无对应关键词→无法判定，按DC-10归L7并备注（"顾客损坏"非表列关键词）',
 '摘要仅"温控异常"无效期/保质期关键词（SKU属DC-04效期清单属规则外推断）→无法判定，归L7并备注',
 '摘要"在库破损"未含运输/收货/干线破损语境→无法判定，归L7并备注',
 '摘要含"系统/同步"→L7',
 '摘要"外箱破损待确认"未含运输/收货/干线破损语境→无法判定，归L7并备注',
]
for i, (loc, desc, sku, real_cat, qty) in enumerate(PENDING):
    d = rand_date()
    add_ledger(d, loc, sku, qty, '待核实', desc.format(n=qty, b=f'B{rng.randint(2409,2510)}'))

# 归类映射（供 derived / golden 使用）
PENDING_MAP = {LEDGER[-10+i]['no']: PENDING[i][3] for i in range(10)}

# ============ 附件03 退货明细生成 ============
CHANNELS_W = [('Amazon US',30),('Amazon DE',20),('Amazon UK',10),('Shopify独立站',15),('TikTok Shop US',15),('MercadoLibre MX',10)]
REASON_W = [('不想要了',30),('尺码不合',18),('质量问题',15),('拍错',10),('描述不符',10),('运输破损',10),('效期问题',7)]
RET_SKU_POOL = ALL_SKU
# 验货分级按退货原因倾向 + SKU价值
GRADE_W = {'不想要了': {'A':50,'B':35,'C':15}, '尺码不合': {'A':55,'B':38,'C':7},
           '质量问题': {'A':20,'B':45,'C':35}, '拍错': {'A':62,'B':32,'C':6},
           '描述不符': {'A':25,'B':45,'C':30}, '运输破损': {'A':10,'B':30,'C':60},
           '效期问题': {'A':8,'B':17,'C':75}}
GRADE_COEF = {'A': 0.0, 'B': 0.5, 'C': 1.0}
GRADE_ACTION = {'A': ('回架销售','可二次销售'), 'B': ('翻新销售','折价处理'), 'C': ('报废销毁','报废处理')}
RETURNS = []
_rseq = [0]
RET_BUYERS = [f'B-{rng.randint(10000,99999)}' for _ in range(28)]
RET_SKU_W = BIG_FRAGILE*3 + MID*2 + CONSUME*1 + L4_SKU
for i in range(240):
    _rseq[0] += 1
    ch = rng.choices([c for c,_ in CHANNELS_W], weights=[w for _,w in CHANNELS_W])[0]
    reason = rng.choices([r for r,_ in REASON_W], weights=[w for _,w in REASON_W])[0]
    # SKU：大件退货率略高（开箱后不想要），耗材多为质量/效期
    if reason == '效期问题':
        sku = rng.choice(L4_SKU)
    elif reason == '运输破损':
        sku = rng.choice(BIG_FRAGILE)
    elif reason in ('质量问题','描述不符'):
        sku = rng.choice(BIG_FRAGILE + MID)
    else:
        sku = pick_sku(RET_SKU_W)
    qty = rng.choice([1,1,1,2,2,3,3,4,6,8]) if SKU_COST[sku] < 15 else rng.choice([1,1,1,2,2,3])
    cost = SKU_COST[sku]; price = SKU_ECON[sku]['price']
    gw = GRADE_W[reason]
    grade = rng.choices(['A','B','C'], weights=[gw['A'],gw['B'],gw['C']])[0]
    loss = r2(qty * cost * GRADE_COEF[grade])
    refund = r2(qty * price)   # 退货退款按零售价×数量（口径见规则）
    act, disp = GRADE_ACTION[grade]
    d = rand_date()
    buyer = rng.choice(RET_BUYERS)
    RETURNS.append(dict(rma=f'RMA-2025-{_rseq[0]:04d}', date=d.isoformat(), ch=ch, sku=sku,
                        name=SKU_NAME[sku], qty=qty, cost=cost, refund=refund,
                        reason=reason, grade=grade, action=act, disposition=disp,
                        loss=loss, buyer=buyer))

# ============ 附件01 盘点差异表生成 ============
COUNTS = []
_cseq = [0]
# 每个地点盘点若干SKU
for loc in LOCS:
    n_sku = rng.randint(6, 9)
    skus = rng.sample(ALL_SKU, n_sku)
    for s in skus:
        _cseq[0] += 1
        cost = SKU_COST[s]
        # 账面量按成本分层：高值SKU库存少、低值SKU库存多
        if cost >= 50:   book = rng.randint(8, 90)
        elif cost >= 15: book = rng.randint(20, 220)
        else:            book = rng.randint(80, 900)
        # 差异分布：~40%非零；非零中 70%盘亏；盘亏件数上限=账面4%且≤15件
        u = rng.random()
        if u < 0.40:
            diff = 0; direction = '无差异'
        elif u < 0.72:  # 盘亏
            diff = -rng.randint(1, max(2, min(15, int(book * 0.04))))
            direction = '盘亏'
        else:           # 盘盈
            diff = rng.randint(1, 10)
            direction = '盘盈'
        phys = book + diff
        cost = SKU_COST[s]
        loss_amt = r2(-diff * cost) if diff < 0 else 0.0
        status = '已查明' if abs(diff) <= 3 or rng.random() < 0.7 else '待查明'
        d = date(2025, 10, rng.randint(8, 31))
        COUNTS.append(dict(no=f'PD-2025-{_cseq[0]:03d}', date=d.isoformat(), loc=loc, sku=s,
                           name=SKU_NAME[s], book=book, phys=phys, diff=diff,
                           direction=direction, cost=cost, loss=loss_amt, status=status))
# 两条典型大额盘亏（待查明状态，供调查跟进）
for loc, s, diff in [('杭州仓','MB-300',-18),('FBA美西','NB-DB02',-30),('上海体验店','BB-1000',-6)]:
    _cseq[0] += 1
    book = {'MB-300': 60, 'NB-DB02': 420, 'BB-1000': 40}[s]
    phys = book + diff
    d = date(2025, 10, rng.randint(20, 31))
    cost = SKU_COST[s]
    COUNTS.append(dict(no=f'PD-2025-{_cseq[0]:03d}', date=d.isoformat(), loc=loc, sku=s,
                       name=SKU_NAME[s], book=book, phys=phys, diff=diff,
                       direction='盘亏', cost=cost, loss=r2(-diff*cost), status='待查明'))
COUNTS.sort(key=lambda x: x['no'])

# ============ 附件04 事件记录生成 ============
EVENTS = [
 ('EV-2025-001','2025-07-08','成都体验店','盗窃报告',86.0,'闭店后监控时段缺失，次日发现展示婴儿车BB-1000失窃，报案登记','已结案','关联LS记录：成都店L5盗损'),
 ('EV-2025-002','2025-07-19','杭州仓','设备故障',0.0,'3号叉车液压异常，停用检修2天，作业改人工','已修复','影响L2破损率短期上升'),
 ('EV-2025-003','2025-08-02','FBA美西','收货差异',412.0,'8月首批FBA补货收货，系统应收142件实收138件，差异4件大件未查明','待索赔','关联L1运输破损索赔批次'),
 ('EV-2025-004','2025-08-15','上海体验店','安全巡检',0.0,'月度安全巡检：消防通道堆货清理，监控覆盖盲区2处已整改','已整改','门店防损基础项'),
 ('EV-2025-005','2025-08-27','杭州仓','盘点异常',96.0,'月度全盘抽查发现NB-DB02账实差异20包，初步定位为移库单漏审','已查明','关联L6盘点差异（已冲回部分）'),
 ('EV-2025-006','2025-09-06','墨西哥海外仓','设备故障',0.0,'仓库除湿机故障48小时，环境湿度超标','已修复','期间BS-300报废批次与此相关'),
 ('EV-2025-007','2025-09-14','成都体验店','盗窃报告',45.0,'营业时段试用区CM-50护臀膏被顺走，收银台未拦截','已结案','关联L5盗损'),
 ('EV-2025-008','2025-09-22','FBA欧洲','收货差异',268.0,'欧洲站补货收货BS-4P床品实收少3套，外箱破损','已索赔','关联L1运输破损'),
 ('EV-2025-009','2025-10-05','上海体验店','退货异常',0.0,'单买家7天内3次退货均为A可二售级，退货运费争议','处理中','退货滥用线索，移交退货防损专项'),
 ('EV-2025-010','2025-10-11','杭州仓','盘点异常',210.0,'双11备货前专项盘点，BB-1000账实差异2台，监控排查为叉车碰撞未上报','已查明','关联L2仓储破损补登记'),
 ('EV-2025-011','2025-10-18','成都体验店','安全巡检',0.0,'巡检发现试用区无监控覆盖，建议加装','待采购','门店防损改进项'),
 ('EV-2025-012','2025-10-25','FBA美西','收货差异',158.0,'大促前最后一批补货收货，TK-100实收少4盒','索赔中','关联L1运输破损'),
 ('EV-2025-013','2025-10-28','上海体验店','盗窃报告',0.0,'夜间入室未遂，玻璃门被撬痕迹，未得手','已结案','门店安全风险提示'),
 ('EV-2025-014','2025-10-30','杭州仓','盘点异常',0.0,'月末盘点启动，重点SKU全盘中','进行中','双11期间盘点计划'),
]
EVENTS = [dict(no=e[0], date=e[1], loc=e[2], etype=e[3], amt=e[4], desc=e[5], status=e[6], link=e[7]) for e in EVENTS]

# ============ 附件05 销售成本月度汇总 ============
# 月份 × 渠道 已售商品成本USD（财务口径：销量×采购成本）
COGS = {
 '2025-07': {'Amazon US': 68000, 'Amazon EU': 46000, 'Shopify独立站': 28000, 'TikTok Shop': 33000, 'MercadoLibre MX': 16000},
 '2025-08': {'Amazon US': 64000, 'Amazon EU': 43000, 'Shopify独立站': 26000, 'TikTok Shop': 30000, 'MercadoLibre MX': 14000},
 '2025-09': {'Amazon US': 73000, 'Amazon EU': 50000, 'Shopify独立站': 31000, 'TikTok Shop': 37000, 'MercadoLibre MX': 18000},
 '2025-10': {'Amazon US': 79000, 'Amazon EU': 54000, 'Shopify独立站': 35000, 'TikTok Shop': 41000, 'MercadoLibre MX': 19000},
}
MONTHS = ['2025-07','2025-08','2025-09','2025-10']
CHS = ['Amazon US','Amazon EU','Shopify独立站','TikTok Shop','MercadoLibre MX']
TOTAL_COGS = sum(sum(v.values()) for v in COGS.values())

# ============ 汇总计算（derived） ============
# 台账分类汇总（待核实按 PENDING_MAP 归入正式类）
ledger_by_cat = {}
ledger_pending = []
for r in LEDGER:
    cat = PENDING_MAP.get(r['no'], r['cat']) if r['cat'] == '待核实' else r['cat']
    if r['cat'] == '待核实':
        ledger_pending.append((r['no'], cat))
    ledger_by_cat[cat] = ledger_by_cat.get(cat, 0) + r['amount']
ledger_total = sum(ledger_by_cat.values())
ledger_n = len(LEDGER)

ret_total = sum(r['loss'] for r in RETURNS)
ret_n = len(RETURNS)
ret_grade = {}
for r in RETURNS:
    ret_grade[r['grade']] = ret_grade.get(r['grade'], 0) + r['loss']
ret_grade_n = {}
for r in RETURNS:
    ret_grade_n[r['grade']] = ret_grade_n.get(r['grade'], 0) + r['qty']
count_loss = sum(c['loss'] for c in COUNTS)
count_n = len(COUNTS)
count_loss_rows = [c for c in COUNTS if c['loss'] > 0]
count_gain_rows = [c for c in COUNTS if c['diff'] > 0]

total_loss = ledger_total + ret_total + count_loss
total_loss_rate = total_loss / TOTAL_COGS
cat_all = {k: ledger_by_cat.get(k, 0) for k in ['L1','L2','L4','L5','L7']}
cat_all['L3'] = ret_total
cat_all['L6'] = count_loss
# 分仓（台账+退货按渠道无仓信息→退货损耗单列渠道维度；盘点按仓）
loc_loss = {}
for r in LEDGER:
    cat = PENDING_MAP.get(r['no'], r['cat']) if r['cat'] == '待核实' else r['cat']
    loc_loss[r['loc']] = loc_loss.get(r['loc'], 0) + r['amount']
for c in COUNTS:
    loc_loss[c['loc']] = loc_loss.get(c['loc'], 0) + c['loss']
# 退货损耗按渠道统计
ret_by_ch = {}
for r in RETURNS:
    ret_by_ch[r['ch']] = ret_by_ch.get(r['ch'], 0) + r['loss']
# TOP SKU（全口径：台账+退货+盘点）
sku_loss = {}
sku_loss_n = {}
for r in LEDGER:
    cat = PENDING_MAP.get(r['no'], r['cat']) if r['cat'] == '待核实' else r['cat']
    sku_loss[r['sku']] = sku_loss.get(r['sku'], 0) + r['amount']
    sku_loss_n[r['sku']] = sku_loss_n.get(r['sku'], 0) + r['qty']
for r in RETURNS:
    sku_loss[r['sku']] = sku_loss.get(r['sku'], 0) + r['loss']
    sku_loss_n[r['sku']] = sku_loss_n.get(r['sku'], 0) + r['qty']
for c in COUNTS:
    sku_loss[c['sku']] = sku_loss.get(c['sku'], 0) + c['loss']
    sku_loss_n[c['sku']] = sku_loss_n.get(c['sku'], 0) + (-c['diff'] if c['diff'] < 0 else 0)
top_sku = sorted(sku_loss.items(), key=lambda x: -x[1])[:10]
# 异常SKU（单SKU损耗金额占其对应销售成本——简化口径：损耗金额>=$1,000 或占总损耗>3%标记）
anomaly_sku = [s for s, v in sku_loss.items() if v >= 1500]
# 大额事件（台账单条≥$1,000）
big_events = [r for r in LEDGER if r['amount'] >= 1000]
# 退货原因分布（按损耗金额）
ret_reason_loss = {}
for r in RETURNS:
    ret_reason_loss[r['reason']] = ret_reason_loss.get(r['reason'], 0) + r['loss']
# 月度损耗（台账按月+退货按月+盘点按月）
def month_of(d): return d[:7]
month_loss = {}
for r in LEDGER:
    cat = PENDING_MAP.get(r['no'], r['cat']) if r['cat'] == '待核实' else r['cat']
    m = month_of(r['date']); month_loss[m] = month_loss.get(m, 0) + r['amount']
for r in RETURNS:
    m = month_of(r['date']); month_loss[m] = month_loss.get(m, 0) + r['loss']
for c in COUNTS:
    m = month_of(c['date']); month_loss[m] = month_loss.get(m, 0) + c['loss']
month_cogs = {m: sum(v.values()) for m, v in COGS.items()}
month_rate = {m: month_loss.get(m, 0) / month_cogs[m] for m in MONTHS}

derived = dict(
    ledger_total=ledger_total, ledger_n=ledger_n, ret_total=ret_total, ret_n=ret_n,
    count_loss=count_loss, count_n=len(COUNTS), count_loss_rows=len(count_loss_rows),
    count_gain_rows=len(count_gain_rows), total_loss=total_loss, total_cogs=TOTAL_COGS,
    total_rate=total_loss_rate, cat_all=cat_all, loc_loss=loc_loss, ret_by_ch=ret_by_ch,
    top_sku=top_sku, sku_loss=sku_loss, anomaly_sku=anomaly_sku, big_events=[(b['no'],b['amount']) for b in big_events],
    ret_grade=ret_grade, ret_grade_n=ret_grade_n, ret_reason_loss=ret_reason_loss,
    month_loss=month_loss, month_cogs=month_cogs, month_rate=month_rate,
    pending_map=PENDING_MAP, pending_n=len(ledger_pending),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 写附件 ============
def save(name, sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for title, (headers, rows, widths, ttitle, notes) in sheets:
        ws = wb.create_sheet(title)
        style_sheet(ws, headers, rows, widths, ttitle, notes=notes)
    wb.save(os.path.join(ATT, name))
    print('saved', name)

# 附件01 盘点差异表
rows1 = [[c['no'], c['date'], c['loc'], c['sku'], c['name'], c['book'], c['phys'], c['diff'],
          c['direction'], c['cost'], c['loss'], c['status']] for c in COUNTS]
save('附件01_库存盘点差异表.xlsx', [
    ('盘点差异', (
        ['盘点单号','盘点日期','仓库/门店','SKU编码','SKU名称','账面库存(件)','实盘库存(件)','差异(件)','差异方向','单位成本USD','盘亏金额USD','差异状态'],
        rows1, [13,11,12,11,18,11,11,10,9,11,12,10],
        '库存盘点差异表（2025-10月循环盘点，基准日2025-11-01）',
        [f'口径：差异件数=实盘-账面；盘亏金额=盘亏件数×单位成本(采购成本USD)；盘盈行不产生损耗，按规则DC-08不冲减损耗；'
         f'共{len(COUNTS)}个SKU×地点盘点记录，其中盘亏{len(count_loss_rows)}条、盘盈{len(count_gain_rows)}条、无差异{len(COUNTS)-len(count_loss_rows)-len(count_gain_rows)}条。']))])

# 附件02 损耗台账
rows2 = [[r['no'], r['date'], r['loc'], r['sku'], r['name'], r['qty'], r['cost'], r['amount'],
          r['cat'], r['desc'], r['status']] for r in sorted(LEDGER, key=lambda x: x['no'])]
save('附件02_库存损耗台账.xlsx', [
    ('损耗台账', (
        ['记录号','日期','地点','SKU编码','SKU名称','数量(件)','单位成本USD','金额USD','损耗类别','事件摘要','处置状态'],
        rows2, [13,11,12,11,18,9,11,11,10,52,10],
        '库存损耗台账（2025-07-01~10-31，实物损耗事件）',
        [f'口径：金额USD=数量×单位成本(采购成本)；损耗类别按规则附件06 DC-01~07归类，'
               f'"待核实"记录须按事件摘要关键词归入正式类别；本台账不含退货损耗(L3，见附件03)与盘点差异(L6，见附件01)。'
               f'共{len(LEDGER)}条记录。']))])

# 附件03 退货明细
rows3 = [[r['rma'], r['date'], r['ch'], r['sku'], r['name'], r['qty'], r['cost'], r['refund'],
          r['reason'], r['grade'], r['action'], r['disposition'], r['loss'], r['buyer']] for r in RETURNS]
save('附件03_退货与验货处置明细.xlsx', [
    ('退货明细', (
        ['RMA号','退货日期','渠道','SKU编码','SKU名称','数量(件)','单位成本USD','退款金额USD','退货原因','验货分级','处置方式','处置说明','退货损耗金额USD','买家ID'],
        rows3, [13,11,15,11,18,9,11,11,10,10,10,12,14,10],
        '退货与验货处置明细（2025-07-01~10-31，RMA口径）',
        [f'口径：退款金额=数量×建议零售价USD；验货分级A=可二次销售/B=需翻新/C=报废销毁；'
               f'退货损耗金额=数量×单位成本×分级系数(A=0/B=50%/C=100%)，系数见规则附件06 DC-13~15；'
               f'共{len(RETURNS)}条RMA明细。']))])

# 附件04 事件记录
rows4 = [[e['no'], e['date'], e['loc'], e['etype'], e['amt'], e['desc'], e['status'], e['link']] for e in EVENTS]
save('附件04_门店与仓库事件记录.xlsx', [
    ('事件记录', (
        ['事件号','日期','地点','事件类型','涉及金额USD','事件描述','处置状态','关联说明'],
        rows4, [12,11,12,11,12,60,10,34],
        '门店与仓库事件记录（2025-07-01~10-31）',
        ['口径：事件记录为损耗调查的辅助证据，涉及金额为事件登记货值(USD)，'
               '不一定等于最终损耗金额；关联说明指向台账/盘点记录或后续专项。']))])

# 附件05 销售成本
rows5 = []
for m in MONTHS:
    for ch in CHS:
        rows5.append([m, ch, COGS[m][ch]])
rows5.append(['合计', '—', TOTAL_COGS])
save('附件05_期间销售成本汇总.xlsx', [
    ('销售成本', (
        ['月份','渠道','已售商品成本USD'],
        rows5, [10,18,16],
        '期间已售商品成本COGS（2025-07~10，财务口径）',
        [f'口径：已售商品成本=当月已售商品×采购成本，按渠道汇总USD；'
               f'损耗率分母=四个月合计{TOTAL_COGS:,}USD，见规则附件06 DC-09。']))])

# 附件06 分类与口径规则
rule_rows = [
 ['DC-01','损耗分类','L1运输破损：承运商干线/尾程运输或平台仓收货环节造成的包装破损报废；含FBA收货破损、海外仓收货破损、干线运输破损','计价=报废数量×采购成本'],
 ['DC-02','损耗分类','L2仓储破损：自有仓/门店内操作（叉车、人工搬运、货架碰撞、盘点翻检）造成破损报废','计价=报废数量×采购成本'],
 ['DC-03','损耗分类','L3退货损耗：RMA退货商品验货分级后无法全额二次销售的损失；A可二售系数0、B需翻新系数50%、C报废销毁系数100%','计价=数量×成本×分级系数'],
 ['DC-04','损耗分类','L4效期报废：有保质期SKU（NB-DB01/NB-DB02/NB-Pull/FW-80/BS-300/CM-50）过期或临期报废销毁','计价=报废数量×采购成本'],
 ['DC-05','损耗分类','L5盗损丢失：门店盗窃、仓库失窃、运输短少经调查未查明责任的丢失','计价=失窃/短少数量×采购成本'],
 ['DC-06','损耗分类','L6盘点差异：账实不符盘亏（实盘<账面），按采购成本计价；盘盈单独列示不冲减损耗','计价=盘亏件数×采购成本'],
 ['DC-07','损耗分类','L7系统与操作差错：系统重复扣减、单据录入错误等非实物损耗差错','计价=差错涉及数量×采购成本（已冲回部分仍计入发生额）'],
 ['DC-08','统计口径','调查期间=2025-07-01~10-31；损耗金额=各类损耗发生额合计（采购成本口径USD）；盘盈不冲减；退货损耗以RMA验货口径为准，台账不含退货类记录','分母与期间以本条为准'],
 ['DC-09','统计口径','损耗率=期间损耗金额合计÷期间已售商品成本COGS合计（附件05）；年度目标损耗率≤1.5%','分母=附件05四个月COGS合计'],
 ['DC-10','统计口径','待核实记录按事件摘要关键词归入正式七类：运输/收货/干线破损→L1；仓内操作/货架/叉车/翻检→L2；效期/保质期→L4；盗窃/失窃/短少→L5；系统/录入/同步→L7；无法判定→L7并备注','优先级：摘要中同时出现多类特征时按实物损失主因归类'],
 ['DC-11','异常阈值','单SKU损耗金额≥$1,500→标记重点核查；单条损耗记录金额≥$1,000→须专项说明','输出报告须列示全部标记项'],
 ['DC-12','异常阈值','单一损耗类别占总损耗≥30%→判定为主因类别；环比口径=当月损耗÷当月COGS','占比=类别金额÷总损耗金额'],
 ['DC-13','退货验货','验货分级A=可二次销售（损耗系数0）、B=需翻新（50%）、C=报废销毁（100%）；分级以仓库验货报告为准','系数适用数量×单位成本'],
 ['DC-14','退货口径','退货损耗金额=Σ(数量×单位成本×分级系数)；退款金额不计入损耗（属收入冲回）','退货原因仅作结构分析，不改变计价'],
 ['DC-15','退货口径','退货渠道以RMA登记渠道为准；跨渠道退货（如Amazon退货寄回独立站仓）按RMA登记渠道统计','—'],
 ['DC-16','盘点口径','盘点差异=实盘-账面；盘亏金额=|差异|×成本计入L6；盘盈单独列示、不冲减损耗、不计入损耗率分子','差异状态=待查明的须在报告中列示'],
 ['DC-17','输出要求','调查报告须包含：损耗分类汇总（金额/占比/超标判定）、分仓分布、TOP损耗SKU、退货损耗结构、事件归因、待核实归类清单、根因结论与整改建议','占比分母=期间损耗总额'],
 ['DC-18','输出要求','全部金额USD、采购成本口径；损耗率保留2位小数百分比；结论须可由附件01~06独立复算','—'],
]
save('附件06_损耗分类与调查口径规则.xlsx', [
    ('规则', (
        ['规则编号','规则类别','规则内容','补充说明'],
        rule_rows, [9,10,80,30],
        '损耗分类与调查口径规则（DC-01~18）',
        ['本附件为损耗调查的唯一口径依据；分类、计价、分母、阈值、输出要求均以本表为准。']))])

# ============ 写交付物 ============
wb = Workbook(); wb.remove(wb.active)
# Sheet1 损耗分类汇总
ws = wb.create_sheet('损耗分类汇总')
hdr = ['损耗类别','类别名称','金额USD','占总损耗','判定']
flag_map = {'L1':'主因·破损类','L2':'主因·破损类','L3':'第二大来源','L4':'效期类主因'}
data = [[k, LOSS_CAT_NAME[k], cat_all.get(k,0), f"{cat_all.get(k,0)/total_loss*100:.1f}%", flag_map.get(k,'')] for k in ['L1','L2','L3','L4','L5','L6','L7']]
data.append(['合计','—',total_loss,'100.0%','—'])
style_sheet(ws, hdr, data, [10,16,14,10,10],
            '损耗分类汇总（2025-07-01~10-31，采购成本USD口径）',
            notes=[f'总损耗金额={total_loss:,.2f}USD；损耗率={total_loss_rate*100:.2f}%（分母=期间已售商品成本COGS {TOTAL_COGS:,}USD，目标≤1.5%，DC-09）；占比分母=期间损耗总额（DC-17）。'])
# Sheet2 分仓损耗分布
ws = wb.create_sheet('分仓损耗分布')
loc_rows = [[l, loc_loss.get(l,0), f"{loc_loss.get(l,0)/total_loss*100:.1f}%"] for l in LOCS]
loc_rows.sort(key=lambda x:-x[1])
loc_rows.append(['小计（不含L3退货损耗）','—','—'])
loc_rows[-1][1] = sum(loc_loss.values()); loc_rows[-1][2]=f"{sum(loc_loss.values())/total_loss*100:.1f}%（占总损耗）"
style_sheet(ws, ['地点','损耗金额USD','占总损耗'], loc_rows, [14,14,12],
            '分仓损耗分布（台账+盘点口径；退货损耗按渠道见退货分析表）',
            notes=['口径：台账损耗按发生地点归集，盘点盘亏按盘点地点归集；退货损耗L3按渠道归集不计入本表，合计列仅含L1/L2/L4/L5/L6/L7。'])
# Sheet3 TOP损耗SKU
ws = wb.create_sheet('TOP损耗SKU')
top_rows = [[i+1, s, SKU_NAME[s], SKU_CAT1[s], round(v,2), sku_loss_n.get(s,0), f"{v/total_loss*100:.1f}%"] for i,(s,v) in enumerate(top_sku)]
style_sheet(ws, ['排名','SKU编码','SKU名称','类目','损耗金额USD','涉及数量(件)','占总损耗'], top_rows, [6,11,20,10,13,14,10],
            'TOP10损耗SKU（2025-07-01~10-31，全口径：台账+退货+盘点）',
            notes=['口径：损耗金额=台账归类金额+退货损耗金额+盘点盘亏金额；占比分母=期间损耗总额。'])
# Sheet4 退货损耗分析
ws = wb.create_sheet('退货损耗分析')
grade_rows = []
for g, label in [('A','A可二次销售'),('B','B需翻新'),('C','C报废销毁')]:
    grade_rows.append([label, ret_grade_n.get(g,0), ret_grade.get(g,0.0), f"{ret_grade.get(g,0.0)/ret_total*100:.1f}%" if ret_total else '0%'])
ch_rows = [[ch, ret_by_ch.get(ch,0), f"{ret_by_ch.get(ch,0)/ret_total*100:.1f}%"] for ch in CHS]
ch_rows.sort(key=lambda x:-x[1])
reason_rows = [[r, ret_reason_loss.get(r,0), f"{ret_reason_loss.get(r,0)/ret_total*100:.1f}%"] for r,_ in REASON_W]
reason_rows.sort(key=lambda x:-x[1])
# 三个小表合一sheet
r = 1
ws.cell(1,1,'退货损耗分析（RMA口径，2025-07-01~10-31）').font = TITLE_FONT
ws.cell(2,1,f'退货损耗合计={ret_total:,.2f}USD，占总损耗{ret_total/total_loss*100:.1f}%（分母=期间损耗总额）；RMA明细{ret_n}条。').font = NOTE_FONT
r = 4
ws.cell(r,1,'①按验货分级').font = HDR_FONT
r += 1
for j,h in enumerate(['验货分级','件数','损耗金额USD','占退货损耗'],1):
    c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
r += 1
for row in grade_rows:
    for j,v in enumerate(row,1):
        c = ws.cell(r,j,v); c.border = THIN
    r += 1
r += 1
ws.cell(r,1,'②按渠道').font = HDR_FONT; r += 1
for j,h in enumerate(['渠道','损耗金额USD','占退货损耗'],1):
    c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
r += 1
for row in ch_rows:
    for j,v in enumerate(row,1):
        c = ws.cell(r,j,v); c.border = THIN
    r += 1
r += 1
ws.cell(r,1,'③按退货原因（损耗金额）').font = HDR_FONT; r += 1
for j,h in enumerate(['退货原因','损耗金额USD','占退货损耗'],1):
    c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
r += 1
for row in reason_rows:
    for j,v in enumerate(row,1):
        c = ws.cell(r,j,v); c.border = THIN
    r += 1
# Sheet5 事件归因与待核实
ws = wb.create_sheet('事件归因与待核实')
pend_rows = [[no, cat, LOSS_CAT_NAME[cat], PENDING_BASIS[i] if i < len(PENDING_BASIS) else '']
             for i,(no,cat) in enumerate(ledger_pending)]
ev_rows = [[e['no'],e['date'],e['loc'],e['etype'],e['amt'],e['desc'],e['status'],e['link']] for e in EVENTS]
# 手动三段式
r = 1
ws.cell(r,1,'待核实损耗记录归类结果（按DC-10规则）').font = TITLE_FONT; r += 2
for j,h in enumerate(['记录号','归入类别','类别名称','归类依据（DC-10）'],1):
    c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
r += 1
for row in pend_rows:
    for j,v in enumerate(row,1):
        c = ws.cell(r,j,v); c.border = THIN
        if j == 4: c.alignment = WRAP
    r += 1
r += 2
ws.cell(r,1,'事件记录归因提示').font = TITLE_FONT; r += 2
for j,h in enumerate(['事件号','日期','地点','事件类型','涉及金额USD','事件描述','处置状态','关联说明'],1):
    c = ws.cell(r,j,h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN
r += 1
for row in ev_rows:
    for j,v in enumerate(row,1):
        c = ws.cell(r,j,v); c.border = THIN; c.alignment = WRAP if j==6 else None
    r += 1
r += 1
ws.cell(r,1,'注：事件记录为辅助证据；FBA收货差异类事件与L1运输破损同源，门店盗窃/巡检类与L5/L2相关。').font = NOTE_FONT
# Sheet6 月度损耗趋势
ws = wb.create_sheet('月度损耗趋势')
m_rows = []
for m in MONTHS:
    ml = month_loss.get(m,0); mc = month_cogs[m]; mr = month_rate[m]
    m_rows.append([m, round(ml,2), mc, f'{mr*100:.2f}%', '超标' if mr > 0.015 else ''])
m_rows.append(['合计', round(total_loss,2), TOTAL_COGS, f'{total_loss_rate*100:.2f}%', '超标'])
style_sheet(ws, ['月份','损耗金额USD','已售商品成本COGS USD','损耗率','判定'], m_rows, [10,14,20,10,8],
            '月度损耗趋势（2025-07~10，采购成本口径）',
            notes=['口径：月度损耗率=当月损耗金额÷当月COGS（DC-09同口径分月计算）；目标≤1.5%/月（年度目标）。'])
# Sheet7 根因结论
ws = wb.create_sheet('根因结论与建议')
root_rows = [
 ['结论1·主因类别','L1运输破损与L2仓储破损合计占总损耗XX%，为最大损耗源；大件（婴儿车/床垫/安全座椅）单位价值高、破损件数少但金额占比最高。'],
]
# 动态生成根因文本
l12 = cat_all.get('L1',0)+cat_all.get('L2',0)
top1, top1v = top_sku[0]
ws_rows = [
 ['调查结论','内容'],
 ['损耗率结论', f'期间损耗率{total_loss_rate*100:.2f}%（{total_loss:,.2f}USD÷COGS {TOTAL_COGS:,}USD），超年度目标1.5%约{(total_loss_rate-0.015)*100:.2f}个百分点，达到专项调查标准。'],
 ['主因类别', f'L1运输破损{cat_all.get("L1",0):,.2f}USD（{cat_all.get("L1",0)/total_loss*100:.1f}%）+L2仓储破损{cat_all.get("L2",0):,.2f}USD（{cat_all.get("L2",0)/total_loss*100:.1f}%）合计占{(cat_all.get("L1",0)+cat_all.get("L2",0))/total_loss*100:.1f}%，为最大损耗源；L3退货损耗{ret_total:,.2f}USD（{ret_total/total_loss*100:.1f}%）为第二大来源。'],
 ['TOP损耗SKU', f'{SKU_NAME[top1]}({top1})损耗{top1v:,.2f}USD居首；TOP10合计占总损耗{sum(v for _,v in top_sku)/total_loss*100:.1f}%。'],
 ['结构性发现', f'退货损耗中C级报废占{ret_grade.get("C",0)/ret_total*100:.1f}%（金额口径），运输破损/质量问题类退货损耗集中；门店盗损事件集中于成都店（EV-2025-001/007/011）。'],
 ['异常标记', f'单SKU损耗≥$1,500共{len(anomaly_sku)}个；单条金额≥$1,000事件{len(big_events)}条；待查明盘点差异{sum(1 for c in COUNTS if c["status"]=="待查明")}条已列入跟进清单。'],
 ['整改建议1', '运输破损：大件SKU外箱加固（护角/气泡柱）、FBA收货开箱视频留证、承运商破损索赔台账化，目标L1损耗降30%。'],
 ['整改建议2', '仓储破损：叉车作业规范复训、货架承重复核、双11高位存储限载，目标L2损耗降25%。'],
 ['整改建议3', '退货损耗：高价值SKU签收需开箱视频、C级报废率纳入验货质检抽查、买家退货率分层管理移交退货防损专项（EV-2025-009线索）。'],
 ['整改建议4', '门店防损：成都店试用区加装监控（EV-2025-011）、上海店夜间门禁联动告警；效期SKU按FEFO出库并设置30天临期预警。'],
 ['整改建议5', '盘点差异：待查明差异逐条核查闭环，盘盈/差错冲回流程SOP化，L7差错类纳入月度系统复盘。'],
]
for row in ws_rows:
    ws.append(row)
ws.column_dimensions['A'].width = 14; ws.column_dimensions['B'].width = 130
for row in ws.iter_rows():
    for c in row:
        c.alignment = WRAP
wb.save(os.path.join(DEL, '商品损耗原因调查报告.xlsx'))
print('saved deliverable')

# 打印关键数字供核对
print('=== derived key numbers ===')
print('ledger_total', ledger_total, 'n', ledger_n)
print('ret_total', ret_total, 'n', ret_n, 'grade', ret_grade)
print('count_loss', count_loss, 'loss_rows', len(count_loss_rows), 'gain_rows', len(count_gain_rows))
print('total_loss', total_loss, 'cogs', TOTAL_COGS, 'rate', total_loss_rate)
print('cat_all', cat_all)
print('loc_loss', loc_loss)
print('ret_by_ch', ret_by_ch)
print('top_sku', top_sku)
print('month_loss', month_loss)
print('month_rate', month_rate)
print('anomaly_sku', anomaly_sku)
print('big_events', [(b['no'], b['amount']) for b in big_events])
print('pending', ledger_pending)
