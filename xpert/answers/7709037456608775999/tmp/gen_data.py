#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037456608775999 商品质量标准工作流 > 识别商品质量风险（P1，meta_hit=true）
场景：棉朵BloomBaby 品质中心 2026年Q1常规期供应商质量风险评估（年度常规评估，
  非大促专项；与同 s3 姊妹题 T2 大促前高危品类专项差异化）。
  基准日 2026-03-31，评估窗口 2025-04~2026-03 共12个月。
  覆盖候选/存量全量供应商：来料批次不良率+客诉率+体系审核分+资质完备度+整改及时率
  五维指标 → 高/中/低/观察 四级评级 + 数据不足/排除处置判例 → 《供应商质量风险评估表》。
输入：附件01供应商主数据与供货范围、附件02来料检验与质量整改月度记录、
  附件03客诉与供货销量月度记录、附件04体系审核与资质有效性记录、
  附件05供应商质量风险评估规则QR-001~009。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有评级数字由本脚本按QR规则实际计算，保证可复算。
"""
import json, os, sys, random
from datetime import date
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp', 'package_template'))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
ATT = os.path.join(BASE_DIR, 'attachments'); DEL = os.path.join(BASE_DIR, 'deliverables'); TMP = os.path.join(BASE_DIR, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

BASE_DATE = '2026-03-31'                       # 评估基准日
MONTHS = ['2025-04','2025-05','2025-06','2025-07','2025-08','2025-09',
          '2025-10','2025-11','2025-12','2026-01','2026-02','2026-03']

# ============ 1. SKU主数据（28个，含已退出/暂停供应商SKU） ============
# sku, name, 一级类目, 二级类目, supplier, 状态
SKU = [
 ('DB-NB01','日用纸尿裤NB码','消耗品','纸尿裤','SP-01','正常'),
 ('DB-NB02','夜用纸尿裤NB+码','消耗品','纸尿裤','SP-01','正常'),
 ('DB-LP01','拉拉裤NB码','消耗品','纸尿裤','SP-01','正常'),
 ('NF-PN1','婴幼儿配方奶粉1段','喂养','奶粉','SP-02','正常'),
 ('NF-PN3','配方奶粉3段','喂养','奶粉','SP-02','正常'),
 ('NF-RF1','婴儿米粉','喂养','辅食','SP-02','正常'),
 ('FC-HM1','胡萝卜泥辅食','喂养','辅食','SP-03','正常'),
 ('FC-PG1','苹果泥辅食','喂养','辅食','SP-03','正常'),
 ('XH-WS1','婴儿洗发沐浴露','洗护','洗护','SP-04','正常'),
 ('XH-HG1','护臀膏50ml','洗护','护肤','SP-04','正常'),
 ('WJ-JM1','早教积木100pcs','玩具','益智玩具','SP-05','正常'),
 ('WJ-GT1','婴儿感统球60cm','玩具','感统玩具','SP-05','正常'),
 ('CX-YC1','轻便婴儿车','出行','婴儿车','SP-06','正常'),
 ('CX-YS1','婴儿车雨罩','配件','雨具','SP-06','正常'),
 ('YF-PN2','儿童配方奶粉2段','喂养','奶粉','SP-07','正常'),
 ('YF-PN4','儿童配方奶粉4段','喂养','奶粉','SP-07','正常'),
 ('YF-NP1','防胀气奶瓶250ml','喂养','奶瓶','SP-07','正常'),
 ('JJ-BP1','婴儿床品4件套','家居','床品','SP-08','正常'),
 ('JJ-MT1','护脊婴儿床垫','家居','床垫','SP-08','正常'),
 ('AQ-AZ1','提篮式安全座椅','出行','安全座椅','SP-09','正常'),
 ('AQ-WD1','婴儿体温计额温枪','健康','监测','SP-09','正常'),
 ('JK-WQ1','恒温水壶1.5L','喂养','水具','SP-10','正常'),
 ('JK-NX1','婴儿鼻吸器','健康','护理','SP-10','正常'),
 ('FS-YS1','加厚连体睡衣NB','服饰','服饰','SP-11','正常'),
 ('FL-BZ1','独立包装辅料包','辅料','辅料','SP-12','正常'),
 ('FL-ZB1','纸品包装材料','辅料','包材','SP-12','正常'),
 ('JJ-LC1','老款床围护栏','家居','床品','SP-13','已停售'),
 ('ZB-ZP1','纸品包装辅料','辅料','包材','SP-14','已停供'),
]
SKUS_BY_SUP = {}
for s in SKU: SKUS_BY_SUP.setdefault(s[4], []).append(s[0])

# ============ 2. 供应商主数据（14家：存量10+候选2+已退出1+暂停1） ============
# code,name,品类,合作状态,供货起始月(月份索引,0=2025-04),备注
SUP = [
 ('SP-01','安睡宝纸业','纸尿裤','存量在供',-12,'纸尿裤三大SKU独家供应，合作5年'),
 ('SP-02','初蕴乳业','奶粉','存量在供',-33,'配方奶粉/米粉三SKU，检测报告2025-11到期未更新'),
 ('SP-03','谷语辅食','辅食','存量在供',-24,'果泥类辅食两SKU'),
 ('SP-04','清沐洗护','洗护','存量在供',-30,'洗护两SKU'),
 ('SP-05','乐搭玩具','玩具','存量在供',-22,'玩具两SKU'),
 ('SP-06','远行出行','出行装备','存量在供',-28,'婴儿车/雨罩两SKU'),
 ('SP-07','优选喂养','奶粉/喂养','存量在供',-26,'奶粉两SKU+奶瓶，奶粉为高危品类'),
 ('SP-08','棉眠家居','家居床品','存量在供',-20,'床品/床垫两SKU'),
 ('SP-09','安心安全','安全座椅','存量在供',-27,'安全座椅/监测两SKU，体系认证2026-02到期未更新'),
 ('SP-10','康伴健康','健康监测','存量在供',-15,'水具/护理两SKU'),
 ('SP-11','新晨服饰','服饰','候选导入',6,'2025-10起试产供货连体睡衣，来料记录仅6个月'),
 ('SP-12','试产辅料','辅料包材','候选导入',0,'2025-04起试产供货辅料包材，最近体系审核2024-06已超12个月'),
 ('SP-13','退役家居','家居','已退出',None,'2025-11退出供货，不再评估'),
 ('SP-14','暂停纸品','纸品辅料','暂停合作',None,'2026-02起因质量整改暂停合作，不参与本期评估'),
]
SUP_MAP = {s[0]: s for s in SUP}

# ============ 3. 来料检验与整改月度参数 ============
# 每供应商：月批次区间 / 不合格率目标 / 月整改应办区间 / 逾期笔数(月索引→笔数)
INSP = {
 'SP-01': dict(batch=(30,40), fail=0.060, rc=(0,2), od=3),              # 逾期3/应办12→及时率75%高
 'SP-02': dict(batch=(18,26), fail=0.040, rc=(0,2), od=2),              # 逾期2/应办11→81.8%中
 'SP-03': dict(batch=(12,18), fail=0.020, rc=(0,1), od=0),              # 逾期0→100%低
 'SP-04': dict(batch=(16,22), fail=0.025, rc=(0,1), od=0),              # 逾期0→低
 'SP-05': dict(batch=(18,26), fail=0.035, rc=(0,2), od=1),              # 逾期1/应办8→87.5%中
 'SP-06': dict(batch=(22,30), fail=0.075, rc=(0,2), od=1),              # 逾期1/应办9→88.9%中
 'SP-07': dict(batch=(26,36), fail=0.056, rc=(0,2), od=3),             # 逾期3/应办10→70%高
 'SP-08': dict(batch=(14,20), fail=0.018, rc=(0,2), od=1),              # 逾期1/应办20→95%低(边界)
 'SP-09': dict(batch=(12,18), fail=0.022, rc=(0,1), od=0),              # 逾期0→低
 'SP-10': dict(batch=(10,15), fail=0.020, rc=(0,1), od=0),              # 逾期0→低
 'SP-11': dict(batch=(4,8),  fail=0.030, rc=(0,1), od=0),               # 试产6个月
 'SP-12': dict(batch=(8,14), fail=0.020, rc=(0,1), od=0),               # 试产12个月
}
# 整改应办总笔数（按月分摊后须等于该值）
RC_TOTAL = {'SP-01':12,'SP-02':11,'SP-03':5,'SP-04':7,'SP-05':8,'SP-06':9,
            'SP-07':10,'SP-08':20,'SP-09':6,'SP-10':4,'SP-11':3,'SP-12':5}
# 质量事件明细（来料不良/客诉升级/审核不符合项），供应商→[(月索引,描述)]
EVENTS = {
 'SP-01': [(1,'2月DB-NB01吸水倍率不达标，整批退运'),(7,'8月DB-LP01外包装破损批量客诉')],
 'SP-02': [(4,'5月NF-PN1冲调性客诉集中，退货18件')],
 'SP-05': [(8,'9月WJ-JM1涂层脱落磕伤客诉')],
 'SP-06': [(3,'4月CX-YC1车架焊点开裂，整批退运')],
 'SP-07': [(5,'6月YF-PN4营养素含量偏差，整批扣货'),(9,'10月YF-NP1瓶身密封圈漏液')],
 'SP-09': [(2,'3月AQ-AZ1安全带卡扣松动，召回整改')],
}

rows_insp = []
sup_idx = 0
for sup in [s[0] for s in SUP if s[3] in ('存量在供', '候选导入')]:
    sup_idx += 1
    srng = random.Random(20260331 + sup_idx * 7919)
    p = INSP[sup]
    start = SUP_MAP[sup][4] if SUP_MAP[sup][4] and SUP_MAP[sup][4] > 0 else 0
    n_months = 12 - start
    ev_list = EVENTS.get(sup, [])
    od_total = p['od']
    # 应办整改按月分摊：均分+尾差后洗牌，合计=RC_TOTAL
    base_rc = RC_TOTAL[sup] // n_months
    extra_rc = RC_TOTAL[sup] % n_months
    rc_month = [base_rc + (1 if j < extra_rc else 0) for j in range(n_months)]
    srng.shuffle(rc_month)
    # 逾期笔数：od_total 笔分配到应办>0的月份（每月至多 min(rc,2) 笔）
    pool = []
    for j in range(n_months):
        pool += [j] * min(rc_month[j], 2)
    srng.shuffle(pool)
    assert od_total <= len(pool), f'{sup}: 逾期{od_total}笔超过可分配月份{len(pool)}'
    od_local = {}
    for j in pool[:od_total]:
        od_local[j] = od_local.get(j, 0) + 1
    for j in range(n_months):
        i = start + j
        m = MONTHS[i]
        b = srng.randint(*p['batch'])
        fr = p['fail'] * srng.uniform(0.9, 1.1)
        if p['fail'] >= 0.05:
            fb = int(round(b * fr))          # 高不良率供应商：月度取整保持稳定
        else:
            fb = sum(1 for _ in range(b) if srng.random() < fr)   # 低不良率：逐批伯努利
        fb = max(0, min(b, fb))
        note = '；'.join(t for (mi, t) in ev_list if mi == i)
        od_cnt = od_local.get(j, 0)
        od_note = f'整改逾期{od_cnt}笔' if od_cnt else ''
        note = '；'.join(x for x in [note, od_note] if x)
        rows_insp.append(dict(sup=sup, month=m, batches=b, fail=fb, inc=0,
                              rc=rc_month[j], od=od_cnt, note=note))

# ============ 4. 供货销量与客诉月度 ============
# 每供应商月销量区间 / 质量客诉率目标 / 非质量客诉率
SALES = {
 'SP-01': dict(sale=(2800,3800), comp=0.0115, nqc=0.0020),
 'SP-02': dict(sale=(1800,2600), comp=0.0030, nqc=0.0015),
 'SP-03': dict(sale=(1200,1800), comp=0.0030, nqc=0.0010),
 'SP-04': dict(sale=(2400,3200), comp=0.0050, nqc=0.0018),
 'SP-05': dict(sale=(1600,2400), comp=0.0035, nqc=0.0012),
 'SP-06': dict(sale=(2000,2800), comp=0.0030, nqc=0.0015),
 'SP-07': dict(sale=(2200,3000), comp=0.0062, nqc=0.0022),
 'SP-08': dict(sale=(1400,2000), comp=0.0028, nqc=0.0010),
 'SP-09': dict(sale=(1000,1500), comp=0.0032, nqc=0.0010),
 'SP-10': dict(sale=(800,1200),  comp=0.0035, nqc=0.0008),
 'SP-11': dict(sale=(150,400),   comp=0.0050, nqc=0.0010),
 'SP-12': dict(sale=(500,900),   comp=0.0030, nqc=0.0010),
}
rows_q = []
sup_idx = 0
for sup in [s[0] for s in SUP if s[3] in ('存量在供', '候选导入')]:
    sup_idx += 1
    qrng = random.Random(20260331 + sup_idx * 104729)
    p = SALES[sup]
    start = SUP_MAP[sup][4] if SUP_MAP[sup][4] and SUP_MAP[sup][4] > 0 else 0
    n_months = 12 - start
    for j in range(n_months):
        i = start + j
        m = MONTHS[i]
        sales = qrng.randint(*p['sale'])
        qc = int(round(sales * p['comp'] * qrng.uniform(0.85, 1.15)))
        nq = int(round(sales * p['nqc'] * qrng.uniform(0.85, 1.15)))
        ret = int(round(sales * qrng.uniform(0.008, 0.025)))   # 质量退货件数(佐证,不分级)
        rows_q.append(dict(sup=sup, month=m, sales=sales, qcomp=qc, nqcomp=nq, qret=ret))

# 客诉典型案例（节选，月度汇总为准）——质量类客诉
CASES = [
 ('XS-2025-0412','SP-01','2025-05','DB-NB01','质量类','尿不湿吸水后渗漏','确认质量问题','已结案',38),
 ('XS-2025-0788','SP-01','2025-09','DB-LP01','质量类','包装破损导致产品受潮','确认质量问题','已结案',12),
 ('XS-2025-1203','SP-07','2025-11','YF-PN4','质量类','冲调结块/营养素含量偏差','确认质量问题','已结案',26),
 ('XS-2025-1355','SP-07','2026-01','YF-NP1','质量类','奶瓶密封圈漏液','确认质量问题','已结案',15),
 ('XS-2025-0917','SP-04','2025-10','XH-HG1','质量类','护臀膏过敏红肿投诉','待检测判定','处理中',8),
 ('XS-2025-0644','SP-06','2025-08','CX-YC1','质量类','车架焊点开裂','确认质量问题','已结案',5),
 ('XS-2025-1589','SP-02','2026-02','NF-PN1','质量类','冲调性发酸客诉','待检测判定','处理中',11),
 ('XS-2025-0330','SP-09','2025-06','AQ-AZ1','质量类','安全带卡扣松动','确认质量问题','已结案',3),
 ('XS-2025-1702','SP-05','2025-12','WJ-JM1','质量类','积木涂层脱落','待检测判定','处理中',6),
 ('XS-2025-0288','SP-03','2025-07','FC-HM1','非质量类','物流破损与尺码建议','非质量问题','已结案',4),
 ('XS-2025-1120','SP-08','2026-01','JJ-BP1','非质量类','色差偏好投诉','非质量问题','已结案',7),
 ('XS-2025-0455','SP-10','2025-08','JK-WQ1','非质量类','使用方法咨询','非质量问题','已结案',2),
]

# ============ 5. 体系审核与资质证书（静态台账） ============
# 审核记录：sup → [(审核完成日,得分,机构,范围)]，取最近一次
AUDIT = {
 'SP-01': [('2025-05-20',85,'中质联合认证CCIC','纸尿裤年度体系审核')],
 'SP-02': [('2025-06-12',82,'华夏认证CTI','奶粉年度体系审核')],
 'SP-03': [('2025-07-08',92,'中质联合认证CCIC','辅食年度体系审核')],
 'SP-04': [('2025-05-30',86,'华夏认证CTI','洗护年度体系审核')],
 'SP-05': [('2025-08-15',91,'中质联合认证CCIC','玩具年度体系审核')],
 'SP-06': [('2025-06-25',84,'华夏认证CTI','出行装备年度体系审核')],
 'SP-07': [('2025-05-10',85,'中质联合认证CCIC','奶粉/喂养年度体系审核')],
 'SP-08': [('2025-09-05',93,'华夏认证CTI','家居年度体系审核')],
 'SP-09': [('2025-04-18',78,'中质联合认证CCIC','安全座椅年度体系审核')],
 'SP-10': [('2025-10-22',90,'华夏认证CTI','健康监测年度体系审核')],
 'SP-11': [('2025-11-28',88,'中质联合认证CCIC','服饰试产体系审核')],
 'SP-12': [('2024-06-15',90,'华夏认证CTI','辅料包材年度体系审核(已超12个月)'),
           ('2023-06-20',91,'华夏认证CTI','辅料包材年度体系审核(历史)')],
 'SP-13': [('2025-03-10',89,'华夏认证CTI','家居年度体系审核(退出前最后一次)')],
 'SP-14': [('2025-12-05',87,'中质联合认证CCIC','纸品辅料审核(暂停前)')],
}
# 资质证书台账：sup → [(证书类型,编号,发证日,有效期至,备注)]；应备4项见QR-006
CERTS = {
 'SP-01': [('营业执照','91330100MA27X****','2020-03-01','长期','正常'),
           ('生产许可或备案凭证','婴幼儿纸尿裤生产备案X-2024-118','2024-01-15','2027-01-14','正常'),
           ('产品质量检测报告(型式检验)','JL-2025-0331','2025-03-10','2026-06-09','有效期内'),
           ('管理体系认证证书','ISO9001-2024-0512','2024-05-12','2027-05-11','有效期内')],
 'SP-02': [('营业执照','91310115MA1K9****','2019-07-22','长期','正常'),
           ('生产许可或备案凭证','婴幼儿配方乳粉生产许可SC-2023-441','2023-09-01','2026-08-31','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2024-1180','2024-11-30','2025-11-29','已过期未更新'),
           ('管理体系认证证书','ISO22000-2024-0333','2024-03-01','2027-02-28','有效期内')],
 'SP-03': [('营业执照','91320594MA1WT****','2021-05-11','长期','正常'),
           ('生产许可或备案凭证','婴幼儿辅食生产备案X-2023-207','2023-06-01','2026-05-31','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0210','2025-02-18','2026-05-17','有效期内'),
           ('管理体系认证证书','ISO9001-2023-0915','2023-09-15','2026-09-14','有效期内')],
 'SP-04': [('营业执照','91310108MA1CN****','2020-11-30','长期','正常'),
           ('生产许可或备案凭证','儿童化妆品备案国妆网备字-2024-5521','2024-04-01','2027-03-31','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0477','2025-04-22','2026-04-21','有效期内'),
           ('管理体系认证证书','ISO9001-2024-0719','2024-07-19','2027-07-18','有效期内')],
 'SP-05': [('营业执照','91330302MA28B****','2021-09-14','长期','正常'),
           ('生产许可或备案凭证','玩具3C认证证书2024-1188','2024-03-15','2027-03-14','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0560','2025-05-30','2026-05-29','有效期内'),
           ('管理体系认证证书','ISO9001-2023-1220','2023-12-20','2026-12-19','临期(90天内)')],
 'SP-06': [('营业执照','91310110MA1GT****','2020-02-18','长期','正常'),
           ('生产许可或备案凭证','婴儿车CCC认证2024-3302','2024-06-01','2027-05-31','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0611','2025-06-05','2026-06-04','有效期内'),
           ('管理体系认证证书','ISO9001-2024-0214','2024-02-14','2027-02-13','有效期内')],
 'SP-07': [('营业执照','91320500MA1H7****','2019-12-05','长期','正常'),
           ('生产许可或备案凭证','婴幼儿配方乳粉生产许可SC-2022-887','2022-11-01','2025-10-31','已过期未更新'),
           ('产品质量检测报告(型式检验)','JL-2025-0399','2025-03-25','2026-02-28','已过期未更新'),
           ('管理体系认证证书','ISO22000-2024-0444','2024-04-10','2027-04-09','有效期内')],
 'SP-08': [('营业执照','91350100MA31C****','2021-03-25','长期','正常'),
           ('生产许可或备案凭证','纺织品备案号GN-2023-7712','2023-08-01','2026-07-31','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0701','2025-07-12','2026-07-11','有效期内'),
           ('管理体系认证证书','ISO9001-2024-1016','2024-10-16','2027-10-15','有效期内')],
 'SP-09': [('营业执照','91320600MA1P5****','2020-06-19','长期','正常'),
           ('生产许可或备案凭证','儿童用品备案号X-2024-309','2024-05-20','2027-05-19','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0288','2025-02-28','2026-05-27','有效期内'),
           ('管理体系认证证书','ISO9001-2023-0815','2023-08-15','2026-02-14','已过期未更新')],
 'SP-10': [('营业执照','91310118MA1N2****','2022-01-10','长期','正常'),
           ('生产许可或备案凭证','医疗器械备案浙20242160****','2024-03-01','2027-02-28','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0833','2025-08-20','2026-08-19','有效期内'),
           ('管理体系认证证书','ISO13485-2024-0555','2024-05-15','2027-05-14','有效期内')],
 'SP-11': [('营业执照','91320211MA28R****','2023-04-18','长期','正常'),
           ('生产许可或备案凭证','婴幼儿服饰备案号苏2025-118','2025-01-10','2027-12-31','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0944','2025-09-15','2026-09-14','有效期内'),
           ('管理体系认证证书','ISO9001-2025-0211','2025-02-11','2028-02-10','有效期内')],
 'SP-12': [('营业执照','91320226MA27K****','2022-08-30','长期','正常'),
           ('生产许可或备案凭证','食品接触材料备案号沪2024-556','2024-02-15','2027-02-14','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0177','2025-01-20','2026-04-15','临期(15天内)'),
           ('管理体系认证证书','ISO9001-2024-1208','2024-12-08','2027-12-07','有效期内')],
 'SP-13': [('营业执照','91350102MA2A8****','2018-05-12','长期','注销'),
           ('生产许可或备案凭证','纺织品备案号GN-2021-3301','2021-04-01','已注销','已失效'),
           ('产品质量检测报告(型式检验)','JL-2024-0912','2024-09-01','2025-08-31','已过期'),
           ('管理体系认证证书','ISO9001-2022-0411','2022-04-11','2025-04-10','已过期')],
 'SP-14': [('营业执照','91320506MA1B6****','2019-10-23','长期','暂停合作-证照冻结核查中'),
           ('生产许可或备案凭证','纸品包装备案号苏2023-664','2023-07-01','2026-06-30','有效期内'),
           ('产品质量检测报告(型式检验)','JL-2025-0522','2025-05-18','2026-05-17','有效期内'),
           ('管理体系认证证书','ISO9001-2023-0519','2023-05-19','2026-05-18','有效期内')],
}
REQUIRED_CERTS = ['营业执照','生产许可或备案凭证','产品质量检测报告(型式检验)','管理体系认证证书']
BASE_D = '2026-03-31'

def cert_valid(expiry, status):
    """证书有效=有效期至>=基准日 且 状态备注不含'已过期/已失效/已注销'。"""
    if any(k in status for k in ('已过期','已失效','已注销','冻结')):
        return False
    return expiry >= BASE_D

# ============ 6. 风险判定引擎（QR-001~009） ============
def dim_insp(r):
    """D1 来料不良率：不合格批次/来料批次；月数<10→数据不足；≥5%高/3~5%中/<3%低"""
    if r['months'] < 10:
        return '数据不足', None
    v = r['fail'] / r['batches'] if r['batches'] else 0
    g = '高' if v >= 0.05 else ('中' if v >= 0.03 else '低')
    return g, v

def dim_comp(r):
    """D2 客诉率=质量客诉件数/供货销量件数×100%；≥0.8%高/0.4~0.8%中/<0.4%低；无销量→数据不足"""
    if r['qsales'] == 0:
        return '数据不足', None
    v = r['qcomp'] / r['qsales'] * 100
    g = '高' if v >= 0.8 else ('中' if v >= 0.4 else '低')
    return g, v

def dim_audit(r):
    """D3 审核分=最近一次体系审核得分；<80高/80~90(含90)中/>90低；审核距基准日>12个月→数据不足"""
    if r['audit'] is None:
        return '数据不足', None
    a = r['audit'][1]
    g = '高' if a < 80 else ('中' if a <= 90 else '低')
    return g, a

def dim_cert(r):
    """D4 资质完备度=有效证书数/应备4项；<75%高/75~<100%中/=100%低"""
    v = r['cert_ok'] / len(REQUIRED_CERTS)
    g = '高' if v < 0.75 else ('中' if v < 1.0 else '低')
    return g, v

def dim_rc(r):
    """D5 整改及时率=按期完成/应办整改=1-逾期/应办；<80%高/80~<95%中/≥95%低；应办=0→低"""
    if r['rc'] == 0:
        return '低', 1.0
    v = 1 - r['od'] / r['rc']
    g = '高' if v < 0.80 else ('中' if v < 0.95 else '低')
    return g, v

results = []
for sup in [s[0] for s in SUP]:
    s = SUP_MAP[sup]
    code, name, cat, status, start, note = s
    if status in ('已退出', '暂停合作'):
        results.append(dict(sup=sup, name=name, cat=cat, status=status, disp='排除',
                            reason=f'合作状态={status}(QR-001)'))
        continue
    rs = [r for r in rows_insp if r['sup'] == sup]
    qs = [r for r in rows_q if r['sup'] == sup]
    tb = sum(r['batches'] for r in rs); tf = sum(r['fail'] for r in rs)
    rc_t = sum(r['rc'] for r in rs); od_t = sum(r['od'] for r in rs)
    qsales = sum(r['sales'] for r in qs); qcomp = sum(r['qcomp'] for r in qs)
    nqcomp = sum(r['nqcomp'] for r in qs); qret = sum(r['qret'] for r in qs)
    # 审核：取最近一次完成日，距基准日>365天→数据不足
    audits = AUDIT.get(sup, [])
    audits_sorted = sorted(audits, key=lambda a: a[0], reverse=True)
    audit_latest = audits_sorted[0] if audits_sorted else None
    audit_stale = False
    if audit_latest:
        ad = date.fromisoformat(audit_latest[0])
        bd = date.fromisoformat(BASE_D)
        audit_stale = (bd - ad).days > 365
    # 资质完备度
    certs = CERTS.get(sup, [])
    cert_ok = sum(1 for c in certs if cert_valid(c[3], c[4]))
    agg = dict(sup=sup, name=name, cat=cat, status=status, months=len(rs),
               batches=tb, fail=tf, rc=rc_t, od=od_t,
               qsales=qsales, qcomp=qcomp, nqcomp=nqcomp, qret=qret,
               audit=audit_latest, audit_stale=audit_stale, cert_ok=cert_ok)
    dims = {}
    dims['来料不良率'] = dim_insp(agg)
    dims['客诉率'] = dim_comp(agg)
    dims['审核分'] = ('数据不足', None) if audit_stale else dim_audit(agg)
    dims['资质完备度'] = dim_cert(agg)
    dims['整改及时率'] = dim_rc(agg)
    grades = {k: v[0] for k, v in dims.items()}
    vals = {k: v[1] for k, v in dims.items()}
    n_high = sum(1 for v in grades.values() if v == '高')
    n_mid = sum(1 for v in grades.values() if v == '中')
    n_na = sum(1 for v in grades.values() if v == '数据不足')
    if n_na > 0:
        level = '数据不足'
    elif n_high >= 2:
        level = '高风险'
    elif n_high == 1 or n_mid >= 3:
        level = '中风险'
    elif n_mid >= 1:
        level = '观察'
    else:
        level = '低风险'
    results.append(dict(agg, dims=grades, vals=vals, n_high=n_high, n_mid=n_mid,
                        n_na=n_na, n_obs=n_mid, level=level))

print('=== 五维评级与综合判定 ===')
for r in results:
    if 'level' in r:
        print(f"{r['sup']} {r['name']:<8} {r['level']:5s} 高{r['n_high']}中{r['n_mid']}不足{r['n_na']} | "
              f"不良率={r['vals']['来料不良率'] and round(r['vals']['来料不良率']*100,2)}% "
              f"客诉率={r['vals']['客诉率'] and round(r['vals']['客诉率'],3)}% "
              f"审核={r['vals']['审核分']} 资质={r['vals']['资质完备度'] and round(r['vals']['资质完备度']*100,0)}% "
              f"及时率={r['vals']['整改及时率'] and round(r['vals']['整改及时率']*100,1)}%")
    else:
        print(f"{r['sup']} {r['name']:<8} {r['disp']} {r['reason']}")

lv_count = {}
for r in results:
    if 'level' in r: lv_count[r['level']] = lv_count.get(r['level'], 0) + 1
    else: lv_count['排除'] = lv_count.get('排除', 0) + 1
print('分级统计:', lv_count)

_work = os.path.join(TMP, 'work'); os.makedirs(_work, exist_ok=True)
json.dump(dict(sku=SKU, sup=SUP, rows_insp=rows_insp, rows_q=rows_q, cases=CASES,
               audit=AUDIT, certs=CERTS, results=results, months=MONTHS, base=BASE_D),
          open(os.path.join(_work, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============================================================
# 7. 写 xlsx：5份附件 + 1份交付物
# ============================================================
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
    return hr

# ---- 附件01 供应商主数据与供货范围 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商主数据'
sup_rows = []
for s in SUP:
    code, name, cat, status, start, note = s
    skus = SKUS_BY_SUP.get(code, [])
    start_m = MONTHS[start] if start is not None and start >= 0 else ('2024年前' if start is not None else '—')
    sup_rows.append([code, name, cat, status, start_m, len(skus), '、'.join(skus), note])
sheet(ws, ['供应商编码','供应商名称','主营品类','合作状态','供货起始','供货SKU数','供货SKU清单','备注'],
      sup_rows, [10,14,12,10,10,10,50,40],
      '棉朵BloomBaby · 供应商主数据与供货范围（常规期全量评估）',
      notes=['口径：合作状态=存量在供/候选导入纳入评估；已退出/暂停合作按QR-001排除不评级。',
             '评估基准日2026-03-31；数据窗口2025-04~2026-03共12个月。'])
ws2 = wb.create_sheet('SKU供货映射')
sheet(ws2, ['SKU编码','商品名称','一级类目','二级类目','供应商编码','SKU状态'],
      [[s[0], s[1], s[2], s[3], s[4], s[5]] for s in SKU],
      [10,22,10,12,10,10], 'SKU供货映射表')
wb.save(os.path.join(ATT, '附件01_供应商主数据与供货范围.xlsx'))

# ---- 附件02 来料检验与质量整改月度记录 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '来料检验月度'
insp_rows = []
for r in rows_insp:
    pr = (r['batches'] - r['fail']) / r['batches'] if r['batches'] else 0
    insp_rows.append([r['sup'], r['month'], r['batches'], r['fail'], round(pr * 100, 2),
                      r['rc'], r['rc'] - r['od'], r['od'], r['note']])
sheet(ws, ['供应商编码','月份','来料批次数','不合格批次数','来料合格率%','整改应办笔数','整改按期笔数','整改逾期笔数','事件与逾期说明'],
      insp_rows, [10,10,11,12,12,12,12,12,52],
      '棉朵BloomBaby · 来料检验与质量整改月度记录（2025-04~2026-03）',
      notes=['来料不良率=不合格批次数/来料批次数（12个月汇总，见QR-003）。',
             '整改及时率=按期完成整改笔数/整改应办笔数=1-逾期/应办（见QR-007）。'])
ws2 = wb.create_sheet('质量事件明细')
ev_rows = []
for sup, lst in EVENTS.items():
    for mi, t in lst:
        ev_rows.append([sup, MONTHS[mi], t, '—', '品质中心登记'])
sheet(ws2, ['供应商编码','发生月份','事件描述','涉及SKU','登记人'], ev_rows,
      [10,10,60,10,14], '质量事件明细（来料不良/客诉升级/审核不符合项）')
wb.save(os.path.join(ATT, '附件02_来料检验与质量整改月度记录.xlsx'))

# ---- 附件03 客诉与供货销量月度记录 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供货销量与客诉月度'
q_rows = [[r['sup'], r['month'], r['sales'], r['qcomp'], r['nqcomp'], r['qret'],
           round(r['qcomp'] / r['sales'] * 100, 3) if r['sales'] else 0,
           round(r['qret'] / r['sales'] * 100, 3) if r['sales'] else 0] for r in rows_q]
sheet(ws, ['供应商编码','月份','供货销量(件)','质量类客诉件数','非质量类客诉件数','质量退货件数','质量客诉率%','质量退货率%'],
      q_rows, [10,10,13,15,16,13,12,12],
      '棉朵BloomBaby · 供货销量与客诉月度记录（2025-04~2026-03）',
      notes=['客诉率=质量类客诉件数合计/供货销量件数合计×100%（12个月汇总，见QR-004）。',
             '非质量类客诉（物流/服务/尺码建议等）与质量退货仅作佐证，不计入客诉率分子。'])
ws2 = wb.create_sheet('客诉典型案例')
case_rows = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8]] for c in CASES]
sheet(ws2, ['客诉单号','供应商编码','发生月份','关联SKU','客诉类型','客诉描述','质量判定','处理状态','涉及件数'],
      case_rows, [13,10,10,11,10,34,12,10,10],
      '客诉典型案例（节选，月度汇总表为准）',
      notes=['本表为典型案例节选，不含全部客诉；客诉率以「供货销量与客诉月度」汇总为准。'])
wb.save(os.path.join(ATT, '附件03_客诉与供货销量月度记录.xlsx'))

# ---- 附件04 体系审核与资质有效性记录 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '体系审核记录'
aud_rows = []
for sup in [s[0] for s in SUP]:
    for a in AUDIT.get(sup, []):
        aud_rows.append([sup, a[0], a[1], a[2], a[3]])
sheet(ws, ['供应商编码','审核完成日','审核得分(0-100)','审核机构','审核范围/备注'],
      aud_rows, [10,12,14,20,44],
      '棉朵BloomBaby · 供应商体系审核记录',
      notes=['评级取最近一次审核得分；审核完成日距基准日2026-03-31超过12个月的记"数据不足"（见QR-005）。'])
ws2 = wb.create_sheet('资质证书台账')
cert_rows = []
for sup in [s[0] for s in SUP]:
    for c in CERTS.get(sup, []):
        valid = cert_valid(c[3], c[4])
        cert_rows.append([sup, c[0], c[1], c[2], c[3], '有效' if valid else '无效/过期', c[4]])
sheet(ws2, ['供应商编码','证书类型','证书编号','发证日期','有效期至','核验状态','备注'],
      cert_rows, [10,20,24,12,12,12,30],
      '棉朵BloomBaby · 供应商资质证书台账（基准日2026-03-31核验）',
      notes=['应备资质4项/家：营业执照、生产许可或备案凭证、产品质量检测报告(型式检验)、管理体系认证证书（见QR-006）。',
             '资质完备度=有效证书数/应备4项；有效期至<基准日或状态为已过期/已失效/已注销/冻结均计无效。'])
wb.save(os.path.join(ATT, '附件04_体系审核与资质有效性记录.xlsx'))

# ---- 附件05 评估规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
rules = [
 ['QR-001','评估范围','合作状态=存量在供或候选导入的供应商纳入评估；合作状态=已退出或暂停合作的供应商不评估，标注"排除"及原因'],
 ['QR-002','数据窗口','来料检验/客诉/整改数据窗口=2025-04~2026-03共12个月；审核取最近一次且完成日距基准日2026-03-31≤12个月；资质以基准日核验有效期'],
 ['QR-003','维度1 来料不良率','来料不良率=不合格批次数/来料批次数（窗口内汇总）。不良率≥5.0%→高；3.0%~5.0%→中；<3.0%→低。来料记录月数<10个月的供应商该维度记"数据不足"'],
 ['QR-004','维度2 客诉率','客诉率=质量类客诉件数合计/供货销量件数合计×100%（窗口内汇总）。客诉率≥0.80%→高；0.40%~0.80%→中；<0.40%→低。无供货销量记录的供应商该维度记"数据不足"；非质量类客诉与质量退货不计入分子'],
 ['QR-005','维度3 审核分','最近一次体系审核得分：<80→高；80~90(含90)→中；>90→低。审核完成日距基准日超过12个月或无审核记录的供应商该维度记"数据不足"'],
 ['QR-006','维度4 资质完备度','资质完备度=有效证书数/应备资质数(4项)。<75%→高；75%~<100%→中；=100%→低。应备资质=营业执照、生产许可或备案凭证、产品质量检测报告(型式检验)、管理体系认证证书；有效期至<基准日或状态为已过期/已失效/已注销/冻结均计无效'],
 ['QR-007','维度5 整改及时率','整改及时率=按期完成整改笔数/整改应办笔数=1-逾期笔数/应办笔数。<80%→高；80%~<95%→中；≥95%→低；应办=0笔时记"低"'],
 ['QR-008','综合判定','任一维度"数据不足"→供应商评级=数据不足。高风险维度≥2个→高风险；高风险维度=1个或中风险维度≥3个→中风险；中风险维度1~2个→观察；其余→低风险'],
 ['QR-009','输出要求','交付物须覆盖全部14家供应商（含排除项），每家给出5维评级、综合等级、关键证据数值与管控建议；百分比须标注分母'],
]
sheet(ws, ['规则编号','规则项','规则内容'], rules, [10,18,110],
      '棉朵BloomBaby · 供应商质量风险评估规则（QR-001~009）')
ws2 = wb.create_sheet('指标口径字典')
dic = [
 ['来料不良率','附件02','不合格批次数/来料批次数，窗口内12个月汇总；月度合格率=(批次数-不合格批次数)/批次数'],
 ['客诉率','附件03','质量类客诉件数合计/供货销量件数合计×100%；非质量类与质量退货不计入'],
 ['审核分','附件04','最近一次体系审核得分(0-100)；完成日距基准日>12个月记数据不足'],
 ['资质完备度','附件04','有效证书数/应备4项；基准日2026-03-31核验有效期'],
 ['整改及时率','附件02','按期完成整改笔数/应办整改笔数；应办=0记低'],
 ['评估窗口','附件02/03','2025-04~2026-03共12个月；候选供应商按实际供货月数计'],
 ['排除口径','附件01','合作状态=已退出或暂停合作→排除，不评级'],
]
sheet(ws2, ['指标','数据来源','口径说明'], dic, [16,10,96], '指标口径字典')
wb.save(os.path.join(ATT, '附件05_供应商质量风险评估规则.xlsx'))

# ---- 交付物 供应商质量风险评估表 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商风险总览'
res_map = {r['sup']: r for r in results if 'level' in r}
ov_rows = []
for r in results:
    if 'disp' in r:
        ov_rows.append([r['sup'], r.get('name',''), r.get('cat',''), r.get('status',''),
                        '—','—','—','—','—','—','排除','—',
                        f"{r.get('status','')}，按QR-001不参与评估"])
        continue
    d = r['dims']; v = r['vals']
    ov_rows.append([r['sup'], r['name'], r['cat'], r['status'],
        f"{v['来料不良率']*100:.2f}%" if v['来料不良率'] is not None else '数据不足',
        f"{v['客诉率']:.3f}%" if v['客诉率'] is not None else '数据不足',
        f"{v['审核分']}分" if v['审核分'] is not None else '数据不足',
        f"{v['资质完备度']*100:.0f}%({r['cert_ok']}/4)" if v['资质完备度'] is not None else '—',
        f"{v['整改及时率']*100:.1f}%({r['rc']-r['od']}/{r['rc']})" if v['整改及时率'] is not None else '—',
        f"高{r['n_high']}/中{r['n_mid']}/不足{r['n_na']}", r['level'],
        '、'.join(k for k, g in d.items() if g == '高') or '无高风险维度',
        '见分维度明细'])
sheet(ws, ['供应商编码','供应商名称','主营品类','合作状态','来料不良率','客诉率','审核分','资质完备度','整改及时率','维度分布(高/中/不足)','综合评级','高风险维度','处置建议'],
      ov_rows, [10,14,12,10,12,10,10,14,16,14,10,26,10],
      '棉朵BloomBaby · 供应商质量风险评估表（常规期全量评估）',
      notes=['基准日2026-03-31；数据窗口2025-04~2026-03；规则依据附件05 QR-001~009。',
             '来料不良率=不合格批次/来料批次；客诉率=质量类客诉件数/供货销量件数×100%；资质完备度=有效证书数/4；整改及时率=按期完成/应办整改。'])
# 风险等级底色
try:
    from openpyxl.styles import PatternFill
    HDR = {'高风险': PatternFill('solid', fgColor='F8CBAD'), '中风险': PatternFill('solid', fgColor='FFF2CC'),
           '观察': PatternFill('solid', fgColor='E2EFDA'), '低风险': PatternFill('solid', fgColor='DDEBF7'),
           '数据不足': PatternFill('solid', fgColor='EDEDED'), '排除': PatternFill('solid', fgColor='D9D9D9')}
    for i, row in enumerate(ov_rows, 6):
        lv = row[10]
        if lv in HDR:
            for j in range(1, 14): ws.cell(i, j).fill = HDR[lv]
except Exception:
    pass
ws2 = wb.create_sheet('分维度评估明细')
d_rows = []
for r in results:
    if 'disp' in r: continue
    d = r['dims']; v = r['vals']
    d_rows.append([r['sup'],
        d['来料不良率'], f"{v['来料不良率']*100:.2f}%({r['fail']}/{r['batches']}批)" if v['来料不良率'] is not None else f"—(仅{r['months']}个月记录)",
        d['客诉率'], f"{v['客诉率']:.3f}%({r['qcomp']}/{r['qsales']}件)" if v['客诉率'] is not None else '—',
        d['审核分'], f"{v['审核分']}分({r['audit'][0] if r['audit'] else '—'})" if v['审核分'] is not None else '—(审核超12个月)',
        d['资质完备度'], f"{r['cert_ok']}/4={v['资质完备度']*100:.0f}%",
        d['整改及时率'], f"{v['整改及时率']*100:.1f}%({r['rc']-r['od']}/{r['rc']}笔)",
        r['level'], '、'.join(k for k, g in d.items() if g == '高') or '无高风险维度'])
sheet(ws2, ['供应商编码','来料不良率评级','来料不良率值','客诉率评级','客诉率值','审核分评级','审核分值','资质完备度评级','资质完备度值','整改及时率评级','整改及时率值','综合评级','高风险维度'],
      d_rows, [10,12,24,10,22,10,20,14,14,14,20,10,24],
      '分维度评估明细（5维评级+底层数值）')
ws3 = wb.create_sheet('风险统计汇总')
lv_count = {}
for r in results:
    if 'level' in r: lv_count[r['level']] = lv_count.get(r['level'], 0) + 1
    else: lv_count['排除'] = lv_count.get('排除', 0) + 1
sum_rows = [['评估供应商总数', len(results)],
            ['高风险', lv_count.get('高风险', 0)], ['中风险', lv_count.get('中风险', 0)],
            ['观察', lv_count.get('观察', 0)], ['低风险', lv_count.get('低风险', 0)],
            ['数据不足', lv_count.get('数据不足', 0)], ['排除(已退出/暂停)', lv_count.get('排除', 0)]]
sheet(ws3, ['统计项', '数值'], sum_rows, [26, 60], '风险统计汇总')
wb.save(os.path.join(DEL, '供应商质量风险评估表.xlsx'))
print('xlsx written:', sorted(os.listdir(ATT)), sorted(os.listdir(DEL)))

# ============ 8. stats.json ============
stats = dict(
    base_date=BASE_D, window=f'{MONTHS[0]}~{MONTHS[-1]}', months=MONTHS,
    supplier_total=len(SUP),
    status_counts={st: sum(1 for s in SUP if s[3] == st) for st in ('存量在供','候选导入','已退出','暂停合作')},
    level_counts=lv_count,
    suppliers={},
)
for r in results:
    if 'level' in r:
        stats['suppliers'][r['sup']] = dict(
            name=r['name'], cat=r['cat'], status=r['status'], level=r['level'],
            insp_months=r['months'], batches=r['batches'], fail=r['fail'],
            defect_rate=round(r['fail']/r['batches'], 5) if r['batches'] else None,
            qsales=r['qsales'], qcomp=r['qcomp'], qcomp_rate=round(r['qcomp']/r['qsales']*100, 4) if r['qsales'] else None,
            nqcomp=r['nqcomp'], qret=r['qret'],
            audit=r['audit'], audit_stale=r['audit_stale'], cert_ok=r['cert_ok'],
            rc=r['rc'], od=r['od'], ontime_rate=round(1-r['od']/r['rc'], 4) if r['rc'] else 1.0,
            dims=r['dims'], n_high=r['n_high'], n_mid=r['n_mid'], n_na=r['n_na'])
    else:
        stats['suppliers'][r['sup']] = dict(name=r.get('name'), cat=r.get('cat'),
            status=r.get('status'), disp=r['disp'], reason=r['reason'])
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
