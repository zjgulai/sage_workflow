#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057543868911423 · 平台招商工作流/分析平台招商供给缺口
场景：朵芽母婴跨境平台 Dooya 招商组，2025-11-01 双11启动日。
Q4（2025-11~12月）平台GMV目标$7,950,000，按12个招商类目拆解，
测算各类目供给缺口、优先级与新商家需求，匹配在审申请池输出招商目标名单。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, math, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
from wave33_common import style_sheet, save_wb, usd
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PLATFORM = '朵芽母婴跨境平台 Dooya'
ASOF = '2025-11-01'
Q4_TARGET_TOTAL = 7_950_000.0          # Q4平台GMV目标（招商政策附件02）
ACHIEVE = 0.6                          # 新商家Q4达产系数（RC-04）
MONTHS = 3                             # Q4=11~12月按3个月测算

# ============ 附件01 类目供给现状 ============
# (code, name, level, merchants, skus, gmv30, mom, season, q4_target, bench_monthly)
CATS = [
 ('CAT-01','纸尿裤耗材','S', 8, 46, 385000, '+12%', 1.4, 1450000, 48000),
 ('CAT-02','喂养用品','S',   6, 32, 230000, '+18%', 1.1, 1050000, 45000),
 ('CAT-03','辅食营养','A',   4, 21, 135000, '+9%',  1.0,  620000, 38000),
 ('CAT-04','婴儿洗护','A',   5, 18,  88000, '+4%',  1.1,  420000, 20000),
 ('CAT-05','床品家居','A',   7, 39, 160000, '-3%',  1.1,  680000, 26000),
 ('CAT-06','出行大件','S',   5, 24, 300000, '+22%', 1.2, 1180000, 62000),
 ('CAT-07','安全座椅','S',   3, 12, 135000, '+15%', 1.1,  560000, 52000),
 ('CAT-08','玩具益智','B',   6, 28, 205000, '+9%',  1.3,  720000, 35000),
 ('CAT-09','童装服饰','B',   5, 22, 105000, '+6%',  1.1,  450000, 24000),
 ('CAT-10','孕产用品','B',   4, 15,  80000, '+4%',  1.0,  360000, 22000),
 ('CAT-11','家居收纳','B',   3, 11,  48000, '+2%',  0.9,  240000, 18000),
 ('CAT-12','母婴综合','C',   6, 20,  58000, '+1%',  1.0,  220000, 12000),
]
CAT = {c[0]: c for c in CATS}
assert abs(sum(c[8] for c in CATS) - Q4_TARGET_TOTAL) < 1, 'Q4目标合计须等于政策目标'

# ============ 缺口测算（RC-01~04） ============
def calc_gap(c):
    code,name,level,mch,sku,gmv30,mom,season,target,bench = c
    pred = round(gmv30 * MONTHS * season, 2)          # 现状Q4预测GMV
    gap = round(target - pred, 2)                      # 缺口GMV（可为负=超额）
    rate = round(gap / target * 100, 1)                # 缺口率%（分母=Q4目标GMV）
    # 优先级 RC-03
    if rate < 0:
        pri = '无需招商(供给超额)'
    elif level == 'S' and rate >= 20 or rate >= 50:
        pri = 'P0'
    elif rate >= 30:
        pri = 'P1'
    elif rate >= 15:
        pri = 'P2'
    else:
        pri = 'P3'
    # 新商家需求 RC-04：ceil(缺口GMV / (月均基准×3×0.6))
    per = bench * MONTHS * ACHIEVE
    need = math.ceil(gap / per) if gap > 0 else 0
    return dict(code=code,name=name,level=level,mch=mch,sku=sku,gmv30=gmv30,mom=mom,
                season=season,pred=pred,target=target,gap=gap,rate=rate,pri=pri,
                bench=bench,per=round(per,2),need=need)
GAPS = [calc_gap(c) for c in CATS]
GAP = {g['code']: g for g in GAPS}
POS_GAPS = [g for g in GAPS if g['gap'] > 0]
TOTAL_GAP = round(sum(g['gap'] for g in POS_GAPS), 2)
TOTAL_SURPLUS = round(-sum(g['gap'] for g in GAPS if g['gap'] < 0), 2)
TOTAL_NEED = sum(g['need'] for g in POS_GAPS)
PRI_COUNT = {}
for g in GAPS: PRI_COUNT[g['pri']] = PRI_COUNT.get(g['pri'],0)+1

# ============ 附件03 商家申请池 ============
# (ap_id, name, cat, status, submit, gmv_m, completeness, exp_y, brands)
# status: 已通过待激活/合同待签/保证金待缴=合格状态；资质审核中=储备不计入
APPS = [
 # CAT-02 喂养用品（缺口291,000 需求4）——4家合格，贡献288,000 覆盖99.0%
 ('AP-2025-001','优哺屋 Youbu','CAT-02','已通过待激活','2025-10-12',46000,95,4,2),
 ('AP-2025-002','奶星人 Naixing','CAT-02','合同待签','2025-10-18',42000,92,3,1),
 ('AP-2025-003','哺恩家 Boun','CAT-02','保证金待缴','2025-10-21',38000,88,5,3),
 ('AP-2025-004','喂养研究所 Feedlab','CAT-02','已通过待激活','2025-10-25',34000,90,2,1),
 ('AP-2025-005','初乳集 Churuli','CAT-02','资质审核中','2025-10-28',40000,76,3,2),
 ('AP-2025-006','宝贝勺 Babespoon','CAT-02','资质审核中','2025-10-30',36000,82,1,1),
 # CAT-03 辅食营养（缺口215,000 需求4）——3家合格，贡献183,600 覆盖85.4%
 ('AP-2025-007','辅食小馆 Fushi','CAT-03','已通过待激活','2025-10-08',40000,96,6,2),
 ('AP-2025-008','谷宝宝谷 Gubao','CAT-03','合同待签','2025-10-15',34000,91,4,1),
 ('AP-2025-009','米小窝 Mixiaowo','CAT-03','保证金待缴','2025-10-22',28000,85,2,1),
 ('AP-2025-010','宝宝辅食研究院 Babyfood','CAT-03','资质审核中','2025-10-27',30000,79,3,2),
 ('AP-2025-011','鲜辅日鲜 Xianfu','CAT-03','保证金待缴','2025-10-30',24000,68,1,1),
 # CAT-04 婴儿洗护（缺口129,600 需求4）——4家合格 覆盖105.6%
 ('AP-2025-012','泡泡小象 Paopao','CAT-04','已通过待激活','2025-10-10',22000,94,5,2),
 ('AP-2025-013','植护宝宝 Zhiho','CAT-04','合同待签','2025-10-16',20000,89,3,1),
 ('AP-2025-014','婴肌研究所 Yingji','CAT-04','保证金待缴','2025-10-19',18000,87,4,2),
 ('AP-2025-015','柔护屋 Rouhu','CAT-04','已通过待激活','2025-10-24',16000,83,2,1),
 ('AP-2025-016','草本婴童 Caoherb','CAT-04','资质审核中','2025-10-29',19000,74,3,1),
 # CAT-05 床品家居（缺口152,000 需求4）——4家合格 覆盖127.9%
 ('AP-2025-017','安睡窝 Anyi','CAT-05','已通过待激活','2025-10-09',30000,93,5,2),
 ('AP-2025-018','云朵家居 Yunduo','CAT-05','合同待签','2025-10-14',28000,90,4,1),
 ('AP-2025-019','婴眠实验室 Mianlab','CAT-05','保证金待缴','2025-10-20',26000,86,3,2),
 ('AP-2025-020','静界床品 Jingjie','CAT-05','已通过待激活','2025-10-26',24000,84,2,1),
 ('AP-2025-021','棉语家居 Manyu','CAT-05','资质审核中','2025-10-31',25000,78,4,1),
 # CAT-06 出行大件（缺口100,000 需求1 P3）——1家合格 覆盖117.0%
 ('AP-2025-022','遛娃神器 Louwa','CAT-06','保证金待缴','2025-10-13',65000,91,6,2),
 ('AP-2025-023','轻行Baby Qingxing','CAT-06','资质审核中','2025-10-23',58000,77,3,1),
 ('AP-2025-024','出行研究所 Chuxing','CAT-06','资质审核中','2025-10-30',52000,80,2,1),
 # CAT-07 安全座椅（缺口114,500 需求2 P0）——2家合格 覆盖161.9%
 ('AP-2025-025','安坐宝 Anzuo','CAT-07','已通过待激活','2025-10-11',55000,95,7,1),
 ('AP-2025-026','童行座椅 Tongxing','CAT-07','合同待签','2025-10-17',48000,89,4,1),
 ('AP-2025-027','座椅实验室 Zuoyi','CAT-07','资质审核中','2025-10-25',50000,75,3,1),
 ('AP-2025-028','护童出行 Hutong','CAT-07','资质审核中','2025-10-31',44000,73,2,1),
 # CAT-09 童装服饰（缺口103,500 需求3）——3家合格 覆盖125.2%
 ('AP-2025-029','小果衣裳 Guoyi','CAT-09','已通过待激活','2025-10-15',26000,92,4,2),
 ('AP-2025-030','童栖 Tongqi','CAT-09','合同待签','2025-10-21',24000,88,3,1),
 ('AP-2025-031','棉朵童装 Mengduo','CAT-09','保证金待缴','2025-10-27',22000,85,2,1),
 ('AP-2025-032','云朵衣橱 Yunduo2','CAT-09','资质审核中','2025-10-30',23000,76,3,1),
 # CAT-10 孕产用品（缺口120,000 需求4）——3家合格 覆盖81.0%
 ('AP-2025-033','孕贝研究所 Yunbei','CAT-10','已通过待激活','2025-10-16',22000,93,5,2),
 ('AP-2025-034','妈咪仓库 Mammy','CAT-10','合同待签','2025-10-22',18000,87,3,1),
 ('AP-2025-035','准妈用品 Zhunma','CAT-10','保证金待缴','2025-10-28',14000,82,2,1),
 ('AP-2025-036','孕养时光 Yanyang','CAT-10','资质审核中','2025-10-30',20000,74,4,1),
 ('AP-2025-037','月子研究所 Yuezi','CAT-10','保证金待缴','2025-10-31',12000,66,1,1),
 # CAT-11 家居收纳（缺口110,400 需求4）——3家合格 覆盖78.3%
 ('AP-2025-038','收纳研究所 Shouna','CAT-11','已通过待激活','2025-10-18',18000,90,3,1),
 ('AP-2025-039','小窝收纳 Xiaowo','CAT-11','合同待签','2025-10-24',16000,86,2,1),
 ('AP-2025-040','宜家收纳 Yijia','CAT-11','保证金待缴','2025-10-29',14000,81,4,2),
 ('AP-2025-041','储物专家 Chuwu','CAT-11','资质审核中','2025-10-31',15000,77,2,1),
 ('AP-2025-042','迷你收纳 Mini','CAT-11','资质审核中','2025-10-31',11000,72,1,1),
 # CAT-12 母婴综合（缺口46,000 需求3）——3家合格 覆盖140.9%
 ('AP-2025-043','全家福母婴 Quanjia','CAT-12','已通过待激活','2025-10-19',14000,91,3,2),
 ('AP-2025-044','一站式母婴 Yizhanshi','CAT-12','合同待签','2025-10-25',12000,84,2,1),
 ('AP-2025-045','母婴优选 Youxuan','CAT-12','保证金待缴','2025-10-30',10000,80,1,1),
 ('AP-2025-046','宝贝集合 BaoBei','CAT-12','资质审核中','2025-10-31',13000,75,2,1),
 # CAT-01 纸尿裤耗材（超额，无需招商）——验证过滤
 ('AP-2025-047','干爽日用 Ganshuang','CAT-01','已通过待激活','2025-10-14',52000,94,5,2),
 ('AP-2025-048','夜用专家 Yeyong','CAT-01','资质审核中','2025-10-26',48000,80,3,1),
 # CAT-08 玩具益智（超额，无需招商）
 ('AP-2025-049','益智乐园 Yizhi','CAT-08','合同待签','2025-10-20',42000,89,4,1),
 ('AP-2025-050','感统玩具 Gantong','CAT-08','资质审核中','2025-10-27',38000,78,2,1),
]
QUAL_STATUS = {'已通过待激活','合同待签','保证金待缴'}
MIN_COMP = 80

def app_qualified(a):
    return a[3] in QUAL_STATUS and a[6] >= MIN_COMP

# ============ 入选与覆盖测算（RC-05~07） ============
QUAL_APPS = [a for a in APPS if app_qualified(a)]
RESERVE_APPS = [a for a in APPS if not app_qualified(a)]
# 每类目合格候选按预计月GMV降序
for g in POS_GAPS:
    cand = sorted([a for a in QUAL_APPS if a[2]==g['code']], key=lambda x:(-x[5], x[0]))
    g['cands'] = cand
    take = cand[:g['need']] if g['need']>0 else []
    # 若合格候选数<需求，全部入选
    if len(cand) < g['need']:
        take = cand
    g['selected'] = take
    g['reserve'] = cand[len(take):]
    contrib = round(sum(a[5] for a in take) * MONTHS * ACHIEVE, 2)
    g['contrib'] = contrib
    g['cover'] = round(contrib / g['gap'] * 100, 1) if g['gap']>0 else 0.0
    g['uncovered'] = round(max(g['gap'] - contrib, 0), 2)
    g['ext_need'] = math.ceil(g['uncovered'] / g['per']) if g['uncovered']>0 else 0
    # 储备（合格但未入选）
    g['resv_qual'] = cand[len(take):]

COVERED = [g for g in POS_GAPS if g['uncovered'] <= 0]
NEED_EXT = [g for g in POS_GAPS if g['uncovered'] > 0]
SEL_TOTAL = sum(len(g['selected']) for g in POS_GAPS)
SEL_CONTRIB = round(sum(g['contrib'] for g in POS_GAPS), 2)
UNCOVERED_TOTAL = round(sum(g['uncovered'] for g in POS_GAPS), 2)
EXT_TOTAL = sum(g['ext_need'] for g in POS_GAPS)

# 目标名单明细（deliverable sheet2）
TARGET_ROWS = []
for g in sorted(POS_GAPS, key=lambda x:(x['pri'], -x['rate'], x['code'])):
    for rank,a in enumerate(g['selected'],1):
        TARGET_ROWS.append([g['code'],g['name'],g['pri'],a[0],a[1],a[4],a[3],a[5],a[6],
                            round(a[5]*MONTHS*ACHIEVE,2),rank,'目标'])
    for a in g['resv_qual']:
        TARGET_ROWS.append([g['code'],g['name'],g['pri'],a[0],a[1],a[4],a[3],a[5],a[6],
                            round(a[5]*MONTHS*ACHIEVE,2),'—','储备(合格未入选)'])

# ============ derived.json ============
derived = dict(
    n_cats=len(CATS), n_apps=len(APPS), n_qual=len(QUAL_APPS), n_reserve=len(RESERVE_APPS),
    q4_target=Q4_TARGET_TOTAL,
    pred_total=round(sum(g['pred'] for g in GAPS),2),
    total_gap=TOTAL_GAP, total_surplus=TOTAL_SURPLUS, total_need=TOTAL_NEED,
    pri_count=PRI_COUNT,
    gaps=[{k:v for k,v in g.items() if k not in ('cands','selected','reserve','resv_qual')} for g in GAPS],
    pos_gaps=[{'code':g['code'],'name':g['name'],'pri':g['pri'],'gap':g['gap'],'rate':g['rate'],
               'need':g['need'],'n_qual':len(g['cands']),'n_sel':len(g['selected']),
               'contrib':g['contrib'],'cover':g['cover'],'uncovered':g['uncovered'],
               'ext_need':g['ext_need']} for g in POS_GAPS],
    covered=[g['code'] for g in COVERED], need_ext=[(g['code'],g['uncovered'],g['ext_need']) for g in NEED_EXT],
    sel_total=SEL_TOTAL, sel_contrib=SEL_CONTRIB, uncovered_total=UNCOVERED_TOTAL, ext_total=EXT_TOTAL,
    target_rows=TARGET_ROWS,
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 类目供给现状 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '类目供给现状'
hdr = ['类目编码','类目名称','战略级别','在营商家数','在营SKU数','近30天GMV(USD)','环比','Q4季节系数','Q4目标GMV(USD)','单商家月均GMV基准(USD)']
data = [[g['code'],g['name'],g['level'],g['mch'],g['sku'],g['gmv30'],g['mom'],g['season'],g['target'],g['bench']] for g in GAPS]
style_sheet(ws, hdr, data, [9,12,9,10,10,14,8,10,15,20],
 f'{PLATFORM} · 附件01 类目供给现状（12个招商类目，基准日{ASOF}）',
 notes=['口径说明：①近30天=2025-10-02~10-31全平台成交GMV（USD）；②环比=近30天GMV对前30天环比；③Q4季节系数=Q4预测GMV/（近30天GMV×3）的类目季节性系数（RC-02）；④Q4目标GMV=招商政策拆解目标；⑤单商家月均GMV基准=类目在营商家月均GMV的保守基准值，用于新商家需求估算（RC-04）。'])
wb.save(os.path.join(ATT,'附件01_类目供给现状.xlsx'))

# ============ 附件02 招商目标与扶持政策 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '招商目标'
hdr = ['项目','数值','口径说明']
data = [
 ['Q4平台GMV目标','$7,950,000','2025-11~12月全平台成交GMV目标（USD），由12个招商类目目标加总'],
 ['Q4新商家需求合计','33家','按RC-04缺口/单商家达产贡献测算（含P3类目）'],
 ['P0/P1类目招商优先级','6个类目','P0×2（喂养用品/安全座椅）+P1×4（辅食营养/婴儿洗护/孕产用品/家居收纳）'],
 ['新商家冷启动扶持期','入驻后90天','佣金优惠+流量加权+专属运营对接'],
 ['招商负责窗口','2025-11-08前完成首批激活','双11大促（11-08~11-21）前须完成首批目标商家开店'],
]
style_sheet(ws, hdr, data, [22,18,90],
 f'{PLATFORM} · 附件02 招商目标（Q4，基准日{ASOF}）',
 notes=['口径说明：①本表为招商组Q4工作目标；②新商家需求合计按RC-04逐类目ceil加总；③双11大促窗口期内新商家流量扶持自动生效。'])
ws2 = wb.create_sheet('扶持政策')
hdr2 = ['政策项','内容','适用条件','有效期']
data2 = [
 ['新商家佣金优惠','类目佣金率基础上减免2个百分点（不低于类目佣金底线）','入驻后90天内','入驻日起90天'],
 ['新商家保证金优惠','类目保证金下限的50%起缴','入驻后首年','首个合同年度'],
 ['流量扶持','新店前30天平台搜索/推荐自然流量加权+活动位倾斜','入驻后30天内','入驻日起30天'],
 ['专属运营对接','招商经理1v1对接，周度经营复盘','全部新商家','前90天'],
 ['冷启动SLA','资料齐全后5个工作日内完成审核并开通','保证金到账+资质通过后','—'],
]
style_sheet(ws2, hdr2, data2, [16,60,26,18],
 f'{PLATFORM} · 附件02 新商家扶持政策',
 notes=['口径说明：①扶持政策面向2025-10-01后新入驻商家；②佣金底线见附件05类目佣金率表；③大促期间活动价锁定规则见平台活动规则，不在本任务范围。'])
wb.save(os.path.join(ATT,'附件02_招商政策与扶持.xlsx'))

# ============ 附件03 商家申请池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家申请池'
hdr = ['申请编号','商家名称','目标类目','申请状态','提交日期','预计月GMV(USD)','资质完整度(%)','平台经验(年)','品牌数']
data = [[a[0],a[1],a[2],a[3],a[4],a[5],a[6],a[7],a[8]] for a in APPS]
style_sheet(ws, hdr, data, [12,18,10,12,11,15,12,12,8],
 f'{PLATFORM} · 附件03 商家申请池（{len(APPS)}家，含在审/待激活，基准日{ASOF}）',
 notes=['口径说明：①申请状态：资质审核中=材料审核阶段；保证金待缴=资质已过待缴保证金；合同待签=保证金已到账待签合同；已通过待激活=全部前置完成待开店；②预计月GMV=商家自述Q4达产后月均GMV（USD）；③资质完整度=必填材料提交比例；④合格候选判定见RC-05。'])
wb.save(os.path.join(ATT,'附件03_商家申请池.xlsx'))

# ============ 附件04 缺口分析规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺口分析规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['RC-01','现状Q4预测GMV','预测GMV=近30天GMV×3×Q4季节系数（系数见附件01）；Q4按2025-11~12月3个月测算','季节系数由平台历史Q4/日常GMV比回归得出，逐类目给定'],
 ['RC-02','缺口GMV与缺口率','缺口GMV=Q4目标GMV−现状Q4预测GMV；缺口率=缺口GMV/Q4目标GMV×100%（保留1位小数，分母=Q4目标GMV）；缺口GMV<0为供给超额','超额类目不计入招商缺口，超额GMV不抵减其他类目缺口'],
 ['RC-03','招商优先级','P0=战略S级且缺口率≥20%，或缺口率≥50%；P1=缺口率≥30%；P2=缺口率≥15%；P3=缺口率≥0且<15%；缺口率<0=无需招商','优先级决定招商资源投入顺序与名单覆盖范围'],
 ['RC-04','新商家需求测算','类目新商家需求=ceil(缺口GMV÷(单商家月均GMV基准×3×0.6))；0.6=新商家Q4达产系数；单商家Q4贡献=预计月GMV×3×0.6','需求量按类目独立测算后加总'],
 ['RC-05','合格候选商家','申请状态为已通过待激活/合同待签/保证金待缴之一 且 资质完整度≥80%；资质审核中与完整度<80%不计入合格候选（列入储备观察）','预计月GMV>0为隐含前提'],
 ['RC-06','名单入选规则','合格候选按预计月GMV降序入选，数量不超过类目新商家需求；合格候选数<需求时全部入选，差额标注需外拓','入选商家预计Q4贡献=预计月GMV×3×0.6'],
 ['RC-07','缺口覆盖测算','覆盖率=入选商家预计Q4贡献合计÷缺口GMV×100%（保留1位小数）；未覆盖缺口=缺口GMV−入选贡献；需外拓家数=ceil(未覆盖缺口÷单商家Q4贡献基准)','覆盖率<100%须给出处置建议：外拓/提升在营商家GMV/延长大促'],
 ['RC-08','统计口径','全部GMV为USD；百分比保留1位小数并标注分母；家数为整数；货币单位与汇率见BRAND_BIBLE','同一类目内商家不重复计入'],
]
style_sheet(ws, hdr, rules, [10,18,95,50],
 f'{PLATFORM} · 附件04 招商供给缺口分析规则 RC-01~08',
 notes=['说明：①本规则集为缺口分析唯一口径依据；②Q4季节系数数据见附件01；③达产系数0.6为平台历史新商家Q4达产中位数。'])
wb.save(os.path.join(ATT,'附件04_招商供给缺口分析规则.xlsx'))

# ============ 附件05 类目佣金率与保证金标准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '类目费率标准'
hdr = ['类目编码','类目名称','标准佣金率','佣金底线','类目保证金下限(USD)','新商家首年保证金(50%)']
COMMISSION = {'CAT-01':0.08,'CAT-02':0.08,'CAT-03':0.10,'CAT-04':0.10,'CAT-05':0.10,'CAT-06':0.15,
              'CAT-07':0.15,'CAT-08':0.10,'CAT-09':0.12,'CAT-10':0.10,'CAT-11':0.08,'CAT-12':0.10}
DEPOSIT = {'CAT-01':3000,'CAT-02':3000,'CAT-03':4000,'CAT-04':3000,'CAT-05':5000,'CAT-06':8000,
           'CAT-07':8000,'CAT-08':3000,'CAT-09':4000,'CAT-10':4000,'CAT-11':2000,'CAT-12':3000}
data = []
for g in GAPS:
    c = COMMISSION[g['code']]; d = DEPOSIT[g['code']]
    data.append([g['code'],g['name'],f'{c*100:.0f}%',f'{max(c-0.02,0.05)*100:.0f}%',d,d//2])
style_sheet(ws, hdr, data, [9,12,11,11,20,20],
 f'{PLATFORM} · 附件05 类目佣金率与保证金标准',
 notes=['口径说明：①标准佣金率按主营类目执行；②佣金底线=佣金优惠后不得低于的下限（新商家90天优惠2pct）；③保证金下限为类目准入门槛；④新商家首年按50%缴纳（扶持政策）。'])
wb.save(os.path.join(ATT,'附件05_类目佣金率与保证金标准.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目缺口总表'
hdr = ['类目编码','类目名称','战略级别','近30天GMV','Q4季节系数','现状Q4预测GMV','Q4目标GMV','缺口GMV','缺口率(%)','优先级','新商家需求(家)','单商家Q4贡献基准']
data = []
for g in GAPS:
    data.append([g['code'],g['name'],g['level'],g['gmv30'],g['season'],g['pred'],g['target'],
                 g['gap'],f"{g['rate']:.1f}",g['pri'],g['need'],g['per']])
style_sheet(ws, hdr, data, [9,12,9,13,10,15,14,13,10,16,15,18],
 f'{PLATFORM} · Q4招商供给缺口总表（基准日{ASOF}）',
 notes=[f'口径：预测GMV=近30天GMV×3×季节系数（RC-01）；缺口率=缺口GMV/Q4目标GMV（RC-02）；优先级RC-03；新商家需求=ceil(缺口÷单商家Q4贡献基准{ACHIEVE}达产)（RC-04）。合计：目标{usd(Q4_TARGET_TOTAL)}、预测{usd(sum(g["pred"] for g in GAPS))}、正缺口{usd(TOTAL_GAP)}、超额{usd(TOTAL_SURPLUS)}、需求{TOTAL_NEED}家。'])
ws2 = wb.create_sheet('缺口覆盖测算')
hdr2 = ['类目编码','类目名称','优先级','缺口GMV','合格候选数','入选商家数','入选预计Q4贡献','覆盖率(%)','未覆盖缺口','需外拓家数','处置建议']
data2 = []
for g in sorted(POS_GAPS, key=lambda x:(x['pri'],-x['rate'],x['code'])):
    advice = '管道覆盖' if g['uncovered']<=0 else f"外拓{g['ext_need']}家或提升在营商家GMV"
    data2.append([g['code'],g['name'],g['pri'],g['gap'],len(g['cands']),len(g['selected']),
                  g['contrib'],f"{g['cover']:.1f}",g['uncovered'],g['ext_need'],advice])
style_sheet(ws2, hdr2, data2, [9,12,9,13,11,10,17,10,13,12,30],
 '缺口覆盖测算（合格候选=RC-05；入选贡献=预计月GMV×3×0.6）',
 notes=[f'覆盖率=入选贡献÷缺口GMV（RC-07）；合计：入选{SEL_TOTAL}家/贡献{usd(SEL_CONTRIB)}/未覆盖{usd(UNCOVERED_TOTAL)}/需外拓{EXT_TOTAL}家。'])
ws3 = wb.create_sheet('招商目标商家名单')
hdr3 = ['类目编码','类目名称','优先级','申请编号','商家名称','提交日期','申请状态','预计月GMV','资质完整度(%)','预计Q4贡献','入选排序','名单标记']
data3 = TARGET_ROWS
style_sheet(ws3, hdr3, data3, [9,12,9,12,18,11,12,13,12,15,9,18],
 '招商目标商家名单（合格候选按预计月GMV降序入选，RC-06）',
 notes=['口径：目标=入选名单内商家；储备=合格但超出类目需求数量未入选；资质审核中与完整度<80%不在本表（见申请池附件03）。'])
ws4 = wb.create_sheet('储备与排除说明')
hdr4 = ['类别','数量','说明']
res_lines = []
for g in POS_GAPS:
    excl = [a for a in RESERVE_APPS if a[2]==g['code']]
    for a in excl:
        reason = '资质审核中' if a[3]=='资质审核中' else f"资质完整度{a[6]}%<80%"
        res_lines.append([g['code']+' '+g['name'], a[0]+' '+a[1], reason])
# 超额类目申请
for a in APPS:
    if a[2] in ('CAT-01','CAT-08'):
        g=GAP[a[2]]
        res_lines.append([g['code']+' '+g['name'], a[0]+' '+a[1], '类目供给超额无需招商(RC-02/03)'])
data4 = res_lines
style_sheet(ws4, hdr4, data4, [20,26,50],
 '储备与排除说明（不计入合格候选的申请）',
 notes=['口径：资质审核中/完整度<80%为储备观察；超额类目申请不进入Q4招商名单，转下期评估。'])
ws5 = wb.create_sheet('口径说明')
hdr5 = ['项目','口径']
data5 = [
 ['数据基准','2025-11-01；近30天=2025-10-02~10-31'],
 ['现状Q4预测','近30天GMV×3×Q4季节系数（RC-01）'],
 ['缺口率','缺口GMV/Q4目标GMV×100%，分母=Q4目标GMV，保留1位小数（RC-02）'],
 ['优先级','P0=S级且缺口率≥20%或缺口率≥50%；P1≥30%；P2≥15%；P3≥0；<0无需招商（RC-03）'],
 ['新商家需求','ceil(缺口GMV÷(月均基准×3×0.6))（RC-04）'],
 ['合格候选','状态为已通过待激活/合同待签/保证金待缴之一且资质完整度≥80%（RC-05）'],
 ['入选与贡献','按预计月GMV降序取至多需求数；Q4贡献=预计月GMV×3×0.6（RC-06）'],
 ['覆盖率','入选贡献÷缺口GMV×100%；<100%标注需外拓家数=ceil(未覆盖÷单商家Q4贡献基准)（RC-07）'],
 ['统计','全部USD；百分比保留1位小数并标分母；超额不抵减其他类目缺口（RC-08）'],
]
style_sheet(ws5, hdr5, data5, [14,110], '口径说明')
wb.save(os.path.join(DEL,'Q4招商供给缺口分析报告.xlsx'))

# 打印核对
print('cats:', len(CATS), 'apps:', len(APPS), 'qual:', len(QUAL_APPS), 'reserve:', len(RESERVE_APPS))
print('q4_target:', Q4_TARGET_TOTAL, 'pred_total:', derived['pred_total'])
print('total_gap:', TOTAL_GAP, 'surplus:', TOTAL_SURPLUS, 'need:', TOTAL_NEED)
print('pri_count:', PRI_COUNT)
for g in POS_GAPS:
    print(f"  {g['code']} {g['name']} pri={g['pri']} gap={g['gap']} rate={g['rate']}% need={g['need']} nqual={len(g['cands'])} nsel={len(g['selected'])} contrib={g['contrib']} cover={g['cover']}% unc={g['uncovered']} ext={g['ext_need']}")
print('sel_total:', SEL_TOTAL, 'sel_contrib:', SEL_CONTRIB, 'uncovered:', UNCOVERED_TOTAL, 'ext:', EXT_TOTAL)
print('covered:', [g['code'] for g in COVERED])
print('need_ext:', NEED_EXT)
