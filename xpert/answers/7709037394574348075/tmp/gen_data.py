#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 黑五备货美国线海关放行状态跟踪 任务数据生成器
任务：7709037394574348075 关务与贸易合规工作流 > 跟踪海关放行状态（wave05 T1）
场景：黑五（2025-11-28）备货美国线，基准日2025-11-17，12票在途报关货物
      LAX洛杉矶7票→FBA美西(ONT8/LGB8)、JFK纽约5票→FBA美东(TEB9/AVP1)，空运+海运混合
与参考题差异：美国线双口岸（LAX/JFK）而非四线路；黑五需到货日2025-11-24；
      查验时限4个工作日（参考题3）；覆盖判定字段=预计FBA入仓日；
      滞期费海运/空运分档（免5天×USD150 vs 免3天×USD120）；查验费按类型计；
      FDA食品接触核查/CPSC证书/低报嫌疑等美国特有监管事件
生成：
  attachments/附件01_黑五在途货物清单.xlsx（12票）
  attachments/附件02_海关放行状态台账.xlsx（12票）
  attachments/附件03_黑五到货排期与安全库存要求.xlsx（11排期行+2线路汇总）
  attachments/附件04_关务异常处置SOP与判定规则.xlsx（CL-01~06+扣留原因分类表）
  attachments/附件05_滞期与查验成本参数.xlsx
  deliverables/黑五美国线在途货物海关放行状态跟踪与异常处置表.xlsx
  tmp/stats.json
判定口径（附件04权威）：
  CL-01 已放行=正常；查验中申报日至基准日工作日数>4wd=异常·超期(P1)，≤4wd=关注(P2)；扣留=异常
  CL-02 P0=扣留且品类在黑五到货缺口内；P1=扣留但品类不在缺口内或查验超期；P2=查验正常时限内
  CL-03 处置时限自扣留通知日起算(工作日)：FDA核查5wd/归类质疑5wd/单证不符2wd(48h)/CPSC证书3wd/低报嫌疑10wd
  CL-04 覆盖量=已放行且预计FBA入仓日≤11-24，或查验中正常时限内且预计入仓日≤11-24；扣留/超期=0；按lane×品类封顶
  CL-05 滞期天数=基准日−扣留通知日(自然日)；滞港/空港费=max(0,滞期−免费期)×费率(海运免5天150/空运免3天120)；
        仓储费=件数×0.35×滞期天数；查验费仅查验中票(80/260/350)
  CL-06 放行率=已放行/在途总票数；异常=扣留+查验超期
本批结果：已放行4(33.3%)/查验中4(超期2+关注2)/扣留4(P0×3+P1×1)；
  缺口62,500件(需87,500/覆盖25,000)；滞期USD60,520+查验费USD950=61,470
"""
import json, os, sys
from datetime import date, timedelta

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

BASE = date(2025, 11, 17)          # 基准日（周一）
NEED_BY = date(2025, 11, 24)       # 黑五需到货日
INSPECT_LIMIT_WD = 4               # CL-01 查验时限（工作日）
FREE_SEA, FREE_AIR = 5, 3          # CL-05 免费期（天）
RATE_SEA, RATE_AIR = 150, 120      # CL-05 滞港/空港费（USD/天/票）
STORAGE_RATE = 0.35                # 仓储费 USD/件/天
EXAM_FEE = {'X-ray机检': 80, '开箱查验': 260, 'MET货到查验': 350}
D = lambda s: date.fromisoformat('2025-' + s)


def workdays(a, b):
    """a~b 区间内周一至周五天数（含两端）"""
    d, n = a, 0
    while d <= b:
        if d.weekday() < 5:
            n += 1
        d += timedelta(days=1)
    return n


def add_workdays(a, n):
    """自 a 起第 n 个工作日（a 为工作日则计入）"""
    d, c = a, 0
    while True:
        if d.weekday() < 5:
            c += 1
            if c == n:
                return d
        d += timedelta(days=1)


# ============ 在途货物清单（12票，附件01/02数据源） ============
# (票号, 报关单号, 运单/提单号, 口岸, 渠道仓, 运输方式, 离境日, 到港日, 预计FBA入仓日,
#  品类, 件数, 申报货值USD, 单证状态, 清关状态, 查验类型, 申报日期, 放行日期, 扣留通知日, 扣留原因, 补充资料状态, 海关状态说明)
SHIPS = [
 ('BF-LAX-01', 'ENT-20251111-L017', '589-27450136', 'LAX', 'FBA美西(ONT8)', '空运', '11-06', '11-11', '11-20',
  '硅胶辅食盒FD-3', 9000, 54000, '齐全', '已放行', 'X-ray机检', '11-11', '11-13', None, None, '无',
  'CBP X-ray机检通过，11-13放行'),
 ('BF-LAX-02', 'ENT-20251105-L021', 'COSU6501287455', 'LAX', 'FBA美西(ONT8)', '海运', '10-22', '11-05', '11-23',
  '恒温睡袋SL-200', 6000, 78000, '齐全', '已放行', '机检', '11-05', '11-10', None, None, '无',
  'CBP机检通过，11-10放行'),
 ('BF-LAX-03', 'ENT-20251110-L033', '297-58102467', 'LAX', 'FBA美西(LGB8)', '空运', '11-05', '11-10', '11-20',
  '婴儿牙胶TG-88', 12000, 36000, '齐全', '查验中', '开箱查验', '11-10', None, None, None, '不需要',
  'CPSC儿童产品开箱抽检，样品送检中'),
 ('BF-LAX-04', 'ENT-20251104-L041', 'MAEU8821460037', 'LAX', 'FBA美西(LGB8)', '海运', '10-20', '11-04', '11-23',
  '硅胶餐盘PL-6', 8000, 40000, 'FCN/检测报告待补', '扣留', '—', '11-04', None, '11-11',
  'FDA食品接触材料核查', '成分与迁移检测已补交，FCN确认函待补',
  'FDA食品接触材料核查扣留，要求补FCN确认函与迁移量检测报告'),
 ('BF-LAX-05', 'ENT-20251114-L052', '176-33902871', 'LAX', 'FBA美西(ONT8)', '空运', '11-09', '11-14', '11-21',
  '学饮杯SC-10', 7500, 45000, '齐全', '查验中', 'X-ray机检', '11-14', None, None, None, '不需要',
  'CBP X-ray机检排队中，正常时限内'),
 ('BF-LAX-06', 'ENT-20251103-L063', 'ONEY2385LAX0706', 'LAX', 'FBA美西(LGB8)', '海运', '10-18', '11-03', '11-22',
  '婴儿背带CA-5', 4000, 96000, '齐全', '扣留', '—', '11-03', None, '11-07',
  '归类质疑', '归类说明11-12已提交，待CBP裁定',
  'CBP归类质疑：申报6307.90，海关疑应归8715.00（婴儿背带）'),
 ('BF-LAX-07', 'ENT-20251111-L077', 'HLCU2251102880', 'LAX', 'FBA美西(LGB8)', '海运', '10-28', '11-11', '11-27',
  '安抚巾CM-20', 10000, 30000, 'ISF已更正', '查验中', 'MET货到查验', '11-11', None, None, None, 'ISF更正已提交',
  'CBP MET货到查验，卡车送查验场排队'),
 ('BF-JFK-01', 'ENT-20251110-J011', '180-77451209', 'JFK', 'FBA美东(TEB9)', '空运', '11-07', '11-10', '11-19',
  '硅胶辅食盒FD-3', 6000, 36000, '齐全', '已放行', '机检', '11-10', '11-12', None, None, '无',
  'CBP机检通过，11-12放行'),
 ('BF-JFK-02', 'ENT-20251111-J026', '551-02984771', 'JFK', 'FBA美东(TEB9)', '空运', '11-08', '11-11', '11-25',
  '学饮杯SC-10', 5000, 30000, '齐全', '已放行', 'X-ray机检', '11-11', '11-14', None, None, '无',
  'CBP X-ray机检通过，11-14放行；FBA预约入仓11-25（黑五入仓高峰）'),
 ('BF-JFK-03', 'ENT-20251113-J033', 'MSCU7401988225', 'JFK', 'FBA美东(AVP1)', '海运', '10-22', '11-13', '11-25',
  '恒温睡袋SL-200', 4000, 52000, 'CPC证书待补', '查验中', '开箱查验', '11-13', None, None, None, '待补CPC证书',
  'CBP开箱查验中，需补CPSC CPC证书'),
 ('BF-JFK-04', 'ENT-20251105-J045', 'EGLV1442007793', 'JFK', 'FBA美东(AVP1)', '海运', '10-20', '11-05', '11-27',
  '婴儿棉袜SK-12', 14000, 21000, '发票待更正', '扣留', '—', '11-05', None, '11-12',
  '单证不符', '更正发票与说明函待提交（已逾48h时限）',
  'CBP单证不符扣留：商业发票总金额与装箱单/舱单不一致（差异USD2,400）'),
 ('BF-JFK-05', 'ENT-20251110-J058', '125-88473092', 'JFK', 'FBA美东(TEB9)', '空运', '11-06', '11-10', '11-19',
  '孕妇托腹带MT-9', 3000, 27000, '待补价格凭证', '扣留', '—', '11-10', None, '11-13',
  '低报价格嫌疑', '待提供采购合同与付款凭证',
  'CBP低报价格嫌疑扣留：申报单价明显低于同类进口均值，要求价格证明'),
]
assert len(SHIPS) == 12

# ============ 黑五到货排期（附件03） ============
# (线路, 品类, 需到货件数, 需到货日, 口径说明)
DEMAND = [
 ('FBA美西(LAX→ONT8/LGB8)', '硅胶辅食盒FD-3', 8000, '2025-11-24', '黑五主推，安全库存口径'),
 ('FBA美西(LAX→ONT8/LGB8)', '恒温睡袋SL-200', 5000, '2025-11-24', '黑五冬款主推'),
 ('FBA美西(LAX→ONT8/LGB8)', '婴儿牙胶TG-88', 10000, '2025-11-24', '黑五引流款'),
 ('FBA美西(LAX→ONT8/LGB8)', '硅胶餐盘PL-6', 9000, '2025-11-24', '黑五套装搭配款'),
 ('FBA美西(LAX→ONT8/LGB8)', '学饮杯SC-10', 7000, '2025-11-24', '黑五主推'),
 ('FBA美西(LAX→ONT8/LGB8)', '婴儿背带CA-5', 6000, '2025-11-24', '高客单引流款'),
 ('FBA美西(LAX→ONT8/LGB8)', '安抚巾CM-20', 12000, '2025-11-24', '黑五赠品+售卖两用'),
 ('FBA美东(JFK→TEB9/AVP1)', '硅胶辅食盒FD-3', 5000, '2025-11-24', '黑五主推，东仓补位'),
 ('FBA美东(JFK→TEB9/AVP1)', '学饮杯SC-10', 4500, '2025-11-24', '黑五主推，东仓补位'),
 ('FBA美东(JFK→TEB9/AVP1)', '恒温睡袋SL-200', 5000, '2025-11-24', '黑五冬款，东仓补位'),
 ('FBA美东(JFK→TEB9/AVP1)', '婴儿棉袜SK-12', 16000, '2025-11-24', '黑五走量款'),
]
assert len(DEMAND) == 11

# ============ CL 判定规则（附件04权威） ============
RULES = [
 ('CL-01', '放行状态判定', '清关状态三态：已放行=正常；查验中=按申报日至基准日(2025-11-17)工作日数判定，>4个工作日=异常(查验超期)，≤4个工作日=关注；扣留=异常。工作日=周一至周五，申报日当日与基准日当日均计入'),
 ('CL-02', '异常等级划分', 'P0=扣留且品类在黑五到货缺口内（按附件03排期行，需到货日2025-11-24）；P1=扣留但品类不在黑五到货缺口内，或查验中已超期；P2=查验中正常时限内（关注）；已放行=正常'),
 ('CL-03', '扣留处置时限', '处置时限自扣留通知日起算（工作日）：FDA食品接触材料核查5个工作日、归类质疑5个工作日、单证不符2个工作日(48h)、CPSC证书补交3个工作日、低报价格嫌疑10个工作日；逾处置时限未闭环→按升级路径上报'),
 ('CL-04', '到货覆盖规则', '覆盖量=已放行且预计FBA入仓日≤需到货日(2025-11-24)的件数，或查验中正常时限内(≤4wd)且预计FBA入仓日≤需到货日的件数；扣留票与查验超期票覆盖量=0；同一线路×品类覆盖量按需到货件数封顶；缺口=需到货件数−覆盖量'),
 ('CL-05', '滞期与查验成本', '滞期天数=基准日−扣留通知日(自然日)；滞港/空港费=max(0,滞期天数−免费期)×费率（海运免费用箱期5天×USD150/天/票、空运免费仓储期3天×USD120/天/票）；仓储费=件数×USD0.35/件/天×滞期天数全程计；查验费仅对当前查验中票按类型一次性计（X-ray80/开箱260/MET350 USD/票），扣留票与已放行票不计查验费'),
 ('CL-06', '汇总口径', '放行率=已放行票数/在途总票数；异常=扣留+查验超期；关注=查验中正常时限内；到货缺口按黑五需到货日2025-11-24口径；金额一律USD'),
]
DETENTION_RULES = [
 ('FDA食品接触材料核查', '食品接触品（辅食盒/餐盘/学饮杯）缺FCN或迁移检测报告', '补交FCN确认函与成分/迁移量检测报告', '5个工作日', '关务专员+报关行+供应商质检', '逾期→关务经理→法务部'),
 ('归类质疑', '申报HTS与海关认定不符，要求说明归类理由', '启动归类复核（引品目注释/先例裁定），提交材质/用途/结构说明', '5个工作日', '关务专员+报关行归类师', '逾期→关务经理→法务部'),
 ('单证不符', '发票/装箱单/舱单金额或品名不一致', '核对单证差异，向海关提交更正发票与说明函', '2个工作日(48h)', '单证专员+报关行', '逾期→关务经理'),
 ('CPSC证书补交', '儿童产品缺CPC证书或追踪标签', '补交CPC证书与第三方CPSC检测报告', '3个工作日', '关务专员+供应商', '逾期→关务经理'),
 ('低报价格嫌疑', '申报单价明显低于同类进口均值，海关要求价格证明', '提供采购合同、付款凭证与价格构成说明', '10个工作日', '关务经理+财务', '逾期→法务部'),
]
COST_PARAMS = [
 ('滞港费DEMURRAGE(海运)', '150', 'USD/天/票', '40HQ柜目的港滞期费率，LAX/JFK海运票按票计（每票对应一个柜/拼箱组）'),
 ('空港仓储费(空运)', '120', 'USD/天/票', 'LAX/JFK空港货站仓储费率，空运票按票计'),
 ('免费用箱期(海运)', '5', '天', '自扣留通知日起算，滞期天数>5天的部分计滞港费'),
 ('空港免费仓储期(空运)', '3', '天', '自扣留通知日起算，滞期天数>3天的部分计空港仓储费'),
 ('目的港仓储费', '0.35', 'USD/件/天', 'LAX/JFK口岸仓储费率，按件数×滞期天数全程计（免费期不免）'),
 ('查验费-X-ray机检', '80', 'USD/票', '一次性已发生费用，仅当前查验中票计'),
 ('查验费-开箱查验', '260', 'USD/票', '一次性已发生费用，含CPSC抽检送检费，仅当前查验中票计'),
 ('查验费-MET货到查验', '350', 'USD/票', '一次性已发生费用，含卡车送查验场费，仅当前查验中票计'),
 ('滞期天数口径', '基准日−扣留通知日', '自然日', '仅扣留票计滞期；查验中票不计滞期；扣留票与已放行票不计查验费'),
]

# ============ 计算 ============
# 状态统计
st_cnt = {}
for s in SHIPS:
    st_cnt[s[13]] = st_cnt.get(s[13], 0) + 1
n_released, n_inspecting, n_detained = st_cnt['已放行'], st_cnt['查验中'], st_cnt['扣留']

# 查验中票工作日数与判定
inspect_wd = {s[0]: workdays(D(s[15]), BASE) for s in SHIPS if s[13] == '查验中'}
overdue = [t for t, n in inspect_wd.items() if n > INSPECT_LIMIT_WD]
watch = [t for t, n in inspect_wd.items() if n <= INSPECT_LIMIT_WD]

# 需求行键 → 排期
dem_rows = {}   # (线路简称, 品类) -> 需到货件数
for lane, cat, qty, need_by, note in DEMAND:
    dem_rows[(lane.split('(')[0], cat)] = qty

# 覆盖量（CL-04）：逐票
cover = {}      # 票号 -> 覆盖件数
for s in SHIPS:
    tid, port, wh, mode, cat, qty = s[0], s[3], s[4], s[5], s[9], s[10]
    eta_in = D(s[8]); status = s[13]
    lane = 'FBA美西' if port == 'LAX' else 'FBA美东'
    need = dem_rows.get((lane, cat), 0)
    cv = 0
    if status == '已放行' and eta_in <= NEED_BY:
        cv = qty
    elif status == '查验中' and inspect_wd[tid] <= INSPECT_LIMIT_WD and eta_in <= NEED_BY:
        cv = qty
    cover[tid] = min(cv, need)

# 缺口表
gap_rows = []
for lane, cat, qty, need_by, note in DEMAND:
    lane_key = lane.split('(')[0]
    cv = sum(cover[s[0]] for s in SHIPS if (('FBA美西' if s[3] == 'LAX' else 'FBA美东'), s[9]) == (lane_key, cat))
    gap_rows.append((lane, cat, qty, cv, qty - cv))
need_total = sum(r[2] for r in gap_rows)
cover_total = sum(r[3] for r in gap_rows)
gap_total = sum(r[4] for r in gap_rows)
gap_west = sum(r[4] for r in gap_rows if '美西' in r[0])
gap_east = sum(r[4] for r in gap_rows if '美东' in r[0])

# 等级判定（CL-02）
level = {}
for s in SHIPS:
    tid, port, cat, status = s[0], s[3], s[9], s[13]
    lane = 'FBA美西' if port == 'LAX' else 'FBA美东'
    in_gap = dem_rows.get((lane, cat), 0) > 0 and any(
        g[0].split('(')[0] == lane and g[1] == cat and g[4] > 0 for g in gap_rows)
    if status == '已放行':
        level[tid] = '—'
    elif status == '查验中':
        level[tid] = 'P1' if inspect_wd[tid] > INSPECT_LIMIT_WD else 'P2'
    else:  # 扣留
        level[tid] = 'P0' if in_gap else 'P1'

# 滞期成本（CL-05）
det_cost = []
for s in SHIPS:
    if s[13] != '扣留':
        continue
    tid, mode, qty, noti = s[0], s[5], s[10], D(s[17])
    days = (BASE - noti).days
    free, rate = (FREE_SEA, RATE_SEA) if mode == '海运' else (FREE_AIR, RATE_AIR)
    dem = max(0, days - free) * rate
    storage = round(qty * STORAGE_RATE * days, 2)
    det_cost.append((tid, s[9], qty, s[17], days, dem, storage, dem + storage))
dem_total = sum(r[7] for r in det_cost)

# 查验费
exam_rows = [(s[0], s[14], EXAM_FEE[s[14]]) for s in SHIPS if s[13] == '查验中']
exam_total = sum(r[2] for r in exam_rows)

# 处置时限（CL-03）
LIMIT_WD = {'FDA食品接触材料核查': 5, '归类质疑': 5, '单证不符': 2, 'CPSC证书补交': 3, '低报价格嫌疑': 10}
deadlines = {}
for s in SHIPS:
    if s[13] == '扣留':
        deadlines[s[0]] = add_workdays(D(s[17]), LIMIT_WD[s[18]])

# ============ 断言（数字自洽） ============
assert n_released == 4 and n_inspecting == 4 and n_detained == 4
assert inspect_wd == {'BF-LAX-03': 6, 'BF-LAX-05': 2, 'BF-LAX-07': 5, 'BF-JFK-03': 3}
assert sorted(overdue) == ['BF-LAX-03', 'BF-LAX-07'] and sorted(watch) == ['BF-JFK-03', 'BF-LAX-05']
assert level == {'BF-LAX-01': '—', 'BF-LAX-02': '—', 'BF-LAX-03': 'P1', 'BF-LAX-04': 'P0',
                 'BF-LAX-05': 'P2', 'BF-LAX-06': 'P0', 'BF-LAX-07': 'P1', 'BF-JFK-01': '—',
                 'BF-JFK-02': '—', 'BF-JFK-03': 'P2', 'BF-JFK-04': 'P0', 'BF-JFK-05': 'P1'}
assert need_total == 87500 and cover_total == 25000 and gap_total == 62500
assert gap_west == 37000 and gap_east == 25500
assert cover == {'BF-LAX-01': 8000, 'BF-LAX-02': 5000, 'BF-LAX-03': 0, 'BF-LAX-04': 0,
                 'BF-LAX-05': 7000, 'BF-LAX-06': 0, 'BF-LAX-07': 0, 'BF-JFK-01': 5000,
                 'BF-JFK-02': 0, 'BF-JFK-03': 0, 'BF-JFK-04': 0, 'BF-JFK-05': 0}
assert [round(r[7], 2) for r in det_cost] == [16950.0, 14750.0, 24500.0, 4320.0]
assert dem_total == 60520.0 and exam_total == 950
assert deadlines == {'BF-LAX-04': date(2025, 11, 17), 'BF-LAX-06': date(2025, 11, 13),
                     'BF-JFK-04': date(2025, 11, 13), 'BF-JFK-05': date(2025, 11, 26)}
p0 = sorted(t for t, v in level.items() if v == 'P0')
p1 = sorted(t for t, v in level.items() if v == 'P1')
p2 = sorted(t for t, v in level.items() if v == 'P2')
assert p0 == ['BF-JFK-04', 'BF-LAX-04', 'BF-LAX-06'] and p1 == ['BF-JFK-05', 'BF-LAX-03', 'BF-LAX-07'] and p2 == ['BF-JFK-03', 'BF-LAX-05']
print('counts:', st_cnt, '| 放行率', pct(n_released, 12), '| 缺口', gap_total, '| 滞期', dem_total, '| 查验费', exam_total)

# ============ 附件01 在途货物清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途货物清单'
write_title(ws, '棉朵BloomBaby · 海外运营中心 · 附件01 黑五在途货物清单（12票，基准日2025-11-17）', 13)
ws.append(['口径说明：①件数为物流件数（SKU件数合计）；②预计FBA入仓日为货代/FBA预约口径，是CL-04覆盖判定字段；③申报货值为商业发票申报金额（USD）；④本清单与附件02台账按票号一一关联。', '', '', '', '', '', '', '', '', '', '', '', ''])
ws.append(['票号', '进口报关单号', '运单/提单号', '口岸', '渠道仓', '运输方式', '离境日', '到港日', '预计FBA入仓日', '品类', '件数', '申报货值(USD)', '单证状态'])
style_header(ws, 3, 13)
for s in SHIPS:
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5], '2025-' + s[6], '2025-' + s[7], '2025-' + s[8], s[9], s[10], s[11], s[12]])
autowidth(ws, [11, 20, 16, 7, 16, 9, 11, 11, 14, 15, 8, 14, 20]); wrap_all(ws)
ws.append([]); ws.append(['口径', '口岸枚举=LAX(洛杉矶)/JFK(纽约)；运输方式=空运/海运；预计FBA入仓日>需到货日2025-11-24即不覆盖黑五缺口（CL-04）；BF-JFK-05孕妇托腹带MT-9为常规补货非黑五排期品类。'])
wb.save(os.path.join(ATT, '附件01_黑五在途货物清单.xlsx'))

# ============ 附件02 海关放行状态台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '放行状态台账'
write_title(ws, '棉朵BloomBaby · 附件02 海关放行状态台账（12票，状态查询时间2025-11-17）', 10)
ws.append(['口径说明：①清关状态三态=已放行/查验中/扣留；②查验类型仅查验中票有值；③申报日期为向CBP提交进口申报之日，是CL-01查验工作日数起算点；④扣留通知日期是CL-03处置时限与CL-05滞期天数起算点；⑤扣留票查验类型记"—"。', '', '', '', '', '', '', '', '', ''])
ws.append(['票号', '清关状态', '查验类型', '申报日期', '放行日期', '扣留通知日期', '扣留原因', '补充资料状态', '海关/代理状态说明', '状态查询时间'])
style_header(ws, 3, 10)
for s in SHIPS:
    ws.append([s[0], s[13], s[14], '2025-' + s[15], ('2025-' + s[16]) if s[16] else '—',
               ('2025-' + s[17]) if s[17] else '—', s[18] or '—', s[19], s[20], '2025-11-17'])
autowidth(ws, [11, 10, 13, 12, 12, 13, 18, 30, 52, 13]); wrap_all(ws)
ws.append([]); ws.append(['口径', '扣留原因枚举=FDA食品接触材料核查/归类质疑/单证不符/CPSC证书补交/低报价格嫌疑（附件04 CL-03）；本批次实际触发前四类中三种+低报嫌疑共4类4票。'])
wb.save(os.path.join(ATT, '附件02_海关放行状态台账.xlsx'))

# ============ 附件03 到货排期 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '到货排期'
write_title(ws, '棉朵BloomBaby · 附件03 黑五到货排期与安全库存要求（需到货日2025-11-24）', 5)
ws.append(['口径说明：①需到货件数=黑五安全库存口径下该线路×品类必须在2025-11-24前完成FBA入仓的件数；②仅黑五排期品类列入本表，孕妇托腹带MT-9等常规补货品类不在缺口口径内；③需到货日为FBA入仓截止日（黑五11-28前预留4天入库上架）。', '', '', '', ''])
ws.append(['线路/渠道仓', '品类', '需到货件数', '需到货日', '口径说明'])
style_header(ws, 3, 5)
for r in DEMAND:
    ws.append(list(r))
autowidth(ws, [24, 15, 12, 12, 30]); wrap_all(ws)
ws2 = wb.create_sheet('线路汇总')
write_title(ws2, '分线路到货需求汇总', 5)
ws2.append(['口径说明：需到货件数为各品类合计；在途票数含已放行/查验中/扣留。', '', '', '', ''])
ws2.append(['线路', '需到货日', '品类数', '需到货件数合计', '当前在途票数'])
style_header(ws2, 3, 5)
ws2.append(['FBA美西(LAX→ONT8/LGB8)', '2025-11-24', 7, sum(r[2] for r in DEMAND if '美西' in r[0]), 7])
ws2.append(['FBA美东(JFK→TEB9/AVP1)', '2025-11-24', 4, sum(r[2] for r in DEMAND if '美东' in r[0]), 4])
ws2.append(['合计', '—', 11, need_total, 11])
autowidth(ws2, [24, 12, 8, 15, 13]); wrap_all(ws2)
ws2.append([]); ws2.append(['备注', 'BF-JFK-05（孕妇托腹带MT-9）在途但不占排期行，故JFK线在途5票>排期4行；排期行与覆盖票按线路×品类关联。'])
wb.save(os.path.join(ATT, '附件03_黑五到货排期与安全库存要求.xlsx'))

# ============ 附件04 SOP与判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
write_title(ws, '棉朵BloomBaby · 海外运营中心 · 附件04 关务异常处置SOP与判定规则（CL-01~06）', 3)
ws.append(['口径说明：①本SOP为公司级关务治理规则，跟踪结论须引用规则编号；②工作日=周一至周五；③金额一律USD。', '', ''])
ws.append(['规则编号', '规则名称', '规则内容'])
style_header(ws, 3, 3)
for r in RULES:
    ws.append(list(r))
autowidth(ws, [10, 16, 120]); wrap_all(ws)
ws2 = wb.create_sheet('扣留原因分类与处置')
write_title(ws2, '扣留原因分类处置表（CL-03引用）', 6)
ws2.append(['口径说明：处置时限自扣留通知日起算（工作日）；本批次扣留4票覆盖其中4类（FDA核查/归类质疑/单证不符/低报嫌疑）。', '', '', '', '', ''])
ws2.append(['扣留原因', '典型情形', '处置动作', '时限', '责任方', '升级路径'])
style_header(ws2, 3, 6)
for r in DETENTION_RULES:
    ws2.append(list(r))
autowidth(ws2, [20, 40, 42, 14, 22, 22]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件04_关务异常处置SOP与判定规则.xlsx'))

# ============ 附件05 成本参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成本参数'
write_title(ws, '棉朵BloomBaby · 附件05 滞期与查验成本参数（USD口径）', 4)
ws.append(['口径说明：①滞期成本估算按CL-05公式执行；②查验费仅对当前查验中票按类型一次性计，扣留票与已放行票不计；③滞港/空港费仅计超免费期部分，仓储费全程计。', '', '', ''])
ws.append(['参数项', '数值', '单位', '口径说明'])
style_header(ws, 3, 4)
for r in COST_PARAMS:
    ws.append(list(r))
autowidth(ws, [22, 18, 12, 80]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件05_滞期与查验成本参数.xlsx'))

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '放行状态汇总'
write_title(w, '棉朵BloomBaby · 黑五美国线在途货物海关放行状态跟踪与异常处置表（基准日2025-11-17）', 3)
w.append(['核查口径：CL-01~06（附件04）；放行率=已放行/在途总票数；需到货日2025-11-24；金额USD。', '', ''])
w.append(['指标', '数值', '口径'])
style_header(w, 3, 3)
for r in [
 ['在途总票数', '12', '附件01全部12票（LAX 7+JFK 5）'],
 ['已放行', '4', '4/12=33.3%，放行率'],
 ['查验中', '4', '正常时限内2票（BF-LAX-05 2wd、BF-JFK-03 3wd）+超期2票（BF-LAX-03 6wd、BF-LAX-07 5wd）'],
 ['扣留', '4', 'FDA核查1+归类质疑1+单证不符1+低报嫌疑1'],
 ['正常', '4', '已放行4票'],
 ['关注(P2)', '2', '查验中正常时限内：BF-LAX-05、BF-JFK-03'],
 ['异常合计', '6', '扣留4+查验超期2；其中P0×3、P1×3'],
 ['P0级', '3', 'BF-LAX-04、BF-LAX-06、BF-JFK-04（扣留且品类在黑五缺口内）'],
 ['P1级', '3', 'BF-LAX-03、BF-LAX-07（查验超期）、BF-JFK-05（扣留非黑五品类）'],
 ['需到货件数', '87,500', '附件03黑五排期11行合计（需到货日2025-11-24）'],
 ['覆盖量', '25,000', '覆盖率25,000/87,500=28.6%（CL-04）'],
 ['到货缺口', '62,500', '美西37,000+美东25,500'],
 ['滞期成本', 'USD 60,520', '扣留4票合计（CL-05）'],
 ['查验费', 'USD 950', '查验中4票一次性费用（CL-05）'],
 ['异常相关成本', 'USD 61,470', '滞期60,520+查验费950'],
 ['处置时限逾期', '1票', 'BF-JFK-04单证不符48h时限至11-13已逾期→升级关务经理'],
]:
    w.append(list(r))
autowidth(w, [15, 14, 72]); wrap_all(w)

w = wbk.create_sheet('逐票跟踪明细')
write_title(w, '逐票跟踪明细与处置建议（12票）', 14)
w.append(['口径说明：①判定=CL-01状态判定结果；②工作日数=申报日至2025-11-17的周一至周五天数；③覆盖量=CL-04规则（已放行或查验正常时限内且预计FBA入仓日≤11-24，按需到货件数封顶）；④处置时限=CL-03自扣留通知日起算工作日。', '', '', '', '', '', '', '', '', '', '', '', '', ''])
w.append(['票号', '口岸', '渠道仓', '运输', '品类', '件数', '清关状态', '查验类型', '申报日', '工作日数', '判定', '等级', '覆盖量(件)', '处置时限与建议'])
style_header(w, 3, 14)
ACTION = {
 'BF-LAX-01': '正常跟进；预约入仓11-20≤11-24可覆盖',
 'BF-LAX-02': '正常跟进；预约入仓11-23≤11-24可覆盖',
 'BF-LAX-03': '查验超期P1：每日跟进CPSC送检进度，48h内取得查验结果，预约入仓改紧急slot',
 'BF-LAX-04': 'FDA核查P0：时限5wd至11-17今日到期，FCN确认函今日内补齐，否则升级关务经理→法务',
 'BF-LAX-05': '查验正常时限内P2：跟进X-ray机检放行',
 'BF-LAX-06': '归类质疑P0：时限5wd至11-13，归类说明11-12已提交，催CBP裁定并备份预归类意见',
 'BF-LAX-07': '查验超期P1：每日跟进MET查验场排队，48h内取得结果，ISF更正已提交',
 'BF-JFK-01': '正常跟进；预约入仓11-19≤11-24可覆盖',
 'BF-JFK-02': '已放行但预约入仓11-25>11-24：申请加急改约，仍计缺口4,500件',
 'BF-JFK-03': '查验正常时限内P2：补CPC证书防转扣留；预约入仓11-25>11-24覆盖0',
 'BF-JFK-04': '单证不符P0：48h时限至11-13已逾期，更正发票即报CBP并升级关务经理，评估分拨改仓',
 'BF-JFK-05': '低报嫌疑P1：时限10wd至11-26，补采购合同与付款凭证；非黑五品类不占缺口资源',
}
JUDGE = {
 '已放行': '已放行，正常履约',
}
for s in SHIPS:
    tid, status = s[0], s[13]
    if status == '已放行':
        judge = JUDGE[status]
        if tid == 'BF-JFK-02':
            judge = '已放行，但预约入仓晚于黑五截止→覆盖0'
    elif status == '查验中':
        n = inspect_wd[tid]
        judge = f'查验中{n}个工作日' + ('>时限4个工作日(超期)' if n > INSPECT_LIMIT_WD else '≤时限4个工作日(正常时限内)')
    else:
        judge = f'扣留({s[18]})'
    wd_cell = inspect_wd.get(tid, '—')
    ws_det = w
    lim = f'处置时限至{deadlines[tid].strftime("%m-%d")}' if tid in deadlines else ('持续跟进' if status == '查验中' else '—')
    w.append([s[0], s[3], s[4], s[5], s[9], s[10], s[13], s[14], '2025-' + s[15], wd_cell,
              judge, level[tid], cover[tid] if dem_rows.get((('FBA美西' if s[3] == 'LAX' else 'FBA美东'), s[9]), 0) > 0 or cover[tid] > 0 else (0 if status != '扣留' else '—'),
              lim + '；' + ACTION[tid]])
autowidth(w, [11, 7, 15, 8, 15, 8, 10, 12, 11, 9, 30, 6, 11, 60]); wrap_all(w)

w = wbk.create_sheet('到货缺口测算')
write_title(w, '到货缺口测算（CL-04覆盖规则，需到货日2025-11-24）', 7)
w.append(['口径说明：①覆盖量=已放行且预计FBA入仓日≤11-24，或查验中正常时限内(≤4wd)且预计入仓日≤11-24的件数；②扣留票与查验超期票覆盖=0；③覆盖量按需到货件数封顶。', '', '', '', '', '', ''])
w.append(['线路', '品类', '需到货件数', '需到货日', '覆盖量(件)', '缺口(件)', '缺口成因'])
style_header(w, 3, 7)
CAUSE = {
 ('FBA美西(LAX→ONT8/LGB8)', '硅胶辅食盒FD-3'): 'BF-LAX-01已放行覆盖9,000→按需求8,000封顶',
 ('FBA美西(LAX→ONT8/LGB8)', '恒温睡袋SL-200'): 'BF-LAX-02已放行覆盖6,000→按需求5,000封顶',
 ('FBA美西(LAX→ONT8/LGB8)', '婴儿牙胶TG-88'): 'BF-LAX-03查验超期(P1)覆盖0',
 ('FBA美西(LAX→ONT8/LGB8)', '硅胶餐盘PL-6'): 'BF-LAX-04扣留(P0)覆盖0',
 ('FBA美西(LAX→ONT8/LGB8)', '学饮杯SC-10'): 'BF-LAX-05查验正常时限内覆盖7,500→按需求7,000封顶',
 ('FBA美西(LAX→ONT8/LGB8)', '婴儿背带CA-5'): 'BF-LAX-06扣留(P0)覆盖0',
 ('FBA美西(LAX→ONT8/LGB8)', '安抚巾CM-20'): 'BF-LAX-07查验超期(P1)覆盖0',
 ('FBA美东(JFK→TEB9/AVP1)', '硅胶辅食盒FD-3'): 'BF-JFK-01已放行覆盖6,000→按需求5,000封顶',
 ('FBA美东(JFK→TEB9/AVP1)', '学饮杯SC-10'): 'BF-JFK-02已放行但预约入仓11-25>11-24→覆盖0',
 ('FBA美东(JFK→TEB9/AVP1)', '恒温睡袋SL-200'): 'BF-JFK-03查验正常时限内但预约入仓11-25>11-24→覆盖0',
 ('FBA美东(JFK→TEB9/AVP1)', '婴儿棉袜SK-12'): 'BF-JFK-04扣留(P0)覆盖0',
}
for lane, cat, qty, cv, gap in gap_rows:
    w.append([lane, cat, qty, '2025-11-24', cv, gap, CAUSE[(lane, cat)]])
w.append(['小计·FBA美西', '', sum(r[2] for r in gap_rows if '美西' in r[0]), '', sum(r[3] for r in gap_rows if '美西' in r[0]), gap_west, ''])
w.append(['小计·FBA美东', '', sum(r[2] for r in gap_rows if '美东' in r[0]), '', sum(r[3] for r in gap_rows if '美东' in r[0]), gap_east, ''])
w.append(['合计', '', need_total, '', cover_total, gap_total, f'覆盖率{pct(cover_total, need_total)}'])
autowidth(w, [24, 15, 12, 12, 11, 10, 52]); wrap_all(w)

w = wbk.create_sheet('滞期成本与查验费')
write_title(w, '滞期成本与查验费估算（CL-05，仅扣留票计滞期/仅查验中票计查验费）', 10)
w.append(['口径说明：①滞期天数=基准日2025-11-17−扣留通知日(自然日)；②滞港/空港费=max(0,滞期天数−免费期)×费率(海运免5天×USD150/天、空运免3天×USD120/天)；③仓储费=件数×USD0.35/件/天×滞期天数全程计；④查验费=查验中票按类型一次性计(X-ray80/开箱260/MET350)。', '', '', '', '', '', '', '', '', ''])
w.append(['票号', '品类', '件数', '扣留通知日', '滞期天数', '免费期(天)', '滞港/空港费(USD)', '仓储费(USD)', '合计(USD)', '说明'])
style_header(w, 3, 10)
NOTE = {
 'BF-LAX-04': 'FDA食品接触核查：餐盘补FCN函与迁移检测',
 'BF-LAX-06': '归类质疑：背带申报6307.90，海关疑8715.00',
 'BF-JFK-04': '单证不符：发票与装箱单差USD2,400，滞期5天=免费期→滞港费0',
 'BF-JFK-05': '低报嫌疑：空运票免3天×USD120/天费率',
}
for tid, cat, qty, noti, days, dem, storage, total in det_cost:
    s = next(x for x in SHIPS if x[0] == tid)
    free = FREE_SEA if s[5] == '海运' else FREE_AIR
    w.append([tid, cat, qty, '2025-' + noti, days, free, dem, storage, total, NOTE[tid]])
w.append(['滞期合计', '', '', '', '', '', '', '', dem_total, '扣留4票'])
w.append([])
w.append(['查验费明细(查验中4票)', '', '', '', '', '', '', '', '', ''])
w.append(['票号', '查验类型', '', '', '', '', '', '', '费用(USD)', ''])
for tid, typ, fee in exam_rows:
    w.append([tid, typ, '', '', '', '', '', '', fee, ''])
w.append(['查验费合计', '', '', '', '', '', '', '', exam_total, ''])
w.append(['异常相关成本合计', '', '', '', '', '', '', '', dem_total + exam_total, '滞期60,520+查验费950'])
autowidth(w, [13, 14, 9, 12, 10, 10, 15, 13, 12, 56]); wrap_all(w)

w = wbk.create_sheet('处置时限与行动计划')
write_title(w, '处置时限与行动计划（CL-02/03）', 5)
w.append(['本页为管理建议与口径声明，供关务经理与运营中心决策参考。', '', '', '', ''])
w.append(['票号/类别', '扣留原因/状态', '时限起算', '处置时限至', '处置动作与升级'])
style_header(w, 3, 5)
for r in [
 ['BF-LAX-04', 'FDA食品接触材料核查', '通知11-11', '2025-11-17(今日到期)', '已补成分与迁移检测，FCN确认函今日内补齐→否则升级关务经理→法务'],
 ['BF-LAX-06', '归类质疑', '通知11-07', '2025-11-13', '归类说明11-12已提交(时限内)，催CBP裁定，备份预归类意见'],
 ['BF-JFK-04', '单证不符(48h)', '通知11-12', '2025-11-13(已逾期)', '更正发票与说明函即报CBP，同步升级关务经理，评估分拨改仓预案'],
 ['BF-JFK-05', '低报价格嫌疑', '通知11-13', '2025-11-26', '补采购合同/付款凭证/价格构成说明，窗口内'],
]:
    w.append(list(r))
w.append([])
for r in [
 ['P0优先处置(3票)', 'BF-LAX-04(FDA)、BF-LAX-06(归类)、BF-JFK-04(单证)——均在黑五缺口内，今日起每日早晚两报进度', '', '', ''],
 ['P1跟进(3票)', 'BF-LAX-03/BF-LAX-07查验超期：每日跟进查验进度+入仓改紧急slot；BF-JFK-05低报嫌疑窗口内补凭证', '', '', ''],
 ['P2关注(2票)', 'BF-LAX-05正常时限内跟进；BF-JFK-03补CPC证书防转扣留', '', '', ''],
 ['升级路径', '关务专员→关务经理→法务/财务；触发条件=处置时限逾期或缺口品类超48h未闭环（BF-JFK-04已触发）', '', '', ''],
 ['缺口应对', '黑五缺口62,500件(美西37,000/美东25,500)已同步运营中心：评估现货调拨、排播改期与空运补货预案', '', '', ''],
 ['口径说明', '判定依据附件04 CL-01~06；金额USD；基准日2025-11-17；需到货日2025-11-24；覆盖判定字段=预计FBA入仓日', '', '', ''],
]:
    w.append(list(r))
autowidth(w, [16, 24, 12, 20, 78]); wrap_all(w)
wbk.save(os.path.join(DEL, '黑五美国线在途货物海关放行状态跟踪与异常处置表.xlsx'))
print('deliverable saved')

# ============ stats.json ============
stats = {
 'baseline': '2025-11-17', 'need_by': '2025-11-24', 'inspect_limit_wd': INSPECT_LIMIT_WD,
 'ship_total': 12, 'status_cnt': st_cnt,
 'release_rate': {'num': n_released, 'den': 12, 'pct': '33.3%'},
 'inspect_wd': inspect_wd, 'inspect_overdue': overdue, 'inspect_watch': watch,
 'level': level, 'p0': p0, 'p1': p1, 'p2': p2,
 'abnormal_total': 6, 'normal': 4, 'watch': 2,
 'need_total': need_total, 'cover_total': cover_total, 'cover_rate': '28.6%',
 'gap_total': gap_total, 'gap_west': gap_west, 'gap_east': gap_east,
 'cover': cover,
 'demurrage': {r[0]: {'days': r[4], 'dem_fee': r[5], 'storage': r[6], 'total': r[7]} for r in det_cost},
 'demurrage_total': dem_total, 'exam_fees': {r[0]: r[2] for r in exam_rows}, 'exam_total': exam_total,
 'abnormal_cost_total': dem_total + exam_total,
 'deadlines': {k: v.isoformat() for k, v in deadlines.items()},
 'overdue_action': 'BF-JFK-04 (48h时限至11-13已逾期→升级)',
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json saved; gap', gap_total, 'dem', dem_total, 'exam', exam_total)
