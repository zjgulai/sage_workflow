#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037520255946532 生成商品下架清单（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，商品合规团队2026-01月度合规例行下架扫描（基准日2026-01-15）。
# 双触发事由：①在售SKU证照台账证照过期未续证 ②监管《禁售商品目录》2026-01版新增项命中在售SKU。
# 规则体系GR-01~08：全集圈定→证照效力判定（过期/临期30天/有效）→禁售命中映射（立即生效/过渡期）
# →例外剔除（已批准移出/审批中与驳回不移除）→P0/P1优先级分级→SKU×渠道执行单元展开→清单生成。
# 与同s3姊妹题差异化：T7=批次召回下架清单（质量事故触发+处置去向）；本题=合规例行清单
# （证照到期+禁售新增命中触发+例外保留审批），SKU普遍证照有效但禁售命中仍须下架。
# 自包含：SKU台账/规则/禁售清单/例外台账/渠道明细全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = dt.date(2026, 1, 15)     # 扫描基准日
WATCH_LIMIT = dt.date(2026, 2, 14)   # 临期上界=基准日+30天=次月扫描基准日
P0_DEADLINE = '2026-01-16 23:59'     # P0执行截止=清单生成后24h内
P1_DEADLINE = '2026-03-31 23:59'     # P1执行截止=BL-2604生效日2026-04-01前一日
EX_MAX_DAYS = 60                     # 例外期上限（GR-06）
BRAND = '棉朵BloomBaby'
SCAN = '2026年1月合规例行下架扫描'

def D(s):
    return dt.date.fromisoformat(s)

# ============ 附件01 在售SKU证照台账（SKU-01~SKU-24） ============
# (sku, 品名, 类目, 证照类型, 证照编号, 证照到期日, 备注)
SKUS = [
 ('SKU-01','棉柔云感纸尿裤NB码','婴儿纸尿裤','质检报告','QC-2025-0601','2027-06-30','年度复检合格'),
 ('SKU-02','婴儿保湿面霜50g','婴童护肤','普通化妆品备案','GZ-2023-0208','2026-02-10','备案续期材料整理中'),
 ('SKU-03','婴儿手口湿巾80抽×3包','婴儿湿巾','消毒产品卫生安全评价报告','WS-2022-0311','2025-12-31','续证加急办理中，例外申请EX-03审批中'),
 ('SKU-04','柔薄透气拉拉裤XL码','婴儿纸尿裤','质检报告','QC-2025-1104','2026-11-30',''),
 ('SKU-05','婴儿纯棉连体衣0-6月','婴儿服饰','纺织品质检报告','FZ-2025-0832','2026-08-31',''),
 ('SKU-06','婴幼儿PPSU奶瓶240ml','喂养用品','食品接触材料检测报告','JC-2025-0918','2026-09-30',''),
 ('SKU-07','柔芯环腰纸尿裤L码','婴儿纸尿裤','年度质检报告','QC-2024-1207','2025-12-20','续证申请未提交'),
 ('SKU-08','婴儿硅胶奶嘴M号','喂养用品','检测报告','JC-2025-1026','2026-10-31',''),
 ('SKU-09','婴儿洗发沐浴露二合一300ml','婴童洗护','普通化妆品备案','GZ-2023-0128','2026-01-28','备案续期已提交待受理'),
 ('SKU-10','婴幼儿营养米饼','婴儿辅食','食品生产许可SC','SC-2024-0330','2027-03-31',''),
 ('SKU-11','儿童可吞咽牙膏草莓味60g','婴童口腔护理','化妆品备案（牙膏类）','GZ-2021-0142','2026-01-05','备案变更未完成'),
 ('SKU-12','婴儿恒温睡袋秋冬款','婴儿寝居','质检报告','QC-2025-0719','2026-07-31',''),
 ('SKU-13','婴幼儿早教布书套装','婴童玩具','玩具CCC认证','CCC-2023-0518','2028-05-31',''),
 ('SKU-14','婴幼儿高铁米粉原味','婴儿辅食','食品生产许可SC','SC-2023-1227','2025-12-28','续证已获省局受理回执2026-01-08，例外EX-01已批准'),
 ('SKU-15','婴儿纱布口水巾6条装','婴童纺织','纺织品质检报告','FZ-2025-0633','2026-06-30','证照有效，命中BL-2601禁售项'),
 ('SKU-16','婴儿隔尿垫防水款','婴儿寝居','质检报告','QC-2025-0922','2026-09-30',''),
 ('SKU-17','儿童实木积木桶','婴童玩具','玩具CCC认证','CCC-2022-1215','2027-12-31',''),
 ('SKU-18','儿童保温杯316不锈钢','儿童餐具水杯','检测报告','JC-2025-0204','2026-02-05','年度检测预约中'),
 ('SKU-19','硅胶咬咬乐磨牙棒','婴童玩具','检测报告','JC-2025-0527','2026-05-31','证照有效，命中BL-2602禁售项'),
 ('SKU-20','婴幼儿核桃油辅食油','婴儿辅食','食品生产许可SC','SC-2024-0131','2027-01-31',''),
 ('SKU-21','磁力建构片玩具64件','婴童玩具','玩具CCC认证','CCC-2022-0830','2027-08-31','证照有效，命中BL-2604过渡期'),
 ('SKU-22','跨境婴儿液态配方奶6瓶装','婴配食品（跨境）','跨境正面清单备案','KJ-2025-1018','2026-10-31','证照有效，命中BL-2603禁售项'),
 ('SKU-23','磁性钓鱼玩具亲子款','婴童玩具','玩具CCC认证','CCC-2022-0429','2027-04-30','证照有效，命中BL-2604过渡期，例外EX-02已批准'),
 ('SKU-24','婴儿抚触按摩油','婴童护肤','普通化妆品备案','GZ-2024-1231','2026-12-31',''),
]
assert len(SKUS) == 24

def cert_status(exp):
    e = D(exp)
    if e < BASE_DATE:
        return '过期'
    if e <= WATCH_LIMIT:
        return '临期'
    return '有效'

EXPIRED = [s[0] for s in SKUS if cert_status(s[5]) == '过期']
WATCH = [s[0] for s in SKUS if cert_status(s[5]) == '临期']
VALID = [s[0] for s in SKUS if cert_status(s[5]) == '有效']
assert EXPIRED == ['SKU-03', 'SKU-07', 'SKU-11', 'SKU-14'], EXPIRED
assert WATCH == ['SKU-02', 'SKU-09', 'SKU-18'], WATCH
assert len(VALID) == 17, VALID

# ============ 附件03 监管禁售清单2026-01版新增项（BL-2601~BL-2604） ============
# (禁售项编号, 条目, 监管文号, 发布日, 生效日, 过渡期, 判定依据)
BLS = [
 ('BL-2601','含荧光增白剂的可入口婴儿纺织品（口水巾/咬咬巾/围嘴）','市监特品〔2025〕87号附件1','2025-12-30','2026-01-10','无（立即生效）','荧光增白剂检出即为命中，不限量'),
 ('BL-2602','邻苯二甲酸酯含量>0.1%的软塑料/硅胶婴儿啃咬玩具','市监特品〔2025〕87号附件2','2025-12-30','2026-01-12','无（立即生效）','抽检DEHP/DBP/BBP任一>0.1%即命中'),
 ('BL-2603','未取得婴幼儿配方食品注册且宣称可替代母乳的跨境液态配方奶','市监特品〔2025〕87号附件3','2025-12-30','2026-01-05','无（立即生效）','未持婴配注册证+宣称替代母乳双要件同时成立'),
 ('BL-2604','含高磁通量小部件（磁通量指数>50kG²mm²）的儿童玩具','市监特品〔2025〕87号附件4','2025-12-30','2026-04-01','90天（发布日至生效日）','磁通量指数实测>50kG²mm²且小部件可吞入'),
]
# (sku, 命中禁售项, 命中证据)
HITS = [
 ('SKU-15','BL-2601','2025-12监管抽检报告JC-P-2512：荧光增白剂检出'),
 ('SKU-19','BL-2602','2025-12监管抽检报告JC-P-2518：DEHP实测0.34%>0.1%'),
 ('SKU-22','BL-2603','商品详情页宣称"可替代母乳"且未持婴幼儿配方注册证'),
 ('SKU-21','BL-2604','磁力片磁通量指数实测58kG²mm²>50且单件可吞入'),
 ('SKU-23','BL-2604','磁性钓鱼玩具小磁件磁通量指数55kG²mm²>50'),
]
HIT_OF = {h[0]: h for h in HITS}
IMMEDIATE = sorted(s for s, bl, _ in HITS if D(dict((b[0], b) for b in BLS)[bl][4]) <= BASE_DATE)
GRACE = sorted(s for s, bl, _ in HITS if D(dict((b[0], b) for b in BLS)[bl][4]) > BASE_DATE)
assert IMMEDIATE == ['SKU-15', 'SKU-19', 'SKU-22'], IMMEDIATE
assert GRACE == ['SKU-21', 'SKU-23'], GRACE

# ============ 附件04 例外保留申请与审批台账（EX-01~EX-04） ============
# (申请编号, sku, 事由, 申请材料, 初审, 终审, 状态, 例外期至, 解除条件)
EXS = [
 ('EX-01','SKU-14','证照过期但续证申请已获监管受理，申请受理期内保留在售','省药监局受理回执（2026-01-08）','合规负责人 2026-01-09 通过','法务 2026-01-10 通过','已批准','2026-02-28','新证下发或例外期届满（先到为准）'),
 ('EX-02','SKU-23','BL-2604设90天过渡期，申请过渡期内消化在库库存','在库130件消化计划（天猫/京东/抖音）','合规负责人 2026-01-11 通过','法务 2026-01-12 通过','已批准','2026-03-10','例外期届满或在库清零（先到为准）'),
 ('EX-03','SKU-03','续证加急办理中，申请宽限至2026-02-15','加急续证受理说明','合规负责人 2026-01-13 通过','法务终审未完成','审批中','—','审批未决，不生成例外'),
 ('EX-04','SKU-15','申请过渡期消化在库库存970件','在库消化计划','合规负责人 2026-01-14 通过','法务 2026-01-14 驳回：立即生效禁售项不得批准例外（GR-06）','已驳回','—','不生成例外，照常下架'),
]
APPROVED = {e[1]: e for e in EXS if e[6] == '已批准'}
PENDING = {e[1]: e for e in EXS if e[6] == '审批中'}
REJECTED = {e[1]: e for e in EXS if e[6] == '已驳回'}
assert set(APPROVED) == {'SKU-14', 'SKU-23'}
assert set(PENDING) == {'SKU-03'} and set(REJECTED) == {'SKU-15'}
# GR-06校验：例外期≤批准日+60天且不晚于禁售生效日
assert (D('2026-02-28') - D('2026-01-10')).days <= EX_MAX_DAYS
assert (D('2026-03-10') - D('2026-01-12')).days <= EX_MAX_DAYS and D('2026-03-10') < D('2026-04-01')

# ============ 附件05 SKU渠道在售与库存明细（SKU×渠道） ============
CHANNEL_ORDER = ['自营商城', '天猫国际', '京东国际', '抖音电商']
CHANNELS = OrderedDict([
 ('SKU-01', [('自营商城', 380), ('天猫国际', 520), ('京东国际', 310), ('抖音电商', 150)]),
 ('SKU-02', [('自营商城', 220), ('天猫国际', 160)]),
 ('SKU-03', [('自营商城', 320), ('天猫国际', 180), ('京东国际', 95)]),
 ('SKU-04', [('自营商城', 410), ('天猫国际', 480), ('京东国际', 260), ('抖音电商', 170)]),
 ('SKU-05', [('天猫国际', 140), ('京东国际', 90)]),
 ('SKU-06', [('自营商城', 180), ('天猫国际', 230), ('京东国际', 120)]),
 ('SKU-07', [('自营商城', 210), ('天猫国际', 140)]),
 ('SKU-08', [('天猫国际', 160), ('抖音电商', 80)]),
 ('SKU-09', [('自营商城', 130), ('京东国际', 70)]),
 ('SKU-10', [('天猫国际', 190), ('京东国际', 110), ('抖音电商', 60)]),
 ('SKU-11', [('天猫国际', 150), ('京东国际', 80), ('抖音电商', 60)]),
 ('SKU-12', [('自营商城', 170), ('天猫国际', 140)]),
 ('SKU-13', [('京东国际', 90), ('抖音电商', 50)]),
 ('SKU-14', [('自营商城', 180), ('天猫国际', 95)]),
 ('SKU-15', [('自营商城', 400), ('天猫国际', 260), ('京东国际', 190), ('抖音电商', 120)]),
 ('SKU-16', [('自营商城', 120), ('京东国际', 85)]),
 ('SKU-17', [('天猫国际', 150), ('京东国际', 100), ('抖音电商', 55)]),
 ('SKU-18', [('自营商城', 110), ('天猫国际', 75)]),
 ('SKU-19', [('自营商城', 90), ('抖音电商', 70)]),
 ('SKU-20', [('天猫国际', 130), ('京东国际', 90)]),
 ('SKU-21', [('自营商城', 130), ('京东国际', 85), ('抖音电商', 45)]),
 ('SKU-22', [('天猫国际', 230), ('京东国际', 110)]),
 ('SKU-23', [('天猫国际', 60), ('京东国际', 40), ('抖音电商', 30)]),
 ('SKU-24', [('自营商城', 140), ('天猫国际', 100), ('京东国际', 60)]),
])
SLA = {'自营商城': '2h', '天猫国际': '24h', '京东国际': '24h', '抖音电商': '24h'}

# ============ 计算：P0/P1/例外保留/观察/正常 ============
p0 = sorted((set(EXPIRED) | set(IMMEDIATE)) - set(APPROVED))
p1 = sorted(set(GRACE) - set(APPROVED))
kept = sorted(APPROVED)
normal = sorted(set(s[0] for s in SKUS) - set(p0) - set(p1) - set(kept) - set(WATCH))
assert p0 == ['SKU-03', 'SKU-07', 'SKU-11', 'SKU-15', 'SKU-19', 'SKU-22'], p0
assert p1 == ['SKU-21'], p1
assert kept == ['SKU-14', 'SKU-23'] and len(normal) == 12
delist = p0 + p1
exec_units = sum(len(CHANNELS[s]) for s in delist)
stock_total = sum(q for s in delist for _, q in CHANNELS[s])
assert exec_units == 19 and stock_total == 2965, (exec_units, stock_total)

SKU_OF = {s[0]: s for s in SKUS}
TRIG_OF = {}
for s in delist:
    if s in HIT_OF:
        bl = HIT_OF[s][1]
        b = dict((b[0], b) for b in BLS)[bl]
        TRIG_OF[s] = ('禁售命中·立即生效' if s in IMMEDIATE else '禁售命中·过渡期',
                      bl, f'{bl}（{b[4]}生效）')
    else:
        TRIG_OF[s] = ('证照过期', SKU_OF[s][4],
                      f'{SKU_OF[s][3]}{SKU_OF[s][4]}（{SKU_OF[s][5]}到期）')
EX_MARK = {'SKU-03': 'EX-03审批中', 'SKU-15': 'EX-04驳回'}

print('过期', EXPIRED, '临期', WATCH, '有效', len(VALID))
print('禁售命中: 立即', IMMEDIATE, '过渡期', GRACE)
print('P0', p0, 'P1', p1, '例外保留', kept, '正常', len(normal))
print('执行单元', exec_units, '库存合计', stock_total)

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在售SKU证照台账'
write_title(ws, f'{BRAND} · 附件01 在售SKU证照台账（{SCAN}基准日{BASE_DATE}）', 8)
ws.append([])
hdr = ['SKU编号', '品名', '类目', '证照类型', '证照编号', '证照到期日', '证照状态（基准日复算）', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5], cert_status(s[5]), s[6]])
autowidth(ws, [9, 26, 16, 24, 14, 12, 18, 40])
wrap_all(ws, ws.max_row - len(SKUS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('扫描基准日', f'{BASE_DATE}（2026年1月月度合规例行扫描，本期扫描区间2025-12-16~2026-01-15）'),
 ('证照状态口径', f'过期=证照到期日<基准日{BASE_DATE}（触发下架）；临期=基准日≤到期日≤基准日+30天即{WATCH_LIMIT}（列预警观察，不入下架清单）；有效=到期日>{WATCH_LIMIT}'),
 ('台账统计', f'在售SKU共24项：过期{len(EXPIRED)}项（{"/".join(EXPIRED)}）、临期{len(WATCH)}项（{"/".join(WATCH)}）、有效{len(VALID)}项'),
 ('证照有效≠合规豁免', '证照状态仅判证照维度；SKU-15/19/21/22/23证照均有效但命中禁售清单仍须下架或例外审批（见附件03）'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_在售SKU证照台账.xlsx')); print('att01 done')

# ============ 附件02 ============
RULES = [
 ('GR-01','清单口径',f'本清单为月度合规例行下架清单：扫描基准日{BASE_DATE}，全集=附件01在售SKU-01~SKU-24共24项；触发事由=证照过期+监管《禁售商品目录》2026-01版新增命中；本清单不覆盖批次质量事故触发的召回下架（另走召回清单口径）','月度例行扫描，与批次召回清单分属不同触发口径'),
 ('GR-02','证照效力判定',f'到期日<基准日→过期（触发下架）；基准日≤到期日≤基准日+30天（{WATCH_LIMIT}）→临期（列预警观察，不入清单）；到期日>{WATCH_LIMIT}→有效','临期窗口固定30天，证照续证受理中的过期SKU仍按过期判定'),
 ('GR-03','禁售命中判定','SKU命中附件03禁售清单2026-01版新增项即触发下架；生效日≤基准日→立即生效项（P0）；生效日>基准日→过渡期项（P1，执行截止=生效日前一日23:59）；存量禁售项已在往期清单处置，本期只判新增项','命中以附件03映射与证据为准，证照有效不豁免禁售命中'),
 ('GR-04','例外剔除','例外台账状态=已批准且例外期至>基准日的SKU移出下架清单，列例外保留清单；审批中/已驳回/已到期的申请不移除，SKU照常下架','审批中SKU先下架后复核，批准后可凭复核恢复上架'),
 ('GR-05','优先级分级',f'P0立即下架=证照过期（未被例外移出）+禁售立即生效项，清单生成后24h内全渠道执行（截止{P0_DEADLINE}）；P1限期下架=禁售过渡期项，生效日前一日23:59前执行（截止{P1_DEADLINE}）；预警观察与例外保留项不进入下架清单','优先级决定渠道工单时限'),
 ('GR-06','例外审批','例外保留申请二级审批=合规负责人初审+法务终审；例外期≤批准日+60天且不得晚于禁售生效日；立即生效禁售项不得批准例外','例外审批留痕可回溯'),
 ('GR-07','执行单元展开','下架执行单元=SKU×在售渠道；逐单元记录渠道/在售库存/渠道SLA；渠道SLA=自营商城2h、平台渠道（天猫国际/京东国际/抖音电商）24h','例外保留与观察SKU不计入执行单元'),
 ('GR-08','清单字段与复核','清单必含字段=SKU编号/品名/触发事由/证照或禁售项编号/优先级/下架时限/渠道范围/在售库存/例外标记；复核链=合规专员生成→合规负责人初审→法务终审→下发渠道运营','清单版本=月度扫描期次（本期2026-01）'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '扫描规则'
write_title(ws, f'{BRAND} · 附件02 合规例行下架扫描规则（GR-01~08，{SCAN}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 16, 100, 36]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('扫描KPI与字段规范')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('扫描期次', '2026-01月度例行扫描（每月15日基准日），本期触发=证照到期核查+禁售清单2026-01版新增命中'),
 ('清单必含字段', 'SKU编号/品名/触发事由/证照或禁售项编号/优先级/下架时限/渠道范围/在售库存/例外标记（GR-08）'),
 ('优先级与SLA', f'P0=24h内全渠道（截止{P0_DEADLINE}，自营商城2h先行）；P1=生效日前一日（截止{P1_DEADLINE}）'),
 ('复核链', '合规专员生成清单→合规负责人初审→法务终审→下发渠道运营执行，复核记录归档'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_合规例行下架扫描规则.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '禁售清单2026-01版新增项'
write_title(ws, f'{BRAND} · 附件03 监管《禁售商品目录》2026-01版新增项（发布日2025-12-30）', 7)
ws.append([])
hdr = ['禁售项编号', '禁售条目', '监管文号', '发布日', '生效日', '过渡期', '命中判定依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for b in BLS: ws.append(list(b))
autowidth(ws, [10, 44, 24, 12, 12, 22, 40]); wrap_all(ws, ws.max_row - len(BLS) + 1)
ws = wb.create_sheet('SKU命中映射')
write_title(ws, '命中映射（本期新增项命中在售SKU共5项：立即生效3项+过渡期2项）', 5)
ws.append([])
hdr = ['SKU编号', '品名', '命中禁售项', '命中证据', '生效判定']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s, bl, ev in HITS:
    ws.append([s, SKU_OF[s][1], bl, ev, '立即生效（P0）' if s in IMMEDIATE else '过渡期（P1，截止2026-03-31）'])
autowidth(ws, [9, 26, 12, 52, 26]); wrap_all(ws, ws.max_row - len(HITS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('生效判定口径', f'生效日≤基准日{BASE_DATE}→立即生效项（P0立即下架）；生效日>基准日→过渡期项（P1限期下架，执行截止=生效日前一日23:59）'),
 ('命中5项', '立即生效3项：SKU-15←BL-2601、SKU-19←BL-2602、SKU-22←BL-2603；过渡期2项：SKU-21/SKU-23←BL-2604（生效2026-04-01，截止2026-03-31）'),
 ('存量禁售项', '禁售清单存量条目已在往期月度清单处置完毕，本期仅判2026-01版新增项BL-2601~BL-2604'),
 ('证照有效不豁免', '命中SKU的证照均有效（见附件01），证照维度不构成豁免，禁售命中仍须下架或走例外审批'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_监管禁售清单2026-01版与命中映射.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '例外保留申请台账'
write_title(ws, f'{BRAND} · 附件04 例外保留申请与审批台账（基准日{BASE_DATE}）', 9)
ws.append([])
hdr = ['申请编号', '申请SKU', '申请事由', '申请材料', '初审', '终审', '状态', '例外期至', '解除条件']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for e in EXS: ws.append(list(e))
autowidth(ws, [9, 9, 40, 30, 24, 42, 9, 12, 30]); wrap_all(ws, ws.max_row - len(EXS) + 1)
ws2 = wb.create_sheet('审批规则')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('审批链', '二级审批=合规负责人初审+法务终审，两级均通过方为已批准；任一未完成=审批中；终审否决=已驳回'),
 ('例外期上限', '例外期≤批准日+60天且不晚于禁售生效日（GR-06）：EX-01批准2026-01-10例外至2026-02-28（48天）；EX-02批准2026-01-12例外至2026-03-10（58天，≤生效日2026-04-01）'),
 ('不得例外情形', '立即生效禁售项不得批准例外：EX-04（SKU-15，BL-2601立即生效）法务终审驳回，照常下架'),
 ('剔除口径（GR-04）', '已批准且例外期至>基准日→移出下架清单列例外保留；审批中/已驳回/已到期不移除，SKU照常下架；审批中SKU批后可凭复核恢复上架'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_例外保留申请与审批台账.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU渠道在售明细'
write_title(ws, f'{BRAND} · 附件05 SKU渠道在售与库存明细（基准日{BASE_DATE}）', 6)
ws.append([])
hdr = ['SKU编号', '品名', '渠道', '在售状态', '在售库存（件）', '渠道下架SLA']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
n_rows = 0
for s in SKUS:
    for ch, q in CHANNELS[s[0]]:
        ws.append([s[0], s[1], ch, '在售', q, SLA[ch]]); n_rows += 1
autowidth(ws, [9, 26, 12, 9, 13, 13]); wrap_all(ws, ws.max_row - n_rows + 1)
ws2 = wb.create_sheet('渠道SLA口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('渠道下架SLA', '自营商城=2h内完成下架；平台渠道（天猫国际/京东国际/抖音电商）=24h内完成下架并复核残余曝光'),
 ('执行单元口径', '下架执行单元=SKU×在售渠道（GR-07），仅对进入下架清单的SKU展开；例外保留与预警观察SKU不计入执行单元'),
 ('本期执行账', f'下架SKU {len(delist)}项展开执行单元{exec_units}个，在售库存合计{stock_total}件'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_SKU渠道在售与库存明细.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清单概况'
write_title(ws, f'{BRAND} · 2026年1月合规例行商品下架清单（扫描基准日{BASE_DATE} · 依据附件02 GR-01~08）', 2)
ws.append([])
for a, b in [
 ('扫描口径', f'月度合规例行扫描（期次2026-01）：全集=附件01在售SKU共24项，触发事由=证照过期未续证+监管《禁售商品目录》2026-01版新增命中'),
 ('证照效力判定', f'过期4项（SKU-03/07/11/14）、临期3项（SKU-02/09/18）、有效17项（GR-02，临期窗口至{WATCH_LIMIT}）'),
 ('禁售命中判定', '新增4项命中5项SKU：立即生效3项（SKU-15←BL-2601、SKU-19←BL-2602、SKU-22←BL-2603）、过渡期2项（SKU-21/23←BL-2604，生效2026-04-01）'),
 ('例外剔除', '已批准2项移出（EX-01→SKU-14、EX-02→SKU-23列例外保留）；审批中EX-03（SKU-03）与已驳回EX-04（SKU-15）不移除'),
 ('清单构成', f'下架合计7项=P0立即下架6项+P1限期下架1项；触发构成=证照类3项+禁售类4项；渠道执行单元{exec_units}个、在售库存合计{stock_total}件'),
 ('分类闭合', '下架7+例外保留2+预警观察3+正常在售12=24项闭合；证照有效不等于合规豁免（5项命中SKU证照均有效）'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('下架清单')
hdr = ['SKU编号', '品名', '触发事由', '编号溯源', '优先级', '下架时限', '渠道执行单元', '在售库存（件）', '例外标记']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in p0 + p1:
    trig, code, code_txt = TRIG_OF[s]
    chs = CHANNELS[s]
    ws.append([s, SKU_OF[s][1], trig if trig == '证照过期' else trig,
               code_txt, 'P0立即下架' if s in p0 else 'P1限期下架',
               P0_DEADLINE if s in p0 else P1_DEADLINE,
               '/'.join(c for c, _ in chs) + f'（{len(chs)}单元）',
               sum(q for _, q in chs), EX_MARK.get(s, '—')])
ws.append(['合计', f'P0×{len(p0)}+P1×{len(p1)}=7项；执行单元{exec_units}个；库存合计{stock_total}件', '', '', '', '', '', '', ''])
autowidth(ws, [9, 26, 20, 40, 11, 17, 30, 13, 12]); wrap_all(ws, 2)

ws = wb.create_sheet('例外保留清单')
hdr = ['SKU编号', '品名', '例外申请', '审批状态', '例外期至', '解除条件', '例外期内在售渠道', '说明']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in kept:
    e = APPROVED[s]
    ws.append([s, SKU_OF[s][1], e[0], '已批准（初审+终审通过）', e[7], e[8],
               '/'.join(c for c, _ in CHANNELS[s]), e[2]])
for s, exid, st, note in [('SKU-03', 'EX-03', '审批中', '不移除下架清单：法务终审未完成，SKU照常下架（P0），批后可凭复核恢复上架'),
                          ('SKU-15', 'EX-04', '已驳回', '不移除下架清单：立即生效禁售项不得批准例外（GR-06），SKU照常下架（P0）')]:
    ws.append([s, SKU_OF[s][1], exid, st, '—', '—', '—', note])
autowidth(ws, [9, 26, 9, 24, 12, 34, 22, 50]); wrap_all(ws, 2)

ws = wb.create_sheet('预警观察清单')
hdr = ['SKU编号', '品名', '证照类型', '证照编号', '证照到期日', '距基准日（天）', '续证跟踪要求']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in WATCH:
    sku = SKU_OF[s]
    ws.append([s, sku[1], sku[3], sku[4], sku[5], (D(sku[5]) - BASE_DATE).days,
               f'{WATCH_LIMIT}次月扫描基准日前取得续证/年检受理回执，逾期转下架清单'])
autowidth(ws, [9, 26, 22, 14, 12, 13, 56]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('口径复算', f'全集24项=过期4+临期3+有效17；禁售命中5项=立即3+过渡期2；下架7项=P0×6+P1×1；例外保留2、预警观察3、正常12；执行单元19、库存合计2965件；全部可由附件01~05按GR-01~08复算'),
 ('时限口径', f'P0=清单生成后24h内全渠道下架（截止{P0_DEADLINE}，自营商城2h先行）；P1=禁售生效日前一日{P1_DEADLINE}前下架'),
 ('例外校验', 'EX-01例外期2026-02-28≤批准日2026-01-10+60天；EX-02例外期2026-03-10≤批准日2026-01-12+60天且≤BL-2604生效日2026-04-01（GR-06）'),
 ('复核链', '合规专员生成清单→合规负责人初审→法务终审→下发渠道运营执行；复核记录随清单版本2026-01归档'),
 ('口径区分', '本清单为月度合规例行触发（证照到期+禁售新增命中），与批次质量事故触发的召回下架清单分属不同口径，召回清单另含批次溯源与处置去向字段'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '2026年1月合规例行商品下架清单.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('base_date', str(BASE_DATE)), ('watch_limit', str(WATCH_LIMIT)),
 ('p0_deadline', P0_DEADLINE), ('p1_deadline', P1_DEADLINE),
 ('sku_n', len(SKUS)),
 ('cert', OrderedDict([('expired', EXPIRED), ('watch', WATCH), ('valid_n', len(VALID))])),
 ('bl_new_n', len(BLS)),
 ('hits', OrderedDict([('immediate', IMMEDIATE), ('grace', GRACE), ('total_n', len(HITS))])),
 ('exceptions', OrderedDict([('approved', kept), ('pending', list(PENDING)), ('rejected', list(REJECTED)),
                             ('ex01_until', '2026-02-28'), ('ex02_until', '2026-03-10')])),
 ('delist', OrderedDict([('p0', p0), ('p1', p1), ('total_n', len(delist)),
                         ('by_trigger', OrderedDict([('cert', 3), ('bl_immediate', 3), ('bl_grace', 1)]))])),
 ('watch_n', len(WATCH)), ('normal_n', len(normal)),
 ('exec_units', exec_units), ('stock_total', stock_total),
 ('closure', '下架7+例外保留2+预警观察3+正常12=24'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
