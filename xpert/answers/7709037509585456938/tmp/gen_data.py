#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509585456938 零售产品需求与发布工作流 > 分析零售业务需求
场景：棉朵BloomBaby 客户体验部「客服工单智能分流」立项前业务需求分析
  （基准日 2026-01-12，数据窗口 90 天 2025-10-14~2026-01-11，覆盖双11+年货节预热）。
  从工单意图样本 + 客服运营现状 + 需求候选池 + 可行性投入测算，
  按附件05评估模型（R1~R6/G1~G3）输出 P0/P1 立项需求清单与需求声明。
与参考题 7705056412347338550（春季新品 SKU 立项评分）及姊妹题 T9（门店导购小程序）差异：
  - 业务域：客服中台/NLP 智能分流（非商品选品、非门店工具）；
  - 数据结构：工单意图标注样本 + 坐席组运营痛点 + 可行性 ROI 测算；
  - 模型：S1 覆盖率（占比非封顶）、S2 痛点严重度求和、S3 可行性档位、S4 首年 ROI 档位；
    门槛含隐私合规预审与训练数据可得性；G2 为 P0/P1 分级（非名额制取前 N）。
产出：attachments 5 份 xlsx + deliverables 1 份 xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037509585456938")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

COMPANY = '棉朵BloomBaby'
AS_OF = '2026-01-12'
WINDOW = '90天（2025-10-14~2026-01-11）'

# ============ 附件01 工单意图样本数据 ============
# (意图编号, 意图名称, 业务域, 90天工单量, 人工分流错分率%, 夜间占比%, 外语占比%, NLP标注样本量, 典型原文)
INTENTS = [
    ('I01', '商品尺码规格咨询',   '售前咨询', 4200, 6,  22, 8,  2400, '"NB码和S码差多少，12斤穿哪个"'),
    ('I02', '产品功能使用咨询',   '售前咨询', 3600, 9,  24, 6,  2000, '"辅食机蒸煮档位怎么用"'),
    ('I03', '促销与优惠券咨询',   '售前咨询', 5800, 5,  26, 10, 3200, '"满299减50能和会员券叠吗"'),
    ('I04', '库存与到货时间咨询', '售前咨询', 2900, 7,  21, 7,  1600, '"吸管杯Pro什么时候补货"'),
    ('I05', '比价与保价咨询',     '售前咨询', 1300, 11, 18, 3,  700,  '"昨天买贵了能补差价吗"'),
    ('I06', '物流进度查询',       '物流配送', 6200, 8,  28, 12, 3500, '"包裹卡在转运中心三天了"'),
    ('I07', '物流破损丢件异常',   '物流配送', 2400, 15, 20, 9,  1300, '"收到外箱破损内物压坏"'),
    ('I08', '修改收货地址',       '物流配送', 1600, 12, 19, 5,  900,  '"地址填错了能改吗"'),
    ('I09', '发货时效咨询',       '物流配送', 1800, 9,  25, 8,  1000, '"年货节下单几天能发"'),
    ('I10', '退货申请与政策',     '售后退换', 4100, 10, 23, 11, 2300, '"七天无理由退货怎么操作"'),
    ('I11', '换货申请',           '售后退换', 2300, 13, 20, 6,  1200, '"尺码小了想换大一码"'),
    ('I12', '退款进度查询',       '售后退换', 2800, 12, 24, 9,  1500, '"退款三天了还没到账"'),
    ('I13', '商品质量问题投诉',   '售后退换', 1900, 18, 18, 7,  1000, '"纸尿裤漏尿孩子红屁股"'),
    ('I14', '使用故障排查',       '售后退换', 1500, 16, 22, 5,  800,  '"辅食机打不动胡萝卜"'),
    ('I15', '支付失败与扣款异常', '支付账户', 1400, 14, 21, 6,  800,  '"扣了钱订单还是待支付"'),
    ('I16', '发票开具',           '支付账户', 1100, 6,  15, 2,  600,  '"要开企业抬头发票"'),
    ('I17', '账户与登录问题',     '支付账户', 900,  10, 26, 4,  400,  '"手机号换了登不上去"'),
    ('I18', '会员积分权益',       '支付账户', 800,  8,  20, 2,  350,  '"积分为什么没到账"'),
    ('I19', '商品真伪与资质查询', '其他综合', 500,  5,  14, 3,  260,  '"能查防伪码吗"'),
    ('I20', '投诉与建议',         '其他综合', 700,  22, 16, 2,  380,  '"客服态度差要求投诉"'),
    ('I21', '海外订单关税咨询',   '其他综合', 600,  17, 30, 68, 200,  '"¿Cuánto tarda la aduana?"'),
    ('I22', '批发与团购咨询',     '其他综合', 400,  9,  10, 1,  120,  '"月子中心批量采购有折扣吗"'),
    ('I23', '直播活动咨询',       '其他综合', 350,  7,  35, 1,  80,   '"今晚直播间抽奖规则"'),
    ('I24', '其他杂项',           '其他综合', 1200, 31, 24, 4,  0,    '"（无法归类的混合诉求）"'),
]
IVOL = {t[0]: t[3] for t in INTENTS}
ISAMPLE = {t[0]: t[7] for t in INTENTS}
IDOMAIN = {t[0]: t[2] for t in INTENTS}
TOTAL_VOL = sum(t[3] for t in INTENTS)                      # 50,350
SAMPLE_MIN = 500                                          # 意图级训练样本充足阈值
N_TICKETS_NIGHT = round(sum(t[3] * t[5] / 100 for t in INTENTS))
N_TICKETS_FOREIGN = round(sum(t[3] * t[6] / 100 for t in INTENTS))
N_TICKETS_MISROUTE = round(sum(t[3] * t[4] / 100 for t in INTENTS))
N_SAMPLE_TOTAL = sum(t[7] for t in INTENTS)

# ============ 附件02 客服运营现状 ============
# 渠道分布（量×占比合计=总工单量）
CHANNELS = [
    ('App在线客服', 23161, '46.0%', '内嵌IM，图文为主'),
    ('小程序商城',   11077, '22.0%', '订单页入口，图文'),
    ('电话客服',     7049,  '14.0%', '语音工单，含IVR'),
    ('邮件',         6042,  '12.0%', '跨境与客诉主渠道'),
    ('社媒私信',     3021,  '6.0%',  'TikTok/INS私信归集'),
]
assert sum(c[1] for c in CHANNELS) == TOTAL_VOL
# 坐席组：(组名, 人数, 日均处理量, 首响30min达标率%, 组内错分流出率%, 备注)
SEAT_GROUPS = [
    ('售前咨询组', 12, 240, 82, 9,  '承接I01~I05类，大促借调6人'),
    ('物流查询组', 10, 150, 76, 13, '承接I06~I09类，夜间仅1人'),
    ('售后退换组', 9,  95,  74, 15, '承接I10~I14类，错分流入最多'),
    ('技术支持组', 4,  45,  85, 8,  '承接I14/I15/I17类故障'),
    ('VIP与外语组', 2, 30,  79, 18, '仅1名双语坐席，外语工单排队>30min'),
]
# 痛点清单：(编号, 痛点, 严重度1-10, 量化影响, 关联需求候选)
PAINS = [
    ('PA-01', '意图判分靠人工，分流错分率高', 9,
     f'90天错分工单约{N_TICKETS_MISROUTE}单（错分率{N_TICKETS_MISROUTE/TOTAL_VOL*100:.1f}%），错分需二次转派平均多耗时22min', 'DR-01'),
    ('PA-02', '路由靠班组长经验，跨组转派率高', 8,
     '跨组二次转派率14%，路由规则无系统承载，新班组长上手需4周', 'DR-02'),
    ('PA-03', '夜间22:00-08:00无人值守，工单积压', 8,
     f'夜间工单约{N_TICKETS_NIGHT}单（占{N_TICKETS_NIGHT/TOTAL_VOL*100:.1f}%）次日首响>4h，夜间差评占比31%', 'DR-03、DR-06'),
    ('PA-04', '大促峰值分流吞吐不足', 7,
     '双11峰值日4,200单/日，人工派单积压峰值9小时，临时工错分率翻倍', 'DR-01、DR-02'),
    ('PA-05', '疑难/低置信工单误答，质检扣分', 6,
     '质检月抽样误答率4.8%，无低置信工单复核通道，错误答复致二次进线', 'DR-03'),
    ('PA-06', 'EN/ES外语工单仅1名双语坐席', 7,
     f'外语工单约{N_TICKETS_FOREIGN}单（占{N_TICKETS_FOREIGN/TOTAL_VOL*100:.1f}%）排队>30min，西语工单常次日才处理', 'DR-05'),
    ('PA-07', '重复进线占坐席工时', 5,
     '同一问题多次进线约占工时18%（物流进度/退款进度最集中），无自动合并机制', 'DR-07'),
    ('PA-08', '情绪激化工单未加急，升级投诉', 8,
     '含激烈措辞工单未被优先处理，升级投诉率2.3%，客诉组要求加急识别', 'DR-04'),
    ('PA-09', '绩效看板口径混乱', 4,
     '坐席绩效统计口径与排班表不一致，属客服系统既有迭代范围', 'DR-08'),
]
PAIN_SEV = {p[0]: p[2] for p in PAINS}

# ============ 附件03 分流需求候选池 ============
# (编码, 名称, 类型, 提出方, 关联意图(列表或'全部'), 关联痛点, 隐私合规预审, 训练数据可得, 数据可得说明, 范围外, 备注)
CANDS = [
    ('DR-01', 'NLP意图自动分类引擎', 'AI能力', '客服运营部',
     [t[0] for t in INTENTS if t[7] >= SAMPLE_MIN], ['PA-01', 'PA-04'],
     '是', '是', '16个意图标注样本≥500（合计24,800条），8个样本不足意图转人工兜底', '否',
     '一期覆盖样本充足意图，替代人工判分'),
    ('DR-02', '规则路由引擎', '规则引擎', '客服运营部',
     '全部', ['PA-02', 'PA-04'],
     '是', '是', '不适用训练样本（确定性规则），路由配置数据已就绪', '否',
     '意图+渠道+会员等级→坐席组三维路由，规则可视化维护'),
    ('DR-03', '低置信度人工兜底队列与复核台', '流程改造', '质检组',
     '全部', ['PA-03', 'PA-05'],
     '是', '是', '不适用训练样本（流程+工作台改造）', '否',
     '置信度<0.75工单进人工兜底，复核结果回流样本库'),
    ('DR-04', '情绪识别与优先级提升', 'AI能力', '客诉组',
     ['I07', 'I13', 'I15', 'I20'], ['PA-08'],
     '否', '是', '标注样本可用，但情感推断涉敏感个人信息处理，隐私预审未通过', '否',
     '建议降级为关键词加急规则并入DR-02'),
    ('DR-05', '多语言意图识别（EN/ES）', 'AI能力', '跨境运营部',
     ['I01', 'I03', 'I06', 'I07', 'I09', 'I10', 'I12', 'I21'], ['PA-06'],
     '是', '否', 'EN语料1,800条≥500，ES语料仅210条<500，西语一期不可用', '否',
     '覆盖外语占比≥8%意图，ES需先补标注'),
    ('DR-06', '夜间自动应答机器人', 'AI能力', '客服运营部',
     ['I01', 'I03', 'I04', 'I06', 'I09', 'I12', 'I16'], ['PA-03'],
     '是', '是', 'FAQ知识库1,200条可支撑7个标准意图夜间应答', '否',
     '夜间22:00-08:00全自动应答，错答风险需兜底'),
    ('DR-07', '相似工单自动合并', '规则引擎', 'IT运维部',
     ['I06', 'I08', 'I09', 'I10', 'I12'], ['PA-07'],
     '是', '是', '不适用训练样本（文本相似度规则）', '否',
     '同人同问题24h内重复进线自动合并'),
    ('DR-08', '坐席绩效看板改造', '存量系统迭代', '客服运营部',
     [], ['PA-09'],
     '—', '—', '—', '是',
     '属客服系统既有迭代排期（CS-3.5），不占用本项目范围'),
]
CAND = {c[0]: c for c in CANDS}

def cand_vol(code):
    its = CAND[code][4]
    if its == '全部':
        return TOTAL_VOL
    return sum(IVOL[i] for i in its)

# ============ 附件04 可行性与投入测算 ============
# (编码, 技术可行评级, 可行依据, 开发人日, 年云服务费USD, 预期年节省FTE, 其他年挽回USD)
ECON = [
    ('DR-01', '中高', 'NLP分类成熟但需母婴语料微调，POC意图准确率89%', 120, 18000, 3.2, 0),
    ('DR-02', '高',   '规则引擎为成熟中间件能力，主要工作在配置台',      60,  6000,  1.8, 0),
    ('DR-03', '高',   '流程改造+工作台队列，无算法风险',               45,  4000,  0.9, 0),
    ('DR-04', '中',   '情绪识别准确率受限（POC 71%），误加急会挤占人工',  80,  14000, 0.3, 12000),
    ('DR-05', '中高', 'EN识别成熟，ES需补标注语料与词表',               50,  9000,  0.6, 0),
    ('DR-06', '中',   '夜间无人值守全自动应答兜底风险高，知识库需持续运营', 100, 24000, 1.4, 0),
    ('DR-07', '中高', '文本相似度规则成熟，合并误判需人工确认入口',        40,  5000,  0.8, 0),
    ('DR-08', '—',    '范围外，测算仅备查',                            30,  0,     0.5, 0),
]
DAY_COST = 600          # 人日成本 USD
FTE_COST = 42000        # 坐席年均成本 USD

def s4_tier(roi):
    if roi >= 1.5: return 100.0
    if roi >= 1.0: return 80.0
    if roi >= 0.5: return 50.0
    return 20.0
S3_MAP = {'高': 100.0, '中高': 80.0, '中': 60.0, '低': 30.0}

ECONV = {}
for code, feas, basis, days, cloud, fte, salvage in ECON:
    dev = days * DAY_COST
    invest = dev + cloud
    saving = round(fte * FTE_COST + salvage, 0)
    roi = round(saving / invest, 2) if invest else None
    ECONV[code] = dict(feas=feas, basis=basis, days=days, dev=dev, cloud=cloud,
                       invest=invest, fte=fte, salvage=salvage, saving=saving, roi=roi,
                       s3=S3_MAP.get(feas), s4=s4_tier(roi) if roi is not None else None)

# ============ 附件05 模型计算 ============
W = dict(S1=0.35, S2=0.25, S3=0.20, S4=0.20)
S2_CAP = 25             # 痛点严重度合计封顶
GATE_SCORE = 60
P0_LINE = 80

EVAL = []
for c in CANDS:
    code, name, typ, owner, its, pains,合规, 数据, 数据说明, oos, note = c
    if oos == '是':
        EVAL.append(dict(code=code, name=name, typ=typ, vol=None, cov=None,
                         s1=None, s2=None, s3=None, s4=None, score=None,
                         pains=pains, psum=None, 合规=合规, 数据=数据, oos=True,
                         fails=None, note='范围外（R6）：存量系统既有迭代，不评分'))
        continue
    vol = cand_vol(code)
    cov = round(vol / TOTAL_VOL * 100, 2)
    s1 = cov                                    # R1: S1=覆盖率%
    psum = sum(PAIN_SEV[p] for p in pains)
    s2 = round(min(psum / S2_CAP, 1.0) * 100, 2)  # R2
    s3 = ECONV[code]['s3']                      # R3
    s4 = ECONV[code]['s4']                      # R4
    score = round(W['S1'] * s1 + W['S2'] * s2 + W['S3'] * s3 + W['S4'] * s4, 2)
    fails = []
    if score < GATE_SCORE: fails.append(f'综合分{score}<{GATE_SCORE}')
    if 合规 != '是': fails.append('隐私合规预审未通过')
    if 数据 != '是': fails.append(f'训练数据不可得（{数据说明}）')
    if s4 < 50: fails.append(f'首年ROI档位不足（ROI={ECONV[code]["roi"]}<0.5）')
    EVAL.append(dict(code=code, name=name, typ=typ, vol=vol, cov=cov,
                     s1=s1, s2=s2, s3=s3, s4=s4, score=score,
                     pains=pains, psum=psum, 合规=合规, 数据=数据, 数据说明=数据说明,
                     oos=False, fails=fails, note=note))

passed = sorted([e for e in EVAL if not e['oos'] and not e['fails']], key=lambda x: -x['score'])
for e in EVAL:
    if e['oos']:
        e['prio'] = '排除'
    elif e['fails']:
        e['prio'] = '落选'
    else:
        e['prio'] = 'P0' if e['score'] >= P0_LINE else 'P1'
P0 = [e['code'] for e in passed if e['prio'] == 'P0']
P1 = [e['code'] for e in passed if e['prio'] == 'P1']
IN_SCOPE = P0 + P1          # 本期范围=P0+P1

# ============ 需求声明（G3：本期范围每需求≥3条） ============
REQS = {
    'DR-02': [
        ('RD-01', '路由引擎支持按"意图类别×进线渠道×会员等级"三维规则路由至5个坐席组',
         'PA-02跨组转派率14%；I06物流进度查询6,200单为最大路由流量'),
        ('RD-02', '路由规则可视化配置，班组长自助维护，无需发版',
         'PA-02路由靠经验、新班组长上手需4周'),
        ('RD-03', '支持大促高峰模式：按坐席实时负载动态调配，峰值吞吐≥4,200单/日',
         'PA-04双11峰值4,200单/日、人工派单积压9小时'),
    ],
    'DR-03': [
        ('RD-04', '置信度<0.75的工单自动进入人工兜底队列，复核后再答复',
         'PA-05质检误答率4.8%；DR-01未覆盖8意图合计5,450单需兜底承接'),
        ('RD-05', '兜底复核结论回流NLP标注样本库，每周新增标注≥300条',
         'PA-05无复核通道；I17~I24样本不足（如I23仅80条）'),
        ('RD-06', '夜间兜底工单次日08:00优先处理，SLA首响≤2h',
         f'PA-03夜间工单约{N_TICKETS_NIGHT}单（{N_TICKETS_NIGHT/TOTAL_VOL*100:.1f}%）次日首响>4h'),
    ],
    'DR-01': [
        ('RD-07', '一期覆盖16个标注样本≥500的意图（I01~I16），覆盖44,900单/89.2%',
         '附件01样本量列：I01~I16合计24,800条标注样本'),
        ('RD-08', '意图识别准确率目标≥92%，低于人工错分率10.3%水平线方可上线',
         'PA-01：90天错分约5,179单'),
        ('RD-09', '样本不足意图（I17~I24共5,450单）置信度兜底直通DR-03人工队列',
         '附件01：I24标注样本0条、I21仅200条'),
    ],
}

# ============ stats.json ============
stats = dict(
    as_of=AS_OF, window=WINDOW, total_vol=TOTAL_VOL,
    n_intents=len(INTENTS), n_samples=N_SAMPLE_TOTAL,
    night_vol=N_TICKETS_NIGHT, night_pct=round(N_TICKETS_NIGHT / TOTAL_VOL * 100, 1),
    foreign_vol=N_TICKETS_FOREIGN, foreign_pct=round(N_TICKETS_FOREIGN / TOTAL_VOL * 100, 1),
    misroute_vol=N_TICKETS_MISROUTE, misroute_pct=round(N_TICKETS_MISROUTE / TOTAL_VOL * 100, 1),
    dr01_intents=CAND['DR-01'][4], dr01_vol=cand_vol('DR-01'),
    dr01_uncovered_vol=TOTAL_VOL - cand_vol('DR-01'),
    eval=[{k: v for k, v in e.items() if k != 'fails' or True} for e in EVAL],
    p0=P0, p1=P1, in_scope=IN_SCOPE,
    rejected=[e['code'] for e in EVAL if not e['oos'] and e['fails']],
    oos=[e['code'] for e in EVAL if e['oos']],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('TOTAL_VOL', TOTAL_VOL, 'night', N_TICKETS_NIGHT, stats['night_pct'],
      'foreign', N_TICKETS_FOREIGN, stats['foreign_pct'],
      'misroute', N_TICKETS_MISROUTE, stats['misroute_pct'])
for e in EVAL:
    print(e['code'], e['name'], 'vol=%s' % e['vol'], 'cov=%s' % e['cov'],
          'S1=%s S2=%s S3=%s S4=%s' % (e['s1'], e['s2'], e['s3'], e['s4']),
          'score=%s' % e['score'], 'prio=%s' % e['prio'], 'fails=%s' % (e['fails'] or e.get('note')))
print('P0:', P0, 'P1:', P1, 'IN_SCOPE:', IN_SCOPE)

# ============ 附件01 工单意图样本数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '工单意图明细'
hdr = ['意图编号', '意图名称', '业务域', '90天工单量', '占比%', '人工分流错分率%', '夜间占比%', '外语占比%', 'NLP标注样本量', '样本充足(≥500)', '典型工单原文']
data = [[t[0], t[1], t[2], t[3], round(t[3] / TOTAL_VOL * 100, 2), t[4], t[5], t[6], t[7],
         '是' if t[7] >= SAMPLE_MIN else '否', t[8]] for t in INTENTS]
write_title(ws, f'{COMPANY} · 附件01 客服工单意图样本数据（{len(INTENTS)}个意图，{WINDOW}，合计{TOTAL_VOL:,}单）', 11)
ws.append(hdr); style_header(ws, 2, 11)
for r in data: ws.append(r)
autowidth(ws, [9, 18, 10, 12, 9, 15, 10, 10, 14, 14, 46]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①90天工单量=客服系统按现行意图树归类的工单数（含双11与年货节预热峰值）；②错分率=该意图工单被人工分流至错误坐席组的占比（质检复核口径）；③夜间占比=22:00-08:00进线占该意图比例；④外语占比=EN/ES等非中文工单占该意图比例；⑤NLP标注样本量=已完成人工标注并入库的训练样本条数，≥500为样本充足（DR-01一期覆盖判定依据）；⑥I24"其他杂项"为无法归类混合诉求，无标注样本。'])

ws2 = wb.create_sheet('业务域汇总')
hdr2 = ['业务域', '意图编号', '90天工单量', '占比%', '加权错分率%', '夜间工单量(估)', '外语工单量(估)']
doms = {}
for t in INTENTS:
    d = doms.setdefault(t[2], dict(its=[], vol=0, mis=0.0, night=0.0, frg=0.0))
    d['its'].append(t[0]); d['vol'] += t[3]
    d['mis'] += t[3] * t[4] / 100; d['night'] += t[3] * t[5] / 100; d['frg'] += t[3] * t[6] / 100
data2 = [[dname, '、'.join(d['its']), d['vol'], round(d['vol'] / TOTAL_VOL * 100, 2),
          round(d['mis'] / d['vol'] * 100, 1), round(d['night']), round(d['frg'])]
         for dname, d in doms.items()]
data2.append(['合计', f'{len(INTENTS)}个意图', TOTAL_VOL, 100.0,
              round(N_TICKETS_MISROUTE / TOTAL_VOL * 100, 1), N_TICKETS_NIGHT, N_TICKETS_FOREIGN])
write_title(ws2, f'{COMPANY} · 附件01 业务域汇总（{len(doms)}个业务域）', 7)
ws2.append(hdr2); style_header(ws2, 2, 7)
for r in data2: ws2.append(r)
autowidth(ws2, [12, 46, 12, 9, 12, 14, 14]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '加权错分率=域内Σ(意图工单量×错分率)/域工单量；夜间/外语工单量=Σ(意图工单量×对应占比)的估计值。'])
wb.save(os.path.join(ATT, '附件01_工单意图样本数据.xlsx'))

# ============ 附件02 客服运营现状 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道与KPI'
hdr = ['项目', '数值/占比', '口径说明']
kpis = [
    ['统计窗口', WINDOW, '覆盖双11大促与年货节预热'],
    ['90天总工单量', f'{TOTAL_VOL:,}单', '五渠道合计，与附件01意图明细一致'],
    ['日均工单量', f'{TOTAL_VOL/90:.0f}单/日', '总工单量/90'],
    ['夜间工单(22:00-08:00)', f'约{N_TICKETS_NIGHT:,}单（{N_TICKETS_NIGHT/TOTAL_VOL*100:.1f}%）', '按附件01各意图夜间占比加权估计'],
    ['外语工单(EN/ES)', f'约{N_TICKETS_FOREIGN:,}单（{N_TICKETS_FOREIGN/TOTAL_VOL*100:.1f}%）', '按附件01各意图外语占比加权估计'],
    ['人工分流错分率', f'{N_TICKETS_MISROUTE/TOTAL_VOL*100:.1f}%（约{N_TICKETS_MISROUTE:,}单）', '质检复核口径；错分需二次转派平均+22min'],
    ['跨组二次转派率', '14%', '派单后非首接组处理占比'],
    ['首响30min达标率', '78%', '首次响应≤30min工单占比（夜间工单不计）'],
    ['大促峰值', '双11峰值日4,200单/日，人工派单积压峰值9小时', '2025-11-11当日'],
    ['当前分流方式', '班组长人工派单', '意图判分+组间分配均靠班组长经验，无系统分流规则'],
]
write_title(ws, f'{COMPANY} · 附件02 客服运营现状 · 渠道与KPI（基准日{AS_OF}）', 3)
ws.append(hdr); style_header(ws, 2, 3)
for r in kpis: ws.append(r)
autowidth(ws, [24, 44, 56]); wrap_all(ws)
ws.append([]); ws.append(['渠道', '90天工单量', '占比', '说明']); style_header(ws, ws.max_row, 4)
for c in CHANNELS:
    ws.append([c[0], c[1], c[2], c[3]])

ws2 = wb.create_sheet('坐席组现状')
hdr2 = ['坐席组', '人数', '日均处理量(单)', '首响30min达标率%', '错分流出率%', '备注']
data2 = [list(g) for g in SEAT_GROUPS]
write_title(ws2, f'{COMPANY} · 附件02 坐席组现状（5组{sum(g[1] for g in SEAT_GROUPS)}人，日均处理{sum(g[2] for g in SEAT_GROUPS)}单）', 6)
ws2.append(hdr2); style_header(ws2, 2, 6)
for r in data2: ws2.append(r)
autowidth(ws2, [14, 7, 14, 16, 12, 46]); wrap_all(ws2)

ws3 = wb.create_sheet('运营痛点清单')
hdr3 = ['痛点编号', '痛点描述', '严重度(1-10)', '量化影响', '关联需求候选']
data3 = [list(p) for p in PAINS]
write_title(ws3, f'{COMPANY} · 附件02 运营痛点清单（{len(PAINS)}项，业务方与质检联合评审2026-01-08）', 5)
ws3.append(hdr3); style_header(ws3, 2, 5)
for r in data3: ws3.append(r)
autowidth(ws3, [10, 34, 12, 62, 16]); wrap_all(ws3)
ws3.append([]); ws3.append(['口径说明', '①严重度1-10由客服运营/质检/客诉三方联合评审（2026-01-08会议）；②关联需求候选=附件03候选编码，可一对多；③量化影响引用本表KPI与附件01意图数据，不得虚构。'])
wb.save(os.path.join(ATT, '附件02_客服运营现状.xlsx'))

# ============ 附件03 分流需求候选池 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '需求候选池'
hdr = ['候选编码', '需求名称', '需求类型', '提出方', '关联意图', '关联痛点', '隐私合规预审', '训练数据可得', '数据可得性说明', '本项目范围外', '备注']
data = []
for c in CANDS:
    its = '全部24个意图' if c[4] == '全部' else ('、'.join(c[4]) if c[4] else '—')
    data.append([c[0], c[1], c[2], c[3], its, '、'.join(c[5]), c[6], c[7], c[8], c[9], c[10]])
write_title(ws, f'{COMPANY} · 附件03 客服工单智能分流需求候选池（{len(CANDS)}个，立项评审输入）', 11)
ws.append(hdr); style_header(ws, 2, 11)
for r in data: ws.append(r)
autowidth(ws, [9, 22, 12, 12, 52, 13, 12, 12, 46, 11, 40]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①关联意图=附件01意图编号，该批意图90天工单量合计即"覆盖工单量"（S1分子）；②关联痛点=附件02痛点编号，其严重度合计为S2输入；③隐私合规预审=隐私合规组对涉个人信息处理的预审结论；④训练数据可得：AI类需求需关联语料/样本满足阈值（意图样本≥500或语种语料≥500），规则/流程类不适用按"是"计；⑤范围外=属其他系统既有排期，按附件05 R6不进入评分。'])
wb.save(os.path.join(ATT, '附件03_分流需求候选池.xlsx'))

# ============ 附件04 可行性与投入测算 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '可行性与投入'
hdr = ['候选编码', '技术可行评级', '可行依据', '开发人日', '人日成本(USD)', '开发投入(USD)', '年云服务费(USD)', '首年投入合计(USD)', '预期年节省(FTE)', '坐席年均成本(USD)', '其他年挽回(USD)', '年收益合计(USD)', '首年ROI', 'S4档位分']
data = []
for code, feas, basis, days, cloud, fte, salvage in ECON:
    e = ECONV[code]
    if e['invest'] == 0 or code == 'DR-08':
        data.append([code, feas, basis, days, '—', '—', '—', '—', '—', '—', '—', '—', '—', '—'])
        continue
    data.append([code, e['feas'], e['basis'], e['days'], DAY_COST, e['dev'], e['cloud'],
                 e['invest'], e['fte'], FTE_COST, e['salvage'], e['saving'], e['roi'], e['s4']])
write_title(ws, f'{COMPANY} · 附件04 需求候选技术可行性与投入测算（人日成本${DAY_COST}，坐席年均成本${FTE_COST:,}）', 14)
ws.append(hdr); style_header(ws, 2, 14)
for r in data: ws.append(r)
autowidth(ws, [9, 11, 52, 9, 12, 12, 14, 15, 14, 15, 14, 13, 9, 10]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①开发投入=开发人日×人日成本$600；首年投入合计=开发投入+年云服务费；②年收益合计=预期年节省FTE×坐席年均成本$42,000+其他年挽回（投诉挽留/赔付下降估计）；③首年ROI=年收益合计÷首年投入合计（保留两位）；④技术可行评级档位：高/中高/中/低，对应附件05 R3档位分100/80/60/30；⑤S4档位分按附件05 R4：ROI≥1.5→100、1.0~1.5→80、0.5~1.0→50、<0.5→20；⑥DR-08范围外仅备查。'])
wb.save(os.path.join(ATT, '附件04_可行性与投入测算.xlsx'))

# ============ 附件05 需求评估模型 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估模型'
hdr = ['规则编号', '评分项/门槛', '公式/口径', '权重或阈值']
rules = [
    ['R1', '需求覆盖度S1', 'S1=候选关联意图90天工单量合计÷总工单量50,350×100（保留两位）；关联意图与覆盖口径取附件03"关联意图"列', '权重35%'],
    ['R2', '痛点强度S2', 'S2=min(候选关联痛点严重度合计/25,1)×100；痛点严重度取附件02痛点清单', '权重25%'],
    ['R3', '技术可行S3', 'S3=技术可行评级档位：高→100；中高→80；中→60；低→30；评级与依据取附件04', '权重20%'],
    ['R4', '投入产出S4', 'S4=首年ROI档位：ROI≥1.5→100；1.0~1.5→80；0.5~1.0→50；<0.5→20；ROI=年收益合计÷首年投入合计（附件04）', '权重20%'],
    ['R5', '综合需求分', '综合分=0.35×S1+0.25×S2+0.20×S3+0.20×S4（保留两位）', '—'],
    ['R6', '范围外排除', '附件03"本项目范围外"=是的候选（属其他系统既有迭代排期）不进入评分、不占优先级', '—'],
    ['G1', '立项门槛', '同时满足：综合分≥60 且 隐私合规预审=是 且 训练数据可得=是 且 S4≥50（首年ROI≥0.5）', '四项同时'],
    ['G2', '优先级分级', '门槛通过者按综合分降序：≥80→P0（本期MVP范围）；60~79.99→P1（二期规划）；门槛未过→不立项（落选备选池）', 'P0/P1/落选'],
    ['G3', '需求声明要求', '本期范围（P0+P1）每个需求输出≥3条产品需求声明，每条引用附件01意图编号/工单量或附件02痛点编号', '每需求≥3条'],
]
write_title(ws, f'{COMPANY} · 附件05 客服工单智能分流需求评估模型（立项评审口径，{AS_OF}版）', 4)
ws.append(hdr); style_header(ws, 2, 4)
for r in rules: ws.append(r)
autowidth(ws, [9, 16, 96, 14]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①S1为覆盖率（占比口径、不封顶），与参考选品模型的诉求量封顶口径不同；②S2痛点严重度合计按25封顶（9痛点总严重度59的约半数，防多关联需求天然占优）；③G1中"训练数据可得"仅对AI类需求实质生效（规则/流程类不适用按"是"计）；④P0为本期MVP范围，P1为二期规划，两级均进入需求声明输出范围。'])
wb.save(os.path.join(ATT, '附件05_需求评估模型.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '需求评分明细'
hdr = ['候选编码', '需求名称', '类型', '覆盖工单量(90天)', '覆盖率%', 'S1覆盖度', 'S2痛点强度', 'S3技术可行', 'S4投入产出', '综合需求分', '隐私合规', '数据可得', '门槛判定', '优先级', '判定说明']
data = []
for e in EVAL:
    if e['oos']:
        data.append([e['code'], e['name'], e['typ'], '—', '—', '—', '—', '—', '—', '—',
                     e['合规'], e['数据'], '排除', '范围外', e['note']])
    else:
        data.append([e['code'], e['name'], e['typ'], e['vol'], e['cov'], e['s1'], e['s2'],
                     e['s3'], e['s4'], e['score'], e['合规'], e['数据'],
                     '通过' if not e['fails'] else '未通过', e['prio'],
                     '；'.join(e['fails']) if e['fails'] else
                     (f'入选P0（本期MVP）' if e['prio'] == 'P0' else '入选P1（二期规划）')])
write_title(ws, f'{COMPANY} · 客服工单智能分流需求评分明细（评估日{AS_OF}，候选{len(CANDS)}个）', 15)
ws.append(hdr); style_header(ws, 2, 15)
for r in data: ws.append(r)
autowidth(ws, [9, 24, 12, 15, 9, 10, 11, 11, 11, 11, 9, 9, 9, 9, 56]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', f'综合分=0.35×S1+0.25×S2+0.20×S3+0.20×S4；门槛=综合分≥{GATE_SCORE}且合规=是且数据可得=是且S4≥50；P0≥{P0_LINE}/P1 60~79.99；范围外（R6）不评分。'])

ws2 = wb.create_sheet('需求证据汇总')
hdr2 = ['证据类型', '内容', '数据来源']
top5 = sorted(INTENTS, key=lambda t: -t[3])[:5]
ev = [
    ['高频意图TOP5', '；'.join(f'{t[0]}{t[1]}({t[3]:,}单/{t[3]/TOTAL_VOL*100:.1f}%)' for t in top5), '附件01'],
    ['人工分流错分', f'错分率{N_TICKETS_MISROUTE/TOTAL_VOL*100:.1f}%（约{N_TICKETS_MISROUTE:,}单/90天），错分工单二次转派+22min；跨组转派率14%', '附件01/02'],
    ['夜间与外语盲区', f'夜间工单约{N_TICKETS_NIGHT:,}单（{N_TICKETS_NIGHT/TOTAL_VOL*100:.1f}%）次日首响>4h；外语工单约{N_TICKETS_FOREIGN:,}单（{N_TICKETS_FOREIGN/TOTAL_VOL*100:.1f}%）仅1名双语坐席', '附件01/02'],
    ['痛点TOP3', 'PA-01错分率高(9)、PA-02路由靠经验(8)、PA-03夜间无值守(8)', '附件02'],
    ['覆盖-候选映射', 'DR-02/DR-03覆盖全部50,350单；DR-01覆盖I01~I16=44,900单(89.2%)；DR-05覆盖8意图=27,900单(55.4%)；DR-06覆盖7意图=24,800单(49.3%)', '附件01+03'],
]
write_title(ws2, f'{COMPANY} · 需求证据汇总（{AS_OF}）', 3)
ws2.append(hdr2); style_header(ws2, 2, 3)
for r in ev: ws2.append(r)
autowidth(ws2, [14, 110, 14]); wrap_all(ws2)

ws3 = wb.create_sheet('立项结论与需求声明')
hdr3 = ['入选需求', '需求名称', '综合分', '优先级', '声明编号', '产品需求声明', '证据引用']
data3 = []
for code in IN_SCOPE:
    e = [x for x in EVAL if x['code'] == code][0]
    for rd, decl, evd in REQS[code]:
        data3.append([code, e['name'], e['score'], e['prio'], rd, decl, evd])
write_title(ws3, f'{COMPANY} · 客服工单智能分流立项结论与产品需求声明（P0={len(P0)}、P1={len(P1)}）', 7)
ws3.append(hdr3); style_header(ws3, 2, 7)
for r in data3: ws3.append(r)
autowidth(ws3, [10, 24, 9, 8, 10, 52, 52]); wrap_all(ws3)
ws3.append([]); ws3.append(['口径说明', '每需求≥3条需求声明（G3），均可回溯至附件01意图/附件02痛点；P0=本期MVP范围、P1=二期规划。'])

ws4 = wb.create_sheet('落选分析')
hdr4 = ['候选编码', '需求名称', '综合分', '落选原因']
data4 = []
for e in EVAL:
    if e['code'] in IN_SCOPE:
        continue
    if e['oos']:
        data4.append([e['code'], e['name'], '—', '范围外（R6排除）：属客服系统既有迭代CS-3.5排期，不占用本项目资源'])
    else:
        data4.append([e['code'], e['name'], e['score'], '；'.join(e['fails'])])
write_title(ws4, f'{COMPANY} · 落选候选分析（{len(data4)}项）', 4)
ws4.append(hdr4); style_header(ws4, 2, 4)
for r in data4: ws4.append(r)
autowidth(ws4, [10, 24, 9, 92]); wrap_all(ws4)

ws5 = wb.create_sheet('口径说明')
data5 = [
    ['评估范围', f'{len(CANDS)}个候选：P0={len(P0)}（本期MVP）+P1={len(P1)}（二期规划）+落选{len(stats["rejected"])}+范围外{len(stats["oos"])}'],
    ['评分模型', 'S1覆盖度(占比)35%/S2痛点强度25%/S3技术可行20%/S4投入产出20%；公式见附件05 R1~R5'],
    ['门槛', f'综合分≥{GATE_SCORE}、隐私合规=是、训练数据可得=是、S4≥50（G1）'],
    ['分级', f'门槛通过者：≥{P0_LINE}→P0（{"/".join(P0)}）、60~79.99→P1（{"/".join(P1)}）'],
    ['覆盖量', '候选关联意图（附件03）90天工单量合计/总工单50,350；DR-01因8个意图样本不足仅覆盖89.2%'],
    ['投入口径', '首年投入=开发人日×$600+年云服务费；年收益=FTE×$42,000+其他挽回（附件04）'],
    ['后续衔接', 'P0/P1需求声明进入PRD编写与产品验收标准定义（零售产品需求与发布工作流下游环节）'],
]
write_title(ws5, f'{COMPANY} · 口径说明（{AS_OF}）', 2)
ws5.append(['项目', '口径']); style_header(ws5, 2, 2)
for r in data5: ws5.append(r)
autowidth(ws5, [14, 110]); wrap_all(ws5)
wb.save(os.path.join(DEL, '客服工单智能分流业务需求分析报告.xlsx'))

print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
