#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056788165414696 · 零售产品需求与发布工作流/定义产品验收标准
场景：棉朵BloomBaby 商品中心+质量团队，2026-01-12 春季「萌芽计划」4 SKU
上市前验收标准定义。验收对象=任务2入选的 FM-03/SC-300/BS-5P/TK-200，
覆盖6渠道24个上架实例。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave84_common as W
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
ASOF = W.ASOF
STD_DATE = '2026-01-12'
COMPANY = '棉朵BloomBaby'

SPRING = W.SPRING_SKUS           # 4 SKU tuples
CODES = W.SPRING_CODES
SD = W.SPRING_DICT
LAUNCH = W.SPRING_LAUNCH
LCH = W.LAUNCH_CHANNELS
CH_NAME = W.CH_NAME

# SKU元数据补充：责任部门/首月预测销量/首批备货/目标毛利率已在SPRING_SKUS
# (code,name,cat1,cat2,cost,price,weight,fba,margin_target,fc_month,predict_first_month? )
# 注意 SPRING_SKUS 第10列=首月预测销量, 毛利率目标在第9列
# 实际结构: (code,name,cat1,cat2,cost,price,wt,fba,margin,首月销量,life)
SKU_DEPT = {'FM-03':'商品中心-喂养组','SC-300':'商品中心-喂养组','BS-5P':'商品中心-家居组','TK-200':'商品中心-玩具组'}
SKU_QC_OWNER = {'FM-03':'质量工程部-电器组','SC-300':'质量工程部-日用品组','BS-5P':'质量工程部-纺织组','TK-200':'质量工程部-玩具组'}

# ============ 附件01 新品上市项目计划 ============
# Sheet1 SKU计划; Sheet2 上架计划(24实例)
# ============ 附件02 渠道上架规范矩阵 ============
# 12个规范项 × 6渠道
NORM_ITEMS = [
    ('N1', '标题结构', '品牌+核心词+规格+卖点，≤200字符', '品牌+品名+规格，≤60字符（西语）', '品牌+品名+规格', '品牌+品名+规格', '品牌+品名+关键词', '品牌+品名+规格（西语）'),
    ('N2', '主图规格', '≥2000×2000px白底≥85%占比', '≥2000×2000px白底', '≥2048×2048px', '≥2048×2048px', '≥1200×1200px', '≥1200×1200px'),
    ('N3', '副图/多图数量', '≥5张（含尺寸图/细节图）', '≥5张', '≥6张', '≥6张', '≥3张', '≥5张'),
    ('N4', '卖点描述', '五点描述≥5条', '五点描述≥5条（德语属性）', '描述≥500字符+卖点模块', '描述≥500字符', '短视频脚本+商品亮点≥3条', '描述≥300字符（西语）'),
    ('N5', 'A+详情页', '必需：≥5模块含对比图/尺寸图', '推荐（可选）', '不适用', '不适用', '不适用', '不适用'),
    ('N6', '商品视频', '推荐≥1条30s+', '推荐≥1条', '可选', '可选', '必需≥1条30s+短视频', '可选'),
    ('N7', '关键属性完整度', '类目必填属性100%+推荐≥90%', '同左+德语属性', '必填100%', '必填100%', '必填100%', '必填100%+西语属性'),
    ('N8', '合规文件', 'CPC/CE证书+儿童产品证书上传', 'CE+GPSR负责人信息', 'CE/材料声明', 'CE/材料声明', 'CPC证书', 'NOM/COFEPRIS相关+CE'),
    ('N9', '价格一致性', '活动价与划线价差≥5%；促销价平台配置', '同左', '划线价与实付一致', '同左', '达人专属价≤标价95%', '同左+MXN定价'),
    ('N10', '变体/父子体', '变体≤2层，变体图独立', '同左', '变体SKU独立链接', '同左', '规格SKU独立', '变体按ML规格树'),
    ('N11', '物流方式', 'FBA必需（本链接发FBA）', 'FBA/EuroFBA', '自发货或3PL', '自发货或3PL', '平台物流或准时达', 'Mercado Envíos或海外仓'),
    ('N12', '本地化', '英语+USD', '德语属性+EUR+VAT展示', '英语+USD', '法语/德语+EUR+GDPR', '英语+USD', '西语+MXN+OXXO/Spei支付'),
]
# 每渠道适用项数（cell≠'—'/'不适用'均算适用规范要求；"不适用"不算）
def applicable(nrow, ch_idx):
    cell = nrow[2 + ch_idx]
    return cell not in ('不适用', '—')

# ============ 附件03 产品合规要求清单 ============
# (SKU, 证书名称, 适用市场, 责任方, 状态, 有效期至, 备注)
CERTS = [
    ('FM-03','CE-EN 60335（家用电器安全）','EU','认证机构SGS','已取得','2028-06-30','辅食机二代电气安全'),
    ('FM-03','FCC Part 15B（美国电磁兼容）','US','实验室Intertek','已取得','2027-12-31',''),
    ('FM-03','CPC儿童产品证书（美国）','US','测试实验室CPSC认可','在办','预计2026-01-20','上架前须取得'),
    ('FM-03','LFGB食品接触材料声明','EU','供应商声明+检测','已取得','2026-12-31','蒸煮腔体食品级'),
    ('FM-03','FDA 21 CFR食品接触合规','US','材料声明','已取得','2026-12-31',''),
    ('SC-300','FDA食品级硅胶材料声明','US','材料供应商声明','已取得','2026-12-31','吸管杯口接触级'),
    ('SC-300','LFGB食品接触材料检测','EU','第三方检测','已取得','2026-12-31',''),
    ('SC-300','CE（玩具/儿童用品指令）','EU','认证机构','已取得','2028-03-31',''),
    ('SC-300','CPC儿童产品证书（美国）','US','测试实验室','在办','预计2026-01-25','上架前须取得'),
    ('BS-5P','OEKO-TEX Standard 100','EU/US','纺织品检测','已取得','2027-09-30','婴幼儿A类'),
    ('BS-5P','CPC婴幼儿床品证书（美国）','US','测试实验室','已取得','2027-05-31','16 CFR 1633阻燃'),
    ('BS-5P','REACH SVHC检测','EU','第三方检测','已取得','2026-11-30',''),
    ('TK-200','ASTM F963-17（美国玩具安全）','US','CPSC认可实验室','已取得','2027-08-15',''),
    ('TK-200','CPC儿童产品证书（美国）','US','测试实验室','已取得','2027-08-15',''),
    ('TK-200','EN71（欧盟玩具安全）','EU','通知机构','已取得','2027-08-15',''),
]
N_CERTS = len(CERTS)                    # 15
CERT_REQ = {'FM-03': 5, 'SC-300': 4, 'BS-5P': 3, 'TK-200': 3}

# ============ 附件05 首批质检与备货数据 ============
# (SKU, 抽样数, 不合格数, 缺陷明细, 首批备货件数)
QC = [
    ('FM-03', 200, 14, '外观划伤8/功能失效4/装配不良2', 3000),
    ('SC-300', 200, 6, '杯盖不密封3/吸管毛刺2/刻度模糊1', 2000),
    ('BS-5P', 150, 3, '缝线跳针2/尺寸偏差1', 1800),
    ('TK-200', 200, 5, '积木毛刺5', 3000),
]

# ============ 验收模型参数（附件04） ============
DIMS = [
    ('A', '商品信息完整性', 25, '渠道必填属性/标题/描述/卖点/变体关系/类目专属标识', 90),
    ('B', '合规认证', 20, '附件03证书齐全有效+宣称合规零违规', 100),
    ('C', '视觉素材', 15, '主图/副图/视频/A+符合附件02规格，无侵权', 85),
    ('D', '价格与库存', 15, '毛利率≥目标/零售价渠道容差±2%/备货覆盖≥30天/无倒挂', 80),
    ('E', '渠道配置', 15, '渠道必填配置项（促销价/变体/FBA/西语本地化等）100%完成', 85),
    ('F', '客服售后准备', 10, 'FAQ≥10条/退货政策发布/质量异常SOP演练', 80),
]
VETO = [
    ('V1', '合规证书缺失或过期', '上架日任一必需证书未取得或已过期'),
    ('V2', '安全警告/召回级缺陷未关闭', '质检或市场反馈存在未关闭的安全缺陷'),
    ('V3', '价格倒挂', '零售价<成本+FBA头程（实际毛利率为负）'),
    ('V4', '库存覆盖不足', '首批备货覆盖首月预测<7天'),
    ('V5', '宣称违规', '医疗功效暗示/年龄适用标识错误/材质虚假宣称'),
]
PASS_SCORE = 85          # 加权总分门槛
QC_GATE = 95.0           # 出厂抽检合格率门槛%
COVER_GATE = 30.0        # 备货覆盖天数门槛
PRICE_TOL = 0.02         # 零售价渠道间容差

# ============ 计算预检结果 ============
PRE = {}
for code, n, bad, detail, stock in QC:
    s = SD[code]
    cost, price, fba, margin_t = s[4], s[5], s[7], s[8]
    fc_month = s[9]
    pass_rate = round((n - bad) / n * 100, 1)
    cover = round(stock * 30 / fc_month, 1)
    actual_margin = round((price - cost - fba) / price * 100, 1)
    margin_ok = actual_margin / 100 >= margin_t
    certs = [c for c in CERTS if c[0] == code]
    cert_ok = sum(1 for c in certs if c[4] == '已取得')
    cert_inprog = [c[1] for c in certs if c[4] == '在办']
    fails = []
    if pass_rate < QC_GATE: fails.append(f'出厂抽检合格率{pass_rate}%<{QC_GATE}%')
    if cover < COVER_GATE: fails.append(f'备货覆盖{cover}天<{COVER_GATE}天')
    if not margin_ok: fails.append(f'实际毛利率{actual_margin}%<目标{margin_t*100}%')
    if price < cost + fba: fails.append('价格倒挂')
    PRE[code] = dict(n=n, bad=bad, detail=detail, pass_rate=pass_rate, stock=stock,
                     fc_month=fc_month, cover=cover, actual_margin=actual_margin,
                     margin_t=margin_t, margin_ok=margin_ok, certs=len(certs),
                     cert_ok=cert_ok, cert_inprog=cert_inprog, fails=fails,
                     verdict='通过' if not fails else '暂缓')

# ============ SKU×渠道适用规范项数 ============
APP = {}
for ch_idx, ch in enumerate(LCH):
    cnt = sum(1 for nr in NORM_ITEMS if applicable(nr, ch_idx))
    APP[ch] = cnt
TOTAL_INSTANCES = len(CODES) * len(LCH)     # 24

derived = dict(
    std_date=STD_DATE, n_skus=len(CODES), n_channels=len(LCH), n_instances=TOTAL_INSTANCES,
    n_norm=len(NORM_ITEMS), app=APP, n_certs=N_CERTS, cert_req=CERT_REQ,
    pre={k: {kk: vv for kk, vv in v.items()} for k, v in PRE.items()},
    dims=DIMS, veto=VETO, pass_score=PASS_SCORE, qc_gate=QC_GATE, cover_gate=COVER_GATE,
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 新品上市项目计划 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'SKU上市计划'
hdr = ['SKU编码', '商品名称', '一级类目', '二级类目', '成本(USD)', '建议售价(USD)', '重量(kg)', 'FBA头程(USD)', '毛利率目标', '首月预测销量(件)', '首批备货(件)', '责任部门', '里程碑']
data = [[s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8], s[9],
         {'FM-03':3000,'SC-300':2000,'BS-5P':1800,'TK-200':3000}[s[0]],
         SKU_DEPT[s[0]], 'PRD定稿2026-01-20→样品确认2026-01-31→首批质检2026-02-05'] for s in SPRING]
style_sheet(ws, hdr, data, [9, 20, 8, 10, 10, 12, 9, 12, 10, 15, 12, 20, 52],
 f'{COMPANY} · 附件01 新品上市项目计划（2026春季「萌芽计划」4 SKU，基准日{ASOF}）',
 notes=['口径说明：①首月预测销量=2026-02首个完整销售月预测（件）；②首批备货=2026-02上架首批到仓件数；③毛利率目标=(售价-成本-FBA头程)/售价；④里程碑为项目排期，验收评审在上架前3个工作日执行。'])
ws2 = wb.create_sheet('上架计划')
hdr2 = ['SKU编码', '商品名称'] + [f'{CH_NAME[c]}\n{W.SPRING_LAUNCH[s[0]][i]}' for i, c in enumerate(LCH)]
data2 = [[s[0], s[1]] + W.SPRING_LAUNCH[s[0]] for s in SPRING]
style_sheet(ws2, hdr2, data2, [9, 20] + [20] * 6,
 'SKU×渠道上架日期计划（6渠道24个上架实例）',
 notes=['口径：上架日为目标上架日；渠道代码：AMZ-US=Amazon US、AMZ-DE=Amazon DE、SF-US/SF-EU=Shopify独立站、TT-US=TikTok Shop US、ML-MX=Mercado Libre墨西哥。'])
wb.save(os.path.join(ATT, '附件01_新品上市项目计划.xlsx'))

# ============ 附件02 渠道上架规范矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '规范矩阵'
hdr = ['规范项', '规范内容'] + [CH_NAME[c] for c in LCH]
data = [[nr[0], nr[1]] + [nr[2 + i] for i in range(6)] for nr in NORM_ITEMS]
style_sheet(ws, hdr, data, [8, 16] + [30] * 6,
 f'{COMPANY} · 附件02 渠道上架规范矩阵（12项×6渠道）',
 notes=['口径说明：①"不适用"=该渠道无此规范项；②"推荐/可选"项纳入验收但权重从低；③详细规格见Sheet2；④本矩阵为验收标准E/C维度的判定基准；⑤"适用规范项数"=N1~N12中非"不适用"项计数（必需/推荐/可选均计入适用，不适用不计）。'])
ws2 = wb.create_sheet('详细规格')
hdr2 = ['规范项', '详细规格说明']
specs = {
 'N1': '标题公式与字符上限按渠道执行；西语站（ML-MX）标题与描述必须为西班牙语',
 'N2': '主图白底、产品占比≥85%、无文字叠加logo、无模特（除非类目允许）',
 'N3': '副图须含尺寸对比图、细节图、使用场景图；TikTok可用短视频封面替代1张',
 'N4': '卖点描述禁用绝对化用语（最/第一/100%）；医疗暗示禁用',
 'N5': 'A+模块含品牌故事/对比图/尺寸指南/FAQ至少5个',
 'N6': '视频时长≥30s、含真人使用演示、字幕齐全',
 'N7': '属性按渠道类目树必填项100%；婴幼儿类目年龄段属性必填',
 'N8': '证书须为CPSC认可实验室/欧盟公告机构出具，扫描件清晰可验证编号',
 'N9': '零售价三渠道（Amazon/独立站/TikTok）价差≤2%；ML-MX按MXN定价不高于USD换算价105%',
 'N10': '变体颜色/尺寸须独立主图与独立条码映射',
 'N11': 'FBA链接库存以FBA可售量为准；ML-MX须选Mercado Envíos或海外仓直发',
 'N12': 'GDPR市场（SF-EU/AMZ-EU）须隐私政策链接；墨西哥站须展示RFC/税号信息',
}
data2 = [[nr[0], specs[nr[0]]] for nr in NORM_ITEMS]
style_sheet(ws2, hdr2, data2, [8, 110], '规范项详细规格说明')
wb.save(os.path.join(ATT, '附件02_渠道上架规范矩阵.xlsx'))

# ============ 附件03 产品合规要求清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合规证书清单'
hdr = ['SKU编码', '商品名称', '证书/声明名称', '适用市场', '责任方', '当前状态', '有效期至', '备注']
data = [[c[0], SD[c[0]][1], c[1], c[2], c[3], c[4], c[5], c[6]] for c in CERTS]
style_sheet(ws, hdr, data, [9, 18, 36, 10, 22, 9, 12, 34],
 f'{COMPANY} · 附件03 产品合规要求清单（{N_CERTS}项，基准日{ASOF}）',
 notes=['口径说明：①每个SKU的必需证书=本表该SKU全部行；②"在办"=已提交检测/认证机构受理，预计取得日见备注；③上架验收要求所有证书在各渠道上架日前取得且在有效期内；④FM-03/SC-300的CPC证书在办，须跟踪取得。'])
# ============ 附件03 类目专属标识要求（需求RD-13） ============
ws2 = wb.create_sheet('类目专属标识要求')
hdr3 = ['SKU编码', '商品名称', '一级类目', '类目专属标识要求（需求RD-13）', '详情页展示位置']
data3 = [
 ['FM-03', SD['FM-03'][1], '喂养（辅食电器）', '电压/插头规格说明标识', '商品详情页参数区'],
 ['SC-300', SD['SC-300'][1], '喂养（学饮杯·食品接触）', '食品接触材质声明标识', '商品详情页材质说明区'],
 ['BS-5P', SD['BS-5P'][1], '家居（床品·纺织）', '纤维成分+洗标说明标识', '商品详情页成分说明区'],
 ['TK-200', SD['TK-200'][1], '玩具（益智玩具）', '适龄分级标识（适用年龄分级）', '商品详情页/包装适龄标识'],
]
style_sheet(ws2, hdr3, data3, [9, 20, 22, 34, 24],
 f'{COMPANY} · 附件03 类目专属标识要求（需求RD-13，{ASOF}口径）',
 notes=['口径说明：①需求RD-13规定详情页类目专属标识：电器类须标注电压/插头规格；食品接触类须标注材质声明；纺织类须标注纤维成分与洗标；玩具类须标注适龄分级；②上架验收A维度"类目专属标识"项按本表逐SKU核对。'])
wb.save(os.path.join(ATT, '附件03_产品合规要求清单.xlsx'))

# ============ 附件04 验收评分模型与阈值 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '验收维度'
hdr = ['维度', '维度名称', '权重%', '验收内容', '达标阈值', '证据要求']
data = [
    ['A', '商品信息完整性', 25, '渠道必填属性/标题/描述/卖点/变体关系/类目专属标识', '维度得分≥90；必填项100%填写', '刊登后台截图+属性导出表'],
    ['B', '合规认证', 20, '附件03证书齐全有效+宣称合规零违规', '维度得分=100（全证书齐全）', '证书扫描件+编号可验证'],
    ['C', '视觉素材', 15, '主图/副图/视频/A+符合附件02规格，无侵权', '维度得分≥85', '素材包+像素检测报告'],
    ['D', '价格与库存', 15, '毛利率≥目标/零售价渠道容差±2%/备货覆盖≥30天/无倒挂', '维度得分≥80', '价格表+库存快照+毛利测算'],
    ['E', '渠道配置', 15, '渠道必填配置项（促销价/变体/FBA/西语本地化等）100%完成', '维度得分≥85', '配置清单截图'],
    ['F', '客服售后准备', 10, 'FAQ≥10条/退货政策发布/质量异常SOP演练', '维度得分≥80', 'FAQ文档+政策链接+演练记录'],
]
style_sheet(ws, hdr, data, [6, 16, 8, 56, 34, 34],
 f'{COMPANY} · 附件04 验收评分模型（6维度，权重合计100%）',
 notes=['口径说明：①维度得分=该维度达标项/总项×100；②加权总分=Σ(维度得分×权重)；③放行=各维度均≥阈值且加权总分≥85且无一票否决。'])
ws2 = wb.create_sheet('一票否决项')
hdr2 = ['否决编号', '否决项', '触发条件']
data2 = [[v[0], v[1], v[2]] for v in VETO]
style_sheet(ws2, hdr2, data2, [10, 26, 70], '一票否决项清单 V1~V5',
 notes=['说明：任一否决项触发即不予放行，无论加权总分；否决项复核由质量+法务双签。'])
ws3 = wb.create_sheet('放行规则与流程')
hdr3 = ['项目', '口径']
data3 = [
    ['放行条件', '六维度各自≥阈值（A90/B100/C85/D80/E85/F80）且加权总分≥85且无V1~V5触发'],
    ['评审节奏', 'R1预检=标准定义后立即执行（基于附件05质检/备货/证书现状）；R2终验=各渠道上架前3个工作日对全部清单项终验'],
    ['签署链', '商品中心经理(A/C)+质量经理(B/D-质检)+渠道运营经理(E)+法务专员(B-宣称/V5)+供应链经理(D-库存)+客服主管(F)，六方会签'],
    ['不通过处理', '未达标项进入整改清单，整改后复验；否决项须关闭证明后方可重报'],
    ['适用范围', '本标准适用于2026春季「萌芽计划」4 SKU×6渠道共24个上架实例；后续新品线参照执行并按类目调整'],
]
style_sheet(ws3, hdr3, data3, [12, 110], '放行判定规则与评审流程')
wb.save(os.path.join(ATT, '附件04_验收评分模型与阈值.xlsx'))

# ============ 附件05 首批质检与备货数据 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '质检记录'
hdr = ['SKU编码', '商品名称', '抽样数', '不合格数', '缺陷明细', '合格率%', '质检标准']
data = []
for code, n, bad, detail, stock in QC:
    pr = PRE[code]['pass_rate']
    data.append([code, SD[code][1], n, bad, detail, pr, f'出厂抽检合格率≥{QC_GATE}%'])
style_sheet(ws, hdr, data, [9, 20, 9, 10, 36, 9, 22, 9],
 f'{COMPANY} · 附件05 首批出厂质检记录（2026-02首批，基准日{ASOF}）',
 notes=['口径说明：①合格率=(抽样数-不合格数)/抽样数；②质检标准=附件04 D维度出厂抽检门槛95%；③缺陷明细为不合格原因分类。'])
ws2 = wb.create_sheet('备货与价格')
hdr2 = ['SKU编码', '商品名称', '首批备货(件)', '首月预测销量(件)', '成本(USD)', '售价(USD)', 'FBA头程(USD)', '毛利率目标%']
data2 = []
for code, n, bad, detail, stock in QC:
    p = PRE[code]
    s = SD[code]
    data2.append([code, s[1], stock, p['fc_month'], s[4], s[5], s[7], p['margin_t']*100])
style_sheet(ws2, hdr2, data2, [9, 20, 12, 16, 10, 10, 12, 12],
 '首批备货与价格基础数据',
 notes=[f'口径：备货覆盖天数=首批备货×30/首月预测销量（门槛≥{COVER_GATE}天）；实际毛利率=(售价-成本-FBA头程)/售价（门槛≥毛利率目标且无价格倒挂，即售价≥成本+头程）；以上指标由验收执行方按附件04 D维度口径计算。'])
wb.save(os.path.join(ATT, '附件05_首批质检与备货数据.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '验收维度与阈值'
hdr = ['维度', '维度名称', '权重%', '验收内容', '达标阈值', '证据要求', '责任方']
resp = {'A': '商品中心经理', 'B': '质量经理+法务专员', 'C': '商品中心经理', 'D': '质量经理+供应链经理', 'E': '渠道运营经理', 'F': '客服主管'}
evid = {'A': '刊登后台截图+属性导出表', 'B': '证书扫描件+编号可验证', 'C': '素材包+像素检测报告',
        'D': '价格表+库存快照+毛利测算', 'E': '配置清单截图', 'F': 'FAQ文档+政策链接+演练记录'}
data = [[d[0], d[1], d[2], d[3], f'维度得分≥{d[4]}' + ('（全证书齐全）' if d[0]=='B' else ''), evid[d[0]], resp[d[0]]] for d in DIMS]
style_sheet(ws, hdr, data, [6, 16, 8, 56, 34, 34, 18],
 f'{COMPANY} · 2026春季「萌芽计划」产品验收标准——验收维度与阈值（标准定义日{STD_DATE}）',
 notes=['口径：维度得分=达标项/总项×100；放行=各维度≥阈值且加权总分≥85且无V1~V5；评审分R1预检/R2终验两轮。'])

ws2 = wb.create_sheet('分项验收标准明细')
hdr2 = ['维度', '验收项', '判定标准', '证据']
items = [
    ['A','渠道必填属性','各渠道N7必填属性100%填写且值准确','属性导出表+后台截图'],
    ['A','标题/描述/卖点','符合附件02 N1/N4规范，禁绝对化用语','刊登页截图'],
    ['A','变体关系','N10变体层级与独立条码映射正确','变体清单'],
    ['A','类目专属标识','电器=电压说明/纺织=成分洗标/玩具=适龄分级/食品接触=材质声明','详情页截图'],
    ['B','证书齐全','附件03该SKU全部证书取得且有效期覆盖上架日','证书扫描件'],
    ['B','宣称合规','无医疗功效暗示/年龄标识/材质宣称准确','文案审核记录'],
    ['C','主图规格','N2像素/白底/占比100%合规','素材检测报告'],
    ['C','素材数量','N3副图数+N5 A+/N6视频按渠道要求达标','素材包清单'],
    ['C','侵权检查','无竞品水印/盗图/商标侵权','法务审核记录'],
    ['D','毛利率','实际毛利率≥毛利率目标','毛利测算表'],
    ['D','价格一致性','零售价渠道间容差≤±2%；ML-MX≤USD换算105%','各渠道价格截图'],
    ['D','备货覆盖','首批备货覆盖首月预测≥30天','库存快照+预测表'],
    ['E','渠道必填配置','促销价/变体/FBA入库/西语本地化等N9~N12项100%完成','配置清单'],
    ['F','FAQ文档','≥10条高频问题解答','FAQ文档'],
    ['F','退货政策','各市场退货政策已发布且符合平台规则','政策链接'],
    ['F','质量SOP','质量异常分级响应SOP已演练','演练记录'],
]
data2 = [[i[0], i[1], i[2], i[3]] for i in items]
style_sheet(ws2, hdr2, data2, [6, 18, 70, 30], '分项验收标准明细（16项）')

ws3 = wb.create_sheet('一票否决项')
hdr3 = ['否决编号', '否决项', '触发条件', '复核责任']
data3 = [[v[0], v[1], v[2], '质量经理+法务专员'] for v in VETO]
style_sheet(ws3, hdr3, data3, [10, 26, 70, 20], '一票否决项 V1~V5')

ws4 = wb.create_sheet('SKU渠道适用矩阵')
hdr4 = ['SKU编码', '商品名称'] + [CH_NAME[c] for c in LCH] + ['合计实例']
data4 = []
for s in SPRING:
    row = [s[0], s[1]] + [APP[ch] for ch in LCH] + [TOTAL_INSTANCES // len(CODES)]
    data4.append(row)
style_sheet(ws4, hdr4, data4, [9, 20] + [16] * 6 + [10],
 'SKU×渠道验收适用规范项数（每格=该渠道适用的附件02规范项数）',
 notes=['口径：各SKU×6渠道共24个上架实例全部适用本标准；格内数字=该渠道适用规范项数（N1~N12中非"不适用"项），SKU间差异体现在类目专属标识与证书要求（附件03）。'])

ws5 = wb.create_sheet('预检结果')
hdr5 = ['SKU编码', '商品名称', '出厂抽检合格率%', '备货覆盖天数', '实际毛利率%', '证书齐全', '在办证书', '预检结论', '处理建议']
data5 = []
for s in SPRING:
    code = s[0]; p = PRE[code]
    advice = '通过，进入终验准备' if p['verdict'] == '通过' else ''
    if '抽检' in '；'.join(p['fails']): advice += '质检整改复检'
    if '备货' in '；'.join(p['fails']): advice += '补货至覆盖≥30天'
    if p['cert_inprog']: advice += ('；' if advice else '') + '跟踪' + '、'.join(p['cert_inprog']) + '取得'
    data5.append([code, s[1], p['pass_rate'], p['cover'], p['actual_margin'],
                  f"{p['cert_ok']}/{p['certs']}", '、'.join(p['cert_inprog']) or '—',
                  p['verdict'], advice.strip('；') or '—'])
style_sheet(ws5, hdr5, data5, [9, 20, 14, 12, 13, 10, 16, 10, 56],
 f'R1预检结果（标准定义日{STD_DATE}，依据附件03/05现状数据）',
 notes=['口径：预检仅覆盖可机读项（质检合格率/备货覆盖/毛利率/证书状态）；信息完整性/视觉/渠道配置/客服项待R2终验。'])

ws6 = wb.create_sheet('口径说明')
hdr6 = ['项目', '口径']
data6 = [
    ['适用范围', f"2026春季「萌芽计划」{len(CODES)} SKU×{len(LCH)}渠道={TOTAL_INSTANCES}个上架实例"],
    ['验收维度', 'A商品信息25%/B合规认证20%/C视觉素材15%/D价格与库存15%/E渠道配置15%/F客服售后10%（合计100%）'],
    ['放行规则', '各维度≥阈值（A90/B100/C85/D80/E85/F80）+加权总分≥85+无V1~V5否决'],
    ['评审节奏', 'R1预检（标准定义后）→整改→R2终验（上架前3个工作日）'],
    ['签署链', '商品中心/质量/渠道运营/法务/供应链/客服六方会签'],
    ['预检现状', 'BS-5P/TK-200预检通过；FM-03质检93.0%<95%暂缓；SC-300覆盖27.3天<30天暂缓'],
]
style_sheet(ws6, hdr6, data6, [14, 110], '口径说明')
wb.save(os.path.join(DEL, '2026春季新品上市验收标准.xlsx'))

# ============ 打印核对 ============
print('instances:', TOTAL_INSTANCES, 'norm items:', len(NORM_ITEMS), 'certs:', N_CERTS)
print('applicable per channel:', APP)
for code in CODES:
    p = PRE[code]
    print(f"  {code}: QC={p['pass_rate']}%({p['n']-p['bad']}/{p['n']}) cover={p['cover']}d margin={p['actual_margin']}% vs {p['margin_t']*100}% certs={p['cert_ok']}/{p['certs']} inprog={p['cert_inprog']} -> {p['verdict']} {p['fails']}")
