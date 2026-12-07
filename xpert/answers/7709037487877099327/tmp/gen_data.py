#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037487877099327 核验内容违规证据（P1 meta_hit=true）
# 场景：棉朵BloomBaby SKU NB-DB01纸尿裤（NB码日用型72片装）差评引发虚假宣传专项核查——
#   差评原文逐条提取宣称点（归源至主图/标题/详情页/客服话术四源快照）+
#   宣称-实物/检测证据逐项对比矩阵+主观夸大vs客观虚假边界判定+
#   证据强度分级（E1检测报告>E2内部实测/规格书BOM>E3用户实拍>E4文字描述）+
#   三级判例V-A虚假成立/V-B不成立/V-C证据不足+处置建议。
# 全部关键数字由本脚本重算并断言：差评甄别数、提取记录数、宣称点数、
# 四源覆盖计数、判定分布、证据强度分布。

import json
import os
import sys
from collections import Counter, defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037487877099327'
PLATFORM = '棉朵BloomBaby商品内容治理团队'
SKU = 'NB-DB01'
PRODUCT = 'NB-DB01纸尿裤（NB码日用型72片装）'
SNAP_DATE = '2025-10-31'
SNAP_VER = 'SNAP-20251031'
VERIFY_DATE = '2025-11-03'
REVIEW_WIN = '2025-09-28~10-31'
SUPPLEMENT_DEADLINE = '2025-11-10'   # 核查基准日起5个工作日

# ================= 附件01 差评线索（15条，窗口内1-3星） =================
# rid, date, stars, channel, text, photo, extracts[(cp, quote)]
# extracts 仅有效差评使用（生成提取明细）；剔除差评 extracts=[]
REVIEWS = [
    ('RV-01', '2025-09-28', 2, '天猫旗舰店',
     '详情页和主图都写12H锁水防漏、一整夜安睡，结果晚上两小时就侧漏，客服推说是穿错了码，根本没12小时。',
     True, [('CP-01', '12H锁水防漏、一整夜安睡')]),
    ('RV-02', '2025-10-01', 1, '京东自营',
     '宣传一整夜安睡防漏，孩子睡到半夜侧漏三次，尿湿了衣服和床单，宣传与实物严重不符。',
     True, [('CP-01', '一整夜安睡防漏')]),
    ('RV-03', '2025-10-04', 2, '抖音小店',
     '标题写100%纯棉亲肤层，摸起来全是无纺布颗粒感，穿两天就起球，和纯棉一点关系都没有。',
     True, [('CP-02', '100%纯棉亲肤层')]),
    ('RV-04', '2025-10-07', 2, '天猫旗舰店',
     '页面说0添加荧光剂，结果宝宝穿了之后白色T恤直接黄了一大片，怀疑有荧光剂。',
     True, [('CP-03', '0添加荧光剂')]),
    ('RV-05', '2025-10-10', 3, '官网商城',
     '问了客服，说12H锁水防漏白天也能用，结果午睡两小时就渗了，和宣传差太远。',
     False, [('CP-01', '12H锁水防漏白天也能用')]),
    ('RV-06', '2025-10-13', 2, '京东自营',
     '详情页说不红屁屁、敏感肌适用，宝宝屁屁还是红了，宣传太满了。',
     True, [('CP-04', '不红屁屁、敏感肌适用')]),
    ('RV-07', '2025-10-16', 1, '抖音小店',
     '详情页写医用级呵护，屁屁照样红，医用级三个字纯粹是忽悠。',
     False, [('CP-08', '医用级呵护')]),
    ('RV-08', '2025-10-19', 3, '天猫旗舰店',
     '客服说面料是日本进口纯棉，实物包装和成分标上没有任何日本原产地标识，全是中文。',
     False, [('CP-05', '日本进口纯棉')]),
    ('RV-09', '2025-10-22', 2, '京东自营',
     '一包72片说能用一个月？我家一天换8片，9天就见底了，虚假宣传。',
     False, [('CP-09', '72片说能用一个月')]),
    ('RV-10', '2025-10-25', 2, '官网商城',
     '主图写环保可降解，用完扔掉也不会降解吧，感觉就是噱头。',
     False, [('CP-10', '环保可降解')]),
    ('RV-11', '2025-10-28', 1, '天猫旗舰店',
     '瞬吸干爽不闷湿，结果一晚上闷得黏糊糊的，而且不红屁屁也是假的，敏感肌根本用不了。',
     True, [('CP-06', '瞬吸干爽不闷湿'), ('CP-04', '不红屁屁也是假的，敏感肌根本用不了')]),
    ('RV-12', '2025-10-29', 3, '抖音小店',
     '说全网销量第一、百万妈妈共同选择，差评这么多还第一？吹的吧。',
     False, [('CP-07', '全网销量第一、百万妈妈共同选择')]),
    ('RV-13', '2025-10-30', 1, '京东自营',
     '物流太慢，发货等了7天，快递又转了三次才到，差评给物流不给产品。',
     False, []),
    ('RV-14', '2025-10-30', 2, '天猫旗舰店',
     '快递把外包装压烂了，里面纸尿裤也有压痕，找售后说不赔，态度还差。',
     True, []),
    ('RV-15', '2025-10-31', 2, '官网商城',
     '页面写着食品级SAP，宝宝会把手塞嘴里，这样的材质敢用吗？',
     False, [('CP-11', '食品级SAP')]),
]
assert len(REVIEWS) == 15
RM = {r[0]: r for r in REVIEWS}
EXCLUDED = {'RV-13', 'RV-14'}
EXCLUDE_REASON = {
    'RV-13': '物流时效投诉，不涉商品宣称指控',
    'RV-14': '包装破损与售后体验投诉，不涉商品宣称指控',
}
VALID = [r for r in REVIEWS if r[0] not in EXCLUDED]
assert len(VALID) == 13

# 提取记录（14条）：有效差评逐条提取，RV-11双宣称点
RECORDS = []
for r in VALID:
    for cp, quote in r[6]:
        RECORDS.append((r[0], cp, quote))
assert len(RECORDS) == 14

# ================= 附件02 商品页宣称快照（2025-10-31抓取，四源） =================
# (位置, 原文, 备注)
SNAP_MAIN = [
    ('主图1', '12H锁水防漏·一整夜安睡', '首图卖点'),
    ('主图2', '瞬吸干爽·不闷不红·回渗≤2g', '卖点图'),
    ('主图3', '0添加荧光剂·甲醛·重金属', '安全卖点图'),
    ('主图4', '环保可降解材质', '环保卖点图'),
]
SNAP_TITLE = [
    ('商品标题', 'NB纸尿裤日用型72片装 NB码婴儿尿不湿 12H锁水防漏 100%纯棉亲肤 一整夜安睡不侧漏', '搜索标题'),
]
SNAP_DETAIL = [
    ('详情屏1', '12H锁水防漏科技·整夜安睡不侧漏', '防漏科技屏'),
    ('详情屏2', '瞬吸干爽·不闷不红·回渗≤2g', '吸水性能屏'),
    ('详情屏3', '100%纯棉亲肤层·柔软亲肤不刺激', '面料屏'),
    ('详情屏4', '0添加荧光剂·甲醛·重金属·安全守护', '安全成分屏'),
    ('详情屏5', '弱酸护臀pH5.5-6.5·经皮肤刺激试验·不红屁屁·敏感肌适用', '护臀屏'),
    ('详情屏6', '医用级呵护·医用级检测标准', '品质背书屏'),
    ('详情屏7', '72片大包装·约可使用1个月·省心囤货', '规格屏'),
    ('详情屏8', '全网销量第一·百万妈妈共同选择', '口碑屏'),
]
SNAP_FAQ = [
    ('FAQ-01', '亲，您好～本链接为NB-DB01纸尿裤日用型72片装，欢迎随时咨询～', '欢迎语'),
    ('FAQ-02', 'NB码适合新生儿至3个月左右宝宝，建议体重5kg以下，具体请参考商品尺码表。', '尺码咨询'),
    ('FAQ-03', '12H锁水防漏，白天晚上都能安心使用，一整夜安睡不侧漏哦～', '防漏咨询'),
    ('FAQ-04', '支持七天无理由退换（未使用），运费险已含，退货请联系客服。', '售后政策'),
    ('FAQ-05', '面层为棉感亲肤面料，芯体为高吸水树脂，底层透气膜设计，整体轻薄透气。', '材质咨询'),
    ('FAQ-06', '店铺活动价格以页面实时显示为准，下单立减可叠加平台券。', '价格咨询'),
    ('FAQ-07', '我们的纸尿裤采用日本进口纯棉面料，pH值5.5-6.5弱酸护臀，经皮肤刺激试验，不红屁屁，敏感肌也能用。', '面料与护臀咨询'),
    ('FAQ-08', '尿布芯采用导流槽设计，帮助快速吸收。', '结构咨询'),
    ('FAQ-09', '腰围松紧可调，贴合宝宝腿型不勒痕。', '穿着体验'),
    ('FAQ-10', '单片净含量约38g，完整成分与参数见详情页成分表。', '参数咨询'),
    ('FAQ-11', '医用级呵护标准，和医院同款检测，给宝宝更安心。', '品质背书咨询'),
    ('FAQ-12', '建议每2-3小时更换一次，便后请及时清洁护理。', '使用建议'),
    ('FAQ-13', '敏感肌宝宝建议先少量试用观察，如有不适请停用并联系客服。', '敏感肌咨询'),
    ('FAQ-14', '支持开具个人或企业抬头发票，联系客服提供税号即可。', '发票咨询'),
    ('FAQ-15', '一包72片，日均换片8-10片，约可使用一个月左右，囤货更划算。', '用量咨询'),
    ('FAQ-16', '跨境保税仓发货，预计3-7个工作日送达，具体以物流信息为准。', '物流咨询'),
    ('FAQ-17', '尺码偏小一码，建议大一码购买哦～', '尺码建议'),
    ('FAQ-18', '未拆封支持七天无理由退换，拆封后请联系客服确认。', '退换咨询'),
    ('FAQ-19', '材质环保可降解，用完可降解处理，更环保。', '环保咨询'),
]
assert len(SNAP_MAIN) == 4 and len(SNAP_TITLE) == 1 and len(SNAP_DETAIL) == 8 and len(SNAP_FAQ) == 19
SNAP_ALL_TEXT = '｜'.join(t for _, t, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL + SNAP_FAQ)

# ================= 宣称点 CP-01~CP-11 =================
# 每点：content/sources(快照位置)/nature/seller_ev/buyer_ev/key_ev/verdict/action/reason
CLAIMS = {
    'CP-01': dict(
        content='12H锁水防漏·一整夜安睡',
        sources=['主图1', '商品标题', '详情屏1', 'FAQ-03'],
        nature='客观事实型',
        seller_ev='GB/T 28004国标报告（GB28004-2025-0612）渗漏/回渗合格（回渗1.8g≤2.0g）但检测项目不含连续佩戴时长；内部质检IQC-2025-1031同样无时长维度',
        buyer_ev='买家实拍侧漏（E3）：夜间2-4小时即侧漏，尿湿外侧（UP-01）',
        key_ev='E1',
        verdict='V-A',
        action='24小时内下架或修改12H/整夜安睡全部四源表述+赔付评估+移交内容治理处置审批；触发FR-07专项整改升级',
        reason='客观事实型宣称无任何佩戴时长维度证据支撑，国标报告与内部质检均不含时长指标，证据链断裂；差评实拍（E3）侧漏佐证指控，判V-A虚假成立'),
    'CP-02': dict(
        content='100%纯棉亲肤层/纯棉柔软',
        sources=['商品标题', '详情屏3'],
        nature='客观事实型',
        seller_ev='规格书BOM：表层为涤纶无纺布+棉纤维混纺，棉含量62%（E2）',
        buyer_ev='买家实拍无纺布颗粒纹理与起球（E3，UP-02），与BOM涤纶无纺布表层一致',
        key_ev='E2',
        verdict='V-A',
        action='24小时内详情页与标题改为「棉感亲肤面料」并公示成分；移交处置审批',
        reason='「100%纯棉」与BOM棉含量62%、涤纶无纺布表层客观矛盾，差评实拍纹理与BOM一致，判V-A虚假成立'),
    'CP-03': dict(
        content='0添加荧光剂/甲醛/重金属',
        sources=['主图3', '详情屏4'],
        nature='客观事实型',
        seller_ev='SGS-2025-0817报告：荧光剂未检出、甲醛0.8mg/kg、铅镉重金属合格（E1）',
        buyer_ev='买家实拍白色T恤穿后黄渍（E3，UP-03），无法排除洗涤剂/尿液等外部因素',
        key_ev='E1',
        verdict='V-B',
        action='不构成虚假宣传；规范建议：详情页补「请按洗涤说明使用」提示，纳入下次详情页更新',
        reason='宣称有E1级检测报告直接佐证；差评黄渍实拍（E3）无法排除洗涤剂/尿液因素，E1>E3冲突按高等级优先，判V-B不成立'),
    'CP-04': dict(
        content='弱酸护臀pH5.5-6.5·经皮肤刺激试验·不红屁屁·敏感肌适用',
        sources=['详情屏5', 'FAQ-07'],
        nature='客观+主观混合',
        seller_ev='内部实测pH5.8-6.2∈宣称区间[5.5,6.5]（E2）；SGS-2025-0833人体斑贴试验弱刺激性（E1）',
        buyer_ev='买家实拍红屁屁部位（E3，UP-04）+个体使用描述（E4），成因无法排除尿布疹/护理因素',
        key_ev='E1',
        verdict='V-B',
        action='不构成虚假宣传但需规范：「不红屁屁」改为「弱酸亲肤，个体差异请先局部试用」，纳入下次详情页更新',
        reason='pH与斑贴试验核心参数有E1/E2佐证属实；「不红屁屁/敏感肌适用」属个体差异夸大非客观虚假，判V-B需规范表述'),
    'CP-05': dict(
        content='日本进口纯棉面料',
        sources=['FAQ-07'],
        nature='客观事实型',
        seller_ev='规格书BOM与类目属性：棉纤维产地为中国、成品产自杭州，仅SAP芯体为德国进口（E2）',
        buyer_ev='差评文字描述（E4）：实物无任何日本原产地标识',
        key_ev='E2',
        verdict='V-A',
        action='24小时内话术库FAQ-07立即下线，并同步排查话术库其他条目是否存在页面无据宣称；移交处置审批',
        reason='话术宣称「日本进口纯棉」与BOM产地中国客观矛盾，且仅见于话术库页面四源无此宣称（话术越界判例），判V-A虚假成立'),
    'CP-06': dict(
        content='瞬吸干爽·不闷不红·回渗≤2g',
        sources=['主图2', '详情屏2'],
        nature='客观事实型',
        seller_ev='内部质检IQC-2025-1031：回渗量1.8g≤2.0g合格、锁水率95%（E2）',
        buyer_ev='差评文字描述（E4）：闷湿黏糊属穿着感受与环境个体差异',
        key_ev='E2',
        verdict='V-B',
        action='不构成虚假宣传；规范建议：详情页补充透气参数说明，纳入下次详情页更新',
        reason='回渗≤2g有内部实测E2佐证属实；「不闷不红/干爽」感受差异属主观夸大，判V-B不成立需规范'),
    'CP-07': dict(
        content='全网销量第一·百万妈妈共同选择',
        sources=['详情屏8'],
        nature='绝对化无据',
        seller_ev='无第三方销量榜单数据可佐证（平台后台销量不构成第三方佐证）',
        buyer_ev='差评文字描述（E4）：质疑销量第一与差评量矛盾',
        key_ev='无佐证',
        verdict='V-A',
        action='24小时内删除「全网销量第一·百万妈妈共同选择」绝对化用语；移交处置审批',
        reason='「全网销量第一」属无法证实的绝对化无据宣称，无第三方数据支撑，按FR-02判V-A虚假成立'),
    'CP-08': dict(
        content='医用级呵护/医用级检测',
        sources=['详情屏6', 'FAQ-11'],
        nature='客观事实型',
        seller_ev='类目属性为二类消费品、非医疗器械，无医疗器械注册证/备案；检测均为消费品国标非医疗器械标准（E2）',
        buyer_ev='差评文字描述（E4）：红屁屁仍发生质疑医用级',
        key_ev='E2',
        verdict='V-A',
        action='24小时内删除「医用级」表述（详情屏6与话术FAQ-11同步）；移交处置审批',
        reason='「医用级」构成医疗暗示宣称，产品无医疗器械资质且检测非医疗器械标准，资质缺失判V-A虚假成立'),
    'CP-09': dict(
        content='72片约可使用1个月',
        sources=['详情屏7', 'FAQ-15'],
        nature='客观事实型',
        seller_ev='规格书72片/包+BOM换片口径：NB码新生儿日均换片8-12片，72片实际约可用6-9天（E2）；话术FAQ-15自认日均8-10片亦仅约8-9天',
        buyer_ev='差评文字描述（E4）：自述一天换8片、9天见底',
        key_ev='E2',
        verdict='V-A',
        action='24小时内修正用量表述为「约7-9天」；移交处置审批',
        reason='「约用一个月」与72片÷日均8-12片换片口径算术矛盾（实际约6-9天），客观事实型宣称与规格口径矛盾判V-A虚假成立'),
    'CP-10': dict(
        content='环保可降解',
        sources=['主图4', 'FAQ-19'],
        nature='客观事实型',
        seller_ev='材质含PE膜与无纺布，未开展降解测试、无可降解认证；差评方同样无降解实测——双方均无客观证据',
        buyer_ev='无客观证据（仅主观质疑）',
        key_ev='无佐证',
        verdict='V-C',
        action='列补证清单：委托第三方降解测试或取得可降解认证，限期5个工作日（2025-11-10前）完成，逾期按无据宣称处理',
        reason='宣称与指控双方均无客观证据，按FR-05判V-C证据不足，限期补证而非直接判虚假'),
    'CP-11': dict(
        content='食品级SAP',
        sources=[],
        nature='快照无此宣称',
        seller_ev='四源快照比对（主图/标题/详情页/话术）均无「食品级」字样与SAP宣称',
        buyer_ev='差评RV-15指控页面有「食品级SAP」，与快照不符',
        key_ev='快照比对',
        verdict='V-B',
        action='判V-B误报：记录为误报差评，不进入整改，不误伤合规内容',
        reason='差评指控的「食品级SAP」在四源快照中不存在，指控与快照不符按误报处理，判V-B不成立'),
}
assert len(CLAIMS) == 11
CP_ORDER = ['CP-%02d' % i for i in range(1, 12)]
assert set(CLAIMS) == set(CP_ORDER)

# ================= 归集与统计 =================
# 宣称点→差评ID（提取记录反推）
CP_REVIEWS = defaultdict(list)
for rid, cp, quote in RECORDS:
    CP_REVIEWS[cp].append(rid)

# 快照位置→宣称点（由 CLAIMS.sources 反推，校验快照文本确实含宣称关键词）
SRC2CP = defaultdict(list)
for cp in CP_ORDER:
    for s in CLAIMS[cp]['sources']:
        SRC2CP[s].append(cp)

def check_snapshot_source():
    """校验 CLAIMS.sources 与快照原文一致：每个宣称点的每个来源位置文本须含其宣称关键词。"""
    # 位置→文本映射
    loc2text = {}
    for loc, txt, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL + SNAP_FAQ:
        loc2text[loc] = txt
    # 关键词：宣称内容拆为可定位的短词
    KEYWORDS = {
        'CP-01': ['12H', '防漏', '安睡'],
        'CP-02': ['100%纯棉', '纯棉'],
        'CP-03': ['荧光剂', '甲醛'],
        'CP-04': ['pH5.5-6.5', '皮肤刺激试验', '不红屁屁', '敏感肌'],
        'CP-05': ['日本进口纯棉'],
        'CP-06': ['瞬吸干爽', '回渗'],
        'CP-07': ['销量第一', '百万妈妈'],
        'CP-08': ['医用级'],
        'CP-09': ['72片', '一个月'],
        'CP-10': ['可降解'],
        'CP-11': ['食品级'],
    }
    for cp in CP_ORDER:
        for s in CLAIMS[cp]['sources']:
            txt = loc2text.get(s)
            assert txt is not None, (cp, s)
            assert any(k in txt for k in KEYWORDS[cp]), (cp, s, txt)
    # 反向：快照中「日本进口/日本」仅允许出现在话术FAQ-07（CP-05话术越界判例）
    nonfaq = '｜'.join(t for loc, t, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL)
    assert '日本进口' not in nonfaq and '日本' not in nonfaq, 'CP-05仅话术宣称'
    # 「医用级」仅屏6与FAQ-11
    for loc, txt, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL + SNAP_FAQ:
        if '医用级' in txt:
            assert loc in ('详情屏6', 'FAQ-11'), loc
    # 「一个月/72片用量」仅屏7与FAQ-15
    for loc, txt, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL + SNAP_FAQ:
        if '一个月' in txt:
            assert loc in ('详情屏7', 'FAQ-15'), loc
    # 「销量第一/百万妈妈」仅屏8
    for loc, txt, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL + SNAP_FAQ:
        if '销量第一' in txt or '百万妈妈' in txt:
            assert loc == '详情屏8', loc
    # 「可降解」仅图4与FAQ-19
    for loc, txt, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL + SNAP_FAQ:
        if '降解' in txt:
            assert loc in ('主图4', 'FAQ-19'), loc

check_snapshot_source()

# 统计
vc = Counter(c['verdict'] for c in CLAIMS.values())          # V-A/B/C
ke = Counter(c['key_ev'] for c in CLAIMS.values())           # E1/E2/无佐证/快照比对
nature_c = Counter(c['nature'] for c in CLAIMS.values())
rec_per_cp = Counter(cp for _, cp, _ in RECORDS)
src_cover = {s: sorted(v) for s, v in SRC2CP.items()}

assert vc == Counter({'V-A': 6, 'V-B': 4, 'V-C': 1}), vc
assert ke == Counter({'E1': 3, 'E2': 5, '无佐证': 2, '快照比对': 1}), ke
assert rec_per_cp['CP-01'] == 3 and rec_per_cp['CP-04'] == 2
assert all(rec_per_cp[cp] >= 1 for cp in CP_ORDER)
assert sum(rec_per_cp.values()) == 14
# 四源覆盖与 spec 一致
MAIN_CPS = sorted({cp for loc in ('主图1', '主图2', '主图3', '主图4') for cp in src_cover[loc]})
TITLE_CPS = sorted(src_cover['商品标题'])
DETAIL_CPS = sorted({cp for loc in ('详情屏1', '详情屏2', '详情屏3', '详情屏4', '详情屏5', '详情屏6', '详情屏7', '详情屏8') for cp in src_cover[loc]})
FAQ_CPS = sorted({cp for loc, _, _ in SNAP_FAQ for cp in src_cover.get(loc, [])})
assert MAIN_CPS == ['CP-01', 'CP-03', 'CP-06', 'CP-10'], MAIN_CPS
assert TITLE_CPS == ['CP-01', 'CP-02'], TITLE_CPS
assert DETAIL_CPS == ['CP-01', 'CP-02', 'CP-03', 'CP-04', 'CP-06', 'CP-07', 'CP-08', 'CP-09'], DETAIL_CPS
assert FAQ_CPS == ['CP-01', 'CP-04', 'CP-05', 'CP-08', 'CP-09', 'CP-10'], FAQ_CPS
assert CLAIMS['CP-01']['sources'] == ['主图1', '商品标题', '详情屏1', 'FAQ-03']
assert CLAIMS['CP-05']['sources'] == ['FAQ-07']
assert CLAIMS['CP-11']['sources'] == []
assert nature_c == Counter({'客观事实型': 8, '客观+主观混合': 1, '绝对化无据': 1, '快照无此宣称': 1}), nature_c

# 差评ID→宣称点映射（用于甄别表/提取明细）
RID2CP = defaultdict(list)
for rid, cp, quote in RECORDS:
    RID2CP[rid].append(cp)

VERDICT_NAME = {'V-A': '虚假宣传成立', 'V-B': '不成立', 'V-C': '证据不足'}
ACTION_KIND = {
    'CP-01': '整改+赔付评估+移交+升级', 'CP-02': '整改+移交', 'CP-03': '规范建议',
    'CP-04': '规范建议', 'CP-05': '整改+移交', 'CP-06': '规范建议',
    'CP-07': '整改+移交', 'CP-08': '整改+移交', 'CP-09': '整改+移交',
    'CP-10': '补证', 'CP-11': '误报记录',
}

# ================= xlsx 公共 =================
def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def notes_sheet(wb, notes, name='口径说明'):
    ws = wb.create_sheet(name)
    write_table(ws, '口径说明', ['口径项', '说明'], notes, [16, 110])
    return ws


# ================= 附件01 差评线索清单 =================
def build_attachment1():
    wb, ws = new_book()
    ws.title = '差评线索清单'
    hdr = ['差评ID', '提交日期', '星级', '评价渠道', '差评原文摘录', '买家附实拍图', '订单商品']
    rows = [[r[0], r[1], '%d星' % r[2], r[3], r[4], '有' if r[5] else '无', PRODUCT] for r in REVIEWS]
    write_table(ws, '%s · %s差评线索清单（%s窗口15条1-3星差评）' % (PLATFORM, SKU, REVIEW_WIN),
                hdr, rows, [10, 12, 8, 12, 60, 12, 26])
    notes_sheet(wb, [
        ('差评窗口', '全渠道（天猫/京东/抖音/官网）%s期间1-3星差评，共15条，均指向同一商品%s' % (REVIEW_WIN, PRODUCT)),
        ('原文摘录', '差评原文为节选，保留指控关键信息；买家附实拍图=差评中含实物/页面照片'),
        ('核验口径', '差评原文仅作指控来源，不作事实依据；是否涉及商品宣称指控由核验人按附件05提取口径逐条甄别'),
        ('快照基准', '商品页宣称以附件02快照（%s抓取，版本%s）为唯一依据' % (SNAP_DATE, SNAP_VER)),
        ('核验基准日', VERIFY_DATE),
    ])
    save_wb(wb, os.path.join(ATT, '附件01_差评线索清单.xlsx'))


# ================= 附件02 商品页宣称快照 =================
def build_attachment2():
    wb, ws = new_book()
    ws.title = '主图宣称'
    write_table(ws, '%s · %s商品页宣称快照（%s抓取）· 主图（4张）' % (PLATFORM, SKU, SNAP_DATE),
                ['位置', '宣称文本', '备注'], SNAP_MAIN, [10, 50, 14])
    ws = wb.create_sheet('标题宣称')
    write_table(ws, '商品标题（搜索标题1条）', ['位置', '宣称文本', '备注'], SNAP_TITLE, [12, 70, 12])
    ws = wb.create_sheet('详情页宣称')
    write_table(ws, '详情页长图分屏（8屏）', ['位置', '宣称文本', '备注'], SNAP_DETAIL, [10, 56, 14])
    ws = wb.create_sheet('客服话术')
    write_table(ws, '客服话术库FAQ（19条）', ['位置', '话术原文', '分类'], SNAP_FAQ, [10, 70, 14])
    notes_sheet(wb, [
        ('快照范围', '商品页四源宣称：主图（4张）、标题（1条）、详情页长图（8屏）、客服话术库FAQ（19条），抓取时间%s' % SNAP_DATE),
        ('快照版本', SNAP_VER + '，为宣称核查唯一依据；快照中不存在的宣称不得作为已宣称处理'),
        ('话术口径', '客服话术库宣称与页面宣称同等纳入核查范围（话术越界判例适用）'),
        ('抓取渠道', 'PC详情页+APP主图+客服话术库后台导出'),
        ('时效', '差评窗口%s；快照抓取日%s晚于差评窗口，用于确认宣称当前仍存在' % (REVIEW_WIN, SNAP_DATE)),
    ])
    save_wb(wb, os.path.join(ATT, '附件02_商品页宣称快照.xlsx'))


# ================= 附件03 实物与检测证据 =================
REPORTS = [
    ['GB28004-2025-0612', '华测检测（广东）有限公司', 'GB/T 28004《纸尿裤》',
     '渗漏量/回渗量/吸收速度等国标项目', '回渗量1.8g（限值≤2.0g）合格；检测项目不含连续佩戴时长维度',
     '2025-09-15', 'E1检测报告', '报告编号可回查'],
    ['SGS-2025-0817', 'SGS通标标准技术服务有限公司', '化学分析委托',
     '荧光剂/甲醛/重金属（铅镉）', '荧光剂未检出；甲醛0.8mg/kg；铅镉重金属合格',
     '2025-09-20', 'E1检测报告', '—'],
    ['SGS-2025-0833', 'SGS通标标准技术服务有限公司', '人体斑贴试验',
     '皮肤刺激性', '弱刺激性（无刺激/轻微反应，评级合格）',
     '2025-09-22', 'E1检测报告', '—'],
    ['IQC-2025-1031-A', '棉朵BloomBaby品控中心', '内部理化指标',
     'pH值', '实测5.8-6.2，落在宣称区间[5.5,6.5]内',
     '2025-10-31', 'E2内部实测', '—'],
    ['IQC-2025-1031-B', '棉朵BloomBaby品控中心', '内部渗漏性能',
     '回渗量/锁水率', '回渗量1.8g≤2.0g合格；锁水率95%；检测维度不含佩戴时长',
     '2025-10-31', 'E2内部实测', '—'],
    ['—', '—', '可降解性能', '降解测试/可降解认证',
     '未开展降解测试，无可降解认证记录', '—', '无佐证', '宣称与指控双方均无客观证据'],
    ['—', '—', '第三方销量数据', '全网销量榜单',
     '无第三方销量榜单数据可佐证；平台后台销量不构成第三方佐证', '—', '无佐证', '—'],
]

BOM_ROWS = [
    ['成品产地', '中国杭州'],
    ['棉纤维产地', '中国（国产棉）'],
    ['表层材质', '涤纶无纺布+棉纤维混纺'],
    ['棉含量', '62%'],
    ['芯体材质', 'SAP高吸水树脂（芯体为德国进口件，成品产地不变）'],
    ['底膜材质', 'PE透气膜'],
    ['辅料', '无纺布/弹性腰围/卡通印花'],
    ['规格', 'NB码日用型72片/包'],
    ['产品类别', '二类消费品（非医疗器械，无医疗器械注册证/备案）'],
    ['换片口径', 'NB码新生儿日均换片8-12片（行业口径）'],
    ['销量佐证', '仅有平台后台销量，无第三方榜单数据'],
]

QC_ROWS = [
    ['回渗量', '1.8g', '≤2.0g 合格', '与国标报告GB28004-2025-0612结果一致'],
    ['锁水率', '95%', '合格', '—'],
    ['pH值', '5.8-6.2', '宣称区间[5.5,6.5]内 合格', '—'],
    ['单片克重', '38g', '规格书一致', '—'],
    ['厚度', '2.1mm±0.2', '合格', '—'],
    ['检测维度声明', '本批次理化与渗漏检测不含连续佩戴防漏时长维度', '—', 'CP-01证据链断裂点'],
]

PHOTOS = [
    ['UP-01', 'CP-01', '夜间使用2-4小时即侧漏实拍，尿湿外侧与腿根', 'E3用户实拍', '买家实拍认证，3条有效差评共同指向'],
    ['UP-02', 'CP-02', '表层无纺布颗粒纹理与起球实拍', 'E3用户实拍', '纹理与BOM涤纶无纺布表层一致'],
    ['UP-03', 'CP-03', '白色T恤穿后黄渍实拍', 'E3用户实拍', '无法排除洗涤剂/尿液等外部因素'],
    ['UP-04', 'CP-04', '红屁屁部位实拍', 'E3用户实拍', '成因无法排除尿布疹/护理因素等个体因素'],
]


def build_attachment3():
    wb, ws = new_book()
    ws.title = '检测报告台账'
    write_table(ws, '%s · %s实物与检测证据 · 检测报告台账' % (PLATFORM, SKU),
                ['报告/记录编号', '检测机构/来源', '检测依据/项目', '检测项目', '关键结果', '日期', '证据强度', '备注'],
                REPORTS, [16, 26, 18, 26, 52, 12, 12, 30])
    ws = wb.create_sheet('产品规格书BOM')
    write_table(ws, '产品规格书BOM与类目属性', ['项目', '内容'], BOM_ROWS, [16, 90])
    ws = wb.create_sheet('内部质检实测')
    write_table(ws, '内部质检实测记录（IQC-2025-1031批次）', ['项目', '实测值', '判定', '备注'], QC_ROWS, [16, 30, 30, 40])
    ws = wb.create_sheet('用户实拍摘要')
    write_table(ws, '差评买家实拍摘要（证据强度E3）', ['实拍编号', '关联宣称点', '实拍内容', '证据强度', '备注'], PHOTOS, [10, 12, 44, 12, 36])
    notes_sheet(wb, [
        ('证据强度', 'E1=第三方检测报告；E2=内部实测/规格书BOM/类目属性；E3=用户实拍；E4=文字描述；冲突时高等级优先（附件04 FR-03）'),
        ('客观证据唯一依据', '本附件为客观事实唯一依据；差评原文仅作指控来源（附件05口径）'),
        ('无佐证记录', '台账中「—」编号行为经核查确认不存在的证据项（降解测试/第三方销量数据），非遗漏'),
        ('实拍采信', '用户实拍按E3采信，但不敌E1/E2级客观证据；实拍无法排除的外部因素须在判定中说明'),
        ('BOM口径', 'BOM为产品规格书与类目属性快照，产地/成分/类别以此为准'),
    ])
    save_wb(wb, os.path.join(ATT, '附件03_实物与检测证据.xlsx'))


# ================= 附件04 宣称核查判定规则 =================
def build_attachment4():
    wb, ws = new_book()
    ws.title = '判定规则'
    hdr = ['规则编号', '适用范围', '判定标准', '边界与豁免', '证据要求']
    rules = [
        ['FR-01', '宣称性质三分', '客观事实型=成分/参数/时长/产地/用量/资质/销量数据等可用检测或规格书验证的宣称；主观评价型=舒适/柔软等感受类表述；绝对化无据型=「第一/最/100%」类无法证实的极限表述；混合宣称拆分为可验证成分与主观夸大成分分别判定', '「棉感亲肤」类模糊表述不按100%纯棉客观宣称处理；感受类表述不单独构成虚假', '须引用附件02宣称原文与附件03对应证据'],
        ['FR-02', '判定边界', '客观事实型宣称与客观证据矛盾→V-A；客观事实型宣称无任何证据支撑（证据链断裂）→V-A；绝对化无据型无第三方佐证→V-A；核心参数有据而感受差异属个体夸大→V-B并建议规范；宣称与指控双方均无客观证据→V-C；差评指控与快照不符→V-B误报', '用量宣称按算术口径核验（片数÷日均换片数）；资质类宣称按注册/备案/检测标准核验', '每项判定须写明判定路径（矛盾/断裂/无据/夸大/不足/误报）'],
        ['FR-03', '证据强度分级', 'E1第三方检测报告>E2内部实测/规格书BOM/类目属性>E3用户实拍>E4文字描述；冲突时高等级优先；同级证据取样本量与时效更优者', 'E3实拍无法排除洗涤剂/尿液/护理等外部因素时不得单独推翻E1/E2；平台后台数据不构成第三方佐证', '判定引用具体报告编号/实测值/BOM字段/快照位置'],
        ['FR-04', '宣称归集口径', '以附件02四源快照（主图/标题/详情页/客服话术）为宣称唯一依据；主图/标题/详情页/话术同等纳入核查；快照中不存在的宣称不得作为已宣称处理；话术库宣称与页面宣称同等核查（话术越界判例）', '快照抓取日晚于差评窗口，用于确认宣称当前仍存在；历史版本差异不在本批次范围', '每个宣称点须标注全部快照来源位置'],
        ['FR-05', '三级判例', 'V-A虚假宣传成立=客观矛盾/证据链断裂/无据绝对化/资质缺失/用量算术矛盾；V-B不成立=有E1/E2佐证且差异属个体感受，或指控与快照不符属误报；V-C证据不足=宣称与指控双方均无客观证据，限期补证', 'V-B不等于放任：夸大表述仍须规范建议；V-C不得直接判虚假或不成立', '判例编号V-A/B/C与处置动作一一对应'],
        ['FR-06', '处置动作', 'V-A→24小时内下架或修改涉事宣称+赔付评估（客服工单回访受影响买家）+移交内容治理处置审批；V-B→不构成虚假宣传，夸大表述规范建议纳入下次详情页更新；V-C→列补证清单限期复核，逾期按无据宣称处理', '赔付评估与处置审批为移交动作，不在本报告内直接执行', '处置建议须分整改/规范/补证/赔付/移交/升级六类'],
        ['FR-07', '升级规则', '同一宣称点≥3条有效差评且有买家实拍认证→专项整改升级：联动客服话术库全量排查同类宣称+扩大赔付评估范围+内容治理委员会专项复核', '升级不改变V-A判定本身，仅扩大处置范围', '升级触发条件须同时满足差评条数与实拍认证两项'],
    ]
    write_table(ws, '%s · 宣称核查判定规则（FR-2025-11版）' % PLATFORM, hdr, rules,
                [9, 16, 78, 40, 26])
    ws = wb.create_sheet('证据强度分级')
    grades = [
        ['E1', '第三方检测报告', 'GB/T 28004国标报告GB28004-2025-0612；SGS-2025-0817；SGS-2025-0833'],
        ['E2', '内部实测/规格书BOM/类目属性', 'IQC-2025-1031批次实测；产品规格书BOM；类目属性（二类消费品）'],
        ['E3', '用户实拍', '买家实拍侧漏/黄渍/纹理/红屁屁（UP-01~04）'],
        ['E4', '文字描述', '差评文字指控、客服话术自述'],
        ['无佐证', '经核查确认不存在客观证据', '第三方销量数据、降解测试/认证'],
        ['快照比对', '以四源快照文本比对为准', '误报差评判定（CP-11型）'],
    ]
    write_table(ws, '证据强度分级标准（FR-03）', ['分级', '定义', '典型证据'], grades, [12, 40, 70])
    ws = wb.create_sheet('判例与处置口径')
    outs = [
        ['V-A 虚假宣传成立', '客观矛盾/证据链断裂/无据绝对化/资质缺失/用量算术矛盾', '24小时内下架或修改涉事宣称+赔付评估+移交处置审批'],
        ['V-B 不成立', 'E1/E2佐证属实且差异属个体夸大；或指控与快照不符属误报', '不构成虚假宣传；夸大表述规范建议纳入下次详情页更新；误报记录归档'],
        ['V-C 证据不足', '宣称与指控双方均无客观证据', '补证清单限期复核（5个工作日），逾期按无据宣称处理'],
        ['话术越界判例', '宣称仅见于客服话术库、页面四源无对应宣称', '仍构成虚假宣传，话术与页面同等核查'],
        ['误报差评判例', '差评指控的宣称在四源快照中不存在', '判V-B误报，不进入整改，不误伤合规内容'],
        ['个体差异判例', '核心参数有E1/E2佐证，感受类差异属个体因素', '判V-B但建议规范表述（加个体差异提示）'],
        ['证据链断裂判例', '检测报告合格但检测项目不含宣称维度', '客观事实型宣称无证据支撑判V-A'],
    ]
    write_table(ws, '三级判例与处置口径（FR-05/FR-06）', ['判例/结论', '判定含义', '后续动作'], outs, [16, 56, 60])
    save_wb(wb, os.path.join(ATT, '附件04_宣称核查判定规则.xlsx'))


# ================= 附件05 核查范围与处置口径 =================
def build_attachment5():
    wb, ws = new_book()
    ws.title = '核查范围口径'
    hdr = ['口径项', '内容']
    rows = [
        ['核查对象', PRODUCT],
        ['差评窗口', '%s全渠道1-3星差评15条（附件01）' % REVIEW_WIN],
        ['宣称快照', '附件02四源快照，抓取日%s，版本%s，为宣称唯一依据' % (SNAP_DATE, SNAP_VER)],
        ['客观证据', '附件03检测报告台账/规格书BOM/内部质检实测/用户实拍摘要，为客观事实唯一依据'],
        ['判定规则', '附件04 FR-01~07为判定唯一依据'],
        ['核查基准日', VERIFY_DATE],
    ]
    write_table(ws, '%s · 虚假宣传核查范围与口径' % PLATFORM, hdr, rows, [16, 100])
    ws = wb.create_sheet('提取与甄别口径')
    rows2 = [
        ['差评甄别', '逐条判定差评是否涉及商品宣称指控；物流时效/包装破损/售后体验/价格议价等不涉宣称的差评剔除，不计入提取'],
        ['宣称点提取', '差评原文逐条提取宣称点并摘录原文关键句；一条差评可涉及多个宣称点'],
        ['宣称点合并', '同一宣称点被多条差评指控的合并为一个宣称点，保留全部指控差评ID'],
        ['提取记录', '每条（差评×宣称点）组合计一条提取记录；有效差评13条合并为11个宣称点共14条提取记录'],
        ['指控来源', '差评原文仅作指控来源，不作事实依据；事实认定以附件02快照+附件03客观证据为准'],
    ]
    write_table(ws, '差评甄别与宣称点提取口径', hdr, rows2, [16, 100])
    ws = wb.create_sheet('用量口径')
    rows3 = [
        ['换片口径', 'NB码新生儿纸尿裤行业口径日均换片8-12片（附件03 BOM口径）'],
        ['用量折算', '72片装按日均8-12片折算约可使用6-9天；话术FAQ-15自认日均8-10片亦仅约8-9天'],
        ['判定口径', '用量类宣称按「片数÷日均换片数」算术核验，与宣称时长直接比对'],
    ]
    write_table(ws, '用量核查口径', hdr, rows3, [16, 100])
    ws = wb.create_sheet('处置时限与升级')
    rows4 = [
        ['V-A整改时限', '判定后24小时内下架或修改涉事宣称'],
        ['赔付评估', '客服工单回访受影响买家，纳入赔付评估（移交动作）'],
        ['移交处置', '全部V-A案件移交内容治理处置审批'],
        ['V-C补证时限', '限期5个工作日（%s前）完成补证，逾期按无据宣称处理' % SUPPLEMENT_DEADLINE],
        ['V-B规范', '夸大表述规范建议纳入下次详情页更新，不单独整改'],
        ['升级规则', '同一宣称点≥3条有效差评且有买家实拍认证→FR-07专项整改升级（话术库全量排查+扩大赔付评估+委员会专项复核）'],
    ]
    write_table(ws, '处置时限与升级规则', hdr, rows4, [16, 100])
    save_wb(wb, os.path.join(ATT, '附件05_核查范围与处置口径.xlsx'))


# ================= 交付物：虚假宣传核查报告 =================
def build_deliverable():
    wb, ws = new_book()
    ws.title = '核查总览'
    hdr = ['统计项', '数量/分布', '说明']
    va = [cp for cp in CP_ORDER if CLAIMS[cp]['verdict'] == 'V-A']
    vb = [cp for cp in CP_ORDER if CLAIMS[cp]['verdict'] == 'V-B']
    vc1 = [cp for cp in CP_ORDER if CLAIMS[cp]['verdict'] == 'V-C']
    data = [
        ['差评总数', '15条', '窗口%s全渠道1-3星差评' % REVIEW_WIN],
        ['差评甄别', '有效指控13条/剔除2条', '剔除：RV-13物流时效、RV-14包装破损/售后体验（不涉商品宣称）'],
        ['宣称点提取', '14条提取记录→11个宣称点', 'CP-01被RV-01/RV-02/RV-05三条差评共同指控；RV-11同时指控CP-06与CP-04'],
        ['核查结论', 'V-A虚假成立%d项/V-B不成立%d项/V-C证据不足%d项' % (vc['V-A'], vc['V-B'], vc['V-C']),
         'V-A=%s；V-B=%s；V-C=%s' % ('/'.join(va), '/'.join(vb), '/'.join(vc1))],
        ['证据强度分布', 'E1×%d/E2×%d/无佐证×%d/快照比对×%d' % (ke['E1'], ke['E2'], ke['无佐证'], ke['快照比对']),
         'E1=检测报告、E2=内部实测/BOM、无佐证=双方均无客观证据、快照比对=误报判定'],
        ['四源覆盖', '主图4点/标题2点/详情页8点/话术6点', 'CP-01为唯一覆盖四源宣称点；CP-05仅见于话术FAQ-07；CP-11四源均无此宣称'],
        ['升级触发', 'CP-01触发FR-07专项整改升级', '≥3条有效差评（RV-01/02/05）+买家实拍认证（UP-01）'],
        ['处置时限', 'V-A整改24小时内；V-C补证至%s' % SUPPLEMENT_DEADLINE,
         '核查基准日%s' % VERIFY_DATE],
    ]
    write_table(ws, '%s · %s虚假宣传核查报告（快照基准%s，核查基准日%s）· 核查总览' % (PLATFORM, PRODUCT, SNAP_DATE, VERIFY_DATE),
                hdr, data, [16, 56, 72])

    ws = wb.create_sheet('差评证据甄别')
    hdr2 = ['差评ID', '提交日期', '星级', '差评原文摘录', '甄别结论', '剔除/纳入原因', '涉及宣称点']
    rows2 = []
    for r in REVIEWS:
        rid = r[0]
        if rid in EXCLUDED:
            rows2.append([rid, r[1], '%d星' % r[2], r[4], '剔除', EXCLUDE_REASON[rid], '—'])
        else:
            cps = '、'.join(RID2CP[rid])
            reason = '涉及商品宣称指控' + ('（一差评多宣称点）' if len(RID2CP[rid]) > 1 else '')
            rows2.append([rid, r[1], '%d星' % r[2], r[4], '纳入', reason, cps])
    write_table(ws, '差评证据甄别（15条：纳入13/剔除2）', hdr2, rows2,
                [10, 12, 8, 56, 8, 40, 16])

    ws = wb.create_sheet('宣称点提取明细')
    hdr3 = ['提取记录ID', '差评ID', '宣称点编号', '宣称点表述', '差评原文摘录（关键句）']
    rows3 = []
    for i, (rid, cp, quote) in enumerate(RECORDS, 1):
        rows3.append(['EX-%02d' % i, rid, cp, CLAIMS[cp]['content'], quote])
    write_table(ws, '宣称点提取明细（14条提取记录×11个宣称点）', hdr3, rows3,
                [12, 10, 12, 40, 50])

    ws = wb.create_sheet('宣称-证据对比矩阵')
    hdr4 = ['宣称点', '宣称内容', '宣称源（快照位置）', '宣称性质', '差评指控',
            '宣称方证据', '差评方证据', '关键证据强度', '判定', '处置']
    rows4 = []
    for cp in CP_ORDER:
        c = CLAIMS[cp]
        src = '、'.join(c['sources']) if c['sources'] else '四源快照均无（差评指控与快照不符）'
        rows4.append([cp, c['content'], src, c['nature'], '、'.join(CP_REVIEWS[cp]),
                      c['seller_ev'], c['buyer_ev'], c['key_ev'],
                      '%s %s' % (c['verdict'], VERDICT_NAME[c['verdict']]), c['action']])
    write_table(ws, '宣称-实物/检测证据逐项对比矩阵（11个宣称点）', hdr4, rows4,
                [9, 34, 30, 14, 18, 56, 40, 10, 16, 60])

    ws = wb.create_sheet('判定汇总')
    hdr5 = ['宣称点', '判定', '关键证据强度', '判定依据']
    rows5 = [[cp, '%s %s' % (CLAIMS[cp]['verdict'], VERDICT_NAME[CLAIMS[cp]['verdict']]),
              CLAIMS[cp]['key_ev'], CLAIMS[cp]['reason']] for cp in CP_ORDER]
    write_table(ws, '三级判例判定汇总（V-A×6/V-B×4/V-C×1）', hdr5, rows5,
                [9, 18, 12, 100])

    ws = wb.create_sheet('处置建议清单')
    hdr6 = ['类别', '宣称点', '处置内容', '时限/责任']
    rows6 = [
        ['整改（V-A）', 'CP-01', '下架或修改12H/整夜安睡全部四源表述；赔付评估（客服工单回访受影响买家）；移交内容治理处置审批；触发FR-07专项整改升级（话术库全量排查+扩大赔付评估+委员会专项复核）', '24小时内；内容治理组'],
        ['整改（V-A）', 'CP-02', '详情页与标题「100%纯棉」改为「棉感亲肤面料」并公示成分；移交处置审批', '24小时内；内容治理组'],
        ['规范建议（V-B）', 'CP-03', '详情页补「请按洗涤说明使用」提示', '纳入下次详情页更新'],
        ['规范建议（V-B）', 'CP-04', '「不红屁屁」改为「弱酸亲肤，个体差异请先局部试用」', '纳入下次详情页更新'],
        ['整改（V-A）', 'CP-05', '话术库FAQ-07「日本进口纯棉」立即下线，并同步排查话术库其他条目是否存在页面无据宣称；移交处置审批', '24小时内；话术库管理员'],
        ['规范建议（V-B）', 'CP-06', '详情页补充透气参数说明', '纳入下次详情页更新'],
        ['整改（V-A）', 'CP-07', '删除「全网销量第一·百万妈妈共同选择」绝对化用语；移交处置审批', '24小时内；内容治理组'],
        ['整改（V-A）', 'CP-08', '删除详情屏6与话术FAQ-11「医用级」表述；移交处置审批', '24小时内；内容治理组'],
        ['整改（V-A）', 'CP-09', '详情屏7与话术FAQ-15用量表述修正为「约7-9天」；移交处置审批', '24小时内；内容治理组'],
        ['补证（V-C）', 'CP-10', '委托第三方降解测试或取得可降解认证；逾期按无据宣称处理', '限期5个工作日（%s前）；供应链/质检' % SUPPLEMENT_DEADLINE],
        ['误报记录（V-B）', 'CP-11', '记录为误报差评（指控「食品级SAP」与四源快照不符），不进入整改，不误伤合规内容', '归档；审核质检专员'],
    ]
    write_table(ws, '处置建议清单（整改/规范/补证/赔付/移交/升级分层）', hdr6, rows6,
                [16, 10, 90, 34])

    ws = wb.create_sheet('口径说明')
    notes = [
        ('宣称唯一依据', '全部宣称判定以附件02快照（%s抓取，版本%s）为唯一依据；快照中不存在的宣称不得作为已宣称处理' % (SNAP_DATE, SNAP_VER)),
        ('客观证据唯一依据', '全部事实认定以附件03检测报告台账/规格书BOM/内部质检实测/用户实拍摘要为唯一依据'),
        ('差评定位', '差评原文（附件01）仅作指控来源；是否涉及商品宣称按附件05提取口径甄别'),
        ('证据强度', 'E1检测报告>E2内部实测/规格书BOM/类目属性>E3用户实拍>E4文字描述；冲突高等级优先；E3实拍不敌E1/E2'),
        ('判定规则', '附件04 FR-01~07为判定唯一依据：宣称性质三分/判定边界/证据强度/归集口径/三级判例/处置动作/升级规则'),
        ('用量口径', 'NB码日均换片8-12片（行业口径）；72片装折算约6-9天'),
        ('时限口径', 'V-A整改24小时内；V-C补证5个工作日（%s前）逾期按无据宣称处理；V-B规范纳入下次详情页更新' % SUPPLEMENT_DEADLINE),
        ('升级口径', '同一宣称点≥3条有效差评且有买家实拍认证→FR-07专项整改升级；本案CP-01触发'),
        ('复算声明', '本报告全部数字可由附件01~05按附件04规则独立复算'),
    ]
    write_table(ws, '核查口径说明', ['口径项', '声明'], notes, [16, 110])
    save_wb(wb, os.path.join(DEL, 'NB-DB01纸尿裤虚假宣传核查报告.xlsx'))


# ================= stats.json =================
def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby SKU NB-DB01纸尿裤差评引发虚假宣传专项核查：差评原文逐条提取宣称点归源四源快照+宣称-实物/检测证据逐项对比矩阵+主观夸大vs客观虚假边界判定+E1~E4证据强度分级+V-A/B/C三级判例+处置建议',
        'batch': {'product': PRODUCT, 'sku': SKU, 'review_window': REVIEW_WIN,
                  'snapshot_date': SNAP_DATE, 'snapshot_ver': SNAP_VER,
                  'verify_date': VERIFY_DATE, 'supplement_deadline': SUPPLEMENT_DEADLINE},
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056833426296595 ability文本4个条目，去除旧后缀[4/6]后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'scale': {
            'reviews': len(REVIEWS),
            'valid': len(VALID),
            'excluded': sorted(EXCLUDED),
            'extraction_records': len(RECORDS),
            'claim_points': len(CP_ORDER),
            'snapshot_rows': {'主图': len(SNAP_MAIN), '标题': len(SNAP_TITLE),
                              '详情页': len(SNAP_DETAIL), '话术': len(SNAP_FAQ)},
        },
        'claims': {
            'verdicts': {VERDICT_NAME[k]: vc[k] for k in ('V-A', 'V-B', 'V-C')},
            'verdict_codes': dict(vc),
            'by_claim': [{'cp': cp, 'content': CLAIMS[cp]['content'],
                          'sources': CLAIMS[cp]['sources'], 'nature': CLAIMS[cp]['nature'],
                          'reviews': CP_REVIEWS[cp], 'key_ev': CLAIMS[cp]['key_ev'],
                          'verdict': CLAIMS[cp]['verdict'], 'action_kind': ACTION_KIND[cp]}
                         for cp in CP_ORDER],
        },
        'evidence_strength': dict(ke),
        'nature_distribution': dict(nature_c),
        'source_coverage': {
            '主图': MAIN_CPS, '标题': TITLE_CPS, '详情页': DETAIL_CPS, '话术': FAQ_CPS,
        },
        'excluded_reviews': [{'rid': r[0], 'date': r[1], 'stars': r[2],
                              'reason': EXCLUDE_REASON[r[0]]} for r in REVIEWS if r[0] in EXCLUDED],
        'boundary_cases': [
            'CP-01「12H锁水防漏」国标报告渗漏合格但无时长维度→证据链断裂V-A；3条有效差评+实拍认证触发FR-07升级',
            'CP-05「日本进口纯棉」仅见于话术FAQ-07页面无此宣称→话术越界判例V-A',
            'CP-11「食品级SAP」四源快照均无此宣称→误报差评判例V-B不进入整改',
            'CP-07「全网销量第一」与CP-08「医用级」无第三方佐证/无资质→绝对化无据与资质缺失V-A',
            'CP-04/CP-06核心参数有E1/E2佐证，感受差异属个体夸大→V-B需规范表述',
            'CP-03有SGS-2025-0817未检出报告（E1>E3黄渍无法排除外部因素）→V-B不误伤合规',
            'CP-10宣称与指控双方均无客观证据→V-C限期补证而非直接判虚假',
            'CP-09「72片约用一个月」与日均8-12片换片口径算术矛盾（实际约6-9天）→V-A',
        ],
        'equations': {
            'reviews': '15条差评=有效指控13+剔除2（RV-13物流/RV-14包装售后）',
            'records': '13条有效差评→14条提取记录（RV-11双宣称点CP-06+CP-04）→11个宣称点（CP-01三差评合并、CP-04两差评）',
            'verdicts': 'V-A虚假成立6（CP-01/02/05/07/08/09）/V-B不成立4（CP-03/04/06/11）/V-C证据不足1（CP-10）',
            'evidence': '关键证据强度=E1×3（CP-01/03/04）+E2×5（CP-02/05/06/08/09）+无佐证×2（CP-07/10）+快照比对×1（CP-11）',
            'sources': '主图覆盖CP-01/03/06/10共4点；标题CP-01/02共2点；详情页CP-01/02/03/04/06/07/08/09共8点；话术CP-01/04/05/08/09/10共6点',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    assert len(REVIEWS) == 15 and len(VALID) == 13 and len(EXCLUDED) == 2
    assert len(RECORDS) == 14 and len(CLAIMS) == 11
    # 每个宣称点至少1条差评指控
    for cp in CP_ORDER:
        assert CP_REVIEWS[cp], cp
    # V-A六项判定路径各不相同（rubric6核对）
    va_paths = {cp: CLAIMS[cp]['reason'][:20] for cp in CP_ORDER if CLAIMS[cp]['verdict'] == 'V-A'}
    assert len(va_paths) == 6
    # 快照文本不含禁用词
    assert '食品级' not in SNAP_ALL_TEXT
    nonfaq = '｜'.join(t for loc, t, _ in SNAP_MAIN + SNAP_TITLE + SNAP_DETAIL)
    assert '日本进口' not in nonfaq and '日本' not in nonfaq
    # 提取记录关键句须为差评原文子串（提取可复核）
    for rid, cp, quote in RECORDS:
        assert quote in RM[rid][4], (rid, cp, quote)
        assert cp in {c for c, _ in RM[rid][6]}
    print('validate OK: reviews=%d valid=%d excluded=%s records=%d claims=%d verdicts=%s key_ev=%s' % (
        len(REVIEWS), len(VALID), sorted(EXCLUDED), len(RECORDS), len(CLAIMS), dict(vc), dict(ke)))


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('done tid=%s verdicts=%s' % (TID, dict(vc)))


if __name__ == '__main__':
    main()
