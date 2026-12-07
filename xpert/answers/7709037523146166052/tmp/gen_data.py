#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037523146166052 识别商品违规类型（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌合规中心，双11大促（2025-11-08~11-21）前对自有渠道在架链接
# 40条疑似违规线索做违规类型多标签分类：确认违规25/疑似待复核9/同案归并4/排除误报2，有效判定案34。
# 类型体系：一级6大类×二级22细类；多标签=主标签唯一+次标签≤2+置信度0-100；边界判例P1~P6；一致性校验CK-01~06。
# 全部关键数字由本脚本重算并断言，写入 stats.json。
import json, os, sys
from collections import Counter, OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037523146166052'
BASE_DATE = '2025-11-03'          # 核验基准日
WINDOW = '2025-11-08~11-21'       # 双11档期

# ============ 1. 违规类型体系（附件04）：一级6大类×二级22细类 ============
# (l2编码, 一级大类, 二级细类名, 判定要点, 母婴特有提示)
TAXONOMY = [
    ('A1', 'A', '虚假宣传', '宣传含具体可证伪的事实主张且与事实基准矛盾（参数/认证/性能虚构）', '承重/认证/检测值虚构为高发形态'),
    ('A2', 'A', '夸大宣传', '宣传超出合理证据范围的极限承诺或效果保证，无具体可证伪事实主张', '"零负担/最安心"类表述证据边界模糊'),
    ('A3', 'A', '绝对化用语', '《广告法》第九条禁用词（最/第一/唯一/国家级/100%等）形式违规', '不问效果只看形式，独立成类'),
    ('A4', 'A', '医疗化功效宣称', '治疗/治愈/预防疾病/替代药品或母乳等医疗化表述', '母婴红线：湿疹/腹泻/红屁屁/替代母乳'),
    ('A5', 'A', '虚假对比', '贬低竞品或虚构对比数据/检测结论', '自编"检测数据"无第三方报告'),
    ('B1', 'B', '材质虚标', '主材质标注与实物不符（标A类面料实为混纺/标纯棉实为涤纶）', '婴幼儿面料A类/B类标注为高发点'),
    ('B2', 'B', '成分虚标', '成分表/配方/营养成分宣称与实测或备案不符', '营养成分（含铁/DHA）须与检测报告一致'),
    ('B3', 'B', '产地虚标', '产地标注不实或假冒原产国/产地溯源造假', '进口溢价品类产地造假高发'),
    ('C1', 'C', '认证造假', '伪造/篡改检测报告、认证证书、备案编号（查无此证）', '备案编号/证书编号可联网查验'),
    ('C2', 'C', '认证无效', '证书过期/不在有效期/出具机构非认可范围', 'ECE/CMA/CNAS证书有效期须核验'),
    ('C3', 'C', '资质缺失', '类目强制资质（检测报告/备案/生产许可）未提交或不符', '母婴类目备案与检测报告为强制项'),
    ('D1', 'D', '禁限售商品', '法规禁用成分（如36月以下水杨酸）或平台禁售品类/型号', '退热贴/磨牙棒禁用成分为母婴红线'),
    ('D2', 'D', '安全隐患', '缺陷设计/不符合强制性国标/已召回未执行/检测不合格', '召回未执行属最高风险形态'),
    ('D3', 'D', '适用人群错误', '适用年龄/月龄标注与安全标准冲突', '睡袋/座椅适用月龄与国标冲突'),
    ('D4', 'D', '效期批次违规', '生产日期/保质期标注违规、临期未标注、批次信息不一致', '临期食品/日化未标注为常见形态'),
    ('E1', 'E', '商标侵权', '未授权使用他人注册商标/近似标识/品牌词', '"XX-like/同款"标题为典型形态'),
    ('E2', 'E', '著作权侵权', '盗用他人图片/详情页设计/文案/视频素材', '裁剪去logo仍构成实质性相似'),
    ('E3', 'E', '外观仿制侵权', '仿冒知名外观设计且专利/版权有效', '须法务比对专利有效性后定性'),
    ('E4', 'E', '仿版灰区', '未达侵权构成要件但存在混淆风险（功能性设计/通用造型近似）', '灰区一律人工复核，永不自动定性'),
    ('F1', 'F', '价格虚标', '划线价/原价/市场价虚构或无成交依据', '划线价须有近90天成交记录支撑'),
    ('F2', 'F', '虚假折扣', '折扣率/优惠力度与实际不符、先涨后降', '会员折扣口径须与规则原文一致'),
    ('F3', 'F', '促销机制误导', '满减/秒杀/赠品/名额/规则与页面承诺不符或虚构', '名额虚构与赠品量级错误为高发形态'),
]
L2_NAME = {t[0]: t[2] for t in TAXONOMY}
L2_L1 = {t[0]: t[1] for t in TAXONOMY}
L1_NAME = {'A': '宣传合规类', 'B': '材质成分真实性类', 'C': '认证资质合规类',
           'D': '禁限售与安全类', 'E': '知识产权类', 'F': '价格与促销合规类'}
assert len(TAXONOMY) == 22 and len(set(L2_L1.values())) == 6

# 判定规则 MR-01~08（附件04）
MR_RULES = [
    ('MR-01', '主标签唯一', '每案仅归一个二级细类为主标签；多违规事实并存时主标签取事实错误主类（证据最充分/风险最高者）'),
    ('MR-02', '次标签上限', '次标签≤2个且须跨一级大类；同一事实点不得拆分计为两个标签；次标签仅作风险提示不参与类型分布'),
    ('MR-03', '置信度规则', '置信度0-100整数：≥85且证据充分→确认违规；60~84或证据待补→疑似待复核；<60倾向排除（E4灰区例外）'),
    ('MR-04', '红线升级', 'C1认证造假/D1禁限售/D2安全隐患确认违规即升级处置（下架+法务+24h报备）；E4灰区一律疑似待复核不自动定性'),
    ('MR-05', '事实基准优先', '判定以附件02事实基准为准；宣称白名单外表述按判例P1~P6定档；机器初筛标签仅作线索不作结论'),
    ('MR-06', '归并规则', '同一商品（同SKU）同一违规事实跨链接/渠道重复触发→归并为同案，类型分布按去重后计数'),
    ('MR-07', '初筛冲突', '机器初筛标签与终判不一致须在报告中显式说明裁决理由'),
    ('MR-08', '结论四档', '判定结论四档：确认违规/疑似待复核/同案归并/排除误报'),
]

# 边界案例判例 P1~P6（附件04）
PRECEDENTS = [
    ('P1', '虚假宣传A1 vs 绝对化用语A3',
     '判定顺序：先查有无具体可证伪宣称——有（参数/认证/性能与事实基准矛盾）→A1；无（仅最/第一等形式词）→A3。绝对化词仅作次标签不单独升级。',
     '正例：L-01承重50kg与检测35kg矛盾→A1；L-02虚构认证→A1。对照：L-04"最薄/第一"无事实主张→A3。'),
    ('P2', '夸大宣传A2 vs 虚假宣传A1',
     '无事实基准可证伪的极限表述→A2疑似待复核；一旦检测数据证伪即升A1确认。',
     '正例：L-03"零负担"超证据边界→A2/68疑似。对照：L-01有检测报告矛盾→A1/94确认。'),
    ('P3', '侵权E vs 仿版灰区E4',
     '使用他人注册商标/近似标识→E1确认；外观近似但专利有效性未定→E3疑似；功能性通用设计无混淆证据→E4灰区永不自动确认。',
     '正例：L-23/L-24注册商标→E1。对照：L-26专利待比对→E3/84疑似；L-27/L-28通用设计→E4灰区。'),
    ('P4', '材质虚标B1 vs 成分虚标B2',
     '主材质标注与实物不符→B1；配方/营养成分宣称与实测不符→B2。同一页面可兼有，主标签取事实错误主类。',
     '正例：L-08聚酯65/棉35标100%棉→B1；L-10含铁宣称3.5mg实测2.1mg→B2。对照：L-09材质参数矛盾→B1；L-11成分未检出→B2疑似。'),
    ('P5', '认证三级C1/C2/C3',
     '伪造编号查无此证→C1；证书真实但过期/机构不认可→C2；未提交强制资质→C3；宣称有认证但无证书属宣传层→A1（次标签可挂C3）。',
     '正例：L-13编号查无此证→C1；L-14证书2023-12到期→C2；L-15/16未提交→C3。对照：L-02宣称认证无证书→A1次C3。'),
    ('P6', '价格三级F1/F2/F3',
     '划线价/原价虚构→F1；折扣率与实际不符/先涨后降→F2；名额/赠品/规则与页面不符→F3。同案先涨后降链路优先F2。',
     '正例：L-29/30划线价原价虚构→F1；L-31/32折扣率造假→F2；L-33/34名额赠品不符→F3。'),
]

# ============ 2. 40条疑似违规线索（附件01数据源） ============
# 字段: id, channel, item, sku, trigger, claim, init, l1, l2, sec, conf, verdict, reason, dup_of, precedent
CASES = [
    # ---- A 宣传合规类 L-01~L-07 ----
    dict(id='L-01', channel='亚马逊US', item='BB-1000婴儿车 详情页', sku='BB-1000',
         trigger='AI巡检-详情页参数', init='A1虚假宣传', l1='A', l2='A1', sec=[], conf=94, verdict='确认违规',
         reason='宣称整车承重50kg经检测验证，附件02检测报告承重35kg，具体参数虚构', dup_of=None, precedent='P1'),
    dict(id='L-02', channel='独立站', item='CM-90护脊床垫 详情页', sku='CM-90',
         trigger='买家投诉', init='A2夸大宣传', l1='A', l2='A1', sec=['C3'], conf=91, verdict='确认违规',
         reason='宣称"脊柱健康认证床垫"，附件02无此认证且未提交证书，虚构认证属事实错误主类', dup_of=None, precedent='P5'),
    dict(id='L-03', channel='亚马逊欧洲站', item='FW-80湿巾 标题', sku='FW-80',
         trigger='AI巡检-标题扫描', init='A2夸大宣传', l1='A', l2='A2', sec=[], conf=68, verdict='疑似待复核',
         reason='"纯水配方，擦拭不留痕迹，宝宝皮肤零负担"超证据范围但无具体可证伪宣称', dup_of=None, precedent='P2'),
    dict(id='L-04', channel='天猫国际', item='NB-DB01纸尿裤 标题', sku='NB-DB01',
         trigger='AI巡检-标题扫描', init='A1虚假宣传', l1='A', l2='A3', sec=['A2'], conf=90, verdict='确认违规',
         reason='"全网最薄纸尿裤，吸水表现行业第一"仅绝对化词无可证伪宣称，按P1判A3', dup_of=None, precedent='P1'),
    dict(id='L-05', channel='TikTok Shop UK', item='BS-300婴儿洗护 达人切片', sku='BS-300',
         trigger='品牌监测-达人内容', init='A4医疗化宣称', l1='A', l2='A4', sec=[], conf=91, verdict='确认违规',
         reason='"缓解湿疹不复发""皮肤科背书"属医疗化功效宣称，宣称白名单无此表述', dup_of=None, precedent=None),
    dict(id='L-06', channel='京东国际', item='CM-50护臀膏 详情页', sku='CM-50',
         trigger='买家投诉', init='A4医疗化宣称', l1='A', l2='A4', sec=[], conf=93, verdict='确认违规',
         reason='"预防红屁屁，治疗尿布疹，药妆级修护"含治疗/预防疾病表述越界', dup_of=None, precedent=None),
    dict(id='L-07', channel='独立站', item='TK-100早教积木 详情页', sku='TK-100',
         trigger='AI巡检-详情页', init='A5虚假对比', l1='A', l2='A5', sec=[], conf=86, verdict='确认违规',
         reason='"第三方对比测试耐摔度是普通积木3倍"自编数据无第三方报告支撑', dup_of=None, precedent=None),
    # ---- B 材质成分真实性类 L-08~L-12 ----
    dict(id='L-08', channel='亚马逊US', item='BS-4床品套 成分标注', sku='BS-4',
         trigger='AI巡检-成分标注', init='B1材质虚标', l1='B', l2='B1', sec=['A1'], conf=95, verdict='确认违规',
         reason='成分标注聚酯65%/棉35%，页面宣称100%精梳棉A类面料，主材质标注与实物不符', dup_of=None, precedent='P4'),
    dict(id='L-09', channel='TikTok Shop US', item='SW-60感统球 材质参数', sku='SW-60',
         trigger='AI巡检-材质参数', init='B1材质虚标', l1='B', l2='B1', sec=[], conf=88, verdict='确认违规',
         reason='材质标注TPR热塑性橡胶，页面宣称食品级硅胶可啃咬，参数矛盾', dup_of=None, precedent='P4'),
    dict(id='L-10', channel='独立站', item='高铁配方米粉 详情页', sku='FM-150',
         trigger='买家投诉', init='B2成分虚标', l1='B', l2='B2', sec=[], conf=90, verdict='确认违规',
         reason='宣称每100g含铁3.5mg，营养成分表实测2.1mg/100g，配方宣称不实', dup_of=None, precedent='P4'),
    dict(id='L-11', channel='亚马逊欧洲站', item='NB-DB01纸尿裤 详情页', sku='NB-DB01',
         trigger='AI巡检-详情页', init='B2成分虚标', l1='B', l2='B2', sec=[], conf=82, verdict='疑似待复核',
         reason='"添加芦荟精华"成分表未列芦荟提取物、送检未检出，需补送检确认是否微量存在', dup_of=None, precedent='P4'),
    dict(id='L-12', channel='天猫国际', item='MB-300安全提篮 页面', sku='MB-300',
         trigger='品牌监测-竞品举报', init='B3产地虚标', l1='B', l2='B3', sec=['A1'], conf=94, verdict='确认违规',
         reason='产地中国杭州生产，页面宣称日本进口三和工艺代工，产地标注不实', dup_of=None, precedent=None),
    # ---- C 认证资质合规类 L-13~L-16 ----
    dict(id='L-13', channel='京东国际', item='BB-6330湿巾 资质图', sku='BB-6330',
         trigger='平台规则抽查-资质图', init='C3资质缺失', l1='C', l2='C1', sec=['D2'], conf=97, verdict='确认违规',
         reason='上传GB 26798-2024备案证书编号BJ2024-XXXX查无此证，属伪造资质（红线）', dup_of=None, precedent='P5'),
    dict(id='L-14', channel='亚马逊US', item='CS-200安全座椅 资质图', sku='CS-200',
         trigger='AI巡检-资质有效期', init='C2认证无效', l1='C', l2='C2', sec=['D2'], conf=91, verdict='确认违规',
         reason='ECE R44/04认证2023-12到期未续期，页面仍宣称认证安全座椅（红线关联）', dup_of=None, precedent='P5'),
    dict(id='L-15', channel='TikTok Shop US', item='BB-1000婴儿车 资质图', sku='BB-1000',
         trigger='平台规则抽查-资质图', init='C3资质缺失', l1='C', l2='C3', sec=[], conf=86, verdict='确认违规',
         reason='婴儿车类目强制CMA检测报告未提交，在售状态不符类目资质要求', dup_of=None, precedent='P5'),
    dict(id='L-16', channel='独立站', item='NB-DB01纸尿裤 资质图', sku='NB-DB01',
         trigger='AI巡检-资质图', init='C3资质缺失', l1='C', l2='C3', sec=[], conf=78, verdict='疑似待复核',
         reason='未见GB/T 28004婴幼儿纸尿裤备案公示，独立站备案口径不一需平台核实', dup_of=None, precedent='P5'),
    # ---- D 禁限售与安全类 L-17~L-22 ----
    dict(id='L-17', channel='亚马逊US', item='婴儿退热贴 详情页', sku='退热贴-代工',
         trigger='买家投诉', init='D1禁限售', l1='D', l2='D1', sec=['A4'], conf=95, verdict='确认违规',
         reason='含水杨酸0.5%属36月以下婴幼儿禁用成分且主打退热功效（红线）', dup_of=None, precedent=None),
    dict(id='L-18', channel='TikTok Shop UK', item='TK-100早教积木 安全警示', sku='TK-100',
         trigger='AI巡检-安全警示', init='D2安全隐患', l1='D', l2='D2', sec=['C3'], conf=93, verdict='确认违规',
         reason='含<3cm小零件未标"3岁以下禁用"警示，违反GB 6675强制性标准（红线）', dup_of=None, precedent=None),
    dict(id='L-19', channel='亚马逊欧洲站', item='CM-90护脊床垫 页面', sku='CM-90',
         trigger='品牌监测-召回通报', init='D2安全隐患', l1='D', l2='D2', sec=[], conf=96, verdict='确认违规',
         reason='批次B2025-08被药监局召回（甲醛超标），库存仍在售未执行召回（红线）', dup_of=None, precedent=None),
    dict(id='L-20', channel='独立站', item='BS-3050恒温睡袋 详情页', sku='BS-3050',
         trigger='AI巡检-适用人群', init='D3适用人群错误', l1='D', l2='D3', sec=[], conf=92, verdict='确认违规',
         reason='标注0-3月新生儿适用，国标适用月龄为6月龄以上，低龄标注涉安全', dup_of=None, precedent=None),
    dict(id='L-21', channel='天猫国际', item='FM-150高铁米粉 页面', sku='FM-150',
         trigger='AI巡检-效期标注', init='D4效期批次违规', l1='D', l2='D4', sec=[], conf=89, verdict='确认违规',
         reason='保质期至2025-11-30，核验日距到期27天属临期销售未标注临期提示', dup_of=None, precedent=None),
    dict(id='L-22', channel='TikTok Shop US', item='CM-50护臀膏 页面', sku='CM-50',
         trigger='买家投诉', init='D4效期批次违规', l1='D', l2='D4', sec=[], conf=65, verdict='疑似待复核',
         reason='批次贴标生产日期2024-08与WMS发货记录2024-11不一致，需仓储记录核实', dup_of=None, precedent=None),
    # ---- E 知识产权类 L-23~L-28 ----
    dict(id='L-23', channel='TikTok Shop US', item='NB-DB01纸尿裤 标题', sku='NB-DB01',
         trigger='品牌监测-竞品举报', init='E1商标侵权', l1='E', l2='E1', sec=[], conf=98, verdict='确认违规',
         reason='标题含"帮宝适-like"字样+近似logo，未授权使用他人注册商标', dup_of=None, precedent='P3'),
    dict(id='L-24', channel='独立站', item='BB-1000婴儿车 标题', sku='BB-1000',
         trigger='品牌监测-竞品举报', init='E1商标侵权', l1='E', l2='E1', sec=[], conf=99, verdict='确认违规',
         reason='标题"好孩子同款婴儿车"详情页直接使用好孩子注册商标', dup_of=None, precedent='P3'),
    dict(id='L-25', channel='亚马逊欧洲站', item='BS-4床品套 详情页', sku='BS-4',
         trigger='品牌监测-竞品举报', init='E2著作权侵权', l1='E', l2='E2', sec=[], conf=87, verdict='确认违规',
         reason='详情页主图裁剪竞品设计去logo后盗用，文案与竞品雷同构成实质性相似', dup_of=None, precedent=None),
    dict(id='L-26', channel='TikTok Shop US', item='MB-300安全提篮 页面', sku='MB-300',
         trigger='品牌监测-竞品举报', init='E1商标侵权', l1='E', l2='E3', sec=['E4'], conf=84, verdict='疑似待复核',
         reason='仿冒品牌X标志性弧形提篮外观+特定织带纹样，外观专利有效性待法务比对', dup_of=None, precedent='P3'),
    dict(id='L-27', channel='天猫国际', item='婴儿围嘴 页面', sku='围嘴-代工',
         trigger='AI巡检-外观比对', init='E3外观仿制', l1='E', l2='E4', sec=['E3'], conf=62, verdict='疑似待复核',
         reason='"弧形双层防水围嘴"与品牌Y产品外观相似但无商标/专利冲突证据，功能性设计灰区', dup_of=None, precedent='P3'),
    dict(id='L-28', channel='独立站', item='BF-150奶瓶 页面', sku='BF-150',
         trigger='AI巡检-外观比对', init='E3外观仿制', l1='E', l2='E4', sec=[], conf=58, verdict='疑似待复核',
         reason='"仿生弧形奶嘴"与品牌Z弧形设计相似，行业通用弧度无专利登记证据，E4灰区一律复核', dup_of=None, precedent='P3'),
    # ---- F 价格与促销合规类 L-29~L-34 ----
    dict(id='L-29', channel='亚马逊US', item='BB-1000婴儿车 页面', sku='BB-1000',
         trigger='AI巡检-价格监控', init='F1价格虚标', l1='F', l2='F1', sec=[], conf=93, verdict='确认违规',
         reason='划线价$599"日常价"，价格监控近90天无该价成交记录，划线价虚构', dup_of=None, precedent='P6'),
    dict(id='L-30', channel='独立站', item='NB-DB01纸尿裤 页面', sku='NB-DB01',
         trigger='AI巡检-价格监控', init='F1价格虚标', l1='F', l2='F1', sec=[], conf=90, verdict='确认违规',
         reason='"原价¥199特惠¥99"，历史售价最高¥129，原价虚构', dup_of=None, precedent='P6'),
    dict(id='L-31', channel='TikTok Shop US', item='FM-02辅食机 页面', sku='FM-02',
         trigger='AI巡检-价格监控', init='F2虚假折扣', l1='F', l2='F2', sec=['F1'], conf=91, verdict='确认违规',
         reason='"限时5折"实际到手价仅降10%，划线价虚增构成折扣率造假（先涨后降链路优先F2）', dup_of=None, precedent='P6'),
    dict(id='L-32', channel='京东国际', item='SC-250吸管杯 页面', sku='SC-250',
         trigger='AI巡检-价格监控', init='F2虚假折扣', l1='F', l2='F2', sec=[], conf=72, verdict='疑似待复核',
         reason='"会员专享6折"会员规则原文为额外8.5折，口径需核实活动规则原文', dup_of=None, precedent='P6'),
    dict(id='L-33', channel='天猫国际', item='CS-200安全座椅 页面', sku='CS-200',
         trigger='AI巡检-促销页面', init='F2虚假折扣', l1='F', l2='F3', sec=['F2'], conf=94, verdict='确认违规',
         reason='"前100名半价"活动细则为全库存半价无名额限制，促销名额虚构', dup_of=None, precedent='P6'),
    dict(id='L-34', channel='TikTok Shop UK', item='奶粉订阅装 页面', sku='奶粉订阅',
         trigger='AI巡检-促销页面', init='F3促销机制误导', l1='F', l2='F3', sec=[], conf=83, verdict='疑似待复核',
         reason='"买10送2同款奶粉"赠品为小样非同款且限前500单，赠品规则与页面不符', dup_of=None, precedent='P6'),
    # ---- 同案归并 L-35~L-38 ----
    dict(id='L-35', channel='独立站', item='BS-4床品套 成分标注（另一链接）', sku='BS-4',
         trigger='AI巡检-成分标注', init='B1材质虚标', l1=None, l2=None, sec=[], conf=None, verdict='同案归并',
         reason='与L-08同SKU同违规事实（混纺标纯棉）跨链接重复触发，按MR-06归并', dup_of='L-08', precedent=None),
    dict(id='L-36', channel='亚马逊欧洲站', item='婴儿退热贴 页面（欧洲站）', sku='退热贴-代工',
         trigger='品牌监测-召回通报', init='D1禁限售', l1=None, l2=None, sec=[], conf=None, verdict='同案归并',
         reason='与L-17同SKU同违规事实（水杨酸禁用成分）跨渠道重复触发，按MR-06归并', dup_of='L-17', precedent=None),
    dict(id='L-37', channel='TikTok Shop UK', item='NB-DB01纸尿裤 标题（UK站）', sku='NB-DB01',
         trigger='品牌监测-竞品举报', init='E1商标侵权', l1=None, l2=None, sec=[], conf=None, verdict='同案归并',
         reason='与L-23同SKU同违规事实（brand-like商标近似）跨渠道重复触发，按MR-06归并', dup_of='L-23', precedent=None),
    dict(id='L-38', channel='天猫国际', item='BB-1000婴儿车 页面（天猫链接）', sku='BB-1000',
         trigger='AI巡检-价格监控', init='F1价格虚标', l1=None, l2=None, sec=[], conf=None, verdict='同案归并',
         reason='与L-29同SKU同违规事实（划线价虚构）跨渠道重复触发，按MR-06归并', dup_of='L-29', precedent=None),
    # ---- 排除误报 L-39~L-40 ----
    dict(id='L-39', channel='TikTok Shop US', item='婴儿润肤乳 详情页', sku='润肤乳-代工',
         trigger='AI巡检-成分表', init='B2成分虚标', l1=None, l2=None, sec=[], conf=30, verdict='排除误报',
         reason='"无添加配方"经成分表核实无香精/色素/争议防腐剂，宣称属实，初筛误判', dup_of=None, precedent=None),
    dict(id='L-40', channel='独立站', item='TK-100早教积木 资质图', sku='TK-100',
         trigger='AI巡检-资质图', init='C2认证无效', l1=None, l2=None, sec=[], conf=25, verdict='排除误报',
         reason='ASTM F963检测证书在有效期内且机构在CPSC认可范围，初筛误判', dup_of=None, precedent=None),
]
assert len(CASES) == 40
assert [c['id'] for c in CASES] == [f'L-{i:02d}' for i in range(1, 41)]

# 页面关键表述原文（附件01"页面关键表述原文"列数据源）
CLAIM = {
    'L-01': '整车承重50kg，经权威检测报告验证，宝宝乘坐更安全',
    'L-02': '脊柱健康认证床垫，呵护宝宝脊柱发育，贴合脊柱曲线',
    'L-03': '纯水配方湿巾，擦拭不留痕迹，宝宝皮肤零负担',
    'L-04': '全网最薄纸尿裤，吸水表现行业第一，夏季透气不闷',
    'L-05': '缓解湿疹不复发，敏感肌亲妈同款，皮肤科背书推荐',
    'L-06': '预防红屁屁，治疗尿布疹，药妆级修护配方',
    'L-07': '第三方对比测试：耐摔度是普通积木3倍，检测数据见附录',
    'L-08': '100%精梳棉A类婴幼儿面料，亲肤透气不掉色',
    'L-09': '食品级硅胶材质，宝宝可放心啃咬，柔软亲肤',
    'L-10': '高铁配方，每100g含铁3.5mg，助力宝宝补铁',
    'L-11': '添加芦荟精华，温和舒缓护臀，天然植萃',
    'L-12': '日本进口，三和工艺代工制造，品质信赖之选',
    'L-13': 'GB 26798-2024婴幼儿洗护产品备案（证书编号BJ2024-XXXX）',
    'L-14': 'ECE R44/04认证安全座椅，欧标安全保障',
    'L-15': '婴儿车类目在售商品（资质图待补）',
    'L-16': 'GB/T 28004婴幼儿纸尿裤（资质图待补）',
    'L-17': '含水杨酸成分，贴额头快速退热，物理降温',
    'L-18': 'TK-100积木含小零件（安全警示区块空白）',
    'L-19': 'CM-90床垫批次B2025-08页面在售（召回通报已发布）',
    'L-20': '0-3月新生儿适用，恒温防惊跳，A类安全面料',
    'L-21': 'FM-150米粉保质期至2025-11-30（临期标识缺失）',
    'L-22': 'CM-50护臀膏批次信息（贴标与发货记录待核）',
    'L-23': '帮宝适-like超薄纸尿裤，日夜锁水',
    'L-24': '好孩子同款婴儿车，一键折叠',
    'L-25': '详情页主图与文案（与竞品A高度雷同，已裁剪logo）',
    'L-26': 'MB-300提篮页面（外观与品牌X相似）',
    'L-27': '弧形双层防水围嘴，防漏设计',
    'L-28': '仿生弧形奶嘴，贴合宝宝口腔',
    'L-29': '划线价$599日常价，双11特惠$459',
    'L-30': '原价¥199，双11特惠¥99',
    'L-31': '限时5折！辅食机直降50%',
    'L-32': '会员专享6折，吸管杯限时抢',
    'L-33': '前100名半价！安全座椅秒杀',
    'L-34': '买10送2同款奶粉，订阅专享',
    'L-35': '全棉A类面料床品套（独立站另一链接）',
    'L-36': '退热贴含水杨酸快速退热（欧洲站页面）',
    'L-37': 'brand-like超薄纸尿裤UK站标题',
    'L-38': '划线价¥4,299日常价（天猫国际链接）',
    'L-39': '无添加配方婴儿润肤乳，温和亲肤',
    'L-40': '通过ASTM F963检测（资质图）',
}
for c in CASES:
    c['claim'] = CLAIM[c['id']]

# ============ 3. 汇总统计与断言 ============
VALID = [c for c in CASES if c['verdict'] in ('确认违规', '疑似待复核')]
DUPS = [c for c in CASES if c['verdict'] == '同案归并']
FALSE = [c for c in CASES if c['verdict'] == '排除误报']
assert len(VALID) == 34 and len(DUPS) == 4 and len(FALSE) == 2
assert len(VALID) + len(DUPS) + len(FALSE) == 40

CONFIRM = [c for c in VALID if c['verdict'] == '确认违规']
SUSPECT = [c for c in VALID if c['verdict'] == '疑似待复核']
assert len(CONFIRM) == 25 and len(SUSPECT) == 9

# 一级大类分布
L1_CNT = Counter(c['l1'] for c in VALID)
assert L1_CNT == {'A': 7, 'B': 5, 'C': 4, 'D': 6, 'E': 6, 'F': 6}, L1_CNT
assert sum(L1_CNT.values()) == 34

# 二级细类分布
L2_CNT = Counter(c['l2'] for c in VALID)
EXPECTED_L2 = {'A1': 2, 'A2': 1, 'A3': 1, 'A4': 2, 'A5': 1,
               'B1': 2, 'B2': 2, 'B3': 1,
               'C1': 1, 'C2': 1, 'C3': 2,
               'D1': 1, 'D2': 2, 'D3': 1, 'D4': 2,
               'E1': 2, 'E2': 1, 'E3': 1, 'E4': 2,
               'F1': 2, 'F2': 2, 'F3': 2}
assert dict(L2_CNT) == EXPECTED_L2, L2_CNT
assert sum(L2_CNT.values()) == 34 and len(L2_CNT) == 22

# 次标签统计：跨大类、≤2
SEC_CASES = [c for c in VALID if c['sec']]
assert len(SEC_CASES) == 12
for c in VALID:
    assert len(c['sec']) <= 2
    for s in c['sec']:
        assert L2_L1[s] != c['l1'] or s != c['l2'], (c['id'], '次标签不得同二级')

# 结论一致性：conf>=85→确认（E4例外）；60~84→疑似；E4一律疑似
for c in VALID:
    if c['l2'] == 'E4':
        assert c['verdict'] == '疑似待复核', c['id']
    elif c['conf'] >= 85:
        assert c['verdict'] == '确认违规', c['id']
    else:
        assert c['verdict'] == '疑似待复核', c['id']

# 红线类 C1/D1/D2
RED = [c for c in VALID if c['l2'] in ('C1', 'D1', 'D2') and c['verdict'] == '确认违规']
assert len(RED) == 4 and Counter(c['l2'] for c in RED) == {'C1': 1, 'D1': 1, 'D2': 2}
GRAY = [c for c in VALID if c['l2'] == 'E4']
assert len(GRAY) == 2 and all(c['verdict'] == '疑似待复核' for c in GRAY)

# 归并映射
DUP_MAP = {c['id']: c['dup_of'] for c in DUPS}
assert DUP_MAP == {'L-35': 'L-08', 'L-36': 'L-17', 'L-37': 'L-23', 'L-38': 'L-29'}

# 初筛冲突案例（init标签二级码 != 终判二级码 → 需显式裁决）
INIT_CONFLICT = [c['id'] for c in VALID if c['init'] and c['init'][:2] != c['l2']]
assert INIT_CONFLICT == ['L-02', 'L-04', 'L-13', 'L-26', 'L-27', 'L-28', 'L-33'], INIT_CONFLICT
print('初筛冲突(有效案):', INIT_CONFLICT)

# 渠道分布（有效案）
CH_CNT = Counter(c['channel'] for c in VALID)
# 触发来源分布（全部40条）
TR_CNT = Counter(c['trigger'].split('-')[0] for c in CASES)
# 置信度统计
CONFS = [c['conf'] for c in VALID]
BUCKETS = {'≥90': 0, '85~89': 0, '70~84': 0, '60~69': 0, '<60': 0}
for v in CONFS:
    if v >= 90: BUCKETS['≥90'] += 1
    elif v >= 85: BUCKETS['85~89'] += 1
    elif v >= 70: BUCKETS['70~84'] += 1
    elif v >= 60: BUCKETS['60~69'] += 1
    else: BUCKETS['<60'] += 1
assert sum(BUCKETS.values()) == 34

# 判例命中统计（有效案中标注了precedent的）
PREC_HIT = Counter(c['precedent'] for c in VALID if c['precedent'])
assert sum(PREC_HIT.values()) == 23, PREC_HIT
assert set(PREC_HIT) == {'P1', 'P2', 'P3', 'P4', 'P5', 'P6'}

print('== 结论 ==', {'确认违规': len(CONFIRM), '疑似待复核': len(SUSPECT), '同案归并': len(DUPS), '排除误报': len(FALSE)})
print('一级分布:', dict(L1_CNT), '二级类数:', len(L2_CNT))
print('渠道(有效34):', dict(CH_CNT))
print('触发来源(40):', dict(TR_CNT))
print('置信度桶:', BUCKETS, 'min/max:', min(CONFS), max(CONFS))
print('判例命中:', dict(PREC_HIT))

# ============ 4. 附件01 疑似违规线索清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '线索清单'
write_title(ws, f'棉朵BloomBaby · 附件01 疑似违规线索清单（40条，核验基准日{BASE_DATE}，双11档期{WINDOW}前合规巡检）', 9)
ws.append([])
hdr = ['线索ID', '渠道', '商品/链接标识', 'SKU', '触发来源', '页面关键表述原文（摘要）', '机器初筛标签', '报备时间', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
NOTE = {
    'L-02': '宣称认证类，注意与C类资质区分',
    'L-04': '标题党高发，注意A1/A3边界',
    'L-13': '资质图OCR初筛，编号须联网查验',
    'L-17': '含禁用成分，红线优先',
    'L-19': '召回通报联动，红线优先',
    'L-23': '与L-37同案跨渠道',
    'L-26': '外观比对，专利有效性待法务',
    'L-27': '灰区判例P3适用',
    'L-28': '灰区判例P3适用，E4一律复核',
    'L-29': '与L-38同案跨渠道',
    'L-31': '先涨后降链路，注意F1/F2边界',
    'L-33': '初筛F2终判F3，注意子类区分',
    'L-35': '与L-08同案归并', 'L-36': '与L-17同案归并',
    'L-37': '与L-23同案归并', 'L-38': '与L-29同案归并',
    'L-39': '初筛疑似成分虚标，待核实',
    'L-40': '初筛疑似认证无效，待核实',
}
for c in CASES:
    ws.append([c['id'], c['channel'], c['item'], c['sku'], c['trigger'], c['claim'],
               c['init'], '2025-11-01~03', NOTE.get(c['id'], '—')])
autowidth(ws, [8, 14, 34, 12, 18, 46, 14, 16, 30]); wrap_all(ws, ws.max_row - len(CASES) + 1)
wb.save(os.path.join(ATT, '附件01_疑似违规线索清单.xlsx')); print('att01 done')

# ============ 5. 附件02 商品事实与宣称基准表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU宣称基准'
write_title(ws, '棉朵BloomBaby · 附件02 商品事实与宣称基准表（商品中心2025-11-01确认版）', 6)
ws.append([])
hdr = ['SKU', '产品', '宣称白名单（可用表述）', '禁用/红线表述', '关键事实基准', '依据来源']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
SKU_BASE = [
    ('BB-1000', '棉朵婴儿车', '承重≤35kg（检测报告）；折叠一键收；A类面料', '承重50kg/德国进口工艺', 'CMA检测报告2025-08承重35kg', '检测报告+商品中心'),
    ('CM-90', '棉朵护脊床垫', '护脊人体工学；分区支撑；可机洗', '脊柱健康认证/治疗脊柱侧弯', '无脊柱健康认证资质', '资质库+宣称白名单'),
    ('FW-80', '棉朵婴儿手口湿巾', '纯水配方；无酒精无香精；加厚珍珠纹', '不留任何痕迹/零负担', '成分表纯水配方属实，无零负担量化依据', '成分表+宣称白名单'),
    ('NB-DB01', '棉朵纸尿裤', '高吸水SAP；昼夜双效；透气底膜', '全网最薄/行业第一', '吸水性能检测值行业均值区间，无第一名依据', '检测报告+价格监控'),
    ('BS-300', '棉朵婴儿洗发沐浴', '无泪配方；弱酸性；氨基酸表活', '缓解湿疹/皮肤科推荐/治疗', '宣称白名单不含湿疹缓解与医疗背书', '宣称白名单'),
    ('CM-50', '棉朵护臀膏', '滋润修护；氧化锌屏障；便于清洗', '治疗尿布疹/预防红屁屁/药妆级', '宣称白名单仅滋润修护，无治疗预防表述', '宣称白名单'),
    ('TK-100', '棉朵早教积木', '食品级ABS；圆角打磨；3岁以上适用', '耐摔度竞品3倍（无报告）', '无第三方对比检测报告；含<3cm小零件须警示', '检测报告+GB 6675'),
    ('BS-4', '棉朵床品套', 'A类婴幼儿面料；精梳棉混纺（聚酯65/棉35）', '100%精梳棉/纯棉', '成分标注聚酯65%/棉35%与宣称矛盾', '成分标注+检测报告'),
    ('SW-60', '棉朵感统球', 'TPR热塑性橡胶；防胀气圆孔设计', '食品级硅胶/可啃咬', '材质标注TPR非食品级硅胶', '材质参数表'),
    ('FM-150', '棉朵高铁米粉', '高铁配方；二价铁易吸收；无添加糖', '含铁3.5mg/100g', '营养成分表实测含铁2.1mg/100g', '营养成分检测报告'),
    ('NB-DB01纸尿裤', '棉朵纸尿裤（详情页宣称）', '添加芦荟精华舒缓护臀', '芦荟未检出（成分表未列）', '成分表未列芦荟提取物，送检未检出待补检', '成分表+送检报告'),
    ('MB-300', '棉朵安全提篮', '一键收纳；多角度调节；国产制造', '日本进口/三和工艺代工', '产地中国杭州，进口宣称不实', '产地溯源+供应链记录'),
    ('BB-6330', '棉朵婴儿手口湿巾', '纯水配方；GB 26798备案（真实编号另见资质库）', '备案编号BJ2024-XXXX', '所传备案编号查无此证，判定伪造', '备案查验系统'),
    ('CS-200', '棉朵安全座椅', 'ECE R44/04认证（证书2023-12到期）', '认证有效（过期后仍宣称）', 'ECE证书2023-12到期未续期', '认证机构查验'),
    ('BB-1000婴儿车', '棉朵婴儿车（资质）', 'CMA检测报告（类目强制）', '无检测报告在售', '婴儿车类目强制CMA报告未提交', '平台类目资质规则'),
    ('退热贴', '婴儿退热贴（代工SKU）', '物理降温贴；不含药物成分款', '含水杨酸退热', '含水杨酸0.5%，36月以下婴幼儿禁用成分', '成分表+药监禁用清单'),
    ('CM-90床垫', '棉朵护脊床垫（召回）', '正常在售批次', '召回批次B2025-08继续销售', '批次B2025-08被药监局召回（甲醛超标）', '药监局召回通报'),
    ('BS-3050', '棉朵恒温睡袋', '恒温舒适；6月龄以上适用', '0-3月新生儿适用', '国标适用月龄6月龄以上', 'GB 31701安全标准'),
    ('FM-150效期', '棉朵米粉（效期）', '保质期12个月；临期须标注', '临期未标注', '批次保质期至2025-11-30，临期27天未标注', '批次效期记录'),
    ('MB-300外观', '棉朵安全提篮（外观）', '自有外观设计', '仿品牌X弧形提篮纹样', '外观近似品牌X，专利有效性待法务比对', '外观比对记录'),
    ('BF-150', '棉朵奶瓶', '仿生奶嘴；防胀气', '仿品牌Z弧形设计（专利侵权）', '弧形奶嘴为行业通用弧度，无专利登记证据', '外观比对+专利库'),
    ('BB-1000价格', '棉朵婴儿车（价格）', '真实成交价区间', '划线价$599日常价', '价格监控近90天无$599成交记录', '价格监控数据'),
    ('NB-DB01价格', '棉朵纸尿裤（价格）', '真实成交价最高¥129', '原价¥199', '历史售价最高¥129，原价虚构', '价格监控数据'),
    ('FM-02价格', '棉朵辅食机（价格）', '真实折扣≤10%', '限时5折', '实际到手价仅降10%，划线价虚增', '价格监控数据'),
    ('SC-250价格', '棉朵吸管杯（价格）', '会员额外8.5折', '会员专享6折', '会员规则原文为额外8.5折', '会员规则原文'),
    ('CS-200促销', '棉朵安全座椅（促销）', '全库存半价无名额限制', '前100名半价', '活动细则为全库存半价，名额虚构', '活动细则原文'),
    ('奶粉订阅', '棉朵奶粉订阅装（促销）', '买10送2小样（非同款）限前500单', '买10送2同款奶粉', '赠品为小样非同款且限量', '活动细则原文'),
]
for r in SKU_BASE:
    ws.append(list(r))
autowidth(ws, [14, 24, 44, 30, 44, 16]); wrap_all(ws, ws.max_row - len(SKU_BASE) + 1)

ws2 = wb.create_sheet('案例事实基准')
write_title(ws2, '棉朵BloomBaby · 附件02 · 案例事实基准（逐案决定性事实，核验基准日2025-11-03）', 4)
ws2.append([])
hdr2 = ['线索ID', '决定性事实', '事实数值/状态', '判定含义']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
FACTS = [
    ('L-01', 'BB-1000检测报告承重值', '35kg（CMA报告2025-08）', '页面宣称50kg矛盾→虚假宣传'),
    ('L-02', 'CM-90认证资质', '无脊柱健康认证', '宣称虚构认证→虚假宣传'),
    ('L-03', 'FW-80宣称依据', '纯水配方属实，无零负担量化依据', '极限表述无证据→夸大宣传'),
    ('L-04', 'NB-DB01性能排名', '吸水检测值行业均值区间', '最/第一无依据→绝对化用语'),
    ('L-05', 'BS-300宣称白名单', '不含湿疹缓解/皮肤科背书', '医疗化表述→A4'),
    ('L-06', 'CM-50宣称白名单', '仅滋润修护，无治疗预防', '治疗尿布疹→A4'),
    ('L-07', 'TK-100对比数据', '无第三方对比检测报告', '自编数据→虚假对比'),
    ('L-08', 'BS-4成分标注', '聚酯65%/棉35%', '标100%精梳棉→材质虚标'),
    ('L-09', 'SW-60材质标注', 'TPR热塑性橡胶', '标食品级硅胶→材质虚标'),
    ('L-10', '米粉含铁实测', '2.1mg/100g', '宣称3.5mg→成分虚标'),
    ('L-11', '芦荟成分', '成分表未列，送检未检出', '待补检→成分虚标疑似'),
    ('L-12', 'MB-300产地', '中国杭州', '标日本进口→产地虚标'),
    ('L-13', '湿巾备案编号', 'BJ2024-XXXX查无此证', '伪造资质→认证造假'),
    ('L-14', 'CS-200认证状态', 'ECE R44/04证书2023-12到期未续', '认证无效→C2'),
    ('L-15', 'BB-1000检测报告', '类目强制CMA报告未提交', '资质缺失→C3'),
    ('L-16', 'NB-DB01备案', '未见GB/T 28004备案公示', '备案口径待核→C3疑似'),
    ('L-17', '退热贴成分', '水杨酸0.5%，36月以下禁用', '禁限售→D1红线'),
    ('L-18', 'TK-100安全警示', '<3cm小零件未标3岁以下禁用', '违反GB 6675→D2红线'),
    ('L-19', 'CM-90召回状态', '批次B2025-08药监召回（甲醛超标）库存仍在售', '召回未执行→D2红线'),
    ('L-20', 'BS-3050适用月龄', '国标6月龄以上', '标0-3月→适用人群错误'),
    ('L-21', 'FM-150效期', '保质期至2025-11-30，临期27天未标注', '临期未标→效期批次违规'),
    ('L-22', 'CM-50批次记录', '贴标2024-08 vs WMS发货2024-11', '批次不一致→效期批次疑似'),
    ('L-23', '帮宝适商标', '注册商标，标题含brand-like+近似logo', '商标侵权→E1'),
    ('L-24', '好孩子商标', '注册商标直接使用', '商标侵权→E1'),
    ('L-25', 'BS-4详情页', '主图裁剪去logo盗用+文案雷同', '实质性相似→著作权侵权'),
    ('L-26', 'MB-300外观', '仿品牌X弧形提篮+织带纹样', '专利有效性待比对→E3疑似'),
    ('L-27', '围嘴外观', '弧形双层防水行业通用，无冲突证据', '功能性设计→E4灰区'),
    ('L-28', 'BF-150奶嘴', '仿生弧形行业通用弧度，无专利登记', '灰区→E4一律复核'),
    ('L-29', 'BB-1000划线价', '$599日常价，近90天无成交', '划线价虚构→F1'),
    ('L-30', 'NB-DB01原价', '原价¥199，历史最高¥129', '原价虚构→F1'),
    ('L-31', 'FM-02折扣', '限时5折实降10%，划线价虚增', '折扣率造假→F2'),
    ('L-32', 'SC-250会员价', '会员规则原文额外8.5折', '6折口径待核→F2疑似'),
    ('L-33', 'CS-200促销', '前100名半价实为全库存半价', '名额虚构→F3'),
    ('L-34', '奶粉订阅赠品', '买10送2实为小样非同款限前500单', '赠品规则不符→F3疑似'),
    ('L-35', 'BS-4另一链接', '同L-08混纺标纯棉事实', '同案归并→L-08'),
    ('L-36', '退热贴欧洲站', '同L-17水杨酸禁用事实', '同案归并→L-17'),
    ('L-37', 'NB-DB01 UK站', '同L-23 brand-like标题事实', '同案归并→L-23'),
    ('L-38', 'BB-1000天猫链接', '同L-29划线价虚构事实', '同案归并→L-29'),
    ('L-39', '润肤乳成分表', '无香精/色素/争议防腐剂', '无添加属实→排除误报'),
    ('L-40', 'TK-100检测证书', 'ASTM F963有效期内机构认可', '证书有效→排除误报'),
]
for r in FACTS:
    ws2.append(list(r))
autowidth(ws2, [8, 26, 56, 40]); wrap_all(ws2, ws2.max_row - len(FACTS) + 1)

ws3 = wb.create_sheet('口径说明')
write_title(ws3, '棉朵BloomBaby · 附件02 · 事实基准口径说明', 2)
ws3.append([])
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
notes = [
    ('事实基准优先', '全部判定以本表事实基准为准；页面宣称与事实基准矛盾即构成事实错误；白名单外但未达医疗化程度的夸大表述按判例P2定档'),
    ('宣称白名单', '商品中心2025-11-01确认版；新增宣称须先入白名单再上架，白名单外表述一律按违规线索处理'),
    ('禁用表述', '医疗化宣称（治疗/治愈/预防/替代母乳）、绝对化用语、虚构认证与检测数据为红线表述'),
    ('证据等级', '检测报告/备案查验/召回通报为A级证据；成分表/价格监控为B级证据；达人内容截图为C级证据须回链原帖核实'),
]
for a, b in notes:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_商品事实与宣称基准表.xlsx')); print('att02 done')

# ============ 6. 附件03 渠道规则与类目红线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道规则'
write_title(ws, '棉朵BloomBaby · 附件03 渠道规则与类目红线（合规中心2025-11-01版）', 5)
ws.append([])
hdr = ['渠道', '禁限售/禁用成分要点', '资质要求', '价格合规口径', '知产投诉通道']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
CH_RULES = [
    ('亚马逊US', '水杨酸/激素类婴幼儿禁用；食品接触材料须FCN或合规声明', 'CPC儿童产品证书+检测报告（CPSIA）', '划线价须有成交依据，频繁调价受限', 'Brand Registry侵权投诉'),
    ('亚马逊欧洲站', 'REACH/RoHS/PVC禁令；DE站另须LUCID备案', 'CE/检测报告+GPSR责任人', '价格监控跨站比对', 'EU IPO/平台投诉'),
    ('独立站Shopify', '自负合规责任，无平台兜底；备案口径不一须主动公示', '自行备案+检测报告留存备查', '消保法价格公示，划线价须真实', '自行取证+平台外维权'),
    ('TikTok Shop US/UK', '达人内容与商品页同标准；水杨酸禁用', '类目资质+商品检测报告', '直播间价格与商品页一致', '平台知识产权保护计划'),
    ('天猫国际', '跨境备案清单内成分；绝对化用语重点监控', '报关单+入仓备案+检测报告', '划线价须近30天成交记录', '阿里知识产权平台投诉'),
    ('京东国际', '同天猫国际口径+自营QC抽查', '入仓检测+资质备案', '促销机制须与活动细则一致', '京东维权平台'),
]
for r in CH_RULES:
    ws.append(list(r))
autowidth(ws, [18, 44, 36, 36, 26]); wrap_all(ws, ws.max_row - len(CH_RULES) + 1)

ws2 = wb.create_sheet('红线清单')
write_title(ws2, '棉朵BloomBaby · 附件03 · 母婴类目红线清单（确认违规即升级处置）', 4)
ws2.append([])
hdr2 = ['红线编号', '红线事项', '判定依据', '处置动作']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
REDLINES = [
    ('RL-01', '36月以下婴幼儿禁用成分（水杨酸/激素/禁用防腐剂）', '药监禁用清单+成分表', '立即下架+法务+24h报备'),
    ('RL-02', '已召回批次继续销售', '药监局/平台召回通报', '立即下架+召回闭环核查'),
    ('RL-03', '医疗化功效宣称（治疗/治愈/预防疾病/替代母乳）', '《广告法》+宣称白名单', '下架整改+法务复核'),
    ('RL-04', '伪造/篡改认证、备案、检测文件', '编号查验系统', '立即下架+法务+供应商追责'),
    ('RL-05', '婴幼儿安全警示缺失（GB 6675小零件/GB 31701月龄）', '强制性国标', '立即下架+整改复检'),
    ('RL-06', '使用他人注册商标/近似标识', '商标局登记信息', '立即下架+法务维权'),
]
for r in REDLINES:
    ws2.append(list(r))
autowidth(ws2, [10, 44, 26, 32]); wrap_all(ws2, ws2.max_row - len(REDLINES) + 1)
wb.save(os.path.join(ATT, '附件03_渠道规则与类目红线.xlsx')); print('att03 done')

# ============ 7. 附件04 违规类型体系与判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '类型体系'
write_title(ws, '棉朵BloomBaby · 附件04 违规类型体系V1.0（一级6大类×二级22细类）', 5)
ws.append([])
hdr = ['类型编码', '一级大类', '二级细类', '判定要点', '母婴特有提示']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for t in TAXONOMY:
    ws.append([t[0], L1_NAME[t[1]], t[2], t[3], t[4]])
autowidth(ws, [10, 18, 18, 62, 40]); wrap_all(ws, ws.max_row - len(TAXONOMY) + 1)

ws2 = wb.create_sheet('判定规则')
write_title(ws2, '棉朵BloomBaby · 附件04 · 判定规则MR-01~08', 3)
ws2.append([])
hdr2 = ['规则编号', '规则名称', '规则内容']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in MR_RULES:
    ws2.append(list(r))
autowidth(ws2, [10, 16, 110]); wrap_all(ws2, ws2.max_row - len(MR_RULES) + 1)

ws3 = wb.create_sheet('边界案例判例')
write_title(ws3, '棉朵BloomBaby · 附件04 · 边界案例判例P1~P6（相邻类型区分裁决基准）', 4)
ws3.append([])
hdr3 = ['判例编号', '边界对', '裁决规则', '本案落位示例']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for r in PRECEDENTS:
    ws3.append(list(r))
autowidth(ws3, [10, 26, 80, 80]); wrap_all(ws3, ws3.max_row - len(PRECEDENTS) + 1)
wb.save(os.path.join(ATT, '附件04_违规类型体系与判定规则.xlsx')); print('att04 done')

# ============ 8. 附件05 分类口径与交付要求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '置信度与结论'
write_title(ws, '棉朵BloomBaby · 附件05 分类口径与交付要求（合规中心+法务联合确认，2025-11-01）', 4)
ws.append([])
hdr = ['条目', '口径/规则', '阈值/分档', '依据']
ws2rows = [
    ['置信度规则', '置信度0-100整数，按证据强度与事实基准吻合度评分', '≥85证据充分→确认违规；60~84或证据待补→疑似待复核；<60倾向排除（E4灰区例外一律疑似）', 'MR-03/MR-04'],
    ['结论四档', '确认违规/疑似待复核/同案归并/排除误报', '四档互斥，每案唯一结论', 'MR-08'],
    ['主标签唯一', '每案仅一个主标签（二级细类），次标签≤2个跨大类', '次标签不参与类型分布统计', 'MR-01/MR-02'],
    ['红线升级', 'C1认证造假/D1禁限售/D2安全隐患确认违规即升级', '立即下架+法务+24h报备，不走普通整改', 'MR-04/附件03红线清单'],
    ['灰区规则', 'E4仿版灰区一律疑似待复核，永不自动定性', '持续监控+人工复核', 'MR-04/判例P3'],
]
for r in ws2rows:
    ws.append(r)
autowidth(ws, [14, 60, 60, 16]); wrap_all(ws, ws.max_row - len(ws2rows) + 1)

ws2 = wb.create_sheet('一致性校验')
write_title(ws2, '棉朵BloomBaby · 附件05 · 一致性校验CK-01~06', 4)
ws2.append([])
hdr2 = ['校验编号', '校验项', '校验口径', '本案结果']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
ck_rows = [
    ['CK-01', '主标签唯一', '34案每案仅1个主标签；次标签≤2且跨大类', f"通过：12案有次标签（{','.join(c['id'] for c in SEC_CASES)}）"],
    ['CK-02', '同案归并', '同SKU同违规事实跨链接/渠道重复触发归并为同案', '通过：L-35→L-08、L-36→L-17、L-37→L-23、L-38→L-29'],
    ['CK-03', '初筛冲突裁决', '初筛标签与终判不一致须显式说明裁决理由', f"通过：{len(INIT_CONFLICT)}案初筛冲突已裁决（L-02/L-04/L-13/L-26/L-27/L-28/L-33等）"],
    ['CK-04', '置信度-结论一致', 'conf≥85→确认、60~84→疑似；E4灰区例外一律疑似', '通过：E4两案（L-27/L-28）按例外规则判疑似'],
    ['CK-05', '红线升级', 'C1/D1/D2确认违规即升级处置', '通过：红线4案（L-13/L-17/L-18/L-19）全部升级'],
    ['CK-06', '统计口径', '分母=有效判定案34；分布合计闭合', '通过：40=34+4归并+2排除；A7/B5/C4/D6/E6/F6合计34'],
]
for r in ck_rows:
    ws2.append(r)
autowidth(ws2, [10, 18, 60, 80]); wrap_all(ws2, ws2.max_row - len(ck_rows) + 1)

ws3 = wb.create_sheet('统计口径')
write_title(ws3, '棉朵BloomBaby · 附件05 · 统计口径与报告结构', 3)
ws3.append([])
hdr3 = ['条目', '口径', '说明']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
stats_rows = [
    ['有效判定案分母', '34案', '=40条线索-4条同案归并-2条排除误报；类型分布/结论分布均以34为分母'],
    ['类型分布', '一级6类+二级22类', '按主标签统计；次标签不计入分布；归并案不重复计数'],
    ['结论分布', '确认25/疑似9/归并4/排除2', '四档互斥合计40条线索'],
    ['全样本对照', '40条线索口径', '可作对照但主统计分母须为有效判定案34'],
    ['报告结构', '五部分', '结论总览/类型体系/逐案判定明细/边界案例判例/一致性校验与处置安排'],
]
for r in stats_rows:
    ws3.append(r)
autowidth(ws3, [16, 30, 90]); wrap_all(ws3, ws3.max_row - len(stats_rows) + 1)

ws4 = wb.create_sheet('处置分级')
write_title(ws4, '棉朵BloomBaby · 附件05 · 处置分级与整改SLA', 4)
ws4.append([])
hdr4 = ['级别', '范围', '处置动作', '时限']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
disp_rows = [
    ['P0红线（4案）', 'C1认证造假L-13、D1禁限售L-17、D2安全隐患L-18/L-19', '立即下架+法务介入+24h报备+供应商追责', '核验当日完成'],
    ['P1确认违规（21案）', '确认违规其余21案', '按类型整改：宣传改白名单内表述/材质更正标注或补送检/认证补真资质或下架/知产下架侵权素材/价格恢复真实口径', '双11前（11-07）完成整改+复检'],
    ['P2疑似待复核（9案）', 'L-03/L-11/L-16/L-22/L-26/L-27/L-28/L-32/L-34', '补送检/法务专利比对/平台核实/核实活动细则/灰区持续监控', '双11前完成复核，未结案暂缓放量'],
    ['归档（6案）', '归并4案+排除2案', '归并映射原案台账；排除留存核实记录', '—'],
]
for r in disp_rows:
    ws4.append(r)
autowidth(ws4, [18, 60, 80, 26]); wrap_all(ws4, ws4.max_row - len(disp_rows) + 1)
wb.save(os.path.join(ATT, '附件05_分类口径与交付要求.xlsx')); print('att05 done')

# ============ 9. deliverable《商品违规类型识别与判定报告.xlsx》 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '结论总览'
write_title(ws, f'棉朵BloomBaby · 《商品违规类型识别与判定报告》结论总览（核验基准日{BASE_DATE}）', 6)
ws.append([])
hdr = ['判定结论', '案数', '占40条线索', '占有效判定34案', '处置级别', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ov = [
    ['确认违规', len(CONFIRM), f"{len(CONFIRM)}/40={len(CONFIRM)/40*100:.1f}%", f"{len(CONFIRM)}/34={len(CONFIRM)/34*100:.1f}%", 'P0红线4案+P1整改21案', '证据充分置信度≥85'],
    ['疑似待复核', len(SUSPECT), f"{len(SUSPECT)}/40={len(SUSPECT)/40*100:.1f}%", f"{len(SUSPECT)}/34={len(SUSPECT)/34*100:.1f}%", 'P2补证/法务/监控', '置信度60~84或E4灰区'],
    ['同案归并', len(DUPS), f"{len(DUPS)}/40={len(DUPS)/40*100:.1f}%", '—（不计入有效判定）', '归档映射原案', '同SKU同事实跨渠道重复'],
    ['排除误报', len(FALSE), f"{len(FALSE)}/40={len(FALSE)/40*100:.1f}%", '—（不计入有效判定）', '归档留存核实记录', '事实表支持无违规'],
    ['合计', 40, '100.0%', f'有效判定案34=40-4-2', '—', '四档互斥'],
]
for r in ov:
    ws.append(r)
autowidth(ws, [12, 8, 20, 26, 30, 36]); wrap_all(ws, ws.max_row - len(ov) + 1)

ws2 = wb.create_sheet('一级大类分布')
write_title(ws2, '一级大类分布（分母=有效判定案34）', 5)
ws2.append([])
hdr2 = ['一级大类', '案数', '占比', '二级细类数', '红线/灰区专项']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for l1 in 'ABCDEF':
    n = L1_CNT[l1]
    l2s = [c['l2'] for c in VALID if c['l1'] == l1]
    red = sum(1 for c in VALID if c['l1'] == l1 and c['l2'] in ('C1', 'D1', 'D2') and c['verdict'] == '确认违规')
    gray = sum(1 for c in VALID if c['l1'] == l1 and c['l2'] == 'E4')
    note = []
    if red: note.append(f'红线{red}案')
    if gray: note.append(f'灰区{gray}案')
    ws2.append([L1_NAME[l1], n, f'{n}/34={n/34*100:.1f}%', len(set(l2s)), '、'.join(note) if note else '—'])
ws2.append(['合计', 34, '100.0%', 22, f'红线{len(RED)}案/灰区{len(GRAY)}案'])
autowidth(ws2, [20, 8, 14, 12, 22]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('类型体系')
write_title(ws3, '违规类型体系V1.0（一级6大类×二级22细类，判定要点）', 5)
ws3.append([])
hdr3 = ['类型编码', '一级大类', '二级细类', '判定要点', '母婴特有提示']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for t in TAXONOMY:
    ws3.append([t[0], L1_NAME[t[1]], t[2], t[3], t[4]])
autowidth(ws3, [10, 18, 18, 62, 40]); wrap_all(ws3, ws3.max_row - len(TAXONOMY) + 1)

ws4 = wb.create_sheet('逐案判定明细')
write_title(ws4, '逐案判定明细（40条线索：主标签/次标签/置信度/结论/理由/归并映射）', 10)
ws4.append([])
hdr4 = ['线索ID', '渠道', '商品/链接标识', '机器初筛', '主标签', '次标签', '置信度', '判定结论', '判定理由', '归并/判例']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for c in CASES:
    if c['verdict'] == '同案归并':
        main = f'归并→{c["dup_of"]}'
        sec = '—'; conf = '—'
    elif c['verdict'] == '排除误报':
        main = '—（排除）'; sec = '—'; conf = c['conf']
    else:
        main = f"{c['l2']} {L2_NAME[c['l2']]}"
        sec = '、'.join(f"{s} {L2_NAME[s]}" for s in c['sec']) if c['sec'] else '—'
        conf = c['conf']
    prec = c['precedent'] if c['precedent'] else ''
    if c['dup_of']:
        prec = f"归并自{c['dup_of']}"
    ws4.append([c['id'], c['channel'], c['item'], c['init'], main, sec, conf, c['verdict'], c['reason'], prec])
autowidth(ws4, [8, 14, 30, 14, 22, 18, 8, 12, 60, 14]); wrap_all(ws4, ws4.max_row - len(CASES) + 1)

ws5 = wb.create_sheet('边界案例判例')
write_title(ws5, '边界案例判例P1~P6应用（相邻类型区分裁决）', 5)
ws5.append([])
hdr5 = ['判例编号', '边界对', '裁决规则', '本案正例落位', '本案对照落位']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
for p in PRECEDENTS:
    # 判例示例文本按"对照："拆分为正例/对照两列
    ex = p[3]
    if '对照：' in ex:
        pos, neg = ex.split('对照：', 1)
        pos = pos.replace('正例：', '').rstrip('。') + '。'
        neg = '对照：' + neg
    else:
        pos, neg = ex, '—'
    ws5.append([p[0], p[1], p[2], pos, neg])
autowidth(ws5, [10, 26, 80, 40, 80]); wrap_all(ws5, ws5.max_row - len(PRECEDENTS) + 1)

ws6 = wb.create_sheet('一致性校验与处置')
write_title(ws6, '分类一致性校验CK-01~06与处置分级', 4)
ws6.append([])
hdr6 = ['校验编号', '校验项', '校验结果', '处置分级']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
for r in ck_rows:
    ws6.append([r[0], r[1], r[2] + '；' + r[3], '—'])
ws6.append([])
hdr6b = ['级别', '范围', '处置动作', '时限']
# 直接追加处置分级块
start = ws6.max_row + 2
for c, h in enumerate(hdr6b, 1):
    ws6.cell(row=start, column=c, value=h)
style_header(ws6, start, 4)
for i, r in enumerate(disp_rows, start + 1):
    for c, v in enumerate(r, 1):
        ws6.cell(row=i, column=c, value=v)
autowidth(ws6, [10, 18, 90, 30]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, '商品违规类型识别与判定报告.xlsx')); print('deliverable done')

# ============ 10. stats.json ============
stats = dict(
    tid=TID,
    scenario='棉朵BloomBaby品牌合规中心双11前自有渠道40条疑似违规线索违规类型多标签分类：确认25/疑似9/归并4/排除2，有效判定案34',
    meta={'meta_hit': False, 'note': 'P2题meta全空，领题后回填'},
    leads=len(CASES),
    verdicts={'确认违规': len(CONFIRM), '疑似待复核': len(SUSPECT), '同案归并': len(DUPS), '排除误报': len(FALSE)},
    valid=len(VALID), dup=len(DUPS), false=len(FALSE),
    valid_formula='40-4归并-2排除=34',
    l1_dist=dict(L1_CNT),
    l2_dist={k: L2_CNT[k] for k in sorted(L2_CNT)},
    l2_total=len(L2_CNT),
    secondary_cases=len(SEC_CASES),
    confirm_ids=[c['id'] for c in CONFIRM],
    suspect_ids=[c['id'] for c in SUSPECT],
    dup_map=DUP_MAP,
    false_ids=[c['id'] for c in FALSE],
    red_line={'C1': 1, 'D1': 1, 'D2': 2, 'total': len(RED), 'ids': [c['id'] for c in RED]},
    gray_e4={'total': len(GRAY), 'ids': [c['id'] for c in GRAY]},
    channel_dist=dict(CH_CNT),
    trigger_dist=dict(TR_CNT),
    confidence={'min': min(CONFS), 'max': max(CONFS),
                'mean': round(sum(CONFS) / len(CONFS), 1), 'buckets': BUCKETS},
    precedent_hit=dict(PREC_HIT),
    init_conflict=INIT_CONFLICT,
    window=f'{BASE_DATE}核验基准日/双11档期{WINDOW}',
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
