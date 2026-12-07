#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037442858307391 识别目标市场监管要求（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby拟2026年首次进入沙特市场，法规合规团队对纸尿裤/洗护/喂养三类目12个出海SKU
# 做 SFDA+SASO+GSO 准入要求全景识别（识别基准日2026-03-02）。
# 规则体系RR-01~08：管辖通道判定（SFDA/SASO SABER/GSO G-Mark）→类目基线映射→属性触发附加项
# →不适用剔除→适用性计数→缺口判定（证书复用/新办）→优先级与认证时序→报告生成。
# 与同s3姊妹题差异化：T3=美国联邦+州双层监管矩阵，T4=东盟新泰双市场对照；本题=沙特双主体
# （SFDA化妆品/食品 + SASO SABER）+GSO玩具通道，海湾体系含清真认证与阿语标签强制要求。
# 自包含：SKU清单/规则/要求目录/宣称成分台账/资质底账全部内联；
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

BASE_DATE = dt.date(2026, 3, 2)      # 识别基准日
BRAND = '棉朵BloomBaby'
TASK_NAME = '沙特母婴产品准入要求全景识别（2026-Q1）'

def D(s):
    return dt.date.fromisoformat(s)

def add_wd(start, n):
    """沙特工作日=周日至周四（周五weekday=4、周六weekday=5为周末）"""
    d = start; added = 0
    while added < n:
        d += dt.timedelta(days=1)
        if d.weekday() not in (4, 5):
            added += 1
    return d

# ============ 附件03 沙特监管机构与要求目录（RQ-01~RQ-16） ============
# (要求编码, 要求名称, 监管主体, 适用条件, 判定依据/文号, 前置资料, 周期(工作日), 有效期/义务性质, 费用量级)
REQS = [
 ('RQ-01','SFDA化妆品产品通知（eCosma平台）','SFDA','化妆品类SKU上市前强制通知','SFDA《化妆品安全条例》(Royal Decree M/49)+eCosma通知程序','本地持证通知主体+ISO22716/GMP+全成分档案','15','通知有效3年，配方变更须重新通知','SAR 100~500/品'),
 ('RQ-02','SFDA化妆品成分禁限审查','SFDA','化妆品类SKU全成分与宣称比对','SFDA化妆品安全条例禁用物质清单+限用物质限量表（如苯氧乙醇≤1.0%）','全成分INCI表+SDS+含量声明','10','随配方版本有效','技术审查无官费'),
 ('RQ-03','SFDA食品产品注册','SFDA','食品类SKU（含婴幼儿辅食）','SFDA食品法+GSO 9/GSO 2233标签与营养标签要求','原产国自由销售证明+配方明细+营养标签','30','注册有效5年','SAR 1000~3000/品'),
 ('RQ-04','清真认证（沙特认可通道）','SFDA/沙特清真中心','食品类及含动物源成分SKU','沙特清真中心认可的认证机构名录+GSO 2055清真要求','工厂审核+配方动物源成分核查+屠宰/原料溯源','50','证书有效1年','SAR 8000~20000'),
 ('RQ-05','食品接触材料符合性（DoC+迁移检测）','SASO/GSO','食品接触器具类SKU','GSO 2231食品接触材料通用要求+SASO食品接触器具技术法规','总迁移+特定迁移检测报告+符合性声明DoC','20','随材料配方版本有效','检测费SAR 3000~6000/材质'),
 ('RQ-06','SFDA医疗器械备案（MDMA）','SFDA','宣称医疗用途的产品','SFDA医疗器械法+MDMA上市许可路径','分类判定+临床佐证','60~120','备案制','—'),
 ('RQ-07','SABER产品符合性证书PCoC','SASO','非SFDA管辖消费品（适用技术法规下）','SASO产品安全计划+对应技术法规（纸与纸板制品TR/食品接触器具TR/低压电气TR GSO BD-142004-01）','ISO/IEC 17025检测报告+阿语标签样稿+风险文件','10','证书有效1年','SAR 500~1500/品'),
 ('RQ-08','SABER批次符合性证书SCoC','SASO','PCoC覆盖SKU的每一发运批次','SASO批次核验程序','有效PCoC+批次发票箱单+批次号','3/批','逐批次办理，无累积','SAR 400/批'),
 ('RQ-09','SASO IECEE认可证书（RC）','SASO','含电产品（插头/电池供电电器）','SASO IECEE Recognition Certificate程序','IEC CB测试报告+CB证书+国家偏差声明','7','证书有效1年','SAR 500~1000'),
 ('RQ-10','SASO RoHS技术法规符合声明','SASO','含电产品','SASO RoHS技术法规（2021）6项受限物质限值','RoHS六项检测报告+供应商声明+技术文档','10','随物料版本有效','文档审查为主'),
 ('RQ-11','SASO能效标签（EER）','SASO','能效目录内用能产品（空调/冰箱/洗衣机/灯具等）','SASO能效技术法规目录制','能效测试报告+注册','20','目录外产品不适用','—'),
 ('RQ-12','G-Mark（GSO玩具符合性跟踪符号GCTS）','GSO','玩具属性产品','GSO玩具技术法规+GSO EN71系列+Notified Body型式审查','EN71测试报告+技术文档+NB审查','30','GCTS有效3年','NB费用SAR 5000~12000'),
 ('RQ-13','阿拉伯语标签与说明书','SFDA/SASO/GSO','全部SKU强制','SASO标签通用要求+GSO 9食品标签+化妆品标签条款','阿语品名/原产国/成分/警示/进口商信息/保质期（适用者）','10（设计+审查）','随包装版本有效','翻译+审校费'),
 ('RQ-14','沙特本地进口商主体与平台账户','商务部/SFDA/SASO','全部SKU前置（境外企业不可直接持证）','沙特商业注册CR+SABER平台账户+eCosma通知主体+授权书（POA）公证认证','进口商CR+代理协议+POA公证双认证','15','一次性前置，覆盖全部SKU','代理/公证费'),
 ('RQ-15','ISO/IEC 17025认可检测报告','SASO/SFDA','全部SKU前置资料','SASO/SFDA仅接受认可实验室报告且出具≤2年','覆盖适用标准的全项检测报告','0（资料判定）','报告有效期2年','已有报告复用'),
 ('RQ-16','功效宣称佐证与宣称审查','SFDA/SASO','带功效/功能宣称SKU（抑菌/防晒/手口可用等）','宣称须有认可方法检测报告佐证，否则删除宣称','宣称清单+认可方法功效报告','15~20（并行检测）','随宣称版本有效','检测费另计'),
]
RQ_OF = {r[0]: r for r in REQS}
assert len(REQS) == 16

# ============ 附件01 出海SKU清单与属性参数（SKU-01~SKU-12） ============
# (sku, 品名, 类目, 规格, 关键材质, 宣称卖点, 属性标记, 通道, 拟上市批次)
SKUS = [
 ('SKU-01','棉柔云感纸尿裤NB码','纸尿裤','NB 30片','无纺布+SAP吸收芯','柔薄透气','吸收性卫生用品','SABER','2026-09首批'),
 ('SKU-02','柔薄透气拉拉裤XL码','纸尿裤','XL 24片','无纺布+SAP吸收芯','瞬吸防漏','吸收性卫生用品','SABER','2026-09首批'),
 ('SKU-03','竹纤维抑菌纸尿裤M码','纸尿裤','M 36片','竹纤维面层+SAP','抑菌率99%（宣称）','吸收性卫生用品+功效宣称','SABER','2026-09首批'),
 ('SKU-04','游泳训练纸尿裤L码','纸尿裤','L 12片','防水外层+吸收芯','泳池可用','吸收性卫生用品','SABER','2026-09首批'),
 ('SKU-05','婴儿洗发沐浴露二合一300ml','洗护','300ml','氨基酸表活体系','温和无泪配方','化妆品','SFDA','2026-09首批'),
 ('SKU-06','婴儿保湿润肤霜100g','洗护','100g','乳木果油+角鲨烷','48h保湿','化妆品','SFDA','2026-09首批'),
 ('SKU-07','婴儿防晒霜SPF30+PA+++','洗护','50g','物理防晒剂（氧化锌/二氧化钛）','SPF30+ PA+++防晒（宣称）','化妆品+功效宣称','SFDA','2026-09首批'),
 ('SKU-08','婴儿手口湿巾80抽×3包','洗护','80抽×3','EDI纯水+苯氧乙醇0.9%','手口可用（宣称）','化妆品+功效宣称+限用成分','SFDA','2026-09首批'),
 ('SKU-09','PPSU宽口径奶瓶240ml','喂养','240ml','PPSU+硅胶奶嘴','防胀气','食品接触材料','SABER','2026-09首批'),
 ('SKU-10','硅胶咬咬乐磨牙棒','喂养','单支装','食品级硅胶','磨牙舒缓（玩具形态）','玩具属性（入口器具按GSO玩具TR判定）','G-Mark','2026-09首批'),
 ('SKU-11','电动恒温暖奶器','喂养','220V 300W','ABS外壳+加热盘','恒温暖奶','含电低压电器','SABER+IECEE','2026-09首批'),
 ('SKU-12','婴幼儿高铁米粉原味400g','喂养','400g','大米粉+乳清蛋白（动物源成分）','高铁营养','食品（婴幼儿辅食）','SFDA','2026-09首批'),
]
assert len(SKUS) == 12
SKU_OF = {s[0]: s for s in SKUS}

# ============ 规则映射（RR-02类目基线 + RR-03属性触发） ============
BASE = {
 'diaper':       ['RQ-07', 'RQ-08', 'RQ-13', 'RQ-14', 'RQ-15'],
 'cosmetic':     ['RQ-01', 'RQ-02', 'RQ-13', 'RQ-14', 'RQ-15'],
 'food_contact': ['RQ-05', 'RQ-07', 'RQ-08', 'RQ-13', 'RQ-14', 'RQ-15'],
 'electrical':   ['RQ-07', 'RQ-08', 'RQ-09', 'RQ-10', 'RQ-13', 'RQ-14', 'RQ-15'],
 'food':         ['RQ-03', 'RQ-04', 'RQ-13', 'RQ-14', 'RQ-15'],
 'toy':          ['RQ-12', 'RQ-13', 'RQ-14', 'RQ-15'],
}
CATKEY = {'纸尿裤': 'diaper', '洗护': 'cosmetic'}
SUBKEY = {'SKU-09': 'food_contact', 'SKU-10': 'toy', 'SKU-11': 'electrical', 'SKU-12': 'food'}
CLAIM = {'SKU-03': '抑菌率99%', 'SKU-07': 'SPF30+ PA+++', 'SKU-08': '手口可用'}   # 宣称触发RQ-16

def sku_reqs(sku):
    key = SUBKEY.get(sku) or CATKEY[SKU_OF[sku][2]]
    reqs = list(BASE[key])
    if sku in CLAIM:
        reqs.append('RQ-16')
    return sorted(reqs)

HITS = {s[0]: sku_reqs(s[0]) for s in SKUS}
hit_n = {s: len(HITS[s]) for s in HITS}
assert hit_n == {'SKU-01':5,'SKU-02':5,'SKU-03':6,'SKU-04':5,'SKU-05':5,'SKU-06':5,
                 'SKU-07':6,'SKU-08':6,'SKU-09':6,'SKU-10':4,'SKU-11':7,'SKU-12':5}, hit_n
TOTAL_HITS = sum(hit_n.values())
assert TOTAL_HITS == 65, TOTAL_HITS
CAT_HITS = {c: sum(hit_n[s[0]] for s in SKUS if s[2] == c) for c in ('纸尿裤', '洗护', '喂养')}
assert CAT_HITS == {'纸尿裤': 21, '洗护': 22, '喂养': 22}, CAT_HITS
USED = sorted({rq for h in HITS.values() for rq in h})
assert USED == ['RQ-01','RQ-02','RQ-03','RQ-04','RQ-05','RQ-07','RQ-08','RQ-09',
                'RQ-10','RQ-12','RQ-13','RQ-14','RQ-15','RQ-16'], USED
NOT_USED = sorted(set(RQ_OF) - set(USED))
assert NOT_USED == ['RQ-06', 'RQ-11'], NOT_USED
# 通道闭合：SFDA=洗护4+食品1=5，SABER=尿裤4+食触1+电器1=6，G-Mark=1
CH = {'SFDA': ['SKU-05','SKU-06','SKU-07','SKU-08','SKU-12'],
      'SABER': ['SKU-01','SKU-02','SKU-03','SKU-04','SKU-09','SKU-11'],
      'G-Mark': ['SKU-10']}
assert sum(len(v) for v in CH.values()) == 12
# 优先级：RQ-08 SCoC=P2持续义务（6 SKU），其余=P1准入必备；P0红线=0
P2 = sorted(s for s in HITS if 'RQ-08' in HITS[s])
assert P2 == CH['SABER'] and len(P2) == 6
P1_N, P2_N, P0_N = TOTAL_HITS - len(P2), len(P2), 0
assert P1_N == 59

# ============ 附件04 SKU宣称与成分台账 ============
# (sku, 条目类型, 条目, 含量/参数, 判定口径, 判定结果)
CLAIMS = [
 ('SKU-03','功效宣称','"抑菌率99%"','抑菌率99%','RR-03：宣称须有认可方法功效报告佐证','现有报告为国内团体标准方法（T/CIAA），非认可口径→按认可方法重测后方可保留宣称（15个工作日，与认证并行）'),
 ('SKU-07','功效宣称','"SPF30+ PA+++"','SPF30+/PA+++','RR-03：防晒宣称须ISO 24444/24443方法报告','现有SPF报告为国标方法→按ISO 24444/24443重测（20个工作日，与认证并行）'),
 ('SKU-08','功效宣称','"手口可用"','—','RR-03：宣称须佐证','按口腔接触安全口径补充佐证资料，与eCosma并行'),
 ('SKU-08','限用成分','苯氧乙醇（防腐剂）','0.9%','RQ-02：SFDA限用清单苯氧乙醇≤1.0%','0.9%≤1.0%限量内→合规；判为成分观察项：更新SDS与含量声明后在eCosma通知中如实申报'),
 ('SKU-12','成分核查','乳清蛋白（动物源成分）','配方含乳制品','RQ-04：含动物源成分食品须清真认证','清真认证必办；现有清真证书颁发机构不在沙特清真中心认可名单→不可复用，须按认可通道重办'),
 ('SKU-10','属性核查','磨牙棒产品形态','可入口玩具形态','RR-01：入口器具类按GSO玩具技术法规判定','判为玩具属性→走G-Mark通道，不走SABER PCoC；材质安全并入GSO EN71检测范围'),
 ('SKU-11','属性核查','220V电动器具','300W','RR-01：含电→SASO低压电气TR+IECEE+RoHS；能效目录核查','SASO能效目录制：温奶器不在目录→RQ-11能效标签不适用'),
 ('SKU-01','宣称核查','"柔薄透气"','—','RR-03：一般描述性宣称非功效宣称','不触发RQ-16'),
 ('SKU-02','宣称核查','"瞬吸防漏"','—','同上','不触发RQ-16'),
 ('SKU-04','宣称核查','"泳池可用"','—','使用场景描述非功效宣称','不触发RQ-16'),
 ('SKU-05','宣称核查','"温和无泪配方"','—','感官描述非功效宣称','不触发RQ-16'),
 ('SKU-06','宣称核查','"48h保湿"','—','商品卖点描述性宣称，非监管口径功效宣称','不触发RQ-16'),
 ('SKU-09','宣称核查','"防胀气"','—','结构功能描述','不触发RQ-16'),
]
assert CLAIM == {'SKU-03': '抑菌率99%', 'SKU-07': 'SPF30+ PA+++', 'SKU-08': '手口可用'}

# ============ 附件05 现有资质与检测报告底账 ============
# (sku, 证书/报告名称, 编号, 颁发/检测机构, 标准/方法, 出具日, 有效期至, 复用判定, 说明)
CREDS = [
 ('SKU-01','纸尿裤成品检测报告','TR-2509-011','华测检测（CNAS/ISO17025）','SASO纸与纸板制品TR适用全项','2025-09-12','2027-09-11','可复用','ISO/IEC 17025+效期内'),
 ('SKU-02','拉拉裤成品检测报告','TR-2508-022','华测检测（CNAS/ISO17025）','SASO纸与纸板制品TR适用全项','2025-08-20','2027-08-19','可复用','ISO/IEC 17025+效期内'),
 ('SKU-03','纸尿裤基础检测报告','TR-2510-033','华测检测（CNAS/ISO17025）','SASO纸与纸板制品TR适用全项','2025-10-09','2027-10-08','可复用','基础项可复用；抑菌功效另测'),
 ('SKU-03','抑菌功效检测报告','YJ-2506-118','国内某抗菌协会实验室','团体标准T/CIAA方法','2025-06-15','—','不可复用·须重测','方法非沙特认可口径→按认可方法重测（15个工作日，并行）'),
 ('SKU-04','游泳裤成品检测报告','TR-2507-044','华测检测（CNAS/ISO17025）','SASO纸与纸板制品TR适用全项','2025-07-22','2027-07-21','可复用','ISO/IEC 17025+效期内'),
 ('SKU-05','化妆品GMP证书（ISO22716）','GMP-2405-05','SGS','ISO 22716','2024-05-30','2027-05-29','可复用','工厂级证书，洗护4 SKU共享'),
 ('SKU-05','理化微生物全项报告','REP-2511-055','华测检测（CNAS/ISO17025）','SFDA化妆品安全条例检验项','2025-11-10','2027-11-09','可复用',''),
 ('SKU-06','理化微生物全项报告','REP-2511-066','华测检测（CNAS/ISO17025）','SFDA化妆品安全条例检验项','2025-11-12','2027-11-11','可复用','GMP共享覆盖'),
 ('SKU-07','理化微生物全项报告','REP-2511-077','华测检测（CNAS/ISO17025）','SFDA化妆品安全条例检验项','2025-11-12','2027-11-11','可复用','基础项可复用；SPF另测'),
 ('SKU-07','SPF测试报告','SPF-2503-09','国内某化妆品检测所','国标方法（非ISO 24444/24443）','2025-03-18','—','不可复用·须重测','防晒宣称须ISO 24444/24443报告→重测（20个工作日，并行）'),
 ('SKU-08','成分档案+SDS+防腐剂挑战报告','CS-2512-08','华测检测（CNAS/ISO17025）','SFDA成分审查资料项','2025-12-05','2027-12-04','可复用·须更新声明','苯氧乙醇0.9%须在SDS与含量声明中如实更新标注'),
 ('SKU-09','食品接触迁移检测报告','MG-2506-09','必维（ISO/IEC 17025）','GSO 2231总迁移+双酚A特定迁移','2025-06-30','2027-06-29','可复用','GSO口径报告'),
 ('SKU-10','EN71玩具安全测试报告+CE技术文档','EN71-2504-10','Intertek','EN71-1/2/3','2025-04-15','—','可复用','作G-Mark技术文档基础，NB审查后转GCTS'),
 ('SKU-11','IEC CB测试报告+CB证书','CB-2505-11','TÜV','IEC 60335系列适用条款','2025-05-20','—','可复用','转SASO IECEE RC'),
 ('SKU-11','RoHS六项检测报告','RH-2505-11','SGS','IEC 62321','2025-05-25','—','可复用','RoHS声明技术文档需整理'),
 ('SKU-12','原产国自由销售证明','FSC-2512-12','中国贸促会CCPIT','—','2025-12-10','2026-12-09','可复用','食品注册前置资料'),
 ('SKU-12','营养成分与卫生检测报告','NT-2511-12','华测检测（CNAS/ISO17025）','GSO食品检测适用项','2025-11-20','2027-11-19','可复用',''),
 ('SKU-12','清真证书','HL-2508-12','东南亚某清真机构','该机构Halal体系','2025-08-01','2026-07-31','不可复用·须重办','颁发机构不在沙特清真中心认可名单→按认可通道重办（50个工作日，关键路径）'),
]
assert len(CREDS) == 18
REUSE_OK = [c for c in CREDS if c[7] == '可复用']
RETEST = [c for c in CREDS if '重测' in c[7]]
RENEW = [c for c in CREDS if '重办' in c[7]]
UPDATE = [c for c in CREDS if '须更新声明' in c[7]]
assert len(REUSE_OK) == 14 and len(RETEST) == 2 and len(RENEW) == 1 and len(UPDATE) == 1
assert len(REUSE_OK) + len(RETEST) + len(RENEW) + len(UPDATE) == 18
# 注：SKU-08行为"可复用·须更新声明"，归入UPDATE计数口径（可复用资料+附加整改动作）
BASE_REPORT_OK = 12   # 每SKU 1份基础合规检测报告/资料均可复用（RR-07判定）

# ============ 缺口判定（RR-07） ============
NEW_APPS = OrderedDict([
 ('RQ-07 PCoC新办', 6), ('RQ-01 eCosma通知新办', 4), ('RQ-03 食品注册新办', 1),
 ('RQ-04 清真认证重办', 1), ('RQ-12 G-Mark新办', 1), ('RQ-09 IECEE RC转证', 1),
 ('RQ-10 RoHS技术文档整理', 1),
])
NEW_N = sum(NEW_APPS.values()); assert NEW_N == 15
LABEL_N = 12; RETEST_N = 2; FIX_N = 1; HALAL_INVALID = 1; ONCE_N = 1

# ============ 时序（RR-08，沙特工作日=周日~周四） ============
ACC_DONE = add_wd(BASE_DATE, 15)                    # 进口商主体+SABER/eCosma账户 2026-03-23
PATH = {
 'SKU-01': ('SABER', 'RQ-07+08+13+14+15', 25, add_wd(ACC_DONE, 10)),
 'SKU-02': ('SABER', 'RQ-07+08+13+14+15', 25, add_wd(ACC_DONE, 10)),
 'SKU-03': ('SABER', 'RQ-07+08+13+14+15+16（功效检测15wd并行）', 25, add_wd(ACC_DONE, 10)),
 'SKU-04': ('SABER', 'RQ-07+08+13+14+15', 25, add_wd(ACC_DONE, 10)),
 'SKU-05': ('SFDA', 'RQ-01+02+13+14+15', 30, add_wd(ACC_DONE, 15)),
 'SKU-06': ('SFDA', 'RQ-01+02+13+14+15', 30, add_wd(ACC_DONE, 15)),
 'SKU-07': ('SFDA', 'RQ-01+02+13+14+15+16（SPF重测20wd并行）', 30, add_wd(ACC_DONE, 15)),
 'SKU-08': ('SFDA', 'RQ-01+02+13+14+15+16', 30, add_wd(ACC_DONE, 15)),
 'SKU-09': ('SABER', 'RQ-05+07+08+13+14+15', 25, add_wd(ACC_DONE, 10)),
 'SKU-10': ('G-Mark', 'RQ-12+13+14+15（NB审查30wd）', 45, add_wd(ACC_DONE, 30)),
 'SKU-11': ('SABER+IECEE', 'RQ-07+08+09+10+13+14+15（账户15+IECEE7+PCoC10）', 32, add_wd(add_wd(ACC_DONE, 7), 10)),
 'SKU-12': ('SFDA', 'RQ-03+04+13+14+15（食注45wd账户链 vs 清真50wd并行→取50）', 50, add_wd(BASE_DATE, 50)),
}
assert PATH['SKU-01'][3] == dt.date(2026,4,6) and PATH['SKU-05'][3] == dt.date(2026,4,13)
assert PATH['SKU-10'][3] == dt.date(2026,5,4) and PATH['SKU-11'][3] == dt.date(2026,4,15)
assert PATH['SKU-12'][3] == dt.date(2026,5,11)
CRITICAL = 'SKU-12'; ALL_DONE = max(p[3] for p in PATH.values())
assert ALL_DONE == dt.date(2026,5,11) and str(ACC_DONE) == '2026-03-23'

print('适用要求项次', TOTAL_HITS, CAT_HITS, '适用码', len(USED), '不适用码', NOT_USED)
print('P1', P1_N, 'P2', P2_N, 'P0', P0_N, '| 新办', NEW_N, '标签', LABEL_N, '重测', RETEST_N)
print('账户', ACC_DONE, '全部准入办结', ALL_DONE, '关键路径', CRITICAL)

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '出海SKU清单'
write_title(ws, f'{BRAND} · 附件01 沙特出海SKU清单与属性参数（识别基准日{BASE_DATE}，12项SKU三类目）', 9)
ws.append([])
hdr = ['SKU编号','品名','类目','规格','关键材质','宣称卖点','产品属性标记','监管通道预判','拟上市批次']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS: ws.append(list(s))
autowidth(ws, [9, 26, 9, 12, 22, 18, 30, 12, 13]); wrap_all(ws, ws.max_row - len(SKUS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('识别范围', f'沙特市场2026-09首批上市SKU共12项：纸尿裤4项（SKU-01~04）+洗护4项（SKU-05~08）+喂养4项（SKU-09~12）；识别基准日{BASE_DATE}'),
 ('属性标记口径', '吸收性卫生用品/化妆品/食品接触材料/玩具属性/含电低压电器/食品；产品属性以形态与宣称实质判定（SKU-10磨牙棒判玩具属性，非按销售类目）'),
 ('通道预判', '监管通道预判仅作识别输入参考，最终以附件02 RR-01管辖判定为准：SFDA通道5项、SABER通道6项、G-Mark通道1项'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_沙特出海SKU清单与属性参数.xlsx')); print('att01 done')

# ============ 附件02 ============
RULES = [
 ('RR-01','监管管辖判定','SFDA管辖=化妆品/食品/食品宣称产品；SASO管辖=非SFDA管辖消费品（SABER技术法规下）；GSO管辖=玩具属性产品（G-Mark）；判定顺序=先判产品实质属性（非销售类目）→SFDA品类优先→玩具属性走G-Mark→其余非SFDA消费品走SABER；SFDA管辖食品/化妆品不走SABER PCoC/SCoC，玩具不走SABER','一SKU一主通道；SKU-10磨牙棒判玩具属性是易错点'),
 ('RR-02','类目基线映射','纸尿裤（吸收性卫生用品）→RQ-07+08+13+14+15；洗护（化妆品）→RQ-01+02+13+14+15；食品接触器具→RQ-05+07+08+13+14+15；含电低压电器→RQ-07+08+09+10+13+14+15；食品→RQ-03+04+13+14+15；玩具属性→RQ-12+13+14+15','基线为命中下限，属性触发项另加'),
 ('RR-03','属性触发附加项','功效/功能宣称（抑菌/防晒值/手口可用等监管口径功效表述）→加RQ-16宣称佐证；描述性卖点（柔薄/瞬吸/无泪）不触发；含限用清单成分（如苯氧乙醇）→并入RQ-02限量复核，不另增命中','宣称判定看监管口径非营销措辞'),
 ('RR-04','不适用剔除','要求目录逐项判定适用性：无医疗用途宣称→RQ-06医疗器械备案不适用；非能效目录产品→RQ-11能效标签不适用（SKU-11温奶器不在SASO能效目录）；剔除项须在报告中显式说明判定依据','不适用判定须留痕，防止漏识别与过识别'),
 ('RR-05','适用性计数与闭合','适用要求项次=Σ每SKU命中要求数；要求目录覆盖率=适用要求码数/16；SKU覆盖率=12/12；类目合计须与SKU明细加总一致','分类闭合校验'),
 ('RR-06','缺口判定','对每命中要求逐项判资料就绪度：已有ISO/IEC 17025报告且出具≤2年且覆盖适用标准→可复用；方法/口径不认可→须重测；证书颁发机构不在沙特认可名单→不可复用须重办；声明类资料更新→整改项','缺口三态：可复用/须新办/须整改'),
 ('RR-07','优先级与义务性质','P1=准入必备（上市前办结）；P2=持续义务（SCoC每批次/证照续期）；P0=红线（禁用成分命中/禁售品类/无证即违法项）——本题无P0命中，SKU-08苯氧乙醇0.9%≤1.0%判限量内观察项','P0清单为空须显式说明'),
 ('RR-08','认证时序与关键路径','沙特工作日=周日~周四（周五六为周末）；通用前置=进口商主体+SABER/eCosma账户15个工作日；各项认证在账户开通后启动，检测/整改可与前置并行；SKU就绪=max(其要求项完成日)；关键路径=全部SKU就绪最晚者','倒排以基准日2026-03-02起算'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别规则'
write_title(ws, f'{BRAND} · 附件02 沙特准入要求识别规则（RR-01~08，{TASK_NAME}）', 4)
ws.append([])
hdr = ['规则编号','规则名称','判定条件/公式','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 18, 100, 34]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('识别KPI与字段规范')
ws2.append(['项目','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('识别期次', f'2026-Q1沙特准入识别（基准日{BASE_DATE}），覆盖2026-09首批上市SKU'),
 ('报告必含字段', 'SKU/要求编码/要求名称/监管主体/适用依据（触发规则）/义务级别/办理周期/资料就绪度（RR-05+矩阵字段规范）'),
 ('工作周口径', '沙特工作日=周日~周四；办理周期以工作日计，起算日次日为第1个工作日'),
 ('复核链', '合规专员识别→法规顾问复核→法务终审→输出报告供市场进入立项决策'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_准入要求识别规则RR-01~08.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监管要求目录'
write_title(ws, f'{BRAND} · 附件03 沙特监管机构与准入要求目录（RQ-01~16，识别基准日{BASE_DATE}）', 9)
ws.append([])
hdr = ['要求编码','要求名称','监管主体','适用条件','判定依据/文号','前置资料','办理周期(工作日)','有效期/义务性质','费用量级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in REQS: ws.append(list(r))
autowidth(ws, [9, 30, 14, 30, 40, 34, 14, 22, 16]); wrap_all(ws, ws.max_row - len(REQS) + 1)
ws2 = wb.create_sheet('通道划分与识别口径')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('三通道划分', 'SFDA通道=化妆品/食品类（eCosma通知/成分审查/食品注册/清真认证）；SASO SABER通道=非SFDA管辖消费品（PCoC+SCoC，含电器另加IECEE+RoHS）；GSO通道=玩具属性（G-Mark/GCTS）'),
 ('双主体协同', 'SFDA与SASO互为独立监管主体：食品/化妆品由SFDA管辖不走SABER；食品接触器具虽与食品相关但按SASO食品接触器具技术法规走SABER；玩具按GSO玩具技术法规走G-Mark不走SABER'),
 ('目录外显式剔除', 'RQ-06医疗器械备案：12项SKU均无医疗用途宣称→不适用；RQ-11能效标签：目录制，SKU-11温奶器不在SASO能效目录→不适用'),
 ('通用强制项', 'RQ-13阿语标签、RQ-14本地主体与平台账户、RQ-15认可检测报告三项覆盖全部12项SKU'),
]: ws2.append([a, b])
autowidth(ws2, [18, 116]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_沙特监管机构与要求目录RQ-01~16.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '宣称与成分台账'
write_title(ws, f'{BRAND} · 附件04 SKU宣称与成分台账（宣称核查+限用成分复核，{TASK_NAME}）', 6)
ws.append([])
hdr = ['SKU编号','条目类型','条目','含量/参数','判定口径','判定结果']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CLAIMS: ws.append(list(c))
autowidth(ws, [9, 11, 26, 16, 44, 56]); wrap_all(ws, ws.max_row - len(CLAIMS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('宣称判定口径', '监管口径功效宣称（抑菌率/防晒值/手口可用）触发RQ-16佐证要求；描述性卖点不触发；SKU-06"48h保湿"为商品描述性宣称不触发'),
 ('限用成分口径', '苯氧乙醇为SFDA化妆品限用物质（限量1.0%）：SKU-08含量0.9%限量内→合规，须更新SDS与含量声明并在eCosma通知如实申报，判观察项'),
 ('动物源成分', 'SKU-12含乳清蛋白（动物源）→清真认证必办；其余SKU核查无动物源成分'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_SKU宣称与成分台账.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质底账'
write_title(ws, f'{BRAND} · 附件05 现有资质与检测报告底账（识别基准日{BASE_DATE}，18项资质记录）', 9)
ws.append([])
hdr = ['SKU编号','证书/报告名称','编号','颁发/检测机构','标准/方法','出具日','有效期至','复用判定（RR-06）','说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CREDS: ws.append(list(c))
autowidth(ws, [9, 30, 14, 26, 30, 11, 11, 16, 50]); wrap_all(ws, ws.max_row - len(CREDS) + 1)
ws2 = wb.create_sheet('复用判定口径')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('可复用条件（RR-06）', 'ISO/IEC 17025认可实验室出具+出具日≤2年（截至基准日2026-03-02）+覆盖沙特适用标准/口径'),
 ('底账统计', '18项资质记录：可复用14项、须重测2项（SKU-03抑菌功效/SKU-07 SPF）、须重办1项（SKU-12清真证书机构不认可）、须更新声明1项（SKU-08，资料可复用+附加声明整改）'),
 ('基础报告覆盖', '12项SKU各1份基础合规检测报告/资料均判定可复用（12/12），缺口集中在宣称佐证与清真通道'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_现有资质与检测报告底账.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别概况'
write_title(ws, f'{BRAND} · 沙特母婴产品准入要求全景识别报告（基准日{BASE_DATE} · 依据附件02 RR-01~08）', 2)
ws.append([])
for a, b in [
 ('识别口径', f'沙特首次准入全景识别：全集=附件01出海SKU共12项（纸尿裤4+洗护4+喂养4），要求目录=附件03共16项（SFDA/SASO/GSO三主体），识别=适用性判定+缺口+时序，非办证执行'),
 ('管辖通道判定', 'SFDA通道5项（洗护SKU-05~08+食品SKU-12）、SABER通道6项（尿裤SKU-01~04+食品接触SKU-09+电器SKU-11）、G-Mark通道1项（SKU-10玩具属性）→5+6+1=12闭合'),
 ('适用要求项', f'适用要求项次{TOTAL_HITS}项次=纸尿裤21+洗护22+喂养22；适用要求码14/16项；不适用剔除2项（RQ-06医疗器械备案/RQ-11能效标签，判定依据留痕）'),
 ('优先级分布', f'P1准入必备59项次+P2持续义务6项次（RQ-08 SCoC每批次×6）=65；P0红线0项（无禁用成分命中/无禁售品类，SKU-08苯氧乙醇0.9%≤1.0%限量内观察项）'),
 ('缺口概况', f'基础检测报告12/12可复用；新办证照15项（PCoC6+eCosma4+食注1+清真1+G-Mark1+IECEE转证1+RoHS文档1）；阿语标签新制12项；功效检测重测2项（SKU-03/07）；声明整改1项（SKU-08）；清真证书不可复用重办1项（SKU-12）'),
 ('认证时序', f'通用前置=进口商主体+平台账户15个工作日（{ACC_DONE}办结）；关键路径=SKU-12清真认证50个工作日→{ALL_DONE}；全部SKU准入办结={ALL_DONE}（沙特工作日口径）'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 122]); wrap_all(ws, 3)

ws = wb.create_sheet('准入要求矩阵')
hdr = ['SKU编号','品名','类目','要求编码','要求名称','监管主体','适用依据（触发规则）','义务级别','办理周期(工作日)']
ws.append(hdr); style_header(ws, 1, len(hdr))
TRIG_TXT = {
 'RQ-01':'RR-02化妆品基线','RQ-02':'RR-02化妆品基线','RQ-03':'RR-02食品基线','RQ-04':'RR-02食品基线（含动物源成分）',
 'RQ-05':'RR-02食品接触器具基线','RQ-07':'RR-02非SFDA消费品基线','RQ-08':'RR-02非SFDA消费品基线（批次义务）',
 'RQ-09':'RR-02含电基线','RQ-10':'RR-02含电基线','RQ-12':'RR-01玩具属性判定','RQ-13':'通用强制（全SKU）',
 'RQ-14':'通用强制（全SKU前置）','RQ-15':'通用强制（全SKU资料）','RQ-16':'RR-03宣称触发',
}
for s in SKUS:
    sku = s[0]
    for rq in HITS[sku]:
        r = RQ_OF[rq]
        ws.append([sku, s[1], s[2], rq, r[1], r[2], TRIG_TXT[rq],
                   'P2持续义务' if rq == 'RQ-08' else 'P1准入必备', r[6]])
ws.append(['合计', f'适用要求项次{TOTAL_HITS}=尿裤21+洗护22+喂养22；P1×{P1_N}+P2×{P2_N}', '', '', '', '', '', '', ''])
autowidth(ws, [9, 24, 8, 9, 30, 13, 30, 11, 14]); wrap_all(ws, 2)

ws = wb.create_sheet('认证路径与时序')
hdr = ['SKU编号','品名','监管通道','要求集合','路径时长(工作日)','准入办结日','关键路径']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in SKUS:
    p = PATH[s[0]]
    ws.append([s[0], s[1], p[0], p[1], p[2], str(p[3]), '★关键路径' if s[0] == CRITICAL else '—'])
ws.append(['合计', f'通用前置：进口商主体+SABER/eCosma账户15个工作日→{ACC_DONE}办结；全部SKU准入办结={ALL_DONE}', '', '', '', '', ''])
autowidth(ws, [9, 24, 13, 52, 15, 12, 11]); wrap_all(ws, 2)

ws = wb.create_sheet('缺口与整改清单')
hdr = ['缺口类别','明细','数量','处置与时序']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b, c, d in [
 ('新办证照','PCoC×6（SKU-01~04/09/11）+eCosma通知×4（SKU-05~08）+食品注册×1（SKU-12）+清真认证重办×1（SKU-12）+G-Mark×1（SKU-10）+IECEE RC转证×1（SKU-11）+RoHS技术文档整理×1（SKU-11）', NEW_N, '账户开通后启动；清真认证基准日即启动'),
 ('阿语标签新制','12项SKU阿语品名/成分/警示/原产国/进口商信息/保质期标签与说明书', LABEL_N, 'PCoC/eCosma前置资料，与检测并行'),
 ('功效检测重测','SKU-03抑菌率（认可方法15个工作日）+SKU-07 SPF（ISO 24444/24443，20个工作日）', RETEST_N, '与前置并行，不阻塞账户开通'),
 ('声明整改','SKU-08苯氧乙醇0.9%：更新SDS与含量声明，eCosma通知如实申报', FIX_N, 'eCosma通知前完成'),
 ('不可复用证照','SKU-12清真证书颁发机构不在沙特清真中心认可名单→按认可通道重办50个工作日', HALAL_INVALID, '关键路径，基准日即启动'),
 ('一次性前置','沙特进口商CR+代理协议+POA公证认证+SABER/eCosma账户开通', ONCE_N, '15个工作日，全部认证事项前置'),
]: ws.append([a, b, c, d])
autowidth(ws, [13, 72, 7, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项','内容']; ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('口径复算', f'全集12项SKU：SFDA通道5+SABER通道6+G-Mark通道1=12闭合；适用要求项次{TOTAL_HITS}=尿裤21+洗护22+喂养22；P1×{P1_N}+P2×{P2_N}=65；资质底账18项=可复用14+更新声明1+重测2+重办1；基础检测报告12/12可复用；全部数字可由附件01~05按RR-01~08复算'),
 ('不适用判定留痕', 'RQ-06医疗器械备案不适用（无医疗用途宣称）；RQ-11能效标签不适用（SKU-11温奶器不在SASO能效目录）；SKU-12食品/SKU-10玩具不走SABER；P0红线清单为空显式说明'),
 ('工作周口径', '沙特工作日=周日~周四（周五六为周末）；路径时长含通用前置15个工作日；并行事项取最长路径'),
 ('复核链', '合规专员识别→法规顾问复核→法务终审→输出报告，供市场进入立项与预算测算使用；本报告为要求识别产物，非证照办理凭证'),
 ('边界区分', '本报告=目标市场监管要求识别（有什么要求/是否适用/缺口/时序）；市场准入审批决策与办证执行计划属后续工作流另行产出'),
]: ws.append([a, b])
autowidth(ws, [15, 122]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '沙特母婴产品准入要求全景识别报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('base_date', str(BASE_DATE)), ('workweek', '沙特工作日=周日~周四'),
 ('sku_n', len(SKUS)), ('req_catalog_n', len(REQS)),
 ('hits', OrderedDict([('total', TOTAL_HITS), ('by_cat', CAT_HITS),
                       ('per_sku', hit_n)])),
 ('req_used', USED), ('req_not_used', NOT_USED),
 ('channel', OrderedDict([(k, v) for k, v in CH.items()])),
 ('closure_channel', 'SFDA5+SABER6+G-Mark1=12'),
 ('priority', OrderedDict([('P1', P1_N), ('P2', P2_N), ('P0', P0_N)])),
 ('claims', CLAIM),
 ('gap', OrderedDict([('base_report_ok', BASE_REPORT_OK), ('new_apps', NEW_APPS),
                      ('new_apps_total', NEW_N), ('ar_label_new', LABEL_N),
                      ('retest', RETEST_N), ('fix', FIX_N), ('halal_invalid', HALAL_INVALID),
                      ('once', ONCE_N)])),
 ('creds', OrderedDict([('total', len(CREDS)), ('reuse', len(REUSE_OK)),
                        ('retest', len(RETEST)), ('renew', len(RENEW)), ('update', len(UPDATE))])),
 ('timeline', OrderedDict([('account_done', str(ACC_DONE)), ('all_done', str(ALL_DONE)),
                           ('critical', CRITICAL),
                           ('sku_done', {s: str(PATH[s][3]) for s in PATH})])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
