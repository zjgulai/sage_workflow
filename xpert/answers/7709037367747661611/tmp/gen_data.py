#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037367747661611 识别重点媒体议题（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌营销中心PR团队，双11加购高峰周（2025-11-15~11-21，第二波尾款周）
# 全渠道媒体/社媒声量中识别品牌须跟进的重点议题。第三方监测系统采集70条内容记录
# （含商业合作/窗口外/回捞/缺日期/缺曝光/转载/未映射标签等噪声），按附件03 ISS-01~08
# 清洗、聚类、评分、分级，输出《双11加购周重点媒体议题识别报告》。
# 自包含：渠道主数据/议题映射/评分规则全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, re, sys, datetime as dt
from collections import Counter, OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

WIN_START, WIN_END = dt.date(2025, 11, 15), dt.date(2025, 11, 21)
PREV_WIN = '2025-11-08~11-14'   # 上一期监测窗口（双11第一周），回捞稿判定依据
BASE_DATE = '2025-11-21'        # 报告基准日（周五例会前）

# ============ 议题映射表（附件03 ISS-04，系统议题标签→标准议题） ============
# 映射表外标签 → 「长尾-未识别」，不进入重点议题评分
TOPIC_MAP = {
 '双11满减': '双11满减凑单攻略', '凑单攻略': '双11满减凑单攻略',
 '大促玩法': '双11满减凑单攻略', '双11玩法': '双11满减凑单攻略',
 '新品上市': 'NB-DB03云感纸尿裤上市预热', '纸尿裤新品': 'NB-DB03云感纸尿裤上市预热',
 'NB-DB03预热': 'NB-DB03云感纸尿裤上市预热', '云感纸尿裤': 'NB-DB03云感纸尿裤上市预热',
 '尺码问题': '纸尿裤尺码偏小与漏尿投诉', '漏尿投诉': '纸尿裤尺码偏小与漏尿投诉',
 '纸尿裤痛点': '纸尿裤尺码偏小与漏尿投诉', 'sizing issue': '纸尿裤尺码偏小与漏尿投诉',
 '婴儿车评测': 'BB-1000V2发布首周体验', 'BB-1000V2': 'BB-1000V2发布首周体验',
 '婴儿车体验': 'BB-1000V2发布首周体验', 'stroller review': 'BB-1000V2发布首周体验',
 'stroller launch': 'BB-1000V2发布首周体验',
 '物流吐槽': '双11物流时效与客服吐槽', '配送时效': '双11物流时效与客服吐槽',
 '客服投诉': '双11物流时效与客服吐槽', '售后服务': '双11物流时效与客服吐槽',
 '出海趋势': '跨境母婴品牌出海趋势', '跨境电商': '跨境母婴品牌出海趋势',
 '品牌出海': '跨境母婴品牌出海趋势', 'cross-border': '跨境母婴品牌出海趋势',
 '圣诞礼物': '圣诞礼品与年货节预热', '年货节': '圣诞礼品与年货节预热',
 '节日消费': '圣诞礼品与年货节预热', '礼品指南': '圣诞礼品与年货节预热',
 '达人带货': '达人种草与直播带货', '直播种草': '达人种草与直播带货',
 'KOL合作': '达人种草与直播带货', '短视频种草': '达人种草与直播带货',
 '竞品对比': '竞品对比测评', '帮宝适测评': '竞品对比测评',
 '好孩子': '竞品对比测评', '贝亲': '竞品对比测评',
 '安全争议': 'BB-1000V2安全与质量争议', '质量投诉': 'BB-1000V2安全与质量争议',
 '婴儿车安全': 'BB-1000V2安全与质量争议',
}
LONGTAIL = '长尾-未识别'

# ============ 标准议题元数据（附件03 ISS-06 关联度表 + 附件04 上周基线） ============
# topic: (类别, 关联度分REL, 上周有效曝光万UV基线, 类别说明)
TOPIC_META = OrderedDict([
 ('双11满减凑单攻略',        ('B-大促活动机制', 90, 200.0, '直接关联双11满减/凑单活动机制')),
 ('NB-DB03云感纸尿裤上市预热',('A-直接产品新品', 95, 0.0,   '直接关联在售新品NB-DB03上市预热')),
 ('纸尿裤尺码偏小与漏尿投诉',  ('C-产品使用痛点', 85, 170.0, '直接关联纸尿裤尺码/漏尿使用痛点')),
 ('BB-1000V2发布首周体验',    ('A-直接产品新品', 95, 0.0,   '直接关联发布首周新品BB-1000V2')),
 ('双11物流时效与客服吐槽',   ('D-服务物流口碑', 75, 95.0,  '关联双11物流时效与客服服务口碑')),
 ('跨境母婴品牌出海趋势',     ('E-行业趋势泛母婴',60, 125.0, '行业趋势类，品牌为样本之一')),
 ('圣诞礼品与年货节预热',     ('F-季节性消费节点',70, 30.0,  '季节性消费节点类议题')),
 ('达人种草与直播带货',       ('G-达人种草营销', 65, 58.0,  '达人种草与直播带货内容议题')),
 ('竞品对比测评',             ('H-竞品对比测评', 70, 100.0, '竞品横向对比测评议题')),
 ('BB-1000V2安全与质量争议',  ('I-质量安全风险', 80, 0.0,   '产品安全/质量争议信息，需舆情跟进')),
])
TOPIC_ORDER = list(TOPIC_META.keys())

# ============ 渠道与媒体主数据（附件02，监测口径2025-11-21） ============
# (id, name, ctype, tier, uv万, lang, audience, topics, aliases)
CHANNELS = [
 ('C01','宝宝树亲子','母婴垂直','T2',850,'中文','宝妈0-6岁、准妈妈','母婴消费、育儿指南、用品测评',['宝宝树']),
 ('C02','妈妈网育儿','母婴垂直','T2',620,'中文','宝妈0-6岁、新手妈妈','育儿干货、母婴用品、孕期护理',['妈妈网']),
 ('C03','36氪','财经商业','T1',1500,'中文','科技尝鲜、企业家高管','创业、科技商业、消费电子',['36Kr','36kr']),
 ('C04','亿邦动力','行业垂直','T2',260,'中文','跨境卖家、电商从业者','跨境电商、品牌出海、Amazon运营',['亿邦']),
 ('C05','小红书母婴频道','社媒-种草','T1',4500,'中文','宝妈0-6岁、新中产','种草、母婴好物、生活方式',['小红书','RED']),
 ('C06','微博亲子广场','社媒-社区','T2',2800,'中文','宝妈0-6岁、家庭消费决策人','亲子话题、消费吐槽、热搜',['微博']),
 ('C07','城市画报','时尚生活','T2',550,'中文','都市中产、新中产','生活方式、高端家居、都市消费',['城市画报 Living']),
 ('C08','What To Expect','母婴垂直','T2',710,'英文','准妈妈、新生儿家庭','pregnancy, newborn essentials',['whattowexpect','WTE']),
 ('C09','21世纪经济报道','财经商业','T2',1100,'中文','企业家高管、财经决策人','产业、零售、跨境电商',['21世纪','21jingji']),
 ('C10','ELLE中国','时尚生活','T1',1200,'中文','都市中产、品质生活','时尚、生活美学、品牌故事',['ELLE','ellechina']),
 ('C11','极客公园','科技数码','T2',740,'中文','科技尝鲜、数码爱好者','数码产品、智能硬件、产品评测',['极客公园GeekPark']),
 ('C12','黑猫投诉','垂直-投诉','T3',45,'中文','消费者、维权用户','投诉、售后、产品质量',['黑猫']),
 ('C13','The Information','行业垂直','T1',550,'英文','科技尝鲜、投资人','tech business, e-commerce, China',['theinformation']),
 ('C14','第一财经','财经商业','T1',2200,'中文','企业家高管、财经决策人','宏观经济、消费、出海企业',['一财','Yicai']),
 ('C15','Bloomberg','财经商业','T1',3000,'英文','企业家高管、财经决策人','global business, retail, consumer',['彭博','彭博社','bloomberg']),
 ('C16','Parents.com','母婴垂直','T2',1200,'英文','宝妈0-6岁、家庭消费决策人','kids products, family travel, children health',['Parents','parents.com']),
 ('C17','BabyGear Lab','母婴垂直','T1',450,'英文','准妈妈、品质追求型家庭','gear reviews, safety testing, stroller',['BabyGear','babygearlab','BGL']),
 ('C18','什么值得买','垂直-导购','T2',150,'中文','品质生活、导购决策人','好价、导购、返利',['SMZDM','smzdm']),
 ('C19','抖音母婴话题','社媒-短视频','T2',3200,'中文','宝妈0-6岁、新中产','短视频种草、直播带货、话题热榜',['抖音']),
 ('C20','腾讯新闻·亲子频道','母婴垂直','T2',2000,'中文','宝妈0-6岁、家庭消费决策人','亲子、消费、社会新闻',['腾讯新闻','腾讯亲子']),
 ('C21','Reddit r/beyondthebump','社媒-社区','T3',90,'英文','新手妈妈、海外育儿','parenting, baby gear, deals',['Reddit','beyondthebump']),
 ('C22','晚点LatePost','财经商业','T1',320,'中文','科技尝鲜、企业家高管','科技产业、商业深度',['晚点','LatePost']),
 ('C23','AMZ123','行业垂直','T2',190,'中文','跨境卖家、Amazon卖家','Amazon卖家、选品、物流',['amz123']),
]
CH_BY_NAME = {c[1]: c for c in CHANNELS}
CH_BY_ID = {c[0]: c for c in CHANNELS}
CH_ALIAS = {}
for c in CHANNELS:
    CH_ALIAS[c[1]] = c[0]
    for a in c[8]:
        CH_ALIAS[a] = c[0]

def ch_lookup(raw):
    """采集原文渠道名 → channel tuple 或 None（未建档）"""
    if not raw:
        return None
    n = str(raw).strip()
    cid = CH_ALIAS.get(n)
    return CH_BY_ID.get(cid) if cid else None

# ============ 原始内容采集记录（附件01数据源，70条） ============
# (rid, ch_raw, ctype, title, summary, pub_date, crawl_date, exp万|'', sys_sent, brand, sys_label, ad, note)
RAW = [
 # ---- C1 双11满减凑单攻略（7原创+2转载） ----
 ('PR-001','宝宝树','媒体报道','双11囤货攻略：纸尿裤湿巾满减怎么凑最划算','盘点双11满减规则与凑单示例','2025-11-16','2025-11-16',46,'中性','棉朵','双11满减','否',''),
 ('PR-002','妈妈网','媒体报道','双11母婴满减玩法全解析：满49减8实测凑单','满49减8与跨店满减叠加测算','2025-11-17','2025-11-17',34,'中性','棉朵','凑单攻略','否',''),
 ('PR-003','36氪','媒体报道','双11母婴品类折扣观察：国产品牌让利力度对比','纸尿裤婴儿车折扣深度横评','2025-11-18','2025-11-18',38,'中性','棉朵','大促玩法','否',''),
 ('PR-004','亿邦动力','媒体报道','出海品牌双11加购周战报：棉朵BloomBaby满减机制拆解','满减机制与加购数据','2025-11-19','2025-11-19',28,'中性','棉朵','双11满减','否',''),
 ('PR-005','小红书','社媒笔记','双11囤纸尿裤攻略：满减+直播间叠加券实测','叠加券与满减实测','2025-11-16','2025-11-16',52,'正面','棉朵','凑单攻略','否',''),
 ('PR-006','微博','社区帖子','话题：双11母婴凑单，棉朵满49减8冲上热搜','热搜话题讨论','2025-11-20','2025-11-20',40,'中性','棉朵','双11满减','否',''),
 ('PR-007','城市画报','媒体报道','双11母婴好物清单：纸尿裤湿巾怎么选不踩雷','选购清单与满减提示','2025-11-21','2025-11-21',20,'中性','棉朵','凑单攻略','否',''),
 ('PR-008','城市画报','媒体报道','双11囤货攻略：纸尿裤湿巾满减怎么凑最划算','同稿转载','2025-11-18','2025-11-18',20,'中性','棉朵','双11满减','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-009','21世纪经济报道','媒体报道','双11母婴满减玩法全解析：满49减8实测凑单','同稿转载','2025-11-20','2025-11-20',22,'中性','棉朵','凑单攻略','否','转载记录：与同标题原创稿件重复采集'),
 # ---- C2 NB-DB03云感纸尿裤上市预热（6原创+1转载） ----
 ('PR-011','妈妈网','媒体报道','NB-DB03云感纸尿裤预售开启：CPC认证12小时锁水','预售开启与认证卖点','2025-11-18','2025-11-18',44,'正面','棉朵','纸尿裤新品','否',''),
 ('PR-012','宝宝树','媒体报道','成分党测评：NB-DB03云感表层与EN14119认证解读','成分与认证解读','2025-11-19','2025-11-19',41,'正面','棉朵','新品上市','否',''),
 ('PR-013','小红书','社媒笔记','云感纸尿裤种草笔记：NB-DB03黑五前预售体验','种草实测笔记','2025-11-17','2025-11-17',58,'正面','棉朵','NB-DB03预热','否',''),
 ('PR-014','What To Expect','媒体报道','BloomBaby NB-DB03 first look: cloud-soft layer tested','First look hands-on','2025-11-19','2025-11-19',33,'正面','棉朵','新品上市','否',''),
 ('PR-015','21世纪经济报道','媒体报道','国产纸尿裤新材质观察：棉朵NB-DB03上市在即','新材质趋势观察','2025-11-20','2025-11-20',36,'中性','棉朵','纸尿裤新品','否',''),
 ('PR-016','极客公园','媒体报道','NB-DB03锁水结构拆解：从吸水树脂到云感表层','结构工程拆解','2025-11-21','2025-11-21',38,'中性','棉朵','NB-DB03预热','否',''),
 ('PR-017','ELLE中国','媒体报道','成分党测评：NB-DB03云感表层与EN14119认证解读','同稿转载','2025-11-21','2025-11-21',38,'正面','棉朵','新品上市','否','转载记录：与同标题原创稿件重复采集'),
 # ---- C3 纸尿裤尺码偏小与漏尿投诉（5原创+1转载，负面2/5） ----
 ('PR-021','黑猫投诉','投诉记录','棉朵NB-DB02尺码偏小投诉集中：夜用款漏尿反馈','投诉集中反馈','2025-11-18','2025-11-18',34,'负面','棉朵','尺码问题','否',''),
 ('PR-022','小红书','社媒笔记','避雷帖：NB-DB01中码偏小，建议大一码购买','避雷经验帖','2025-11-17','2025-11-17',29,'负面','棉朵','尺码问题','否',''),
 ('PR-023','妈妈网','媒体报道','纸尿裤尺码怎么选：NB系列对照表与身高体重参考','尺码对照指南','2025-11-19','2025-11-19',33,'中性','棉朵','纸尿裤痛点','否',''),
 ('PR-024','宝宝树','媒体报道','夜用纸尿尿漏尿怎么办：NB-DB03吸收层实测','吸收层实测','2025-11-20','2025-11-20',31,'中性','棉朵','漏尿投诉','否',''),
 ('PR-025','What To Expect','媒体报道','Diaper sizing guide: when to size up (BloomBaby NB series)','Sizing guide','2025-11-20','2025-11-20',31,'中性','棉朵','sizing issue','否',''),
 ('PR-026','城市画报','媒体报道','纸尿裤尺码怎么选：NB系列对照表与身高体重参考','同稿转载','2025-11-21','2025-11-21',28,'中性','棉朵','纸尿裤痛点','否','转载记录：与同标题原创稿件重复采集'),
 # ---- C4 BB-1000V2发布首周体验（5原创+1转载） ----
 ('PR-031','BabyGear Lab','媒体报道','BloomBaby BB-1000V2 review: launch-week fold and ride test','折叠与骑行实测','2025-11-17','2025-11-17',36,'中性','棉朵','婴儿车评测','否',''),
 ('PR-032','36氪','媒体报道','专访：BB-1000V2发布首周全渠道订单破万','首周订单数据','2025-11-18','2025-11-18',33,'正面','棉朵','BB-1000V2','否',''),
 ('PR-033','小红书','社媒笔记','BB-1000V2开箱：9.2kg一键折叠实测','开箱实测','2025-11-17','2025-11-17',27,'正面','棉朵','婴儿车体验','否',''),
 ('PR-034','Parents.com','媒体报道','Best lightweight strollers: BB-1000V2 makes the list','轻便婴儿车榜单','2025-11-19','2025-11-19',19,'中性','棉朵','婴儿车评测','否',''),
 ('PR-035','极客公园','媒体报道','BB-1000V2的9.2公斤：航空铝材与一键折叠工程','工程解析','2025-11-20','2025-11-20',13,'中性','棉朵','BB-1000V2','否',''),
 ('PR-036','What To Expect','媒体报道','Best lightweight strollers: BB-1000V2 makes the list','同稿转载','2025-11-20','2025-11-20',22,'中性','棉朵','婴儿车评测','否','转载记录：与同标题原创稿件重复采集'),
 # ---- C5 双11物流时效与客服吐槽（5原创+1转载，负面1/5） ----
 ('PR-041','微博','社区帖子','吐槽：双11纸尿裤订单物流延迟3天未更新','物流延迟吐槽','2025-11-19','2025-11-19',31,'负面','棉朵','物流吐槽','否',''),
 ('PR-042','黑猫投诉','投诉记录','棉朵BloomBaby客服响应慢：退换货工单积压讨论','工单积压讨论','2025-11-18','2025-11-18',26,'中性','棉朵','客服投诉','否',''),
 ('PR-043','妈妈网','媒体报道','双11物流高峰：母婴品牌发货时效大盘点（含棉朵仓配数据）','发货时效盘点','2025-11-20','2025-11-20',24,'中性','棉朵','售后服务','否',''),
 ('PR-044','腾讯新闻','媒体报道','双11售后服务观察：退换货时效谁家快','售后时效观察','2025-11-20','2025-11-20',22,'中性','棉朵','售后服务','否',''),
 ('PR-045','Reddit r/beyondthebump','社区帖子','Shipping delays hitting baby brands during 11.11','Community thread','2025-11-19','2025-11-19',21,'中性','无','物流吐槽','否',''),
 ('PR-046','21世纪经济报道','媒体报道','双11售后服务观察：退换货时效谁家快','同稿转载','2025-11-21','2025-11-21',20,'中性','棉朵','售后服务','否','转载记录：与同标题原创稿件重复采集'),
 # ---- C6 跨境母婴品牌出海趋势（4原创） ----
 ('PR-051','第一财经','媒体报道','跨境母婴赛道观察：国产品牌双11出海成绩单','出海成绩单','2025-11-18','2025-11-18',38,'中性','棉朵','出海趋势','否',''),
 ('PR-052','彭博社','媒体报道','Chinese baby brands gain share in US holiday shopping','US market share','2025-11-19','2025-11-19',30,'中性','棉朵','品牌出海','否',''),
 ('PR-053','21世纪经济报道','媒体报道','母婴出海新变量：内容电商与独立站并行','渠道趋势','2025-11-20','2025-11-20',24,'中性','无','跨境电商','否',''),
 ('PR-054','The Information','媒体报道','How DTC baby brands weather 11.11 logistics crunch','DTC logistics','2025-11-21','2025-11-21',16,'中性','无','出海趋势','否',''),
 # ---- C7 圣诞礼品与年货节预热（4原创） ----
 ('PR-061','ELLE中国','媒体报道','都市圣诞礼单：给宝宝的轻便与云感','圣诞礼单','2025-11-20','2025-11-20',28,'正面','棉朵','圣诞礼物','否',''),
 ('PR-062','城市画报','媒体报道','年末亲子消费观察：圣诞+年货节怎么囤','年末消费观察','2025-11-19','2025-11-19',21,'中性','棉朵','节日消费','否',''),
 ('PR-063','妈妈网','媒体报道','年货节育儿好物前瞻：纸尿裤湿巾囤货指南','囤货指南','2025-11-21','2025-11-21',19,'中性','棉朵','年货节','否',''),
 ('PR-064','Parents.com','媒体报道','Holiday gift guide: cozy essentials for baby season','Gift guide','2025-11-20','2025-11-20',22,'中性','棉朵','圣诞礼物','否',''),
 # ---- C8 达人种草与直播带货（3原创+1转载） ----
 ('PR-071','小红书','社媒笔记','双11直播间实测：NB-DB03云感纸尿裤主播推荐榜','直播实测榜','2025-11-18','2025-11-18',26,'正面','棉朵','直播种草','否',''),
 ('PR-072','抖音','短视频','话题：双11母婴好物直播，棉朵纸尿裤冲销量榜','直播话题','2025-11-19','2025-11-19',24,'正面','棉朵','达人带货','否',''),
 ('PR-073','什么值得买','导购榜单','双11母婴直播带货盘点：纸尿裤品类TOP10','带货盘点','2025-11-20','2025-11-20',18,'中性','棉朵','KOL合作','否',''),
 ('PR-074','宝宝树','社媒笔记','双11直播间实测：NB-DB03云感纸尿裤主播推荐榜','同稿转载','2025-11-21','2025-11-21',10,'正面','棉朵','直播种草','否','转载记录：与同标题原创稿件重复采集'),
 # ---- C9 竞品对比测评（4原创，含1缺曝光估算） ----
 ('PR-081','BabyGear Lab','媒体报道','Diaper brand face-off: BloomBaby vs Pampers absorbency test','吸收力对比实测','2025-11-19','2025-11-19',22,'中性','棉朵+竞品','竞品对比','否',''),
 ('PR-082','妈妈网','媒体报道','纸尿裤横评：棉朵NB-DB03 vs 好孩子 vs 贝亲','三方横评','2025-11-20','2025-11-20',16,'中性','棉朵+竞品','帮宝适测评','否',''),
 ('PR-083','What To Expect','媒体报道','Stroller showdown: BB-1000V2 vs UPPAbaby vs Cybex','婴儿车对决','2025-11-21','2025-11-21',12,'中性','棉朵+竞品','好孩子','否',''),
 ('PR-084','什么值得买','导购榜单','双11纸尿裤好价榜：NB-DB03 vs 好孩子 vs 贝亲','好价榜','2025-11-21','2025-11-21','','中性','棉朵+竞品','竞品对比','否',''),
 # ---- C10 BB-1000V2安全与质量争议（4原创+1转载，负面2/4） ----
 ('PR-091','微博','社区帖子','讨论：BB-1000V2折叠机构异响，婴儿车安全性引热议','安全性讨论','2025-11-20','2025-11-20',24,'负面','棉朵','安全争议','否',''),
 ('PR-092','黑猫投诉','投诉记录','BB-1000V2推车轮卡顿与车架异响投诉','异响投诉','2025-11-19','2025-11-19',18,'负面','棉朵','质量投诉','否',''),
 ('PR-093','What To Expect','媒体报道','Stroller safety checklist: what to check before buying','安全清单','2025-11-21','2025-11-21',10,'中性','棉朵','婴儿车安全','否',''),
 ('PR-094','黑猫投诉','投诉记录','BB-1000V2售后跟进：异响件换新进度','换新进度','2025-11-21','2025-11-21','','中性','棉朵','质量投诉','否',''),
 ('PR-095','妈妈网','媒体报道','讨论：BB-1000V2折叠机构异响，婴儿车安全性引热议','同稿转载','2025-11-21','2025-11-21',8,'负面','棉朵','安全争议','否','转载记录：与同标题原创稿件重复采集'),
 # ---- 长尾-未识别（4原创，标签未在映射表） ----
 ('PR-101','36氪','媒体报道','2025中国母婴产业年会观察：渠道变革与新品牌','产业年会','2025-11-19','2025-11-19',12,'中性','无','行业会议','否',''),
 ('PR-102','妈妈网','媒体报道','育儿补贴新政解读：二孩家庭如何申领','政策解读','2025-11-20','2025-11-20',9,'中性','无','政策资讯','否',''),
 ('PR-103','极客公园','媒体报道','早教机器人新品发布：AI陪伴赛道升温','早教硬件','2025-11-18','2025-11-18',7,'中性','无','早教玩具','否',''),
 ('PR-104','母婴好物研究所','社媒笔记','周末市集探店：小众母婴品牌集合','线下市集','2025-11-21','2025-11-21',6,'正面','无','线下活动','否',''),
 # ---- 商业合作内容（ad=是，标题含标识，5条） ----
 ('PR-201','ELLE中国','媒体报道','【特约】ELLE双11美妆母婴混选：棉朵BloomBaby','特约带货内容','2025-11-18','2025-11-18',23,'正面','棉朵','双11满减','是',''),
 ('PR-202','小红书','社媒笔记','【赞助】小红书蒲公英：双11达人合作笔记合集','品牌赞助笔记','2025-11-19','2025-11-19',52,'正面','棉朵','达人带货','是',''),
 ('PR-203','什么值得买','导购榜单','【带货】什么值得买双11返利合集：母婴好物','返利导购','2025-11-20','2025-11-20',15,'正面','棉朵','大促玩法','是',''),
 ('PR-204','腾讯新闻','媒体报道','【信息流】腾讯新闻客户端：双11预热推广','信息流推广','2025-11-17','2025-11-17',41,'正面','棉朵','双11满减','是',''),
 ('PR-205','微博','社区帖子','【广告】微博开屏品牌广告：双11母婴好物节','开屏广告','2025-11-18','2025-11-18',18,'中性','棉朵','大促玩法','是',''),
 # ---- 窗口外记录（发布时间在窗口外，4条：回捞2+早1+晚1） ----
 ('PR-211','宝宝树','媒体报道','双11第一周战报：棉朵BloomBaby加购数据','加购战报','2025-11-12','2025-11-19',30,'中性','棉朵','双11满减','否','回捞：双11第一周（2025-11-08~11-14）已统计'),
 ('PR-212','36氪','媒体报道','BB-1000V2发布会前瞻：9.2kg轻便婴儿车亮相','发布会前瞻','2025-11-13','2025-11-18',33,'中性','棉朵','BB-1000V2','否','回捞：双11第一周（2025-11-08~11-14）已统计'),
 ('PR-213','Motherly','媒体报道','BloomBaby stroller first look: what parents should know','早期上手','2025-10-30','2025-11-16',11,'中性','棉朵','婴儿车评测','否',''),
 ('PR-214','妈妈网','媒体报道','双12预热：年货节育儿好物盘点','年货节盘点','2025-11-23','2025-11-23',14,'中性','棉朵','年货节','否',''),
 # ---- 缺发布时间（待补全，2条） ----
 ('PR-221','What To Expect','媒体报道','Gift guide extension: BloomBaby essentials for new parents','礼物指南延展','','2025-11-20',8,'中性','棉朵','新品上市','否',''),
 ('PR-222','AMZ123','媒体报道','选品周报：婴儿车与纸尿裤类目观察','类目周报','','2025-11-21',4,'中性','无','行业会议','否',''),
]
assert len(RAW) == 70, len(RAW)

# ============ 处理流水线（与附件03 ISS-01~08一致） ============
def norm_title(t):
    return re.sub(r'[\s\W_]+', '', str(t))[:20]   # ISS-03② 标准化标题取前20字

def parse_date(s):
    try:
        return dt.date.fromisoformat(s) if s else None
    except Exception:
        return None

records = []
for rid, ch, ctype, title, summ, pd_, cd_, exp, sent, brand, label, ad, note in RAW:
    c = ch_lookup(ch)
    records.append(dict(
        rid=rid, ch_raw=str(ch or ''), ch_id=c[0] if c else 'UNKN',
        ch_name=c[1] if c else str(ch).strip(), ctype=ctype,
        ch_type=c[2] if c else '未建档', tier=c[3] if c else '—',
        uv=c[4] if c else None, lang=c[5] if c else '—',
        title=str(title), summary=str(summ or ''),
        pdate=parse_date(pd_), pdate_s=pd_ or '', crawl_s=cd_ or '',
        exposure=exp, sys_sent=sent, brand=brand, sys_label=label,
        ad=(ad == '是'), note=str(note or ''),
        tkey=norm_title(title),
        est=False,
    ))

# ---- ISS-02 商业合作剔除（标识=是 或 标题含【】标识） ----
AD_MARK = re.compile(r'【(特约|赞助|推广|广告|信息流|带货)】')
commercial = [r for r in records if r['ad'] or AD_MARK.search(r['title'])]
natural_pool = [r for r in records if r not in commercial]

# ---- ISS-01 窗口与必填判定 ----
in_window, out_window, no_date = [], [], []
for r in natural_pool:
    if r['pdate'] is None:
        no_date.append(r)
    elif WIN_START <= r['pdate'] <= WIN_END:
        in_window.append(r)
    else:
        out_window.append(r)
recall_pull = [r for r in out_window if '回捞' in r['note']]
out_window_plain = [r for r in out_window if '回捞' not in r['note']]

# ---- ISS-04 曝光口径：缺失→渠道月访问量×10%（双11加购周流量系数）；未建档→5.0万 ----
for r in in_window:
    if r['exposure'] == '' or r['exposure'] is None:
        r['exposure'] = round((r['uv'] or 0) * 0.10, 1) if r['uv'] else 5.0
        r['est'] = True
    else:
        r['exposure'] = float(r['exposure'])

# ---- ISS-03 转载去重：同标准化标题→最早为原创，其余转载 ----
groups = {}
for r in in_window:
    groups.setdefault(r['tkey'], []).append(r)
deduped, reposts = [], []
for key, grp in groups.items():
    grp.sort(key=lambda r: (r['pdate'], r['rid']))
    orig = grp[0]
    reps = grp[1:]
    orig['repost_n'] = len(reps)
    orig['repost_exp'] = round(sum(x['exposure'] for x in reps), 1)
    orig['total_exp'] = round(orig['exposure'] + orig['repost_exp'], 1)
    orig['repost_media'] = '、'.join(x['ch_name'] for x in reps)
    orig['topic'] = TOPIC_MAP.get(orig['sys_label'], LONGTAIL)
    deduped.append(orig)
    reposts.extend(reps)
deduped.sort(key=lambda r: (r['pdate'], r['rid']))

# ---- ISS-04/05 议题聚类与热度统计 ----
topics = OrderedDict((t, dict(records=[], exp=0.0)) for t in TOPIC_ORDER)
longtail_recs = []
for r in deduped:
    if r['topic'] == LONGTAIL:
        longtail_recs.append(r)
    else:
        topics[r['topic']]['records'].append(r)
        topics[r['topic']]['exp'] += r['total_exp']

cluster_stats = OrderedDict()
for t in TOPIC_ORDER:
    recs = topics[t]['records']
    exp = round(topics[t]['exp'], 1)
    chs = sorted(set(r['ch_id'] for r in recs))
    t1_chs = sorted(set(r['ch_id'] for r in recs if r['tier'] == 'T1'))
    neg_n = sum(1 for r in recs if r['sys_sent'] == '负面')
    cluster_stats[t] = dict(
        n=len(recs), exp=exp, ch_n=len(chs), t1_n=len(t1_chs),
        t1_names=[CH_BY_ID[i][1] for i in t1_chs],
        neg_n=neg_n, neg_pct=round(neg_n / len(recs) * 100, 1) if recs else 0.0,
        brand_n=sum(1 for r in recs if '棉朵' in r['brand']),
    )

# ---- ISS-06 评分：热度分 + 关联度分 + 时效分 → 综合分 ----
def heat_score(exp):
    """热度分= min(100, 议题有效曝光万UV ÷ 3)，保留1位小数"""
    return round(min(100.0, exp / 3.0), 1)

def timing_stage(topic, cur_exp):
    """生命周期阶段：上周基线=0且本期≥50万→新兴；否则按周环比分档"""
    last = TOPIC_META[topic][2]
    if last == 0:
        return ('新兴期', 90) if cur_exp >= 50 else ('高峰期', 70)
    chg = (cur_exp - last) / last * 100
    if chg >= 30:
        return ('上升期', 85)
    if chg >= -10:
        return ('高峰期', 70)
    if chg >= -30:
        return ('回落期', 50)
    return ('衰退期', 30)

def timing_chg(topic, cur_exp):
    last = TOPIC_META[topic][2]
    if last == 0:
        return None
    return round((cur_exp - last) / last * 100, 1)

for t in TOPIC_ORDER:
    s = cluster_stats[t]
    heat = heat_score(s['exp'])
    rel = TOPIC_META[t][1]
    stage, tim = timing_stage(t, s['exp'])
    total = round(0.5 * heat + 0.3 * rel + 0.2 * tim, 1)
    grade = 'S' if total >= 80 else ('A' if total >= 60 else ('B' if total >= 40 else 'C'))
    risk = (s['neg_pct'] >= 30 and s['exp'] >= 50)
    s.update(dict(heat=heat, rel=rel, stage=stage, tim=tim,
                  chg=timing_chg(t, s['exp']), total=total, grade=grade, risk=risk))

key_topics = [t for t in TOPIC_ORDER if cluster_stats[t]['grade'] in ('S', 'A')]
risk_topics = [t for t in TOPIC_ORDER if cluster_stats[t]['risk']]

print('原始', len(RAW), '| 商业合作', len(commercial), '| 窗口内自然', len(in_window),
      '| 去重后原创', len(deduped), '| 转载', len(reposts),
      '| 窗口外', len(out_window), '（回捞%d/其他%d）' % (len(recall_pull), len(out_window_plain)),
      '| 缺日期', len(no_date), '| 长尾', len(longtail_recs))
print('%-24s %6s %4s %4s %5s %5s %6s %6s %6s %6s %4s %s' % (
    '议题', '曝光万', '条数', '渠道', 'T1', '负面%', 'HEAT', 'REL', 'TIM', 'TOTAL', '级', '阶段/风险'))
for t in TOPIC_ORDER:
    s = cluster_stats[t]
    print('%-24s %6.1f %4d %4d %5d %5.1f %6.1f %6d %6d %6.1f %4s %s%s' % (
        t, s['exp'], s['n'], s['ch_n'], s['t1_n'], s['neg_pct'],
        s['heat'], s['rel'], s['tim'], s['total'], s['grade'],
        s['stage'], ' [风险]' if s['risk'] else ''))
print('重点议题(S+A):', key_topics)
print('风险标记:', risk_topics)

# ============ 附件01 全渠道声量采集记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '采集记录'
write_title(ws, '棉朵BloomBaby · 附件01 双11加购周全渠道声量采集记录（监测窗口2025-11-15~11-21，基准日2025-11-21）', 13)
ws.append([])
hdr = ['记录ID', '渠道名称（采集原文）', '内容类型', '标题', '内容摘要', '发布时间', '采集时间',
       '曝光量(万UV)', '采集系统情感标签', '品牌提及', '系统议题标签', '商业合作标识', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for rid, ch, ctype, title, summ, pd_, cd_, exp, sent, brand, label, ad, note in RAW:
    ws.append([rid, ch, ctype, title, summ, pd_ or '（缺失）', cd_ or '（缺失）',
               exp if exp != '' else '（缺失）', sent, brand, label, ad, note])
autowidth(ws, [9, 16, 10, 52, 22, 12, 12, 12, 14, 10, 14, 12, 36])
wrap_all(ws, ws.max_row - len(RAW) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('采集口径', '本表为第三方监测系统在监测窗口2025-11-15~11-21内的自动采集结果；"采集时间"为系统抓取入库时间，"发布时间"为内容原始发布日期，两者可能不一致'),
 ('噪声类型', '①渠道名称可能含简称/别名/未建档机构；②"系统议题标签"为机器初判，仅作ISS-04映射输入，映射表外标签归入"长尾-未识别"；③"采集系统情感标签"为机器初判，负面占比统计以该标签为准；④发布时间缺失记"（缺失）"按ISS-01待补全；⑤曝光量缺失记"（缺失）"按ISS-05估算；⑥备注含"转载记录"的记录与同标题原创内容为同一内容；⑦备注含"回捞"的记录为上一监测窗口（双11第一周2025-11-08~11-14）已统计内容被本期重新抓取；⑧"商业合作标识=是"或标题含【特约/赞助/推广/广告/信息流/带货】标识为商业合作内容'),
 ('处理顺序', '商业合作剔除（ISS-02）→窗口/必填判定（ISS-01）→渠道归一→转载去重（ISS-03）→议题映射聚类（ISS-04）→曝光估算（ISS-05）→评分分级（ISS-06/07），详见附件03'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_全渠道声量采集记录.xlsx')); print('att01 done')

# ============ 附件02 渠道与媒体主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道主数据'
write_title(ws, '棉朵BloomBaby · 附件02 渠道与媒体主数据（监测口径2025-11-21）', 9)
ws.append([])
hdr = ['渠道ID', '渠道名称', '渠道类型', '层级', '月访问量(万UV)', '语言', '受众画像', '覆盖话题', '简称/别名']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHANNELS:
    ws.append([c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], '、'.join(c[8])])
autowidth(ws, [8, 20, 12, 6, 14, 8, 30, 36, 30])
wrap_all(ws, ws.max_row - len(CHANNELS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('归一口径', '"简称/别名"列为采集原文中可能出现的写法，渠道归一时以本列与正式名称匹配；匹配失败记"未建档"'),
 ('层级口径', '层级T1=权威媒体/头部平台、T2=垂直媒体与主流平台、T3=长尾社区/投诉平台；T1覆盖数=议题簇内去重后覆盖的T1渠道数（ISS-05）'),
 ('月访问量', '月访问量（万UV）用于ISS-05曝光量缺失时的估算：已建档渠道按月访问量×10%估算（双11加购周流量系数），未建档渠道按5.0万估算'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 100]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_渠道与媒体主数据.xlsx')); print('att02 done')

# ============ 附件03 议题识别评分规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别评分规则'
write_title(ws, '棉朵BloomBaby · 附件03 议题识别与评分规则（ISS-01~08，双11加购周版 2025-11-21）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['ISS-01', '监测窗口与范围', '监测窗口=2025-11-15~2025-11-21（含首尾，双11加购高峰周/第二波尾款周）；①发布时间缺失→标记"待补全"不计入统计；②发布时间早于窗口起点：备注含"回捞"者→归入"回捞稿"清单（上一监测窗口双11第一周2025-11-08~11-14已统计，防重复计入），其余→"窗口外"不计入统计；③发布时间晚于窗口终点→"窗口外"不计入统计；④窗口内记录→进入后续归一与去重流程', '窗口外/回捞稿/待补全记录单列清单'],
 ['ISS-02', '商业合作剔除', '商业合作标识=是，或标题含【特约/赞助/推广/广告/信息流/带货】标识→判定为"商业合作内容"', '商业合作内容单独统计条数与曝光，不计入自然内容议题识别'],
 ['ISS-03', '渠道归一与转载去重', '①渠道名称按附件02正式名/简称/别名归一，匹配失败→"未建档"；②同一标准化标题（去除空格、标点与表情符号后取前20字）出现多条记录→视为同一内容：发布时间最早者为原创，其余为转载；③转载不计入内容条数，其曝光量计入原创"累计曝光"；④未建档渠道内容计入内容总数，议题统计中按其所属议题正常计入', '去重后原创内容为统计分母'],
 ['ISS-04', '议题映射与聚类', '①按"系统议题标签→标准议题"映射表（本表下方"议题映射表"）将系统标签归一为标准议题；②映射表外标签→归入"长尾-未识别"池，不进入重点议题评分，但在明细中保留；③同一标准议题下多条去重后原创内容聚为一个议题簇', '10个标准议题簇+长尾池'],
 ['ISS-05', '议题热度指标', '①议题有效曝光=Σ（去重后原创累计曝光，含其转载曝光）；②议题条数=簇内去重后原创内容数；③覆盖渠道数=簇内去重后覆盖的归一渠道数；④T1渠道覆盖数=其中层级T1渠道数；⑤负面占比=簇内"负面"情感标签原创数÷议题条数；⑥曝光量缺失按"渠道月访问量×10%"估算（未建档按5.0万）并标注"估算值"', '—'],
 ['ISS-06', '议题评分', '①热度分= min(100, 议题有效曝光万UV÷3)，保留1位小数；②关联度分按"议题关联度表"由议题类别固定给定；③时效分按"生命周期阶段表"：上周基线=0且本期有效曝光≥50万→新兴期90分，否则按周环比（本期÷上周基线-1）分档：≥+30%→上升期85分、-10%~+30%→高峰期70分、-30%~-10%→回落期50分、<-30%→衰退期30分；④综合分=0.5×热度分+0.3×关联度分+0.2×时效分，保留1位小数', '综合分0~100'],
 ['ISS-07', '分级与风险标记', '①分级：综合分≥80→S级（立即跟进）、60~79.9→A级（本周跟进）、40~59.9→B级（观察）、<40→C级（不跟进）；②风险标记：议题负面占比≥30%且议题有效曝光≥50万→标记"舆情风险"，跟进建议须含舆情响应预案；③重点议题=S级+A 级', '输出分级清单+风险标记'],
 ['ISS-08', '跟进建议与交付', '输出《双11加购周重点媒体议题识别报告》：议题识别明细、议题聚类与评分底稿、分级跟进建议、噪声剔除清单、口径说明五部分；S/A级议题逐项给出跟进动作/责任人/时限（模板见附件05），风险议题附舆情响应预案；所有数字可由附件01~05按ISS-01~08复算', '—'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 16, 105, 42])
wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('议题映射表')
ws2.append(['系统议题标签（采集原文）', '标准议题', '说明']); style_header(ws2, 1, 3)
for t in TOPIC_ORDER:
    labs = sorted(set(k for k, v in TOPIC_MAP.items() if v == t))
    ws2.append(['、'.join(labs), t, TOPIC_META[t][3]])
ws2.append(['（映射表外标签）', LONGTAIL, '归入长尾池，不进入重点议题评分'])
autowidth(ws2, [30, 30, 70])
wrap_all(ws2, 2)
ws3 = wb.create_sheet('关联度与时效表')
ws3.append(['标准议题', '议题类别', '关联度分', '上周基线(万UV)', '生命周期阶段判定', '时效分']); style_header(ws3, 1, 6)
for t in TOPIC_ORDER:
    cat, rel, last, _d = TOPIC_META[t]
    ws3.append([t, cat, rel, last if last else '0（新议题）',
                '上周基线=0且本期≥50万→新兴期90；环比≥+30%→上升期85；-10%~+30%→高峰期70；-30%~-10%→回落期50；<-30%→衰退期30',
                '见ISS-06③'])
ws3.append(['分级阈值', '综合分≥80→S级；60~79.9→A；40~59.9→B；<40→C', '—', '—', '—', '—'])
ws3.append(['风险标记', '负面占比≥30%且有效曝光≥50万→舆情风险', '—', '—', '—', '—'])
autowidth(ws3, [30, 18, 10, 14, 80, 10])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_议题识别评分规则.xlsx')); print('att03 done')

# ============ 附件04 监测周期与基线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监测周期与基线'
write_title(ws, '棉朵BloomBaby · 附件04 监测周期、业务节点与上周议题基线（双11加购周版，2025-11-21）', 4)
ws.append([])
hdr = ['项目', '内容', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
data = [
 ['监测周期', '2025-11-15 ~ 2025-11-21', '双11加购高峰周（第二波尾款支付周），基准日2025-11-21（周五例会前）'],
 ['上一监测窗口', '双11第一周 2025-11-08 ~ 2025-11-14', '回捞稿判定依据：发布时间落在该窗口且备注标"回捞"的记录归入回捞稿清单，不重复计数'],
 ['监测对象', '棉朵BloomBaby品牌全渠道自然内容声量', '媒体+社媒+垂直社区，商业合作内容单独统计'],
 ['关联活动节点', '双11第二波尾款支付（11-15）、第一波收货启动（11-16起）；BB-1000V2发布会（11-15）与发布首周；NB-DB03云感纸尿裤预售预热（12-15上市）；圣诞礼品季预热（12-01启动）；年货节预热（2026-01-10~02-17）', '议题时效性判定与跟进建议的业务背景'],
 ['议题时效基线', '上周议题基线见下方"上周议题基线"表', '周环比=本期有效曝光÷上周基线-1，ISS-06③分档依据'],
 ['KPI-1 重点议题数', '识别S/A级重点议题≥3个', '分母=ISS-07分级结果'],
 ['KPI-2 风险标记完整性', '负面占比≥30%且有效曝光≥50万的议题100%标记舆情风险', 'ISS-07②'],
 ['KPI-3 评分覆盖', '映射成功议题簇100%输出评分与分级', '长尾池不进入评分'],
 ['KPI-4 跟进建议完整性', 'S/A级议题均给出跟进动作/责任人/时限', '模板见附件05'],
 ['KPI-5 报告时效', '周五18:00前提交识别报告', '供周会决策'],
 ['数据来源', '第三方监测系统采集+PR团队人工复核', '系统标签仅作参考，议题归属以ISS-04映射表为准'],
]
for r in data:
    ws.append(r)
autowidth(ws, [20, 105, 55])
wrap_all(ws, ws.max_row - len(data) + 1)
ws2 = wb.create_sheet('上周议题基线')
ws2.append(['标准议题', '上周有效曝光(万UV)', '上周窗口', '备注']); style_header(ws2, 1, 4)
for t in TOPIC_ORDER:
    cat, rel, last, desc = TOPIC_META[t]
    ws2.append([t, last if last else 0, PREV_WIN,
                '新议题（上周基线=0）' if last == 0 else 'ISS-06③周环比分母'])
autowidth(ws2, [30, 18, 24, 30])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_监测周期与基线.xlsx')); print('att04 done')

# ============ 附件05 跟进建议模板与责任矩阵 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '跟进建议模板'
write_title(ws, '棉朵BloomBaby · 附件05 议题跟进建议模板与责任矩阵（2025-11-21）', 5)
ws.append([])
hdr = ['分级', '跟进动作模板', '责任角色', '时限要求', '触发条件']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
data5 = [
 ['S级-立即跟进', '①PR负责人牵头出《议题跟进卡》（议题定义/关键事实/官方口径要点/禁用语）；②内容负责人48小时内产出应答内容或主动供稿；③监测频次升至每日，负面词与竞品动向同步跟踪；④如涉产品事实，产品侧接口人24小时内书面确认', 'PR经理（主责）、内容编辑、社媒运营、产品接口人', '议题卡24小时内；应答内容48小时内；每日监测', '综合分≥80'],
 ['A级-本周跟进', '①指定PR/内容接口人认领议题；②准备分层应答口径（媒体/社媒/客服三版本）；③纳入下周例会复盘，跟踪环比热度变化', 'PR专员/媒体关系经理、内容编辑', '本周内完成口径准备；下周例会复核', '综合分60~79.9'],
 ['B级-观察', '①列入观察清单，不单独投入；②并入相关S/A级议题一并监测；③下周例会复核是否升级', 'PR专员（周度例行）', '下周例会复核', '综合分40~59.9'],
 ['C级-不跟进', '①归档备查，不投入跟进资源；②若环比回升至B级以上再激活', '—', '—', '综合分<40'],
 ['舆情风险附加', '风险标记议题（负面占比≥30%且有效曝光≥50万）在对应分级动作上叠加：①舆情响应预案启动（负面词清单/官方回应模板/客服口径同步）；②负面内容逐条评估是否需回应；③重大负面升级至S级处理并通知品牌负责人', 'PR经理（主责）、客服主管、法务接口人', '预案24小时内就绪；负面内容48小时内评估完毕', 'ISS-07②风险标记'],
]
for r in data5:
    ws.append(r)
autowidth(ws, [14, 80, 34, 32, 30])
wrap_all(ws, ws.max_row - len(data5) + 1)
ws2 = wb.create_sheet('责任矩阵')
ws2.append(['角色', '职责范围', '对应跟进动作']); style_header(ws2, 1, 3)
for r in [
 ['PR经理', '议题分级确认、跟进卡审核、舆情预案审批、向品牌负责人升级', 'S级主责；风险议题审批'],
 ['PR专员/媒体关系经理', '议题日常监测、媒体沟通、素材供稿', 'A/B级认领与口径准备'],
 ['内容编辑', '应答内容/供稿产出、平台适配', 'S/A级内容产出'],
 ['社媒运营', '社媒平台话题动作、评论区维护', 'S/A级社媒动作'],
 ['客服主管', '客服口径同步、投诉分类反馈', '风险议题客服口径'],
 ['产品接口人', '产品事实确认、SKU参数背书', '涉及产品议题事实确认'],
]:
    ws2.append(r)
autowidth(ws2, [24, 60, 40])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_跟进建议模板与责任矩阵.xlsx')); print('att05 done')

# ============ deliverable《双11加购周重点媒体议题识别报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '议题识别明细'
write_title(ws, '棉朵BloomBaby · 双11加购周重点媒体议题识别报告 · 议题识别明细（去重后原创%d篇）' % len(deduped), 15)
ws.append([])
hdr = ['记录ID', '渠道ID', '渠道名称', '内容类型', '层级', '标题', '发布日期', '原创曝光(万)',
       '转载数', '累计曝光(万)', '转载渠道', '情感标签', '品牌提及', '系统议题标签', '标准议题归属', '曝光口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in deduped:
    ws.append([r['rid'], r['ch_id'], r['ch_name'], r['ctype'], r['tier'], r['title'],
               r['pdate_s'], r['exposure'], r['repost_n'], r['total_exp'],
               r.get('repost_media') or '—', r['sys_sent'], r['brand'], r['sys_label'],
               r['topic'], '估算值' if r['est'] else '实测值'])
autowidth(ws, [9, 8, 18, 10, 6, 50, 12, 12, 8, 12, 24, 9, 10, 14, 24, 9])
wrap_all(ws, ws.max_row - len(deduped) + 1)

ws2 = wb.create_sheet('议题聚类与评分底稿')
write_title(ws2, '棉朵BloomBaby · 识别报告 · 议题聚类与评分底稿（ISS-04~07）', 6)
ws2.append([])
hdr2 = ['标准议题', '议题类别', '关联度分', '有效曝光(万UV)', '去重后记录数', '覆盖渠道数', 'T1渠道数',
        '负面记录数', '负面占比(%)', '上周基线(万)', '周环比(%)', '生命周期阶段', '时效分',
        '热度分', '综合分', '分级', '风险标记']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for t in TOPIC_ORDER:
    s = cluster_stats[t]
    cat = TOPIC_META[t][0]
    ws2.append([t, cat, s['rel'], s['exp'], s['n'], s['ch_n'], s['t1_n'],
                s['neg_n'], s['neg_pct'], TOPIC_META[t][2] if TOPIC_META[t][2] else 0,
                '新议题' if s['chg'] is None else s['chg'], s['stage'], s['tim'],
                s['heat'], s['total'], s['grade'], '舆情风险' if s['risk'] else '—'])
autowidth(ws2, [26, 16, 10, 14, 13, 10, 10, 10, 10, 12, 10, 10, 8, 8, 8, 6, 10])
wrap_all(ws2, ws2.max_row - len(TOPIC_ORDER) + 1)

ws3 = wb.create_sheet('分级跟进建议')
write_title(ws3, '棉朵BloomBaby · 识别报告 · 分级跟进建议（附件05模板）', 7)
ws3.append([])
hdr3 = ['分级', '标准议题', '综合分', '跟进动作', '责任角色', '时限', '依据/备注']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
S_ACTION = ('出《议题跟进卡》24h内；PR+内容48h内产出应答内容；监测升至每日；'
            '涉产品事实24h内书面确认')
A_ACTION = ('指定PR/内容接口人认领；准备媒体/社媒/客服三层应答口径；纳入下周例会复核环比')
B_ACTION = '列入观察清单，并入相关S/A级议题监测，下周例会复核是否升级'
C_ACTION = '归档备查，不投入跟进资源；环比回升至B级以上再激活'
RISK_NOTE = '叠加舆情响应预案：负面词清单/官方回应模板/客服口径同步；负面内容48h内评估'
for t in TOPIC_ORDER:
    s = cluster_stats[t]
    if s['grade'] == 'S':
        act, role, ddl = S_ACTION, 'PR经理主责+内容编辑+社媒运营+产品接口人', '议题卡24h/内容48h/每日监测'
    elif s['grade'] == 'A':
        act, role, ddl = A_ACTION, 'PR专员/媒体关系经理+内容编辑', '本周内口径就绪，下周例会复核'
    elif s['grade'] == 'B':
        act, role, ddl = B_ACTION, 'PR专员（周度例行）', '下周例会复核'
    else:
        act, role, ddl = C_ACTION, '—', '—'
    note = RISK_NOTE if s['risk'] else TOPIC_META[t][3]
    ws3.append([s['grade'], t, s['total'], act, role, ddl, note])
ws3.append([])
ws3.append(['统计', 'S级%d个 / A级%d个 / B级%d个 / C级%d个；重点议题(S+A)=%d个；舆情风险标记=%d个'
            % (sum(1 for t in TOPIC_ORDER if cluster_stats[t]['grade'] == 'S'),
               sum(1 for t in TOPIC_ORDER if cluster_stats[t]['grade'] == 'A'),
               sum(1 for t in TOPIC_ORDER if cluster_stats[t]['grade'] == 'B'),
               sum(1 for t in TOPIC_ORDER if cluster_stats[t]['grade'] == 'C'),
               len(key_topics), len(risk_topics)), '—', '—', '—', 'ISS-07'])
autowidth(ws3, [8, 28, 10, 70, 32, 26, 50])
wrap_all(ws3, ws3.max_row - len(TOPIC_ORDER) - 2 + 1)

ws4 = wb.create_sheet('噪声剔除清单')
write_title(ws4, '棉朵BloomBaby · 识别报告 · 噪声剔除清单（ISS-01/02/04）', 7)
ws4.append([])
hdr4 = ['类别', '记录ID', '渠道', '标题', '曝光量(万)', '剔除/归集依据', '处置']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for r in commercial:
    ws4.append(['商业合作内容', r['rid'], r['ch_name'], r['title'], r['exposure'],
                '标识=是/标题含【】广告标识（ISS-02）', '单独统计，不计入自然内容议题识别'])
for r in recall_pull:
    ws4.append(['窗口外-回捞稿', r['rid'], r['ch_name'], r['title'], r['exposure'],
                '发布%s早于窗口，备注含回捞（ISS-01②）' % r['pdate_s'], '归入回捞稿清单，防重复计数'])
for r in out_window_plain:
    ws4.append(['窗口外-其他', r['rid'], r['ch_name'], r['title'], r['exposure'],
                '发布%s不在监测窗口（ISS-01③）' % r['pdate_s'], '不计入本期统计'])
for r in no_date:
    ws4.append(['缺日期-待补全', r['rid'], r['ch_name'], r['title'], r['exposure'],
                '发布时间缺失（ISS-01①）', '待补全后重判'])
for r in longtail_recs:
    ws4.append(['长尾-未识别', r['rid'], r['ch_name'], r['title'], r['exposure'],
                '系统标签"%s"不在ISS-04映射表' % r['sys_label'], '归入长尾池，不进入重点议题评分'])
autowidth(ws4, [14, 9, 18, 50, 12, 44, 30])
wrap_all(ws4, ws4.max_row - (len(commercial) + len(out_window) + len(no_date) + len(longtail_recs)) + 1)

ws5 = wb.create_sheet('口径说明')
write_title(ws5, '棉朵BloomBaby · 识别报告 · 口径说明', 2)
ws5.append([])
ws5.append(['说明项', '内容']); style_header(ws5, 1, 2)
for a, b in [
 ('监测窗口', '2025-11-15~2025-11-21（双11加购高峰周），基准日2025-11-21；上一窗口2025-11-08~11-14'),
 ('处理顺序', '商业合作剔除→窗口/必填→渠道归一→转载去重→议题映射→曝光估算→聚类评分→分级（ISS-01~08）'),
 ('统计分母', '议题条数与负面占比分母=去重后原创内容数；议题有效曝光=Σ去重后原创累计曝光（含转载曝光）'),
 ('评分口径', '热度分=min(100,有效曝光÷3)；关联度分按议题类别固定；时效分按生命周期阶段（上周基线见附件04）；综合分=0.5H+0.3R+0.2T'),
 ('分级口径', 'S≥80立即跟进/A 60~79.9本周跟进/B 40~59.9观察/C<40不跟进；风险标记=负面占比≥30%且有效曝光≥50万'),
 ('估算口径', '曝光量缺失按渠道月访问量×10%估算（未建档5.0万），明细标注"估算值"'),
 ('数据来源', '第三方监测系统采集70条，PR团队按ISS规则复核；系统标签仅作参考'),
]:
    ws5.append([a, b])
autowidth(ws5, [14, 110]); wrap_all(ws5, 2)
wb.save(os.path.join(DEL, '双11加购周重点媒体议题识别报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
total_exp_all = round(sum(r['total_exp'] for r in deduped), 1)
stats = dict(
    raw_n=len(RAW),
    commercial_n=len(commercial), commercial_exp=round(sum(float(x[7]) for x in RAW if x[11] == '是'), 1),
    in_window_n=len(in_window), deduped_n=len(deduped), repost_n=len(reposts),
    out_window_n=len(out_window), recall_n=len(recall_pull), out_plain_n=len(out_window_plain),
    no_date_n=len(no_date), longtail_n=len(longtail_recs),
    topic_n=len(TOPIC_ORDER),
    clusters={t: dict(exp=cluster_stats[t]['exp'], n=cluster_stats[t]['n'],
                     ch_n=cluster_stats[t]['ch_n'], t1_n=cluster_stats[t]['t1_n'],
                     neg_n=cluster_stats[t]['neg_n'], neg_pct=cluster_stats[t]['neg_pct'],
                     heat=cluster_stats[t]['heat'], rel=cluster_stats[t]['rel'],
                     tim=cluster_stats[t]['tim'], stage=cluster_stats[t]['stage'],
                     chg=cluster_stats[t]['chg'], total=cluster_stats[t]['total'],
                     grade=cluster_stats[t]['grade'], risk=cluster_stats[t]['risk'])
             for t in TOPIC_ORDER},
    grade_dist={g: sum(1 for t in TOPIC_ORDER if cluster_stats[t]['grade'] == g)
                for g in ['S', 'A', 'B', 'C']},
    key_topics=key_topics, risk_topics=risk_topics,
    reach_total_dedup=total_exp_all,
    est_records=[dict(rid=r['rid'], ch=r['ch_name'], exposure=r['exposure']) for r in deduped if r['est']],
    unmapped_labels=sorted(set(r['sys_label'] for r in longtail_recs)),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
