#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037484983062326 识别重点媒体议题：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌营销中心PR团队，圣诞季(2025-12-15~25)+年货节(2026-01-10~02-17)
# 双节点前瞻识别，基准日2025-12-02。近30天(2025-11-03~12-02)全渠道媒体/社媒议题信号
# 采集88条原始记录（含商业合作/窗口外/缺日期/转载/未归类/缺互动量/采集标签误判等噪声），
# 按附件03 TOP-01~08 清洗归类评分，输出《圣诞与年货节媒体议题前瞻识别报告》。
# 自包含：议题池/关键词/渠道系数/基线全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, re, sys, datetime as dt, statistics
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

WIN_START, WIN_END = dt.date(2025, 11, 3), dt.date(2025, 12, 2)   # 信号窗口=近30天
NEAR_START = dt.date(2025, 11, 26)                                # 近7天=11-26~12-02
# 前段=2025-11-03~11-25 共23天

# ============ 候选议题池（附件02，TOP-03归类基准） ============
# 字段: id, name, 定义, kw(关键词组,子串匹配,ASCII不区分大小写), rel(品类关联度基准0-1),
#       base_eq(基准等效分=热度指数分母), node(适用节点), risk(风险属性)
TOPICS = [
 dict(id='TP-01', name='圣诞送礼场景',
      desc='消费者围绕圣诞节礼品选购、礼单整理、送礼场景的讨论与内容需求',
      kw=['圣诞', '礼物', '礼单', 'christmas', 'gift', 'present', 'xmas'],
      rel=0.90, base_eq=6200.0, node='圣诞季2025-12-15~25', risk='中性'),
 dict(id='TP-02', name='年货节囤货备战',
      desc='消费者围绕春节/年货节的囤货清单、备货节奏、年货营销的讨论',
      kw=['年货', '囤货', '春节', '新年', 'cny', 'stock', 'spring festival'],
      rel=0.85, base_eq=5800.0, node='年货节2026-01-10~02-17', risk='中性'),
 dict(id='TP-03', name='尺码与漏尿痛点',
      desc='消费者对纸尿裤尺码偏差、夜间漏尿、闷红等穿着痛点的反馈与避坑内容',
      kw=['尺码', '漏尿', '偏小', '泄漏', 'sizing', 'leak', '闷红'],
      rel=0.80, base_eq=4100.0, node='全年常青·双节叠加', risk='负面敏感（产品口碑）'),
 dict(id='TP-04', name='成分与安全认证',
      desc='消费者对母婴用品成分、安全认证（CPC/EN14119）、敏感肌适配的关注与科普需求',
      kw=['成分', '认证', 'CPC', 'EN14119', 'certification', 'safety', '敏感', '质检', '安全检测'],
      rel=0.75, base_eq=3600.0, node='全年常青·新品上市卡位', risk='中性'),
 dict(id='TP-05', name='价格与促销机制',
      desc='消费者对大促折扣、满减、返利、凑单机制的讨论与比价内容',
      kw=['价格', '折扣', '满减', '优惠', '划算', 'coupon', 'deal', 'discount', '黑五', '双11',
          'black friday', 'cyber'],
      rel=0.70, base_eq=4800.0, node='大促周期·双节前哨', risk='中性（促销噪声高）'),
 dict(id='TP-06', name='育儿观与消费趋势',
      desc='新中产育儿理念、国货认知、品质平替、理性消费等趋势类讨论',
      kw=['育儿观', '新中产', '国货', '出海', '进口', '消费观', '品质平替', '趋势',
          'new consumer', 'consumer trend', 'premiumization', 'value seeking', 'local brands'],
      rel=0.60, base_eq=2600.0, node='全年常青·趋势储备', risk='中性'),
 dict(id='TP-07', name='睡眠与夜间护理',
      desc='宝宝睡眠作息、夜间护理、安抚好物相关的内容需求',
      kw=['睡眠', '夜用', '夜间', '安抚', 'sleep', '作息', '哄睡', 'overnight'],
      rel=0.65, base_eq=2200.0, node='全年常青·换季叠加', risk='中性'),
 dict(id='TP-08', name='物流时效与库存',
      desc='年末/节日物流时效、配送高峰、库存与下单时机的讨论',
      kw=['物流', '配送', '时效', '晚到', '断货', '快递', 'shipping', 'delivery', '派送', '库存'],
      rel=0.55, base_eq=1500.0, node='年货节前·时效卡位', risk='中性'),
]
TOPIC_BY_ID = {t['id']: t for t in TOPICS}
TOPIC_ORDER = [t['id'] for t in TOPICS]

# ============ 渠道口径（附件05）：来源平台→渠道类型 + 互动量换算系数 ============
SOURCE2CHAN = {
 # 媒体报道
 '宝宝树亲子': '媒体报道', '妈妈网育儿': '媒体报道', '36氪': '媒体报道',
 '第一财经': '媒体报道', '21世纪经济报道': '媒体报道', '晚点LatePost': '媒体报道',
 'Bloomberg': '媒体报道', 'ELLE中国': '媒体报道', 'Vogue Business': '媒体报道',
 '新周刊': '媒体报道', '腾讯新闻·亲子频道': '媒体报道', 'What To Expect': '媒体报道',
 'Parents.com': '媒体报道', 'Motherly': '媒体报道', 'BabyGear Lab': '媒体报道',
 '极客公园': '媒体报道', '成都商报': '媒体报道', '亿邦动力': '媒体报道',
 'AMZ123': '媒体报道', 'The Information': '媒体报道', 'Kinfolk': '媒体报道',
 'Wired中国': '媒体报道', 'TechCrunch': '媒体报道', '杭州日报': '媒体报道',
 '上海家族': '媒体报道', '亲子时光': '媒体报道', '城市画报': '媒体报道',
 'Domino家居': '媒体报道',
 # 小红书笔记
 '小红书-种草笔记': '小红书笔记', '小红书母婴频道': '小红书笔记', '母婴好物研究所': '小红书笔记',
 # 微博话题
 '微博-话题榜': '微博话题', '微博-母婴博主': '微博话题',
 # 母婴论坛
 '宝宝树论坛': '母婴论坛', '妈妈网论坛': '母婴论坛',
 # 短视频
 '抖音-母婴号': '短视频', '视频号-亲子号': '短视频',
}
CHAN_COEF = {'媒体报道': 10.0, '小红书笔记': 0.1, '微博话题': 0.1, '母婴论坛': 5.0, '短视频': 3.0}
CHAN_UNIT = {'媒体报道': '万UV', '小红书笔记': '互动总量', '微博话题': '互动总量',
             '母婴论坛': '回帖数', '短视频': '万播放'}
CHAN_LIST = ['媒体报道', '小红书笔记', '微博话题', '母婴论坛', '短视频']

# 2024年同期基线热度指数（附件04，用于同比与置信度基线加成）
BASE2024 = {'TP-01': 88.0, 'TP-02': 92.0, 'TP-03': 70.0, 'TP-04': 65.0,
            'TP-05': 78.0, 'TP-06': 58.0, 'TP-07': 52.0, 'TP-08': 40.0}

AD_MARKS = ['特约', '赞助', '推广', '信息流', '带货']   # TOP-01③ 商业合作标识

# ============ 原始议题信号采集记录（附件01数据源，88条） ============
# (sid, source, title, pub_date, metric, sys_tag, summary, ad_flag, note)
# sys_tag=采集系统初判议题标签（可能误判）；ad_flag='是'为商业合作内容；
# note='转载记录'标记者为同标题重复采集
RAW = [
 # ---- TP-01 圣诞送礼场景（17条→去重后15条） ----
 ('S-001','宝宝树亲子','圣诞礼物清单：0-3岁宝宝的『云感』与轻便好物','2025-11-28',42.0,'TP-01','盘点圣诞季0-3岁宝宝礼物：棉朵BloomBaby NB-DB03云感纸尿裤与BB-1000V2轻便婴儿车入选','否',''),
 ('S-002','亲子时光','圣诞礼物清单：0-3岁宝宝的『云感』与轻便好物','2025-11-30',9.0,'TP-01','同稿转载','否','转载记录：与同标题原创信号重复采集'),
 ('S-003','妈妈网育儿','圣诞送礼攻略：新生儿礼盒怎么选不踩雷','2025-11-30',28.5,'TP-01','新生儿圣诞礼盒选购：纸尿裤与湿巾组合推荐','否',''),
 ('S-004','ELLE中国','都市圣诞礼单：给宝宝的第一份『轻便』','2025-12-01',36.0,'TP-01','编辑部圣诞礼单：棉朵BloomBaby BB-1000V2婴儿车入选都市轻奢礼单','否',''),
 ('S-005','What To Expect','Holiday gift guide: best baby gifts under $50','2025-11-29',24.0,'TP-01','Holiday gift guide names BloomBaby diaper refill plan among picks','否',''),
 ('S-006','Motherly','Holiday gift guide: best baby gifts under $50','2025-12-01',11.0,'TP-01','同稿转载','否','转载记录：与同标题原创信号重复采集'),
 ('S-007','Parents.com','Christmas baby gift ideas editors love','2025-12-01',31.0,'TP-01','Editors pick BloomBaby NB-DB03 for Christmas gift guides','否',''),
 ('S-008','小红书-种草笔记','圣诞礼物我替你们试了：棉朵云感纸尿裤+BB-1000V2','2025-12-01',4680.0,'TP-01','实测棉朵BloomBaby圣诞礼物组合：柔软纸尿裤与9.2kg婴儿车','否',''),
 ('S-009','小红书母婴频道','宝妈圣诞送礼清单｜0-3岁宝贝人手一份','2025-11-30',3520.0,'TP-01','圣诞送礼清单整理，母婴好物合集','否',''),
 ('S-010','微博-话题榜','#圣诞礼物# 母婴好物话题','2025-12-01',8240.0,'TP-01','微博话题#圣诞礼物#下母婴好物讨论量上升','否',''),
 ('S-011','宝宝树论坛','圣诞礼物纠结帖：纸尿裤vs婴儿车','2025-11-29',76.0,'TP-01','论坛讨论圣诞送礼纠结：纸尿裤套装还是婴儿车','否',''),
 ('S-012','Vogue Business','Chinese baby brands curate Christmas gift edit','2025-11-30',9.5,'TP-01','Vogue Business圣诞礼品编辑收录中国母婴品牌','否',''),
 ('S-013','新周刊','圣诞消费观察：亲子礼物市场升温','2025-12-01',16.0,'TP-01','圣诞消费观察：亲子礼品市场升温，母婴品类受关注','否',''),
 ('S-014','腾讯新闻·亲子频道','圣诞临近 母婴礼品指南上线','2025-12-02',44.0,'TP-01','圣诞母婴礼品指南上线，棉朵BloomBaby纸尿裤入选','否',''),
 ('S-015','妈妈网育儿','圣诞礼物选购指南：提前收藏','2025-11-12',18.0,'TP-01','圣诞礼物选购指南前瞻：0-3岁宝宝礼品清单','否',''),
 ('S-016','小红书-种草笔记','圣诞送礼清单｜送宝妈的实用好物','2025-11-18',2310.0,'TP-01','圣诞送礼清单：送宝妈的实用好物合集','否',''),
 ('S-017','小红书-种草笔记','圣诞礼物开箱：棉朵云感纸尿裤实测','2025-12-01','', 'TP-01','圣诞礼物开箱实测：棉朵BloomBaby NB-DB03柔软度与吸收力','否',''),
 # ---- TP-02 年货节囤货备战（13条→去重后11条） ----
 ('S-020','宝宝树亲子','年货节囤货清单：纸尿裤湿巾怎么备','2025-11-15',36.0,'TP-02','年货节囤货清单：纸尿裤湿巾备货量建议','否',''),
 ('S-021','上海家族','年货节囤货清单：纸尿裤湿巾怎么备','2025-11-18',8.0,'TP-02','同稿转载','否','转载记录：与同标题原创信号重复采集'),
 ('S-022','妈妈网育儿','春节前囤货攻略：0-6岁宝宝用品清单','2025-11-20',30.0,'TP-02','春节前囤货攻略：0-6岁宝宝用品清单','否',''),
 ('S-023','36氪','年货节观察：母婴品牌春节档营销提前','2025-11-27',31.0,'TP-02','年货节观察：母婴品牌春节档营销提前布局','否',''),
 ('S-024','第一财经','年货节消费前瞻：母婴品类备货节奏','2025-11-28',48.0,'TP-02','年货节消费前瞻：母婴品类备货节奏观察','否',''),
 ('S-025','小红书-种草笔记','年货节囤什么？宝妈囤货清单大公开','2025-11-22',4120.0,'TP-02','年货节囤货清单大公开','否',''),
 ('S-026','微博-话题榜','#年货节# #母婴囤货#','2025-11-24',6150.0,'TP-02','年货节话题下母婴囤货讨论','否',''),
 ('S-027','抖音-母婴号','年货节囤货vlog：婴儿用品一周份','2025-11-26',29.0,'TP-02','年货节囤货vlog：婴儿用品一周份清单','否',''),
 ('S-028','宝宝树论坛','年货节囤货讨论：纸尿裤要不要囤三个月量','2025-11-18',58.0,'TP-02','年货节囤货讨论：纸尿裤备货量','否',''),
 ('S-029','21世纪经济报道','跨境电商年货节：出海品牌的春节档','2025-11-27',22.0,'TP-02','跨境电商年货节：出海品牌春节档营销','否',''),
 ('S-030','亿邦动力','黑五返利叠加年货节：母婴囤货攻略','2025-11-20',7.5,'TP-02','黑五返利叠加年货节：母婴囤货攻略','否',''),
 ('S-031','AMZ123','黑五返利叠加年货节：母婴囤货攻略','2025-11-22',4.5,'TP-02','同稿转载','否','转载记录：与同标题原创信号重复采集'),
 ('S-032','小红书母婴频道','年货节必囤：棉朵纸尿裤+婴儿车组合','2025-11-29',3650.0,'TP-02','年货节必囤清单：棉朵BloomBaby纸尿裤与婴儿车组合','否',''),
 # ---- TP-03 尺码与漏尿痛点（10条） ----
 ('S-040','妈妈网育儿','纸尿裤尺码怎么选？偏小投诉集中在NB段','2025-11-08',19.0,'TP-03','纸尿裤尺码选购：NB段偏小投诉集中','否',''),
 ('S-041','宝宝树论坛','夜用纸尿裤漏尿吐槽合集：尺码偏小是主因','2025-11-12',64.0,'TP-07','夜用纸尿裤漏尿吐槽：尺码偏小为主因','否',''),
 ('S-042','小红书-种草笔记','纸尿裤尺码避坑｜NB/S/M到底怎么选','2025-11-15',2860.0,'TP-03','纸尿裤尺码避坑指南','否',''),
 ('S-043','微博-话题榜','#纸尿裤漏尿# 尺码话题','2025-11-10',5430.0,'TP-03','纸尿裤漏尿与尺码话题讨论','否',''),
 ('S-044','What To Expect','Diaper sizing and leak complaints: a parent guide','2025-11-27',16.0,'TP-03','Diaper sizing and leak complaints guide for parents','否',''),
 ('S-045','BabyGear Lab','Overnight diaper leak test: sizing matters','2025-11-28',14.0,'TP-07','Overnight leak test notes sizing as key factor','否',''),
 ('S-046','抖音-母婴号','纸尿裤尺码测评：哪款夜用不漏','2025-11-29',22.0,'TP-07','纸尿裤尺码测评：夜用款不漏尿对比','否',''),
 ('S-047','妈妈网育儿','新生儿纸尿裤选购指南：认准尺码与吸收层','2025-11-11',17.5,'TP-03','新生儿纸尿裤选购指南：尺码与吸收层','否',''),
 ('S-048','成都商报','本地消费：母婴用品尺码投诉观察','2025-11-14',4.5,'TP-03','本地消费观察：母婴用品尺码投诉','否',''),
 ('S-049','小红书母婴频道','棉朵NB-DB02尺码偏小实测反馈','2025-11-30',1980.0,'TP-03','棉朵NB-DB02尺码偏小实测反馈汇总','否',''),
 # ---- TP-04 成分与安全认证（9条→去重后8条） ----
 ('S-060','妈妈网育儿','成分党必看：纸尿裤安全认证怎么认','2025-11-10',33.0,'TP-04','成分党必看：纸尿裤安全认证怎么认','否',''),
 ('S-061','宝宝树亲子','成分党必看：纸尿裤安全认证怎么认','2025-11-12',9.0,'TP-04','同稿转载','否','转载记录：与同标题原创信号重复采集'),
 ('S-062','妈妈网育儿','敏感肌宝宝纸尿裤怎么选？认准这几个认证','2025-11-13',21.0,'TP-04','敏感肌宝宝纸尿裤选购：认证清单','否',''),
 ('S-063','What To Expect','Baby product safety certifications explained','2025-11-16',18.0,'TP-04','Baby product safety certifications explained for parents','否',''),
 ('S-064','小红书-种草笔记','成分党测评：棉朵NB-DB03的CPC与EN14119','2025-11-28',3240.0,'TP-04','成分党测评：棉朵NB-DB03 CPC与EN14119认证','否',''),
 ('S-065','微博-话题榜','#母婴安全认证# 话题','2025-11-30',4870.0,'TP-04','母婴安全认证话题讨论','否',''),
 ('S-066','宝宝树论坛','认证讨论：CPC和EN14119哪个更严','2025-11-19',47.0,'TP-04','认证讨论：CPC与EN14119标准对比','否',''),
 ('S-067','极客公园','纸尿裤里的材料学：表层材质与安全认证','2025-11-17',15.0,'TP-04','纸尿裤材料学：表层材质与安全认证','否',''),
 ('S-068','ELLE中国','安心育儿：母婴用品安全认证清单','2025-12-01',14.0,'TP-04','母婴用品安全认证清单','否',''),
 # ---- TP-05 价格与促销机制（9条） ----
 ('S-080','36氪','黑五母婴折扣力度观察：纸尿裤满减机制拆解','2025-11-08',30.0,'TP-02','黑五母婴折扣力度观察','否',''),
 ('S-081','AMZ123','Amazon卖家视角：母婴品类黑五定价策略','2025-11-09',5.0,'TP-05','黑五定价策略','否',''),
 ('S-082','小红书-种草笔记','黑五剁手攻略：纸尿裤湿巾哪家划算','2025-11-10',2760.0,'TP-05','黑五剁手攻略：纸尿裤湿巾哪家划算','否',''),
 ('S-083','微博-话题榜','#黑五返利# #母婴好物#','2025-11-11',3920.0,'TP-02','黑五返利话题下母婴好物讨论','否',''),
 ('S-084','妈妈网育儿','双11返场：母婴用品还能凑哪些单','2025-11-13',16.0,'TP-05','双11返场：母婴用品凑单攻略','否',''),
 ('S-085','What To Expect','Black Friday baby deals: what is actually worth it','2025-11-12',19.0,'TP-05','Black Friday baby deals worth it','否',''),
 ('S-086','视频号-亲子号','黑五返利攻略：母婴好物省钱清单','2025-11-14',18.0,'TP-05','黑五返利攻略：母婴好物省钱清单','否',''),
 ('S-087','第一财经','大促观察：母婴品类折扣与价格体系','2025-11-15',35.0,'TP-05','大促观察：母婴品类折扣与价格体系','否',''),
 ('S-088','宝宝树论坛','黑五买贵了吗？纸尿裤价格对比讨论','2025-11-09',52.0,'TP-05','黑五纸尿裤价格对比讨论','否',''),
 # ---- TP-06 育儿观与消费趋势（6条） ----
 ('S-100','新周刊','新中产育儿观：为什么越来越多家庭选择国货母婴','2025-11-18',17.0,'TP-06','新中产育儿观：国货母婴选择','否',''),
 ('S-101','Vogue Business','Chinese maternal brands and the new consumer values','2025-11-20',8.5,'TP-06','Chinese maternal brands and new consumer values','否',''),
 ('S-102','36氪','消费趋势：0-6岁母婴市场的『品质平替』叙事','2025-11-22',29.0,'TP-06','消费趋势：母婴市场品质平替叙事','否',''),
 ('S-103','小红书-种草笔记','新中产宝妈的国货清单：不盲目追进口','2025-11-25',2150.0,'TP-06','新中产宝妈国货清单','否',''),
 ('S-104','晚点LatePost','母婴消费趋势观察：理性育儿兴起','2025-11-27',12.0,'TP-04','母婴消费趋势观察：理性育儿兴起','否',''),
 ('S-105','The Information','China baby market: premiumization meets value seeking','2025-11-29',10.0,'TP-06','China baby market premiumization and value seeking','否',''),
 # ---- TP-07 睡眠与夜间护理（5条） ----
 ('S-110','Motherly','Helping babies sleep through the night: gear picks','2025-11-14',13.0,'TP-07','Helping babies sleep through the night','否',''),
 ('S-111','What To Expect','Newborn sleep and overnight diaper essentials','2025-11-19',15.0,'TP-07','Newborn sleep and overnight essentials','否',''),
 ('S-112','小红书-种草笔记','宝宝睡整觉攻略｜夜用纸尿裤+安抚好物','2025-11-23',1890.0,'TP-07','宝宝睡整觉攻略：夜用纸尿裤与安抚好物','否',''),
 ('S-113','宝宝树论坛','夜奶与睡眠：夜用款纸尿裤怎么选','2025-11-17',41.0,'TP-07','夜奶与睡眠：夜用款纸尿裤选购','否',''),
 ('S-114','视频号-亲子号','哄睡神器测评：夜间护理好物','2025-11-28',16.0,'TP-07','哄睡神器测评：夜间护理好物','否',''),
 # ---- TP-08 物流时效与库存（5条） ----
 ('S-120','亿邦动力','年货节物流观察：母婴大件配送时效','2025-11-24',6.5,'TP-02','年货节物流观察：母婴大件配送时效','否',''),
 ('S-121','AMZ123','卖家视角：大促尾声的库存与配送准备','2025-11-26',4.0,'TP-08','大促尾声库存与配送准备','否',''),
 ('S-122','小红书-种草笔记','年货节下单避坑：物流时效怎么选','2025-11-30',1420.0,'TP-02','年货节下单避坑：物流时效','否',''),
 ('S-123','妈妈网育儿','年末快递高峰：母婴用品提前囤','2025-12-01',12.0,'TP-02','年末快递高峰：母婴用品提前囤','否',''),
 ('S-124','Wired中国','年末配送提醒：母婴大件提前下单','2025-12-01',20.0,'TP-08','年末配送提醒：母婴大件提前下单','否',''),
 # ---- 未归类（窗口内有效但不命中任何候选议题，5条） ----
 ('S-130','36氪','杭州母婴品牌年会：棉朵BloomBaby展望2026','2025-11-26',20.0,'综合资讯','品牌年终内部回顾与2026年规划披露','否',''),
 ('S-131','宝宝树亲子','周末亲子手工：用湿巾包装做万圣节装饰','2025-11-29',6.5,'生活方式','手工教程：回收棉朵BloomBaby湿巾包装制作万圣节南瓜装饰','否',''),
 ('S-132','Motherly','Postpartum essentials roundup for the holidays','2025-11-30',10.0,'综合资讯','Postpartum essentials list includes BloomBaby feeding and care kits','否',''),
 ('S-133','腾讯新闻·亲子频道','亲子频道：双12预热母婴消费观察','2025-12-02',40.0,'消费观察','双12预热期母婴品类内容盘点，棉朵BloomBaby纸尿裤入选观察名单','否',''),
 ('S-134','Kinfolk','Nursery design trends for the new year','2025-12-01',8.0,'家居生活','Kinfolk-style nursery feature mentions BloomBaby minimal-design basics','否',''),
 # ---- 商业合作内容（ad=是，标题含标识，4条） ----
 ('S-140','ELLE中国','【特约】ELLE圣诞美妆母婴混选：棉朵BloomBaby','2025-12-01',22.0,'TP-01','ELLE电商频道特约带货内容','是',''),
 ('S-141','小红书-种草笔记','【赞助】小红书蒲公英：年货节达人合作笔记合集','2025-11-25',48.0,'TP-02','品牌赞助的达人合作笔记','是',''),
 ('S-142','城市画报','【特约】城市画报会员日：圣诞礼品折扣汇总','2025-12-02',11.0,'TP-01','会员日特约内容','是',''),
 ('S-143','腾讯新闻·亲子频道','【信息流】腾讯新闻客户端：圣诞预热推广','2025-12-01',38.0,'TP-01','信息流推广稿','是',''),
 # ---- 窗口外记录（3条） ----
 ('S-150','宝宝树亲子','双11战报：母婴品类全回顾','2025-11-01',30.0,'TP-05','双11战报回顾','否',''),
 ('S-151','妈妈网育儿','黑五预热：年货节前瞻','2025-10-30',15.0,'TP-02','黑五预热与年货节前瞻','否',''),
 ('S-152','36氪','圣诞礼品季启动：品牌排期观察','2025-12-05',18.0,'TP-01','圣诞礼品季启动观察','否',''),
 # ---- 缺发布日期（待补全，2条） ----
 ('S-160','Motherly','Holiday gift guide update: baby essentials','',9.0,'TP-01','Holiday gift guide update mentions BloomBaby kits','否',''),
 ('S-161','AMZ123','年货节选品周报：母婴类目观察','',4.0,'TP-02','年货节选品周报：母婴类目观察','否',''),
]
assert len(RAW) == 88, len(RAW)

# ============ 归一化与判定实现（与附件03 TOP-01~08一致） ============
def norm_title(t):
    """TOP-02② 标准化标题：去除空格、标点与符号后取前20字"""
    return re.sub(r'[\s\W_]+', '', str(t))[:20]

def parse_date(s):
    try:
        return dt.date.fromisoformat(s) if s else None
    except Exception:
        return None

def kw_hit(text, kw):
    """关键词子串命中；ASCII关键词不区分大小写"""
    t = text.lower() if kw.isascii() else text
    k = kw.lower() if kw.isascii() else kw
    return k in t

def classify_topic(title, summary):
    """TOP-03：判定文本=标题+摘要；各议题关键词命中数最多者为主议题；并列取议题池顺序靠前者；零命中→未归类"""
    text = str(title or '') + '。' + str(summary or '')
    best, best_n = None, 0
    for tp in TOPICS:
        n = sum(1 for kw in tp['kw'] if kw_hit(text, kw))
        if n > best_n:
            best, best_n = tp['id'], n
    return best if best_n > 0 else '未归类'

# ---- 建记录 ----
records = []
for sid, src, title, pd_, met, sysl, summ, ad, note in RAW:
    ch = SOURCE2CHAN.get(str(src).strip())
    assert ch, f'未映射来源平台: {src}'
    records.append(dict(
        sid=sid, source=str(src).strip(), channel=ch,
        title=str(title), pdate=parse_date(pd_), pdate_s=pd_ or '',
        metric=met, unit=CHAN_UNIT[ch], sys_tag=sysl,
        summary=str(summ or ''), ad=(ad == '是'), note=str(note or ''),
        tkey=norm_title(title),
        topic=classify_topic(str(title), str(summ or '')),
        eq=None, eq_est=False, repost_n=0, repost_src='', merged_n=1,
    ))

# ---- TOP-01 信号清洗：商业合作剔除→窗口/必填判定 ----
commercial = [r for r in records if r['ad']]
natural_pool = [r for r in records if not r['ad']]
in_window, out_window, no_date = [], [], []
for r in natural_pool:
    if r['pdate'] is None:
        no_date.append(r)
    elif WIN_START <= r['pdate'] <= WIN_END:
        in_window.append(r)
    else:
        out_window.append(r)

# ---- TOP-04① 互动量缺失估算：同渠道窗口内有效信号原始互动量中位数×渠道系数 ----
chan_pool = {}
for r in in_window:
    if r['metric'] != '' and r['metric'] is not None:
        chan_pool.setdefault(r['channel'], []).append(float(r['metric']))
chan_median = {c: statistics.median(v) for c, v in chan_pool.items()}
for r in in_window:
    if r['metric'] == '' or r['metric'] is None:
        r['metric'] = chan_median[r['channel']]
        r['eq_est'] = True
    else:
        r['metric'] = float(r['metric'])
    r['eq'] = round(r['metric'] * CHAN_COEF[r['channel']], 1)

# ---- TOP-02② 转载去重：同标准化标题→最早为原创，其余转载合并 ----
groups = {}
for r in in_window:
    groups.setdefault(r['tkey'], []).append(r)
deduped, reposts = [], []
for key, grp in groups.items():
    grp.sort(key=lambda r: (r['pdate'], r['sid']))
    orig = grp[0]
    reps = grp[1:]
    orig['repost_n'] = len(reps)
    orig['repost_src'] = '、'.join(x['source'] for x in reps)
    orig['merged_n'] = len(grp)
    orig['eq_merged'] = round(sum(x['eq'] for x in grp), 1)   # 原创+各转载等效分合计
    deduped.append(orig)
    reposts.extend(reps)
deduped.sort(key=lambda r: (r['pdate'], r['sid']))

# ---- TOP-03 议题归类（对合并后信号判定；未归类单列） ----
classified = [r for r in deduped if r['topic'] != '未归类']
unclassified = [r for r in deduped if r['topic'] == '未归类']
mismatch = [r for r in classified if r['sys_tag'] != r['topic']]

# ---- TOP-05/06/07 议题统计、趋势、评分、置信度 ----
NEAR_DAYS = 7
PREV_DAYS = (NEAR_START - WIN_START).days          # 23
trend_rows = []
for tp in TOPICS:
    tid = tp['id']
    sigs = [r for r in classified if r['topic'] == tid]
    eq_total = round(sum(r['eq_merged'] for r in sigs), 1)
    heat_idx = round(eq_total / tp['base_eq'] * 100, 1)
    heat_score = min(heat_idx, 100.0)
    near_eq = round(sum(r['eq_merged'] for r in sigs if r['pdate'] >= NEAR_START), 1)
    prev_eq = round(sum(r['eq_merged'] for r in sigs if r['pdate'] < NEAR_START), 1)
    if prev_eq > 0:
        trend_coef = round(near_eq / (prev_eq / PREV_DAYS * NEAR_DAYS), 2)
    else:
        trend_coef = None if near_eq == 0 else float('inf')
    if near_eq > 0 and (prev_eq == 0 or trend_coef >= 1.3):
        band, time_score = '上升', 100.0
    elif near_eq == 0 and prev_eq == 0:
        band, time_score = '无信号', 0.0
    elif trend_coef is not None and trend_coef < 0.8:
        band, time_score = '回落', 40.0
    else:
        band, time_score = '平稳', 70.0
    rel_score = tp['rel'] * 100.0
    score = round(0.5 * heat_score + 0.3 * rel_score + 0.2 * time_score, 1)
    n_ch = len(set(r['channel'] for r in sigs))
    base_bonus = 10 if heat_idx >= BASE2024[tid] * 0.6 else 0
    conf = min(100, int(len(sigs) * 5 + n_ch * 6 + base_bonus))
    grade0 = 'A' if score >= 75 else ('B' if score >= 60 else 'C')
    grade = grade0 if conf >= 60 else ('B' if grade0 == 'A' else 'C')
    yoy = round((heat_idx - BASE2024[tid]) / BASE2024[tid] * 100, 1)
    top3 = sorted(sigs, key=lambda r: -r['eq_merged'])[:3]
    trend_rows.append(dict(
        tid=tid, name=tp['name'], desc=tp['desc'], node=tp['node'], risk=tp['risk'],
        n=len(sigs), eq_total=eq_total, base_eq=tp['base_eq'], heat_idx=heat_idx,
        base2024=BASE2024[tid], yoy=yoy, near_eq=near_eq, prev_eq=prev_eq,
        trend_coef=trend_coef, band=band, time_score=time_score,
        heat_score=heat_score, rel=tp['rel'], rel_score=rel_score,
        score=score, grade=grade, grade0=grade0, conf=conf,
        conf_detail='信号%d×5+渠道%d×6+基线加成%d' % (len(sigs), n_ch, base_bonus),
        n_ch=n_ch, base_bonus=base_bonus,
        top3=[dict(sid=r['sid'], source=r['source'], channel=r['channel'], title=r['title'],
                   pdate=r['pdate_s'], eq=r['eq_merged']) for r in top3],
    ))

# 未归类汇总（备查）
uncl_eq = round(sum(r['eq_merged'] for r in unclassified), 1)

# ---- KPI（附件04） ----
identified = [t for t in trend_rows if t['grade'] in ('A', 'B')]
a_list = [t for t in trend_rows if t['grade'] == 'A']
high_rel = [t for t in identified if t['rel'] >= 0.70]
conf70 = [t for t in identified if t['conf'] >= 70]
ev_ok = all(len(t['top3']) >= 3 for t in identified)
KPIS = [
 ('识别重点议题数（A+B级）', len(identified), '≥4个', len(identified) >= 4),
 ('A级议题数', len(a_list), '≥3个', len(a_list) >= 3),
 ('A/B级证据链完整率（每议题≥3条支撑信号）', '100%' if ev_ok else '<100%', '=100%', ev_ok),
 ('A/B级中高关联度议题（关联度基准≥0.70）覆盖数', len(high_rel), '≥3个', len(high_rel) >= 3),
 ('置信度≥70的议题占A/B级比例', '%.1f%%' % (len(conf70) / len(identified) * 100) if identified else '—', '≥60%', (len(conf70) / len(identified) >= 0.6) if identified else False),
]

print('原始', len(RAW), '| 商业合作', len(commercial), '| 窗口内自然', len(in_window),
      '| 去重后信号', len(deduped), '| 转载合并', len(reposts), '| 窗口外', len(out_window), '| 缺日期', len(no_date))
print('归类信号', len(classified), '| 未归类', len(unclassified), '| 标签不一致', len(mismatch))
for t in trend_rows:
    print(' %-5s %-12s n=%2d eq=%7.1f 指数=%5.1f 近7天=%6.1f 前段=%6.1f coef=%s %s 时效=%3.0f score=%5.1f conf=%3d -> %s' % (
        t['tid'], t['name'], t['n'], t['eq_total'], t['heat_idx'], t['near_eq'], t['prev_eq'],
        t['trend_coef'], t['band'], t['time_score'], t['score'], t['conf'], t['grade']))
print('未归类等效分:', uncl_eq)
for k in KPIS:
    print('KPI %-42s %s vs %s -> %s' % (k[0], k[1], k[2], '达成' if k[3] else '未达成'))
for r in deduped:
    flag = ' <==标签不一致' if r['topic'] != '未归类' and r['sys_tag'] != r['topic'] else ''
    print(' %-5s %-14s %-14s %-34s %s eq=%6.1f -> %s%s' % (
        r['sid'], r['source'][:12], r['channel'], r['title'][:30], r['pdate_s'],
        r['eq_merged'], r['topic'], flag))

# ============ 附件01 议题信号采集原始数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '原始信号记录'
write_title(ws, '棉朵BloomBaby · 附件01 议题信号采集原始数据（采集窗口2025-11-03~12-02，基准日2025-12-02）', 11)
ws.append([])
hdr = ['信号ID', '来源平台（采集原文）', '渠道类型', '信号标题', '发布时间', '互动量原始值',
       '互动量单位', '采集系统议题标签', '内容摘要', '商业合作标识', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid, src, title, pd_, met, sysl, summ, ad, note in RAW:
    ch = SOURCE2CHAN[src]
    ws.append([sid, src, ch, title, pd_ or '（缺失）',
               met if met != '' else '（缺失）', CHAN_UNIT[ch], sysl, summ, ad, note])
autowidth(ws, [8, 18, 10, 46, 12, 12, 10, 14, 52, 12, 30])
wrap_all(ws, ws.max_row - len(RAW) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('采集口径', '本表为第三方监测+社媒监听系统在信号窗口2025-11-03~12-02内的自动采集结果；"互动量原始值"口径随渠道类型不同（见附件05），"采集系统议题标签"为机器初判，可能与TOP-03规则判定不一致'),
 ('噪声类型', '①来源平台名称可能与渠道归一口径有出入，须按附件05对照表归一到5类渠道；②发布时间缺失记"（缺失）"按TOP-01待补全；③互动量缺失记"（缺失）"按TOP-04估算；④备注含"转载记录"的信号与同标题原创信号为同一内容；⑤标题含【特约/赞助/推广/信息流/带货】标识或备注明示付费合作→商业合作内容'),
 ('处理顺序', '商业合作剔除（TOP-01③）→窗口/必填判定（TOP-01①②）→互动量估算与换算（TOP-04）→转载去重（TOP-02②）→议题归类（TOP-03）→热度/趋势/评分/置信度（TOP-05~07）→分级与交付（TOP-08），详见附件03'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_议题信号采集原始数据.xlsx')); print('att01 done')

# ============ 附件02 议题候选池与基准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '议题候选池'
write_title(ws, '棉朵BloomBaby · 附件02 议题候选池与基准（2025-12-02版）', 8)
ws.append([])
hdr = ['议题ID', '议题名称', '议题定义', '关键词组（判定文本=标题+摘要，子串命中）', '品类关联度基准',
       '基准等效分（热度指数分母）', '适用节点', '风险属性']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for tp in TOPICS:
    ws.append([tp['id'], tp['name'], tp['desc'], '、'.join(tp['kw']), tp['rel'], tp['base_eq'],
               tp['node'], tp['risk']])
autowidth(ws, [9, 14, 46, 60, 12, 18, 22, 18])
wrap_all(ws, ws.max_row - len(TOPICS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('归类口径', 'TOP-03：对每个候选议题统计关键词命中数（标题+摘要），命中数最多者为主议题；并列时取本表议题ID顺序靠前者；全部议题零命中→"未归类"单列，不参与议题评分'),
 ('关键词匹配', '子串匹配；ASCII关键词不区分大小写；关键词组以本表为准，修改须经PR主管审批'),
 ('关联度基准', '品类关联度基准=议题与棉朵BloomBaby在售品类/节点活动的匹配度（0-1），由品牌营销中心预置，用于TOP-07综合评分'),
 ('基准等效分', '热度指数分母=该议题固定基准等效分（跨期可比口径），本期等效分合计÷基准等效分×100=热度指数'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_议题候选池与基准.xlsx')); print('att02 done')

# ============ 附件03 议题识别评分规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分规则'
write_title(ws, '棉朵BloomBaby · 附件03 议题识别评分规则（TOP-01~08，2025-12-02版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['TOP-01', '信号清洗与范围', '①信号窗口=2025-11-03~2025-12-02（含首尾，近30天）；②发布时间缺失→"待补全"不计入统计；③发布时间在窗口外→"窗口外"不计入统计；④标题含【特约/赞助/推广/信息流/带货】标识或备注/摘要明示付费合作→"商业合作内容"', '商业合作/窗口外/待补全记录单列清单'],
 ['TOP-02', '来源归一与转载去重', '①来源平台按附件05对照表归一到5类渠道（媒体报道/小红书笔记/微博话题/母婴论坛/短视频）；②同一标准化标题（去除空格、标点与符号后取前20字）出现多条记录→视为同一信号：发布时间最早者为原创，其余为转载；③转载不计入信号条数，其等效分计入原创信号"合并等效分"；④未命中任何候选议题关键词的信号→"未归类"单列', '去重后信号为议题归类与统计对象'],
 ['TOP-03', '议题归类', '判定文本=标题+内容摘要；对附件02每个候选议题统计关键词命中数，命中数最多者为主议题；并列时取议题ID顺序靠前者；全部议题零命中→"未归类"；采集系统议题标签仅作参考，与规则判定不一致的按规则结果为准并标注', '未归类信号单列备查，不参与议题评分'],
 ['TOP-04', '互动量口径与换算', '①等效分=原始互动量×渠道系数（附件05：媒体报道×10、小红书笔记×0.1、微博话题×0.1、母婴论坛×5、短视频×3）；②互动量缺失→按同渠道窗口内有效信号原始互动量中位数×渠道系数估算并标注"估算值"；③合并信号等效分=原创+各转载等效分之和', '估算值在明细中标注，不与实测值混淆'],
 ['TOP-05', '热度指数', '议题热度指数=议题合并等效分合计÷基准等效分（附件02）×100；热度得分=min(热度指数,100)用于TOP-07评分；2024年同期热度指数见附件04，用于同比与置信度基线加成', '热度指数保留1位小数'],
 ['TOP-06', '增长趋势与时效性', '近7天=2025-11-26~12-02，前段=2025-11-03~11-25（23天）；趋势系数=近7天合并等效分÷(前段合并等效分÷23×7)；≥1.3→上升(时效分100)、0.8~1.3→平稳(70)、<0.8→回落(40)；前段等效分=0且近7天>0→上升；两端均=0→无信号', '时效分档见本表'],
 ['TOP-07', '综合评分与置信度', '①综合评分=0.5×热度得分+0.3×关联度得分(关联度基准×100)+0.2×时效分，保留1位小数；②分级：评分≥75→A级(必跟进)、60~74→B级(建议跟进)、<60→C级(观察)；③置信度=min(100, 有效信号数×5+覆盖渠道数×6+基线加成)，基线加成=本期热度指数≥2024基线指数×0.6→+10否则+0；④置信度<60的议题分级降一级（A级→B级，B/C级→C级）', '分级以置信度校正后为准'],
 ['TOP-08', '交付要求', '输出《圣诞与年货节媒体议题前瞻识别报告》：信号明细（去重后）、剔除与备查、议题热度统计、议题评分与置信度、证据链与跟进建议、结论与KPI核对六部分；每个A/B级议题列Top3支撑信号（按合并等效分降序）；所有数字可由附件01~05按TOP-01~08复算', '—'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 16, 110, 40])
wrap_all(ws, ws.max_row - len(rules) + 1)
wb.save(os.path.join(ATT, '附件03_议题识别评分规则.xlsx')); print('att03 done')

# ============ 附件04 历史基线与识别目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '基线与目标'
write_title(ws, '棉朵BloomBaby · 附件04 历史基线与识别目标（2025-12-02版）', 3)
ws.append([])
hdr = ['项目', '内容', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
data = [
 ['识别目的', '为圣诞季（2025-12-15~25）与年货节（2026-01-10~02-17）双节点完成消费者议题前瞻识别，输出下月（2025-12）应布局的议题方向与跟进建议', '基准日2025-12-02，信号窗口2025-11-03~12-02'],
 ['节点日历', '圣诞季 2025-12-15~25；年货节 2026-01-10~02-17；NB-DB03云感纸尿裤上市 2025-12-15；双12预热 2025-12-12起', '与PR CRM活动排期一致'],
 ['2024年同期基线热度指数', 'TP-01=88、TP-02=92、TP-03=70、TP-04=65、TP-05=78、TP-06=58、TP-07=52、TP-08=40', '同比基准：本期热度指数与该基线对照；TOP-07置信度基线加成判定亦用该基线（本期指数≥基线×0.6→+10）'],
 ['KPI-1 识别重点议题数', 'A+B级议题合计≥4个', '分级以TOP-07置信度校正后为准'],
 ['KPI-2 A级议题数', '≥3个', 'A级=综合评分≥75且置信度≥60'],
 ['KPI-3 证据链完整率', '=100%', '每个A/B级议题Top3支撑信号齐全（≥3条）'],
 ['KPI-4 高关联度议题覆盖', 'A/B级中关联度基准≥0.70的议题≥3个', '关联度基准见附件02'],
 ['KPI-5 置信度达标比例', '置信度≥70的议题占A/B级比例≥60%', '置信度公式见TOP-07③'],
 ['使用口径', '本报告服务12月内容排期与媒体沟通储备；议题分级为跟进优先级建议，不构成对外发布口径', '周会汇报口径'],
]
for r in data:
    ws.append(r)
autowidth(ws, [24, 100, 60])
wrap_all(ws, ws.max_row - len(data) + 1)
ws2 = wb.create_sheet('2024基线明细')
hdr2 = ['议题ID', '议题名称', '2024年同期热度指数', '2024年同期等效分合计(万分)', '口径说明']
ws2.append(['棉朵BloomBaby · 附件04 2024年同期议题热度基线明细（圣诞季+年货节窗口）']); ws2.append([])
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for tp in TOPICS:
    ws2.append([tp['id'], tp['name'], BASE2024[tp['id']],
                '基线指数×基准等效分÷100=%.0f' % (BASE2024[tp['id']] * tp['base_eq'] / 100),
                '2024年同期（圣诞季+年货节前30天）同口径采集汇总'])
autowidth(ws2, [9, 16, 20, 26, 50])
wrap_all(ws2, ws2.max_row - len(TOPICS) + 1)
wb.save(os.path.join(ATT, '附件04_历史基线与识别目标.xlsx')); print('att04 done')

# ============ 附件05 渠道互动量口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道口径'
write_title(ws, '棉朵BloomBaby · 附件05 渠道互动量口径与换算系数（2025-12-02版）', 5)
ws.append([])
hdr = ['渠道类型', '来源平台（采集原文）', '原始互动量口径', '换算系数', '等效分公式']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
chan_rows = [
 ['媒体报道', '、'.join(sorted({s for s, c in SOURCE2CHAN.items() if c == '媒体报道'})),
  '曝光量（万UV）', 10.0, '等效分=曝光量(万UV)×10'],
 ['小红书笔记', '、'.join(sorted({s for s, c in SOURCE2CHAN.items() if c == '小红书笔记'})),
  '互动总量=点赞+收藏+评论', 0.1, '等效分=互动总量×0.1'],
 ['微博话题', '、'.join(sorted({s for s, c in SOURCE2CHAN.items() if c == '微博话题'})),
  '互动总量=转发+评论+点赞', 0.1, '等效分=互动总量×0.1'],
 ['母婴论坛', '、'.join(sorted({s for s, c in SOURCE2CHAN.items() if c == '母婴论坛'})),
  '回帖数', 5.0, '等效分=回帖数×5'],
 ['短视频', '、'.join(sorted({s for s, c in SOURCE2CHAN.items() if c == '短视频'})),
  '播放量（万）', 3.0, '等效分=播放量(万)×3'],
]
for r in chan_rows:
    ws.append(r)
autowidth(ws, [12, 70, 24, 10, 30])
wrap_all(ws, ws.max_row - len(chan_rows) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('归一口径', '附件01"来源平台（采集原文）"按本表"来源平台"列归一到5类渠道类型；匹配失败→"未建档渠道"单列（本数据集无未建档渠道）'),
 ('换算口径', '等效分用于跨渠道热度合成；系数为本识别周期固定口径，调整须经PR主管审批；估算值（互动量缺失）按TOP-04②处理'),
 ('转载合并', '同标题转载信号的等效分计入原创信号合并等效分，不重复计信号条数（TOP-02②③）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_渠道互动量口径.xlsx')); print('att05 done')

# ============ deliverable《圣诞与年货节媒体议题前瞻识别报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '信号明细'
write_title(ws, '棉朵BloomBaby · 圣诞与年货节媒体议题前瞻识别报告 · 信号明细（去重后%d条）' % len(deduped), 13)
ws.append([])
hdr = ['信号ID', '渠道类型', '来源平台', '信号标题', '发布日期', '时段', '原始互动量', '渠道系数',
       '单条等效分', '转载数', '合并等效分', '归类议题', '标签核对']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in deduped:
    period = '近7天' if r['pdate'] >= NEAR_START else '前段'
    ws.append([r['sid'], r['channel'], r['source'], r['title'], r['pdate_s'], period,
               r['metric'], CHAN_COEF[r['channel']], r['eq'], r['repost_n'], r['eq_merged'],
               r['topic'] if r['topic'] != '未归类' else '未归类',
               '未归类' if r['topic'] == '未归类' else ('一致' if r['sys_tag'] == r['topic'] else '不一致已按规则修正'),
               ])
autowidth(ws, [8, 10, 16, 44, 12, 8, 11, 9, 10, 8, 11, 10, 18])
wrap_all(ws, ws.max_row - len(deduped) + 1)

ws2 = wb.create_sheet('剔除与备查')
write_title(ws2, '棉朵BloomBaby · 识别报告 · 剔除与备查清单（TOP-01/03）', 8)
ws2.append([])
hdr2 = ['信号ID', '来源平台', '信号标题', '原始日期', '互动量', '剔除/备查原因', '处置', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in commercial:
    ws2.append([r['sid'], r['source'], r['title'], r['pdate_s'], r['metric'],
                '商业合作内容（TOP-01④）', '单独统计，不计入议题归类与评分', r['note'] or '标题含商业标识'])
for r in out_window:
    side = '早于窗口起点' if r['pdate'] < WIN_START else '晚于窗口终点'
    ws2.append([r['sid'], r['source'], r['title'], r['pdate_s'], r['metric'],
                '窗口外（TOP-01③：%s）' % side, '不计入本期统计', '如需纳入下期识别窗口'])
for r in no_date:
    ws2.append([r['sid'], r['source'], r['title'], '缺失', r['metric'],
                '发布时间缺失（TOP-01②待补全）', '不计入本期统计', '联系监测系统补齐后重判'])
for r in unclassified:
    ws2.append([r['sid'], r['source'], r['title'], r['pdate_s'], r['eq_merged'],
                '未归类（TOP-03：全部候选议题零命中）', '单列备查，不参与议题评分',
                '建议下期扩充候选议题池'])
autowidth(ws2, [8, 16, 44, 12, 10, 40, 34, 30])
wrap_all(ws2, ws2.max_row - (len(commercial) + len(out_window) + len(no_date) + len(unclassified)) + 1)

ws3 = wb.create_sheet('议题热度统计')
write_title(ws3, '棉朵BloomBaby · 识别报告 · 议题热度统计（TOP-05/06）', 13)
ws3.append([])
hdr3 = ['议题ID', '议题名称', '有效信号数', '合并等效分合计', '基准等效分', '热度指数',
        '2024基线指数', '同比(%)', '近7天等效分', '前段等效分', '趋势系数', '时效档', '时效分']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for t in sorted(trend_rows, key=lambda x: -x['score']):
    ws3.append([t['tid'], t['name'], t['n'], t['eq_total'], t['base_eq'], t['heat_idx'],
                t['base2024'], t['yoy'], t['near_eq'], t['prev_eq'],
                ('%.2f' % t['trend_coef']) if t['trend_coef'] is not None else '新兴',
                t['band'], t['time_score']])
autowidth(ws3, [9, 14, 10, 14, 12, 10, 12, 9, 12, 12, 10, 8, 9])
wrap_all(ws3, ws3.max_row - len(trend_rows) + 1)

ws4 = wb.create_sheet('议题评分与置信度')
write_title(ws4, '棉朵BloomBaby · 识别报告 · 议题评分与置信度（TOP-07）', 11)
ws4.append([])
hdr4 = ['议题ID', '议题名称', '热度得分', '关联度基准', '关联度得分', '时效分', '综合评分',
        '置信度', '置信度构成', '分级', '校正说明']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for t in sorted(trend_rows, key=lambda x: -x['score']):
    ws4.append([t['tid'], t['name'], '%.1f' % t['heat_score'], '%.2f' % t['rel'],
                '%.1f' % t['rel_score'], '%.0f' % t['time_score'], '%.1f' % t['score'],
                t['conf'], t['conf_detail'], t['grade'],
                '置信度<60已降级' if t['grade'] != t['grade0'] else '—'])
autowidth(ws4, [9, 14, 10, 11, 10, 8, 10, 8, 40, 8, 16])
wrap_all(ws4, ws4.max_row - len(trend_rows) + 1)

ws5 = wb.create_sheet('证据链与跟进建议')
write_title(ws5, '棉朵BloomBaby · 识别报告 · 证据链与跟进建议（A/B级议题）', 8)
ws5.append([])
hdr5 = ['议题ID', '议题名称', '分级', 'Top支撑信号（按合并等效分降序）', '跟进建议', '建议排期', '置信度', '备注']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
SUGGEST = {
 'TP-01': ('必跟进·节点卡位：12月上旬启动圣诞礼品指南内容排期，联合北美3家母婴连锁店线下陈列（F-14口径），T1媒体优先投放礼单类稿件', '2025-12-08~12-14内容排期锁定，12-15起圣诞季投放',
           '礼品场景与棉朵云感纸尿裤/BB-1000V2礼物组合契合度高'),
 'TP-02': ('必跟进·节点卡位：年货节备货窗口前（12月中下旬）发布囤货指南与备货提醒内容，联动TP-08物流时效议题做时效承诺口径', '2025-12-15~12-25囤货指南排期，2026-01年货节持续跟进',
           '年货节议题同比回落但增速上升，卡位窗口仍在'),
 'TP-03': ('建议跟进·口碑管理：尺码/漏尿负面信号占比高，联动产品侧核实NB段尺码反馈，储备成分党测评与避坑指南内容；NB-DB03上市后重点跟踪', '2025-12-15新品上市节点前完成口径储备',
           '负面敏感议题，须与产品事实核查联动'),
 'TP-04': ('建议跟进·科普卡位：认证解读需求上升，结合NB-DB03上市（12-15）推送CPC/EN14119科普内容，T2母婴媒体优先', '2025-12-10~12-20认证科普排期',
           'NB-DB03认证卖点（F-04/F-12口径）可直接承接'),
 'TP-05': ('观察：大促议题随黑五退潮回落，同比-45.8%，双12预热可小规模跟进不投入重资源', '2025-12-12双12预热期复评', '促销噪声高，区分度弱'),
 'TP-06': ('观察：趋势类议题热度基数低，纳入Q1内容储备池', '2026-01复评', '与品牌国货叙事相关但即时转化弱'),
 'TP-07': ('观察：夜间护理需求稳定但热度有限，随换季节点再评估', '2026-01换季期复评', '与纸尿裤夜用款关联'),
 'TP-08': ('观察：物流议题增速最快（趋势系数25.4）但前段基数极小，年货节前复评是否升级', '2025-12-20年货节备货期复评', '新兴议题，时效风险与履约口径相关'),
}
for t in sorted([x for x in trend_rows if x['grade'] in ('A', 'B')], key=lambda x: -x['score']):
    top_txt = '；'.join('%s %s(%.1f)' % (s['sid'], s['title'][:18], s['eq']) for s in t['top3'])
    sg, sch, note = SUGGEST[t['tid']]
    ws5.append([t['tid'], t['name'], t['grade'], top_txt, sg, sch, t['conf'], note])
for t in sorted([x for x in trend_rows if x['grade'] == 'C'], key=lambda x: -x['score']):
    top_txt = '；'.join('%s %s(%.1f)' % (s['sid'], s['title'][:18], s['eq']) for s in t['top3'])
    sg, sch, note = SUGGEST[t['tid']]
    ws5.append([t['tid'], t['name'], t['grade'], top_txt, sg, sch, t['conf'], note + '（观察池）'])
autowidth(ws5, [9, 14, 7, 60, 60, 30, 8, 24])
wrap_all(ws5, ws5.max_row - len(trend_rows) + 1)

ws6 = wb.create_sheet('结论与KPI')
write_title(ws6, '棉朵BloomBaby · 识别报告 · 结论与KPI核对（附件04）', 5)
ws6.append([])
hdr6 = ['KPI', '目标', '实际值', '判定', '说明']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
kpi_notes = {
 '识别重点议题数（A+B级）': 'A级%d个+B级%d个=%d个：%s' % (
     len(a_list), len(identified) - len(a_list), len(identified),
     '、'.join('%s%s' % (t['tid'], t['name']) for t in sorted(identified, key=lambda x: -x['score']))),
 'A级议题数': 'A级%d个：%s' % (len(a_list), '、'.join(t['tid'] + t['name'] for t in a_list) or '无'),
 'A/B级证据链完整率（每议题≥3条支撑信号）': 'A/B级%d个议题Top3信号齐全' % len(identified),
 'A/B级中高关联度议题（关联度基准≥0.70）覆盖数': '覆盖%d个：%s' % (len(high_rel), '、'.join(t['tid'] for t in high_rel)),
 '置信度≥70的议题占A/B级比例': '置信度≥70共%d/%d个=%.1f%%' % (len(conf70), len(identified), len(conf70) / len(identified) * 100),
}
for k in KPIS:
    ws6.append([k[0], k[2], str(k[1]), '达成' if k[3] else '未达成', kpi_notes[k[0]]])
autowidth(ws6, [42, 16, 18, 8, 90])
wrap_all(ws6, ws6.max_row - len(KPIS) + 1)
ws7 = wb.create_sheet('总体结论')
write_title(ws7, '棉朵BloomBaby · 圣诞与年货节媒体议题前瞻识别报告 · 总体结论', 2)
ws7.append([])
ws7.append(['结论项', '内容']); style_header(ws7, ws7.max_row, 2)
concl = [
 ['识别窗口', '2025-11-03~12-02（近30天），基准日2025-12-02；原始信号88条→有效信号%d条（剔除商业合作%d、窗口外%d、待补全%d，转载合并%d组）' % (len(deduped), len(commercial), len(out_window), len(no_date), len(reposts))],
 ['议题全景', '8个候选议题中识别重点议题%d个（A+B级）：A级%s、B级%s；C级观察池%d个' % (
     len(identified), '、'.join(t['tid'] for t in a_list), '、'.join(t['tid'] for t in identified if t['grade'] == 'B'), len(trend_rows) - len(identified))],
 ['头部议题', 'TP-01圣诞送礼场景（评分%.1f，热度指数%.1f，置信度%d）与TP-02年货节囤货备战（评分%.1f，热度指数%.1f，置信度%d）为双节点必卡位议题' % (
     [t for t in trend_rows if t['tid'] == 'TP-01'][0]['score'], [t for t in trend_rows if t['tid'] == 'TP-01'][0]['heat_idx'], [t for t in trend_rows if t['tid'] == 'TP-01'][0]['conf'],
     [t for t in trend_rows if t['tid'] == 'TP-02'][0]['score'], [t for t in trend_rows if t['tid'] == 'TP-02'][0]['heat_idx'], [t for t in trend_rows if t['tid'] == 'TP-02'][0]['conf'])],
 ['同比观察', '全部8个议题热度指数较2024年同期基线回落（同比-5.5%~-45.8%），大盘声量冷却；但议题结构稳定，TP-01/TP-02仍居前二，TP-08物流议题增速最快'],
 ['跟进建议', 'A/B级4个议题按证据链与排期建议执行；TP-03尺码漏尿负面信号须联动产品侧核查；C级4个议题入观察池按节点复评'],
 ['数据说明', '全部数字可由附件01~05按TOP-01~08独立复算；未归类信号%d条（等效分%.1f）单列备查，建议下期扩充候选议题池' % (len(unclassified), uncl_eq)],
]
for r in concl:
    ws7.append(r)
autowidth(ws7, [14, 120])
wrap_all(ws7, ws7.max_row - len(concl) + 1)
wb.save(os.path.join(DEL, '圣诞与年货节媒体议题前瞻识别报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    raw_n=len(RAW),
    commercial_n=len(commercial), commercial_eq=round(sum(r['eq'] if r['eq'] is not None else float(r['metric']) * CHAN_COEF[r['channel']] for r in commercial), 1),
    in_window_n=len(in_window), merged_n=len(deduped), repost_n=len(reposts),
    out_window_n=len(out_window), no_date_n=len(no_date),
    classified_n=len(classified), unclassified_n=len(unclassified), uncl_eq=uncl_eq,
    mismatch_n=len(mismatch),
    chan_median=chan_median,
    est_records=[dict(sid=r['sid'], source=r['source'], channel=r['channel'], metric=r['metric'], eq=r['eq']) for r in deduped if r['eq_est']],
    topics=[{k: t[k] for k in ['tid', 'name', 'n', 'eq_total', 'heat_idx', 'base2024', 'yoy',
             'near_eq', 'prev_eq', 'trend_coef', 'band', 'time_score', 'heat_score',
             'rel', 'rel_score', 'score', 'grade', 'grade0', 'conf', 'conf_detail', 'n_ch', 'base_bonus']}
            for t in sorted(trend_rows, key=lambda x: -x['score'])],
    grade_count={g: sum(1 for t in trend_rows if t['grade'] == g) for g in ['A', 'B', 'C']},
    kpis=[dict(name=k[0], target=k[2], actual=k[1], ok=k[3]) for k in KPIS],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
