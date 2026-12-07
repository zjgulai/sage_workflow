#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037446718492452 媒体关系工作流 > 记录媒体沟通结果
场景：棉朵BloomBaby品牌营销中心，双11媒体沟通周（2025-11-03~11-14）已结束。
各渠道PR/海外组/电商运营同事提交的52条原始「媒体沟通结果登记」（圆桌会议/专访/
直播连线/视频群访/线下沙龙五种形式）需按《双11媒体沟通结果归档规范》归档为
《双11媒体沟通结果归档台账》，作为双11战报复盘与知识库沉淀底表。基准日2025-11-15。
与参考题（7705056692594446080 外联触达记录）差异：本题为活动型沟通结果归档，
含归一结果分类（6类）/意向度判定（A-E）/跟进动作/知识沉淀分类四层派生。
产出：attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, re, sys, datetime as dt
from collections import Counter

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = dt.date(2025, 11, 15)   # 双11沟通周结束次日
CAMPAIGN = "EVT-2025.11 双11媒体沟通周"

# ============ 媒体机构主数据（附件02-机构主数据） ============
# id, name, mtype, tier, uv(万), city, lang, rate(USD), group, audience, topics, coop, last, grade
def M(*a):
    return dict(id=a[0], name=a[1], mtype=a[2], tier=a[3], uv=a[4], city=a[5], lang=a[6],
                rate=a[7], group=a[8], audience=a[9], topics=a[10], coop=a[11],
                last=a[12] if a[12] else None, grade=a[13])
MEDIA = [
 # ---- 母婴亲子 ----
 M('N01','宝宝树母婴频道','母婴亲子','T2',850,'杭州','中文',1200,'G1',['宝妈0-6岁','准妈妈','家庭消费决策人'],['母婴消费','育儿指南','用品测评'],6,'2025-10-20','A'),
 M('N02','妈妈网育儿','母婴亲子','T2',620,'北京','中文',900,'G2',['宝妈0-6岁','新手妈妈'],['育儿干货','母婴用品','孕期护理'],4,'2025-10-08','B'),
 M('N03','亲子时报','母婴亲子','T3',180,'上海','中文',400,'G3',['宝妈0-6岁','二胎家庭'],['亲子生活','儿童成长'],2,'2025-08-20','C'),
 M('N04','Motherly','母婴亲子','T2',380,'New York','英文',1500,'G4',['新手妈妈','0-3岁家庭'],['new parent','baby gear','postpartum'],3,'2025-09-25','B'),
 M('N05','BabyGear Lab','母婴亲子','T1',450,'Austin','英文',2500,'G5',['准妈妈','品质追求型家庭'],['gear reviews','safety testing','stroller'],2,'2025-10-30','B'),
 M('N06','What To Expect','母婴亲子','T2',710,'New York','英文',1800,'G6',['准妈妈','新生儿家庭'],['pregnancy','newborn essentials'],1,'2025-06-30','C'),
 M('N07','Parents.com','母婴亲子','T2',1200,'New York','英文',2200,'G7',['宝妈0-6岁','家庭消费决策人'],['kids products','family travel','children health'],2,'2025-08-11','B'),
 # ---- 时尚生活 ----
 M('N08','城市画报','时尚生活','T2',550,'上海','中文',1600,'G8',['都市中产','新中产'],['生活方式','高端家居','都市消费'],3,'2025-09-02','B'),
 M('N09','ELLE中国','时尚生活','T1',1200,'上海','中文',3000,'G9',['都市中产','品质生活'],['时尚','生活美学','品牌故事'],1,'2025-05-20','C'),
 M('N10','Domino家居','时尚生活','T3',180,'北京','中文',600,'G10',['新中产','家居爱好者'],['家居设计','儿童房','收纳'],2,'2025-09-28','B'),
 M('N11','Apartment Therapy','时尚生活','T2',920,'New York','英文',2000,'G11',['都市中产','新中产'],['home decor','kids rooms','small space'],2,'2025-10-15','B'),
 M('N12','Kinfolk','时尚生活','T2',680,'Copenhagen','英文',2400,'G12',['品质生活','新中产'],['slow living','design','family'],1,'2025-04-10','C'),
 # ---- 数码科技 ----
 M('N13','36氪','数码科技','T1',1500,'北京','中文',2800,'G13',['科技尝鲜','企业家高管'],['创业','科技商业','消费电子'],3,'2025-09-18','B'),
 M('N14','极客公园','数码科技','T2',740,'北京','中文',1500,'G14',['科技尝鲜','数码爱好者'],['数码产品','智能硬件','产品评测'],4,'2025-10-22','A'),
 M('N15','Wired中国','数码科技','T2',410,'上海','中文',1300,'G15',['科技尝鲜','都市中产'],['科技趋势','产品深度评测'],1,'2025-07-08','C'),
 M('N16','TechCrunch','数码科技','T1',1800,'San Francisco','英文',3500,'G16',['科技尝鲜','投资人'],['startups','e-commerce','cross-border'],1,'2025-03-12','C'),
 M('N17','虎嗅','数码科技','T2',520,'北京','中文',1100,'G17',['科技尝鲜','商业观察'],['商业科技','消费趋势'],2,'2025-08-30','C'),
 # ---- 跨境电商 ----
 M('N18','亿邦动力','跨境电商','T2',260,'杭州','中文',900,'G18',['跨境卖家','电商从业者'],['跨境电商','品牌出海','Amazon运营'],5,'2025-10-28','A'),
 M('N19','AMZ123','跨境电商','T2',190,'深圳','中文',600,'G19',['跨境卖家','Amazon卖家'],['Amazon卖家','选品','物流'],4,'2025-10-10','B'),
 M('N20','雨果跨境','跨境电商','T2',150,'杭州','中文',700,'G20',['跨境卖家','独立站卖家'],['跨境选品','合规','独立站'],2,'2025-09-15','B'),
 M('N21','出海笔记','跨境电商','T3',90,'深圳','中文',350,'G21',['新兴跨境卖家','TikTok Shop卖家'],['新兴渠道','达人生态'],1,'2025-07-25','C'),
 # ---- 财经商业 ----
 M('N22','第一财经','财经商业','T1',2200,'上海','中文',3200,'G22',['企业家高管','财经决策人'],['宏观经济','消费','出海企业'],2,'2025-08-25','B'),
 M('N23','21世纪经济报道','财经商业','T2',1100,'深圳','中文',1800,'G23',['企业家高管','财经决策人'],['产业','零售','跨境电商'],3,'2025-09-30','B'),
 M('N24','Bloomberg','财经商业','T1',3000,'New York','英文',5000,'G24',['企业家高管','财经决策人'],['global business','retail','consumer'],1,'2025-02-20','C'),
 # ---- 本地资讯 ----
 M('N25','杭州日报都市圈','本地资讯','T3',350,'杭州','中文',700,'G25',['本地居民','都市中产'],['杭州本地','民生','消费'],2,'2025-10-05','B'),
 M('N26','上海家族','本地资讯','T3',150,'上海','中文',500,'G26',['本地居民','宝妈0-6岁'],['上海本地','亲子','社区'],1,'2025-08-18','C'),
 M('N27','成都商报都市报道','本地资讯','T3',280,'成都','中文',600,'G27',['本地居民','新中产'],['本地生活','消费'],0,None,'-'),
 # ---- 行业垂直 ----
 M('N28','晚点LatePost','行业垂直','T1',320,'上海','中文',2000,'G28',['科技尝鲜','企业家高管'],['科技产业','商业深度'],1,'2025-06-15','C'),
 M('N29','The Information','行业垂直','T1',550,'San Francisco','英文',2600,'G29',['科技尝鲜','投资人'],['tech business','e-commerce','China'],1,'2025-05-30','C'),
 M('N30','母婴产业观察','行业垂直','T2',120,'杭州','中文',800,'G30',['母婴从业者','渠道商'],['母婴产业','渠道动向','B2B观察'],2,'2025-09-10','B'),
]
MEDIA_BY_ID = {m['id']: m for m in MEDIA}
MEDIA_BY_NAME = {m['name']: m for m in MEDIA}

# 简称/别名 → 机构ID（附件02"简称/别名"列的逆向表）
MEDIA_ALIAS = {
 '宝宝树':'N01','宝宝树母婴':'N01','宝树':'N01',
 '妈妈网':'N02','妈妈网育儿频道':'N02',
 '亲子时报':'N03',
 'Motherly':'N04','Motherly US':'N04','motherly':'N04',
 'BabyGear Lab':'N05','BabyGear':'N05','babygearlab':'N05','BabyGearLab':'N05',
 'What To Expect':'N06','whattowexpect':'N06',
 'Parents.com':'N07','Parents':'N07','parents.com':'N07',
 '城市画报':'N08','城市画报Living':'N08',
 'ELLE':'N09','ELLE中国':'N09','ellechina':'N09',
 'Domino':'N10','Domino家居':'N10',
 'Apartment Therapy':'N11','apartmenttherapy':'N11',
 'Kinfolk':'N12','kinfolk':'N12',
 '36氪':'N13','36Kr':'N13','36kr':'N13','36氪创投':'N13',
 '极客公园':'N14','极客公园GeekPark':'N14',
 'Wired中国':'N15','Wired':'N15','wiredchina':'N15',
 'TechCrunch':'N16','techcrunch':'N16','TC':'N16',
 '虎嗅':'N17','虎嗅APP':'N17',
 '亿邦动力':'N18','亿邦':'N18','ebrun':'N18',
 'AMZ123':'N19','amz123':'N19',
 '雨果跨境':'N20','雨果':'N20',
 '出海笔记':'N21',
 '第一财经':'N22','一财':'N22','Yicai':'N22',
 '21世纪经济报道':'N23','21世纪':'N23','21jingji':'N23',
 'Bloomberg':'N24','bloomberg':'N24','彭博':'N24',
 '杭州日报':'N25','杭州日报都市圈':'N25','都市快报':'N25',
 '上海家族':'N26','上海家族报':'N26',
 '成都商报':'N27','成都商报都市报道':'N27',
 '晚点':'N28','晚点LatePost':'N28','LatePost':'N28',
 'The Information':'N29','theinformation':'N29',
 '母婴产业观察':'N30','母婴产业观察传媒':'N30',
}

def media_lookup(name):
    if not name:
        return None
    n = str(name).strip()
    if n in MEDIA_BY_NAME:
        return MEDIA_BY_NAME[n]
    mid = MEDIA_ALIAS.get(n)
    return MEDIA_BY_ID.get(mid) if mid else None

# ============ 联系人库（附件02-联系人库） ============
# name, mid, title, column, prefs, reply, last, email
def J(*a):
    return dict(name=a[0], mid=a[1], title=a[2], column=a[3], prefs=a[4],
                reply=a[5], last=a[6], email=a[7])
JOURNALISTS = [
 J('林晓','N01','母婴编辑','母婴消费观察',['母婴消费','用品测评','育儿指南'],0.82,'2025-10-20','linxiao@***.com'),
 J('陈静','N01','首席记者','深度报道',['母婴行业','品牌故事'],0.65,'2025-08-30','chenjing@***.com'),
 J('王芳','N02','育儿频道主编','育儿干货',['育儿干货','新生儿护理','母婴用品'],0.78,'2025-10-08','wangfang@***.com'),
 J('刘洋','N02','记者','孕期专栏',['孕期','母婴用品'],0.60,'2025-09-19','liuyang@***.com'),
 J('赵敏','N03','内容总监','亲子生活',['亲子生活','儿童成长'],0.55,'2025-08-20','zhaomin@***.com'),
 J('Emily Carter','N04','Senior Editor','New Parent',['new parent','baby gear'],0.70,'2025-09-25','emily.carter@***.com'),
 J('Mike Torres','N05','Gear Editor','Gear Reviews',['stroller','safety testing','car seat'],0.50,'2025-10-30','mtorres@***.com'),
 J('Rachel Kim','N06','Health Editor','Newborn Essentials',['newborn essentials','children health'],0.60,'2025-06-30','rkim@***.com'),
 J('David Park','N07','Family Products Writer','Kids Products',['kids products','family travel'],0.72,'2025-08-11','dpark@***.com'),
 J('苏晴','N08','生活方式主笔','都市消费',['高端家居','都市消费','生活方式'],0.58,'2025-09-02','suqing@***.com'),
 J('张琳','N09','首席记者','品牌故事',['品牌故事','生活美学','时尚'],0.45,'2025-05-20','zhanglin@***.com'),
 J('何俊','N10','家居主编','儿童房',['儿童房','家居设计','收纳'],0.62,'2025-09-28','hejun@***.com'),
 J('Anna Lee','N11','Kids Editor','Kids Rooms',['kids rooms','home decor','small space'],0.68,'2025-10-15','alee@***.com'),
 J('韩梅','N13','消费记者','消费前沿',['消费电子','出海企业','零售'],0.66,'2025-09-18','hanmei@***.com'),
 J('周子昂','N14','硬件主编','硬件评测',['智能硬件','产品评测','数码产品'],0.74,'2025-10-22','zhouza@***.com'),
 J('方骁','N17','科技记者','商业科技',['商业科技','消费趋势'],0.52,'2025-08-30','fangxiao@***.com'),
 J('Alex Chen','N18','出海品牌主编','品牌出海',['品牌出海','Amazon运营','跨境电商'],0.85,'2025-10-28','achen@***.com'),
 J('孙悦','N22','消费记者','消费洞察',['消费','零售','出海企业'],0.60,'2025-08-25','sunyue@***.com'),
 J('郑凯','N23','产业记者','产业观察',['跨境电商','零售','产业'],0.70,'2025-09-30','zhengkai@***.com'),
 J('钱峰','N25','都市圈记者','民生消费',['杭州本地','民生','消费'],0.57,'2025-10-05','qianfeng@***.com'),
 J('沈亦','N28','LatePost记者','商业深度',['科技产业','商业深度'],0.48,'2025-06-15','shenye@***.com'),
 J('吴桐','N30','行业分析师','B2B观察',['母婴产业','渠道动向'],0.50,'2025-09-10','wutong@***.com'),
]
J_BY_NAME = {}
for j in JOURNALISTS:
    J_BY_NAME.setdefault(j['name'], []).append(j)

def journalist_lookup(name, media_id=None):
    if not name:
        return None
    cands = J_BY_NAME.get(str(name).strip(), [])
    if not cands:
        return None
    if media_id:
        for j in cands:
            if j['mid'] == media_id:
                return j
    return cands[0] if len(cands) == 1 else None

# ============ 原始沟通结果记录（附件01数据源，52条） ============
# (rid, date, form_raw, media_raw, contact_raw, topic, summary, result_raw, sediment, registrar, note)
RAW = [
 # ---- 圆桌会议 ----
 ('CR-001','2025-11-04','圆桌','宝宝树','林晓','双11大促机制与战报','圆桌现场顺利，林晓确认双11满减口径可对外引用并索要战报数据包','圆桌完成，沟通顺利','口径确认：满49减8、单件最高8折','PR-小周',''),
 ('CR-002','2025-11-05','圆桌会','宝宝树','林晓','双11大促机制与战报','补充登记：圆桌后群内确认出席名单与直播回放链接','补充登记，圆桌流程正常完成','—','PR-阿May',''),
 ('CR-003','2025-11-05','圆桌会议','妈妈网','王芳','欧洲站黑五预热','王芳对欧洲站黑五机制感兴趣，确认约稿时间下周','圆桌完成，沟通顺利','媒体偏好：偏好欧洲本地化选题','PR-小周',''),
 ('CR-004','2025-11-06','圆桌','ELLE','张琳','圣诞礼品指南预热','张琳婉拒参与圣诞专题，称品牌暂不接母婴推广','圆桌完成，沟通顺利','—','PR-阿May',''),
 ('CR-005','2025-11-06','圆桌讨论','36Kr','韩梅','双11大促机制与战报','韩梅确认约11-12发战报数据稿，确定刊发时间待排期','圆桌完成，沟通顺利','口径确认：GMV=成交额退款前','PR-小周',''),
 ('CR-006','2025-11-07','圆桌','The Information','Tessa Wong','品牌出海故事','英文圆桌，记者问到欧洲站履约时效与退货政策','圆桌完成，但出席名单与登记信息不一致待核实','FAQ新增：欧洲履约时效问答已记录','海外组-小陈',''),
 ('CR-007','2025-11-07','圆桌会','母婴产业观察','吴桐','NB-DB03新品预热','行业媒体圆桌，吴桐对新品预热没兴趣，婉拒参与','圆桌完成，沟通顺利','禁用语提醒：检测表述不得延伸为安全承诺','PR-小周',''),
 ('CR-008','2025-11-08','媒体圆桌','城市画报','苏晴','欧洲站黑五预热','苏晴对黑五专题表示感兴趣，计划跟进，约11-14沙龙二次沟通','圆桌完成，沟通顺利','媒体偏好：偏好生活方式与消费场景结合','PR-小周',''),
 ('CR-009','2025-11-08','圆桌','虎嗅','方骁','双11战报数据口径','虎嗅方骁临时有事未出席圆桌，改天再约','圆桌未出席，对方临时有事缺席','—','PR-阿May',''),
 ('CR-010','2025-11-09','圆桌会议','晚点','沈亦','品牌出海故事','沈亦对出海故事角度感兴趣，确定专题合作意向，约稿时间已确认','圆桌完成，沟通顺利','媒体偏好：偏好商业深度与产业链','PR-小周',''),
 # ---- 专访 ----
 ('CR-011','2025-11-09','专访','Motherly','Emily Carter','NB-DB03新品预热','Emily完成新品专访，承诺刊发英文版测评（11-20）','专访完成，沟通顺利','口径确认：12小时锁水须带实验室条件限定','PR-小周',''),
 ('CR-012','2025-11-09','一对一专访','妈妈网','王芳','欧洲站履约与退货','王芳专访欧洲站履约时效，索要退货政策口径','专访完成，沟通顺利','FAQ新增：欧洲退货政策问答','PR-阿May',''),
 ('CR-013','2025-11-10','一对一专访','妈妈网','王芳','欧洲站履约与退货','补充登记：专访后王芳确认欧洲仓时效数据可引用','专访收尾，流程正常完成','数据引用：欧洲仓履约时效','PR-阿May',''),
 ('CR-014','2025-11-10','深度专访','BabyGear Lab','Mike Torres','NB-DB03新品预热','Mike完成测评专访，确定稿件排期下周','专访完成，沟通顺利','—','PR-小周',''),
 ('CR-015','2025-11-11','专访','What To Expect','Rachel Kim','NB-DB03检测与认证','Rachel Kim已离职，原定专访由机构通知取消','联系人已离职，机构取消专访','—','PR-小周',''),
 ('CR-016','2025-11-12','专访连线','Parents.com','David Park','圣诞礼品指南预热','David对圣诞送礼场景感兴趣，因时间冲突改期至下周','沟通改期，已改期至下周','媒体偏好：偏好送礼场景与家庭决策','PR-阿May',''),
 ('CR-017','2025-11-12','一对一采访','Apartment Therapy','Anna Lee','圣诞礼品指南预热','Anna完成儿童房专题采访，承诺刊发12月专题','专访完成，沟通顺利','—','PR-小周',''),
 ('CR-018','2025-11-12','深访','Kinfolk','北美生活方式编辑','品牌故事深度访谈','Kinfolk深访预约，编辑部调整原对接人离职','联系人已离职，对接人待定','—','PR-小周',''),
 ('CR-019','2025-11-12','专访','第一财经','孙悦','双11战报数据口径','孙悦专访双11战报数据，确认约稿时间11-14','专访完成，沟通顺利','口径确认：同比+38%基准期须写明','PR-阿May',''),
 ('CR-020','2025-11-13','专访','21世纪经济报道','郑凯','欧洲站履约与退货','郑凯已离职，产业组改由新记者对接，原定专访取消','联系人已离职，机构取消专访','—','PR-阿May',''),
 ('CR-021','2025-11-13','一对一专访','亿邦','Alex Chen','双11战报数据口径','Alex完成出海品牌专访，确定稿件下周刊发','专访完成，沟通顺利','—','PR-小周',''),
 ('CR-022','2025-11-11','专访','Domino','何俊','圣诞礼品指南预热','何俊专访儿童房场景，刊发时间口径前后不一致待核实','专访完成，但刊发时间口径前后不一致待核实','—','PR-小周',''),
 ('CR-023','2025-11-14','专访','Bloomberg','企业新闻-Marcus','品牌出海故事','Bloomberg深度专访欧洲站故事，记者问到合规与物流','专访部分完成，对方时间紧只聊了一半','FAQ新增：欧洲合规问答已记录','海外组-小陈',''),
 ('CR-024','2025-11-10','专访','杭州日报','钱峰','品牌出海故事','钱峰专访总部探访，确定稿件明日刊发','专访完成，沟通顺利','媒体偏好：偏好本地企业故事','PR-小周',''),
 ('CR-025','2025-11-11','专访','成都商报','都市报道组','品牌出海故事','成都商报记者专访，记者临时有事未出席','专访未出席，对方临时有事缺席','—','PR-阿May',''),
 ('CR-026','2025-11-13','专访','Wired中国','科技观察员-阿灿','双11战报数据口径','Wired中国专访科技消费角度，对双11数据角度没兴趣','专访完成，沟通顺利','数据引用：出货128万件','PR-小周',''),
 ('CR-027','2025-11-14','专访','亲子时报','赵敏','NB-DB03新品预热','赵敏专访新品，沟通超时只聊了一半，待续','专访部分完成，沟通超时','—','PR-阿May',''),
 # ---- 直播连线 ----
 ('CR-028','2025-11-09','直播连线','AMZ123','站内编辑','双11大促机制与战报','AMZ123直播连线讲解活动机制，站内编辑索要机制说明文档，因时间冲突改期至下周','沟通改期，已改期至下周','—','电商运营-大刘',''),
 ('CR-029','2025-11-10','直播','雨果跨境','跨境观察-阿May','欧洲站黑五预热','雨果跨境直播答疑欧洲站黑五，感兴趣并索要选品建议','直播完成，沟通顺利','媒体偏好：偏好跨境选品与合规','海外组-小陈',''),
 ('CR-030','2025-11-11','直播连麦','TechCrunch','企业新闻编辑','品牌出海故事','TechCrunch直播连麦欧洲站故事，记者问到融资与合规','直播连线部分完成，信号不稳中途结束','FAQ新增：融资合规问答已记录','海外组-小陈','对方留了邮箱 tc.editor@techcrunch.com 勿外传'),
 ('CR-031','2025-11-12','直播连线','BabyGear Lab','Mike Torres','NB-DB03检测数据','Mike直播连线补充测评数据，确定稿件下周刊发','直播连线完成，沟通顺利','数据引用：锁水实验室12小时','PR-小周',''),
 ('CR-032','2025-11-13','直播采访','妈妈网','刘洋','双11大促机制与战报','刘洋直播采访活动机制，刘洋临时有事未出席','直播未出席，对方临时有事缺席','—','PR-阿May',''),
 ('CR-033','2025-11-13','直播连线','出海笔记','平台主理人-阿灿','欧洲站黑五预热','出海笔记直播连线欧洲站选品，感兴趣并计划跟进','','媒体偏好：偏好新兴渠道与达人生态','海外组-小陈',''),
 ('CR-034','2025-11-14','直播','上海家族','亲子版主编','圣诞礼品指南预热','上海家族直播连线圣诞送礼，对方临时有事未出席','直播未出席，对方临时有事缺席','—','PR-小周',''),
 # ---- 视频群访 ----
 ('CR-035','2025-11-10','视频群访','极客公园','周子昂','NB-DB03新品预热','周子昂视频群访新品卖点，确认约稿时间，确定稿件下周刊发','视频群访完成，沟通顺利','媒体偏好：偏好硬件与产品深度','PR-小周',''),
 ('CR-036','2025-11-11','视频群访','极客公园','周子昂','NB-DB03新品预热','补充登记：群访后周子昂确认卖点页链接已收到','视频群访收尾，流程正常完成','—','PR-小周',''),
 ('CR-037','2025-11-11','视频采访','36Kr','韩梅','双11战报数据口径','韩梅视频采访战报数据，确定稿件11-15刊发','视频群访完成，沟通顺利','口径确认：GMV退款前口径','PR-阿May','记者电话13912345678，备注勿外传'),
 ('CR-038','2025-11-12','视频群访','第一财经','孙悦','欧洲站履约与退货','孙悦视频群访欧洲站履约，索要清关时效数据，但口径与已发资料不一致待核实','视频群访完成，但索要数据口径与已发资料不一致待核实','数据引用：欧洲仓履约时效','PR-小周',''),
 ('CR-039','2025-11-12','视频连线','亿邦','Alex Chen','欧洲站黑五预热','Alex视频连线欧洲站黑五，确定专题合作意向但时间冲突改期至下周','沟通改期，已改期至下周','口径确认：黑五机制与双11一致','海外组-小陈',''),
 ('CR-040','2025-11-08','视频群访','杭州日报','钱峰','杭州总部探访','钱峰视频群访品牌故事，感兴趣并约线下探班','视频群访完成，沟通顺利','媒体偏好：偏好本地企业探访','PR-小周',''),
 ('CR-041','2025-11-09','视频群访','杭州日报','钱峰','杭州总部探访','补充登记：群访后钱峰确认探班时间待定','视频群访收尾，流程正常完成','—','PR-小周',''),
 ('CR-042','2025-11-13','线上群访','Motherly','Emily Carter','圣诞礼品指南预热','Emily线上群访圣诞送礼，对方临时有事未出席','视频群访未出席，对方临时有事缺席','—','PR-阿May',''),
 ('CR-043','2025-11-13','视频群访','亲子时报','赵敏','NB-DB03检测认证问答','赵敏视频群访检测认证，沟通超时只聊了一半','视频群访部分完成，沟通超时','禁用语提醒：检测表述注意限定语','PR-小周',''),
 ('CR-044','2025-11-14','视频会议','Apartment Therapy','Anna Lee','欧洲站黑五预热','Anna视频会议欧洲站黑五，感兴趣并索要独立站数据','视频会议部分完成，超时只聊了一半','数据引用：独立站转化数据','PR-阿May',''),
 ('CR-045','2025-11-14','语音信箱留言','成都商报','都市报道组','双11大促机制与战报','成都商报群访活动机制，记者问到本地仓发货','视频群访完成，沟通顺利','FAQ新增：本地仓发货问答','PR-小周',''),
 ('CR-052','2025-11-13','群访','星妈会MCN','商务-小马','达人合作与媒体资源','星妈会MCN群访，推荐母婴达人合作并交换媒体资源','视频群访完成，沟通顺利','—','PR-阿May',''),
 # ---- 线下沙龙 ----
 ('CR-046','2025-11-10','线下沙龙','城市画报','苏晴','欧洲站黑五专题合作','苏晴线下沙龙深度沟通黑五专题，承诺刊发11-20专题','线下沙龙完成，沟通顺利','口径确认：黑五时间11-28起','PR-小周',''),
 ('CR-047','2025-11-11','见面会','ELLE','张琳','圣诞礼品指南预热','张琳见面会再次沟通圣诞专题，表示改期再谈','沟通改期，已改期再谈','—','PR-阿May',''),
 ('CR-048','2025-11-12','线下沙龙','Kinfolk','编辑部-北美','品牌故事深度访谈','Kinfolk线下沙龙（纽约）反响好，编辑想做专题并确定稿件排期','线下沙龙完成，沟通顺利','媒体偏好：偏好慢生活与品牌叙事','海外组-小陈',''),
 ('CR-049','2025-11-14','沙龙','杭州日报','钱峰','杭州总部探访','钱峰沙龙后确认探班改期，原定11-15探班改到11-18','沟通改期，已改期至11-18','—','PR-小周',''),
 ('CR-050','','线下沙龙','亲子时报','赵敏','圣诞礼品指南预热','亲子时报沙龙沟通记录，详情待补','线下沙龙完成，沟通顺利','—','PR-阿May',''),
 # ---- 未建档机构 ----
 ('CR-051','2025-11-10','圆桌','CBME中国孕婴童展组委会','市场部-李经理','双11大促机制与战报','展会组委会圆桌沟通，交换展会合作资料与观众数据口径','圆桌完成，沟通顺利','—','PR-小周',''),
]
assert len(RAW) == 52, len(RAW)
# 记录按 rid 排序输出
RAW.sort(key=lambda r: r[0])

# ============ 归一化规则（与附件03 REC-01~10一致） ============
# REC-04 沟通形式归一：优先级 线下沙龙>圆桌会议>直播连线>专访>视频群访
FORM_RULES = [
 ('线下沙龙', ['沙龙','见面会','线下']),
 ('圆桌会议', ['圆桌','roundtable','Roundtable']),
 ('直播连线', ['直播','直播连麦','带货直播']),
 ('专访',     ['专访','一对一','深访','单独采访','深度采访','单访']),
 ('视频群访', ['群访','视频','线上座谈','视频连线','视频会议','线上群访']),
]
FORM_UNKNOWN_NOTE = '无法归入五种沟通形式枚举'

# REC-05 结果归一：优先级 已失效>待核实>改期>未出席>部分完成>正常完成
RESULT_RULES = [
 ('已失效',   ['机构取消','活动取消','取消活动','合作终止','解约','离职','不再负责','失效','换岗','撤销','停用','取消专访']),
 ('待核实',   ['待核实','存疑','矛盾','不一致','需核实','待确认','信息有误','待复核']),
 ('改期',     ['改期','延期','推迟','顺延','改到','另约','改期至','延至']),
 ('未出席',   ['未出席','爽约','没来','缺席','未参加','临时取消出席','对方没来','临时有事','失约']),
 ('部分完成', ['超时','只聊了一半','中途','时间不够','提前结束','部分完成','没聊完','仓促','时间紧','只进行了一半','超时结束']),
 ('正常完成', ['完成','顺利','圆满','聊完','结束','正常','已完成','进行完毕','圆满结束','顺利结束','顺利完成']),
]
RESULT_PRIORITY = {'待核实': 6, '已失效': 5, '改期': 4, '未出席': 3, '部分完成': 2, '正常完成': 1}
RESULT_ORDER = ['正常完成', '部分完成', '未出席', '改期', '待核实', '已失效', '待补全']

# REC-07 意向度判定：E(已失效)>D(婉拒)>A(承诺刊发)>B(积极信号)>C(一般)，作用于结果摘要
def map_intent(result_class, summary):
    if result_class == '已失效':
        return 'E'
    t = str(summary or '')
    D_KW = ['婉拒', '没兴趣', '不接', '拒绝', '不合适', '暂不', '这次不做', '婉拒了', '不太合适', '先不考虑', '不太方便']
    A_KW = ['承诺刊发', '确定稿件', '排期确定', '确认出稿', '锁定采访', '约稿时间', '承诺出稿', '确定刊发',
            '已排期', '稿件已排期', '确认采访时间', '承诺专题', '确定出稿时间', '锁定专题', '确定专题', '承诺刊发12月']
    B_KW = ['感兴趣', '索要', '要资料', '转给', '内部评审', '看后回复', '想了解', '争取', '约时间', '提议',
            '想做', '计划跟进', '考虑', '希望跟进', '待回复', '想约', '希望约', '待评估', '内部讨论', '待续']
    for kw in D_KW:
        if kw in t: return 'D'
    for kw in A_KW:
        if kw in t: return 'A'
    for kw in B_KW:
        if kw in t: return 'B'
    return 'C'

# REC-08 跟进动作：结果分类特殊类优先，其余按意向度
FOLLOW_RULES = [
 ('已失效',   None, '更新联系人状态'),
 ('待核实',   None, '24小时内核实登记信息'),
 ('改期',     None, '按改期日期重排沟通计划'),
 ('未出席',   None, '48小时内致歉并二次邀约'),
 (None,       'A',  '确认刊发排期并回传资料包'),
 (None,       'B',  '3个工作日内二次跟进'),
 (None,       'D',  '记录婉拒原因，不再主动跟进'),
 (None,       'C',  '纳入复盘观察名单'),
]
def map_followup(result_class, intent):
    for rc, it, act in FOLLOW_RULES:
        if rc is not None and rc == result_class:
            return act
        if rc is None and it == intent:
            return act
    return '纳入复盘观察名单'

# REC-09 沉淀分类：作用于沉淀要点文本，优先级 禁用语>口径>FAQ>数据>偏好>无沉淀
SED_RULES = [
 ('禁用语提醒', ['禁用','别提','不提','慎用','不要说','注意表述','别用','表述注意','不得延伸','绝对化']),
 ('口径确认',   ['口径','价格','活动机制','时间','库存','发言人','承诺','满减','折扣','机制']),
 ('FAQ新增',    ['常见问题','FAQ','被问','记者问','问到','提问','问答']),
 ('数据引用',   ['数据','报告','检测','认证','百分比','销量','出货','复购','GMV','排名','同比','转化']),
 ('媒体偏好',   ['偏好','擅长','关注','栏目','风格','选题','反响']),
]
def map_sediment(text):
    t = str(text or '').strip()
    if not t or t in ('—', '-', '无', '无特殊', '暂无'):
        return '无沉淀'
    for cat, kws in SED_RULES:
        for kw in kws:
            if kw in t:
                return cat
    return '无沉淀'

def map_form(text):
    if not text:
        return 'UNKNOWN'
    t = str(text).strip()
    for form, kws in FORM_RULES:
        for kw in kws:
            if kw in t:
                return form
    return 'UNKNOWN'

def map_result(text):
    if not text:
        return 'UNKNOWN'
    t = str(text)
    for st, kws in RESULT_RULES:
        for kw in kws:
            if kw in t:
                return st
    return 'UNKNOWN'

def topic_key(topic, n=8):
    return re.sub(r'\s+', '', str(topic or ''))[:n]

EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}')
PHONE_RE = re.compile(r'(?<!\d)1[3-9]\d{9}(?!\d)')

def mask_sensitive(text):
    if not text:
        return text, False
    t = str(text)
    hit = bool(EMAIL_RE.search(t) or PHONE_RE.search(t))
    t = EMAIL_RE.sub('[已脱敏-邮箱]', t)
    t = PHONE_RE.sub('[已脱敏-电话]', t)
    return t, hit

def norm_records():
    """归一化+去重合并+待补全判定+派生标记。返回合并后记录列表。"""
    recs = []
    for rid, dt_, form, med, con, topic, summ, res, sed, reg, note in RAW:
        m = media_lookup(med) if med else None
        media_id = m['id'] if m else ('UNKN' if med else '')
        media_name = m['name'] if m else (str(med).strip() if med else '')
        media_type = m['mtype'] if m else ('未建档' if med else '')
        j = journalist_lookup(con, media_id if media_id not in ('UNKN', '') else None)
        if j:
            contact_id, contact_name, contact_flag = j['name'], j['name'], '已匹配'
        else:
            contact_id, contact_name = '', str(con).strip() if con else ''
            contact_flag = '待补全'
        form_n = map_form(form)
        result = map_result(res)
        try:
            cdate = dt.date.fromisoformat(dt_) if dt_ else None
        except Exception:
            cdate = None
        recs.append(dict(rid=rid, cdate=cdate, cdate_s=dt_ or '', form_raw=str(form or ''),
                         form=form_n, media_raw=str(med or ''), media_id=media_id,
                         media_name=media_name, media_type=media_type,
                         contact_raw=str(con or ''), contact_id=contact_id,
                         contact_name=contact_name, contact_flag=contact_flag,
                         topic=str(topic or ''), tkey=topic_key(topic),
                         summary=str(summ or ''), result_raw=str(res or ''),
                         result=result, sediment=str(sed or ''), registrar=reg,
                         note=str(note or '')))
    # ---- 去重合并 REC-06：key=(机构+联系人+主题前8字)，相邻日期差<=3天链式合并 ----
    groups = {}
    for r in recs:
        if not r['cdate']:
            continue
        mk = r['media_id'] if r['media_id'] != 'UNKN' else 'UNKN:' + r['media_raw']
        ck = r['contact_id'] or ('RAW:' + r['contact_raw'])
        groups.setdefault((mk, ck, r['tkey']), []).append(r)
    merged = []
    for key, grp in groups.items():
        grp.sort(key=lambda r: r['cdate'])
        cur = None
        for r in grp:
            if cur is None:
                cur = dict(r, members=[r]); continue
            if (r['cdate'] - cur['members'][-1]['cdate']).days <= 3:
                cur['members'].append(r)
                best = max(cur['members'], key=lambda x: RESULT_PRIORITY.get(x['result'], 0) if x['result'] in RESULT_PRIORITY else -1)
                cur['result'] = best['result']
                cur['summary'] = '；'.join(dict.fromkeys([mm['summary'] for mm in cur['members'] if mm['summary']]))
                cur['sediment'] = '；'.join(dict.fromkeys([mm['sediment'] for mm in cur['members'] if mm['sediment'] and mm['sediment'] != '—']))
                cur['note'] = '；'.join(dict.fromkeys([mm['note'] for mm in cur['members'] if mm['note']]))
                cur['cdate'] = min(mm['cdate'] for mm in cur['members'])
                cur['cdate_s'] = min(mm['cdate_s'] for mm in cur['members'])
                cur['form'] = cur['members'][0]['form']
                cur['form_raw'] = cur['members'][0]['form_raw']
                cur['result_raw'] = '；'.join(dict.fromkeys([mm['result_raw'] for mm in cur['members']]))
                cur['rid'] = cur['members'][0]['rid'] + '+' + r['rid']
                cur['merge_n'] = len(cur['members'])
            else:
                cur['merge_n'] = len(cur['members']); merged.append(cur)
                cur = dict(r, members=[r])
        if cur is not None:
            cur['merge_n'] = len(cur['members']); merged.append(cur)
    for r in recs:
        if not r['cdate']:
            merged.append(dict(r, members=[r], merge_n=1))
    # ---- 待补全判定 + 派生标记 ----
    out = []
    for r in merged:
        missing = []
        if not r['cdate']: missing.append('沟通日期')
        if r['form'] == 'UNKNOWN': missing.append('沟通形式')
        if not r['media_id']: missing.append('机构')
        if not r['tkey']: missing.append('沟通主题')
        if not r['summary']: missing.append('结果摘要')
        if r['result'] == 'UNKNOWN': missing.append('沟通结果')
        # 媒体分级 REC-09
        if r['media_id'] in ('UNKN', ''):
            mclass = '未建档'
        elif r['media_type'] in ('母婴亲子', '时尚生活', '数码科技', '跨境电商', '本地资讯'):
            mclass = '目标媒体'
        else:
            mclass = '非目标媒体（行业观察）'
        # 意向度/跟进/沉淀（先派生，统计时按有效记录口径取用）
        intent = map_intent(r['result'], r['summary'])
        follow = map_followup(r['result'], intent)
        sed_class = map_sediment(r['sediment'])
        # SLA REC-07
        sla = ''
        days = (BASE_DATE - r['cdate']).days if r['cdate'] else None
        if days is not None:
            if r['result'] == '待核实' and days > 2:
                sla = '核实超时'
            elif intent == 'A' and days > 3:
                sla = '刊发确认超时'
            elif r['result'] == '改期':
                sla = '改期待重排'
        summ_m, hit1 = mask_sensitive(r['summary'])
        sed_m, hit2 = mask_sensitive(r['sediment'])
        note_m, hit3 = mask_sensitive(r['note'])
        out.append(dict(r, missing=missing, mclass=mclass, intent=intent, follow=follow,
                        sed_class=sed_class, sla=sla, days=days,
                        result_label=('待补全' if missing else r['result']),
                        summary_m=summ_m, sediment_m=sed_m, note_m=note_m,
                        masked=hit1 or hit2 or hit3))
    return out

records = norm_records()
pending = [r for r in records if r['missing']]
valid = [r for r in records if not r['missing']]

# ============ 统计 ============
stats = {}
stats['raw_n'] = len(RAW)
stats['merged_n'] = len(records)
stats['pending_n'] = len(pending)
stats['valid_n'] = len(valid)
stats['unregistered_n'] = sum(1 for r in valid if r['mclass'] == '未建档')
stats['target_n'] = sum(1 for r in valid if r['mclass'] == '目标媒体')
stats['nontarget_n'] = sum(1 for r in valid if r['mclass'] == '非目标媒体（行业观察）')
stats['result_dist'] = Counter(r['result_label'] for r in records)
stats['form_dist_valid'] = Counter(r['form'] for r in valid)
stats['intent_dist'] = Counter(r['intent'] for r in valid)
stats['follow_dist'] = Counter(r['follow'] for r in valid)
stats['sed_dist'] = Counter(r['sed_class'] for r in valid)
stats['sla_recs'] = {s: [r for r in records if r['sla'] == s] for s in ('核实超时', '刊发确认超时', '改期待重排')}
stats['masked_recs'] = [r for r in records if r['masked']]
stats['contact_pending'] = [r for r in valid if r['contact_flag'] == '待补全']
stats['merge_pairs'] = [r['rid'] for r in records if '+' in r['rid']]
stats['target_orgs'] = len({r['media_id'] for r in valid if r['mclass'] == '目标媒体'})
stats['a_orgs'] = len({(r['media_id'] if r['media_id'] != 'UNKN' else 'UNKN:' + r['media_raw'])
                       for r in valid if r['intent'] == 'A'})

print('原始', stats['raw_n'], '合并后', stats['merged_n'], '待补全', stats['pending_n'], '有效', stats['valid_n'])
print('目标', stats['target_n'], '非目标', stats['nontarget_n'], '未建档', stats['unregistered_n'])
print('结果分布:', dict(stats['result_dist']))
print('形式分布(有效):', dict(stats['form_dist_valid']))
print('意向分布:', dict(stats['intent_dist']), 'A级机构', stats['a_orgs'])
print('跟进分布:', dict(stats['follow_dist']))
print('沉淀分布:', dict(stats['sed_dist']))
print('SLA:', {k: len(v) for k, v in stats['sla_recs'].items()})
print('脱敏', len(stats['masked_recs']), '联系人待补全', len(stats['contact_pending']), '合并对', stats['merge_pairs'])
for r in sorted(records, key=lambda x: (x['cdate'] or dt.date(1900,1,1), x['rid'])):
    print(' %-14s %-10s %-8s %-16s %-10s %-8s %-6s %-8s %-10s %s' % (
        r['rid'], r['cdate_s'], r['form'], r['media_name'][:14], r['contact_name'][:8],
        r['result_label'], r['intent'], r['mclass'][:4], r['sla'] or '-',
        r['missing'] and 'MISS:' + ','.join(r['missing']) or ''))

# ============ 附件01 沟通结果原始记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '原始沟通记录'
ws.append(['棉朵BloomBaby · 附件01 双11媒体沟通结果原始记录汇总（2025-11-03~11-14，基准日2025-11-15）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
ws.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr = ['记录ID', '沟通日期', '沟通形式（原始填写）', '机构名称（原始填写）', '联系人', '沟通主题',
       '结果摘要', '沟通结果登记（原始填写）', '沉淀要点', '登记人', '备注']
ws.append(hdr); style_header(ws, 2, 11)
data = [[rid, dt_, form, med, con, topic, summ, res, sed, reg, note] for rid, dt_, form, med, con, topic, summ, res, sed, reg, note in RAW]
for row in data: ws.append(row)
autowidth(ws, [9, 12, 14, 22, 14, 18, 52, 22, 30, 11, 36])
wrap_all(ws, 3)
ws.append([])
ws.append(['口径说明', '①本表为各渠道同事提交的原始登记，沟通形式/机构名称/沟通结果均为自由文本，可能含简称、别名、不规范写法；②同一媒体同一联系人同一主题的多次登记可能为重复登记或跟进，需按附件03 REC-06归并；③备注列可能含联系方式等敏感信息，归档前须按REC-08脱敏；④沉淀要点为登记人摘录的可复用信息，归档时按REC-09沉淀分类映射。'])
ws.merge_cells(start_row=ws.max_row, start_column=2, end_row=ws.max_row, end_column=11)
for c in ws[ws.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
wb.save(os.path.join(ATT, '附件01_双11媒体沟通结果原始记录.xlsx'))

# ============ 附件02 媒体机构与联系人库 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '机构主数据'
ws.append(['棉朵BloomBaby · 附件02 媒体机构主数据（PR CRM，2025-11-15版）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
ws.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '月访问量(万)', '城市', '语言', '单次合作刊例价(USD)',
       '集团归属', '受众画像标签', '覆盖话题', '历史合作次数', '最近联系日期', '关系等级', '简称/别名']
ws.append(hdr); style_header(ws, 2, 15)
alias_rev = {}
for a, mid in MEDIA_ALIAS.items():
    alias_rev.setdefault(mid, []).append(a)
data = []
for m in MEDIA:
    aliases = '、'.join(sorted(set(alias_rev.get(m['id'], [])) - {m['name']}))
    data.append([m['id'], m['name'], m['mtype'], m['tier'], m['uv'], m['city'], m['lang'],
                 m['rate'], m['group'], '、'.join(m['audience']), '、'.join(m['topics']),
                 m['coop'], m['last'] or '—', m['grade'], aliases])
for row in data: ws.append(row)
autowidth(ws, [8, 18, 10, 6, 12, 14, 8, 16, 9, 30, 30, 11, 12, 8, 32])
wrap_all(ws, 3)
ws.append([])
ws.append(['口径说明', '①"简称/别名"列为原始记录中可能出现的写法，归一时以本列与正式名称匹配；②媒体类型七类：母婴亲子/时尚生活/数码科技/跨境电商/本地资讯/财经商业/行业垂直；③层级T1=权威媒体、T2=垂直媒体、T3=本地/长尾媒体；④刊例价为单次合作参考价（USD），非报价承诺。'])
ws.merge_cells(start_row=ws.max_row, start_column=2, end_row=ws.max_row, end_column=15)
for c in ws[ws.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
ws2 = wb.create_sheet('联系人库')
ws2.append(['棉朵BloomBaby · 附件02 媒体联系人库（2025-11-15版）'])
ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
ws2.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr2 = ['姓名', '所属机构ID', '所属机构', '职务', '专栏/方向', '偏好话题', '历史回复率', '最近联系日期', '联系邮箱（脱敏）']
ws2.append(hdr2); style_header(ws2, 2, 9)
data2 = [[j['name'], j['mid'], MEDIA_BY_ID[j['mid']]['name'], j['title'], j['column'],
          '、'.join(j['prefs']), '%.0f%%' % (j['reply'] * 100), j['last'], j['email']] for j in JOURNALISTS]
for row in data2: ws2.append(row)
autowidth(ws2, [14, 9, 18, 18, 16, 32, 10, 12, 20])
wrap_all(ws2, 3)
ws2.append([])
ws2.append(['口径说明', '①联系人按"机构ID+姓名"匹配；②历史回复率=历史沟通中对方有效回复占比；③邮箱已脱敏，仅供识别，不对外提供。'])
ws2.merge_cells(start_row=ws2.max_row, start_column=2, end_row=ws2.max_row, end_column=9)
for c in ws2[ws2.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
wb.save(os.path.join(ATT, '附件02_媒体机构与联系人库.xlsx'))

# ============ 附件03 沟通结果归档规范与口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '归档规则'
ws.append(['棉朵BloomBaby · 附件03 双11媒体沟通结果归档规范与口径（REC-01~10，2025-11-15版）'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, 2, 4)
rules = [
 ['REC-01', '机构归一', '机构名称按附件02正式名称、简称/别名列匹配；匹配成功→取机构ID与正式名称；匹配失败但原文非空→机构ID记"UNKN"、机构类型记"未建档"；原文为空→按必填字段判定为待补全', '未建档记录保留但不计入目标/非目标媒体统计'],
 ['REC-02', '联系人归一', '按"机构ID+姓名"在附件02联系人库匹配；匹配成功→记录联系人姓名；匹配失败→联系人字段记"待补全（原文：XX）"，记录仍有效', '联系人待补全不影响记录有效性'],
 ['REC-03', '必填字段', '沟通日期、沟通形式、机构、沟通主题、结果摘要、沟通结果6项缺一→该记录判"待补全"', '待补全记录单列清单，不参与结果分类/意向度/形式/分级统计'],
 ['REC-04', '沟通形式归一', '沟通形式按关键词映射枚举：线下沙龙>圆桌会议>直播连线>专访>视频群访（映射关键词见本表下方"沟通形式枚举"）；无法识别→按必填字段判定为待补全', '枚举外写法（如"语音信箱留言"）无法归一'],
 ['REC-05', '结果归一', '沟通结果登记按关键词映射枚举：已失效>待核实>改期>未出席>部分完成>正常完成（映射关键词见本表下方"结果分类映射表"）；无法映射→按必填字段判定为待补全', '以映射结果为准，原文保留在登记结果列'],
 ['REC-06', '去重合并', '归一后同一（机构ID+联系人+主题前8字）组合下，沟通日期相差≤3天（72小时窗口）的记录合并为一条：保留最早沟通日期、沟通形式取最早记录形式、归一结果取成员中优先级最高者（结果优先级：待核实>已失效>改期>未出席>部分完成>正常完成）、摘要/沉淀要点/备注合并（分号连接去重）、登记次数=合并条数；间隔>3天的后续沟通不合并', '重复登记合并为一条有效记录'],
 ['REC-07', '时效标记', '基准日2025-11-15；①结果分类=待核实且沟通日期距基准日>2个自然日→标"核实超时"；②意向度=A且距基准日>3个自然日→标"刊发确认超时"；③结果分类=改期→标"改期待重排"；同时命中按①>②>③取第一个', '超时/待重排记录列入异常与待办清单'],
 ['REC-08', '敏感信息脱敏', '摘要、沉淀要点与备注中出现11位手机号或邮箱地址→替换为"[已脱敏-电话]"/"[已脱敏-邮箱]"，记录标记"含敏感信息已脱敏"', '脱敏后方可进入正式台账'],
 ['REC-09', '媒体分级', '机构类型∈{母婴亲子,时尚生活,数码科技,跨境电商,本地资讯}→"目标媒体"；∈{财经商业,行业垂直}→"非目标媒体（行业观察）"；机构未建档→"未建档"', '非目标媒体记录保留但不计入目标媒体触达统计'],
 ['REC-10', '统计口径', '①原始记录数=附件01行数；②合并后记录数=去重合并后条数；③结果分类分布以合并后全部记录（含待补全）为分母；④意向度/跟进动作/沉淀分类/沟通形式分布以有效记录（合并后剔除待补全）为分母；⑤媒体分级统计以有效记录为分母；⑥KPI核对：家=按机构去重计数（未建档按原文各计1家），场次=有效记录条数', '所有占比须标注分母'],
 ['OUT-1', '交付要求', '输出《双11媒体沟通结果归档台账》：沟通结果明细（归一后）、结果分类统计、意向度与跟进统计、沟通形式统计、媒体分级统计、知识沉淀汇总、KPI核对、异常与待办清单（核实超时/刊发确认超时/改期待重排/待补全/脱敏/未建档/联系人待补全）', '—'],
]
for row in rules: ws.append(row)
autowidth(ws, [10, 16, 100, 44])
wrap_all(ws, 3)
ws.append([])
ws.append(['口径说明', '①处理顺序=字段归一→去重合并→必填判定→时效/脱敏/分级→派生（意向度/跟进/沉淀）→统计；②意向度判定优先级E>D>A>B>C，作用于合并后结果摘要；③跟进动作判定优先级：结果分类特殊类（已失效/待核实/改期/未出席）优先，其余按意向度A>B>D>C。'])
ws.merge_cells(start_row=ws.max_row, start_column=2, end_row=ws.max_row, end_column=4)
for c in ws[ws.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws2 = wb.create_sheet('结果分类映射表')
ws2.append(['棉朵BloomBaby · 附件03 登记沟通结果→归一结果分类映射表'])
ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
ws2.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr2 = ['归一结果分类', '关键词（命中任一即映射）', '说明']
ws2.append(hdr2); style_header(ws2, 2, 3)
data2 = [
 ['正常完成', '完成、顺利、圆满、聊完、结束、正常、已完成、进行完毕、圆满结束、顺利结束、顺利完成', '沟通按计划完成'],
 ['部分完成', '超时、只聊了一半、中途、时间不够、提前结束、部分完成、没聊完、仓促、时间紧、只进行了一半、超时结束', '沟通中途结束或未达预期时长'],
 ['未出席', '未出席、爽约、没来、缺席、未参加、临时取消出席、对方没来、临时有事、失约', '对方未参加且无有效沟通'],
 ['改期', '改期、延期、推迟、顺延、改到、另约、改期至、延至', '沟通改到后续日期，产生重排跟进'],
 ['待核实', '待核实、存疑、矛盾、不一致、需核实、待确认、信息有误、待复核', '登记信息矛盾或需二次确认'],
 ['已失效', '机构取消、活动取消、取消活动、合作终止、解约、离职、不再负责、失效、换岗、撤销、停用、取消专访', '联系人/机构/活动失效'],
]
for row in data2: ws2.append(row)
autowidth(ws2, [14, 90, 36])
wrap_all(ws2, 3)
ws2.append([])
ws2.append(['口径说明', '按已失效→待核实→改期→未出席→部分完成→正常完成的顺序首个命中生效；原文不在关键词内→待补全；"临时取消出席"归未出席，"机构取消活动"归已失效。'])
ws2.merge_cells(start_row=ws2.max_row, start_column=2, end_row=ws2.max_row, end_column=3)
for c in ws2[ws2.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws3 = wb.create_sheet('沟通形式枚举')
ws3.append(['棉朵BloomBaby · 附件03 沟通形式归一枚举表'])
ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
ws3.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr3 = ['归一沟通形式', '可识别原文写法']
ws3.append(hdr3); style_header(ws3, 2, 2)
data3 = [
 ['线下沙龙', '沙龙、见面会、线下、闭门沙龙、线下见面会'],
 ['圆桌会议', '圆桌、圆桌会、圆桌会议、圆桌讨论、媒体圆桌、roundtable'],
 ['直播连线', '直播、直播连线、直播连麦、直播采访、带货直播'],
 ['专访', '专访、一对一、深访、单独采访、深度采访、单访、一对一采访、一对一专访、专访连线'],
 ['视频群访', '群访、视频群访、视频采访、视频连线、视频会议、线上群访、线上座谈'],
]
for row in data3: ws3.append(row)
autowidth(ws3, [14, 70])
wrap_all(ws3, 3)
ws3.append([])
ws3.append(['口径说明', '按线下沙龙→圆桌会议→直播连线→专访→视频群访的顺序首个命中生效；枚举外写法（如"语音信箱留言""微信语音通话"）无法归一→待补全。'])
ws3.merge_cells(start_row=ws3.max_row, start_column=2, end_row=ws3.max_row, end_column=2)
for c in ws3[ws3.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws4 = wb.create_sheet('意向度判定规则')
ws4.append(['棉朵BloomBaby · 附件03 意向度判定规则（作用于合并后结果摘要）'])
ws4.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
ws4.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr4 = ['意向度', '判定条件（按优先级首个命中）', '含义']
ws4.append(hdr4); style_header(ws4, 2, 3)
data4 = [
 ['E-失效', '归一结果分类=已失效', '沟通关系失效，无意向判定意义'],
 ['D-低意向', '摘要命中婉拒类关键词：婉拒、没兴趣、不接、拒绝、不合适、暂不、这次不做、婉拒了、不太合适、先不考虑、不太方便', '对方明确拒绝或无兴趣'],
 ['A-高意向', '摘要命中承诺类关键词：承诺刊发、确定稿件、排期确定、确认出稿、锁定采访、约稿时间、承诺出稿、确定刊发、已排期、稿件已排期、确认采访时间、承诺专题、确定出稿时间、锁定专题、确定专题、承诺刊发12月', '已承诺稿件/刊发/排期，确定性最高'],
 ['B-中意向', '摘要命中积极类关键词：感兴趣、索要、要资料、转给、内部评审、看后回复、想了解、争取、约时间、提议、想做、计划跟进、考虑、希望跟进、待回复、想约、希望约、待评估、内部讨论、待续', '有正面反馈或待跟进信号'],
 ['C-一般', '以上均未命中', '正常完成但无明确后续信号'],
]
for row in data4: ws4.append(row)
autowidth(ws4, [10, 110, 30])
wrap_all(ws4, 3)
ws4.append([])
ws4.append(['口径说明', '判定优先级E>D>A>B>C；E由归一结果分类直接判定，其余按结果摘要关键词首个命中生效；待补全记录不参与意向度统计。'])
ws4.merge_cells(start_row=ws4.max_row, start_column=2, end_row=ws4.max_row, end_column=3)
for c in ws4[ws4.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws5 = wb.create_sheet('跟进动作映射')
ws5.append(['棉朵BloomBaby · 附件03 跟进动作映射表'])
ws5.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
ws5.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr5 = ['判定条件（按优先级首个命中）', '跟进动作']
ws5.append(hdr5); style_header(ws5, 2, 2)
data5 = [
 ['归一结果分类=已失效', '更新联系人状态'],
 ['归一结果分类=待核实', '24小时内核实登记信息'],
 ['归一结果分类=改期', '按改期日期重排沟通计划'],
 ['归一结果分类=未出席', '48小时内致歉并二次邀约'],
 ['意向度=A（且结果分类非上述四类）', '确认刊发排期并回传资料包'],
 ['意向度=B（且结果分类非上述四类）', '3个工作日内二次跟进'],
 ['意向度=D（且结果分类非上述四类）', '记录婉拒原因，不再主动跟进'],
 ['意向度=C（且结果分类非上述四类）', '纳入复盘观察名单'],
]
for row in data5: ws5.append(row)
autowidth(ws5, [46, 30])
wrap_all(ws5, 3)

ws6 = wb.create_sheet('沉淀分类映射')
ws6.append(['棉朵BloomBaby · 附件03 知识沉淀分类映射表（作用于沉淀要点文本）'])
ws6.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
ws6.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr6 = ['沉淀分类', '关键词（命中任一即映射）', '说明']
ws6.append(hdr6); style_header(ws6, 2, 3)
data6 = [
 ['禁用语提醒', '禁用、别提、不提、慎用、不要说、注意表述、别用、表述注意、不得延伸、绝对化', '涉及禁用语/限定语/合规表述提醒'],
 ['口径确认', '口径、价格、活动机制、时间、库存、发言人、承诺、满减、折扣、机制', '对外口径/价格/机制确认'],
 ['FAQ新增', '常见问题、FAQ、被问、记者问、问到、提问、问答', '记者提问沉淀为FAQ'],
 ['数据引用', '数据、报告、检测、认证、百分比、销量、出货、复购、GMV、排名、同比、转化', '可引用数据/报告/认证信息'],
 ['媒体偏好', '偏好、擅长、关注、栏目、风格、选题、反响', '媒体偏好与选题倾向'],
 ['无沉淀', '（沉淀要点为空或为"—/无/无特殊"，或以上均未命中）', '无可复用沉淀'],
]
for row in data6: ws6.append(row)
autowidth(ws6, [12, 80, 40])
wrap_all(ws6, 3)
ws6.append([])
ws6.append(['口径说明', '按禁用语提醒→口径确认→FAQ新增→数据引用→媒体偏好→无沉淀的顺序首个命中生效；去重合并记录的沉淀要点合并后按同一规则判定。'])
ws6.merge_cells(start_row=ws6.max_row, start_column=2, end_row=ws6.max_row, end_column=3)
for c in ws6[ws6.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
wb.save(os.path.join(ATT, '附件03_沟通结果归档规范与口径.xlsx'))
print('att03 saved')

# ============ 附件04 双11沟通活动安排与目标 ============
sched = [
 ['2025-11-03~11-05', '圆桌会议', '3场', '双11大促机制与战报口径、欧洲站黑五预热'],
 ['2025-11-05~11-07', '专访', '5场', 'NB-DB03新品预热、品牌出海故事'],
 ['2025-11-08~11-10', '直播连线', '3场', '双11机制答疑、欧洲站黑五答疑'],
 ['2025-11-08~11-12', '视频群访', '6场', '新品卖点、战报数据口径、欧洲站履约'],
 ['2025-11-10~11-14', '线下沙龙', '4场', '黑五专题、圣诞礼品指南、品牌出海故事'],
 ['2025-11-03~11-14', '全部形式', '计划合计43场', '覆盖目标媒体16家以上，沉淀可复用口径/FAQ/媒体偏好'],
]
hdr = ['日期', '沟通形式', '场次安排', '主题/说明']
wb2 = openpyxl.Workbook()
wsA = wb2.active; wsA.title = '活动安排'
wsA.append(['棉朵BloomBaby · 附件04 双11媒体沟通周活动安排与目标（2025-11-03~11-14，基准日2025-11-15）'])
wsA.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
wsA.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
wsA.append(hdr); style_header(wsA, 2, 4)
for row in sched: wsA.append(row)
autowidth(wsA, [20, 12, 12, 60])
wrap_all(wsA, 3)
wsB = wb2.create_sheet('KPI目标')
wsB.append(['棉朵BloomBaby · 附件04 双11媒体沟通周KPI目标'])
wsB.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
wsB.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdrB = ['KPI编号', '指标', '目标值', '统计口径（附件03 REC-10）']
wsB.append(hdrB); style_header(wsB, 2, 4)
kpis = [
 ['KPI-1', '有效沟通记录', '≥40场', '有效记录（合并后剔除待补全）条数'],
 ['KPI-2', '目标媒体覆盖', '≥16家', '有效记录中目标媒体去重机构数（家=去重机构）'],
 ['KPI-3', '高意向（A级）媒体', '≥13家', '有效记录中意向度=A的去重机构数（未建档按原文各计1家）'],
 ['KPI-4', '圆桌会议场次', '≥8场', '有效记录中归一沟通形式=圆桌会议的条数'],
 ['KPI-5', '待补全记录', '≤4条', '合并后判定为待补全的记录条数'],
]
for row in kpis: wsB.append(row)
autowidth(wsB, [10, 20, 10, 70])
wrap_all(wsB, 3)
wsC = wb2.create_sheet('口径要点')
wsC.append(['棉朵BloomBaby · 附件04 口径要点与背景'])
wsC.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
wsC.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdrC = ['项目', '内容', '说明']
wsC.append(hdrC); style_header(wsC, 2, 3)
bg = [
 ['活动编号', CAMPAIGN, '关联正式活动：双11大促（2025-11-08~11-21）与黑五预热（11-28~12-02）'],
 ['沟通窗口', '2025-11-03 ~ 2025-11-14', '共12天，基准日2025-11-15'],
 ['核心主题', '①双11大促机制与战报口径；②欧洲站黑五预热与履约；③NB-DB03云感纸尿裤新品预热（2025-12-15上市）；④圣诞礼品指南预热；⑤品牌出海故事', '五类主题并行'],
 ['沟通形式', '圆桌会议/专访（含一对一、深访、专访连线）/直播连线/视频群访/线下沙龙', '五种形式，归一枚举见附件03'],
 ['本轮发言人', '品牌营销中心总监 林晚秋', '统一对外口径'],
 ['关键口径（可对外）', '双11纸尿裤/湿巾满49美元减8美元、单件最高8折；NB-DB03实验室条件12小时锁水（须带限定语）；品牌2025年1-10月累计出货128万件；欧洲仓履约时效以已发资料为准', '须引用事实清单编号对外使用'],
 ['台账用途', '本台账为双11战报复盘、超时跟进与知识库沉淀底表，供周会汇报与黑五沟通轮复用', '—'],
]
for row in bg: wsC.append(row)
autowidth(wsC, [16, 70, 50])
wrap_all(wsC, 3)
wb2.save(os.path.join(ATT, '附件04_双11媒体沟通活动安排与目标.xlsx'))
print('att04 saved')

# ============ 附件05 知识沉淀口径与数据字典 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '沉淀要点分类'
ws.append(['棉朵BloomBaby · 附件05 知识沉淀口径与数据字典'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
ws.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr = ['沉淀分类', '沉淀要点示例', '沉淀去向']
ws.append(hdr); style_header(ws, 2, 3)
sed_ex = [
 ['口径确认', '满49减8、单件最高8折；GMV=成交额退款前；黑五机制与双11一致', '对外口径库（须带事实编号引用）'],
 ['数据引用', '欧洲仓履约时效；分渠道GMV同比+38%；出货128万件；锁水实验室12小时', '数据口径库（须带口径限定语）'],
 ['禁用语提醒', '检测表述不得延伸为安全承诺；绝对化表述慎用', '禁用语清单更新'],
 ['FAQ新增', '欧洲履约时效问答；欧洲退货政策问答；融资合规问答；本地仓发货问答', '媒体FAQ知识库'],
 ['媒体偏好', '偏好欧洲本地化选题；偏好生活方式与消费场景结合；偏好商业深度与产业链；偏好本地企业故事', '媒体偏好画像更新'],
 ['无沉淀', '—', '不沉淀'],
]
for row in sed_ex: ws.append(row)
autowidth(ws, [12, 70, 36])
wrap_all(ws, 3)
ws2 = wb.create_sheet('对外口径与禁用语')
ws2.append(['棉朵BloomBaby · 附件05 对外口径要点与禁用语清单'])
ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws2.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr2 = ['编号', '类别', '内容', '级别']
ws2.append(hdr2); style_header(ws2, 2, 4)
kb = [
 ['F-10', '活动机制', '双11活动期2025-11-08~11-21：纸尿裤与湿巾品类满49美元减8美元，单件最高可享8折；黑五机制同口径', 'L1'],
 ['F-01', '经营数据', '2025年双11第一周（11-08~11-14）全渠道GMV 240万美元（约合人民币1,704万元），同比增长38%；GMV=渠道成交额（退款前）', 'L2'],
 ['F-02', '经营数据', '2025年1-10月累计出货128万件，覆盖纸尿裤、湿巾、喂养、家居、玩具、服饰全品类；出货量=品牌向渠道发货件数', 'L2'],
 ['F-12', '新品卖点', 'NB-DB03核心卖点：云朵般柔软表层材质，实验室条件下12小时锁水；宣传须带"实验室条件"限定语', 'L2'],
 ['F-09', '组织信息', '品牌对外统一发言人为品牌营销中心总监林晚秋', 'L1'],
 ['N-05', '禁用', '竞品点名贬损表述（如"优于XX品牌""碾压XX"）', 'L2'],
 ['N-06', '禁用', '无事实编号支持的绝对化用语（"最安全""第一""顶级""100%有效"）', 'L2'],
 ['N-08', '禁用', '未经法务审定的延伸安全声明（"零添加""医用级""100%纯天然""不过敏保证"）', 'L3'],
]
for row in kb: ws2.append(row)
autowidth(ws2, [8, 12, 80, 8])
wrap_all(ws2, 3)
ws3 = wb.create_sheet('数据字典与噪声说明')
ws3.append(['棉朵BloomBaby · 附件05 数据字典与噪声说明'])
ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
ws3.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr3 = ['字段/项目', '说明', '备注']
ws3.append(hdr3); style_header(ws3, 2, 3)
dd = [
 ['沟通日期', 'YYYY-MM-DD；缺失日期的记录无法参与去重合并，直接判待补全', '附件01约定格式'],
 ['沟通形式', '自由文本，可能含简称/别名/不规范写法（如"圆桌会""媒体圆桌""直播连麦""线上群访""见面会"）', '按附件03 REC-04归一'],
 ['机构名称', '自由文本，可能含正式名/简称/别名（如"36Kr""亿邦""晚点""一财"）；未建档机构（如展会组委会、MCN）不在附件02', '按附件03 REC-01归一'],
 ['联系人', '自由文本；附件02联系人库仅覆盖部分对接人，库内无匹配记"待补全（原文：XX）"', '按附件03 REC-02归一'],
 ['沟通结果登记', '自由文本，可能含同义表述（如"沟通超时只聊了一半""对方临时有事未出席""表示改期再谈"）', '按附件03 REC-05归一'],
 ['沉淀要点', '登记人摘录的可复用信息；"—"表示无沉淀', '按附件03沉淀分类映射'],
 ['备注', '可能含手机号/邮箱等敏感信息，归档前须按REC-08脱敏', '—'],
 ['噪声声明', '①同一沟通事件可能被多名同事重复登记（≤3天窗口内合并）；②个别记录缺日期/形式无法归一/结果为空；③个别机构与联系人未建档', '均须显式识别而非静默忽略'],
]
for row in dd: ws3.append(row)
autowidth(ws3, [16, 80, 40])
wrap_all(ws3, 3)
wb.save(os.path.join(ATT, '附件05_知识沉淀口径与数据字典.xlsx'))
print('att05 saved')

# ============ deliverable 双11媒体沟通结果归档台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '沟通结果明细'
ws.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账（基准日2025-11-15）· 沟通结果明细'])
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=20)
ws.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr = ['归一记录ID', '沟通日期', '沟通形式', '机构ID', '机构名称', '媒体类型', '媒体分级', '联系人', '联系人状态',
       '沟通主题', '归一结果分类', '意向度', '跟进动作', '沉淀分类', 'SLA标记', '结果摘要（脱敏后）',
       '沉淀要点（脱敏后）', '登记次数', '距基准日(天)', '归档判定']
ws.append(hdr); style_header(ws, 2, 20)
data = []
INTENT_NAME = {'A': 'A-高意向', 'B': 'B-中意向', 'C': 'C-一般', 'D': 'D-低意向', 'E': 'E-失效'}
for r in sorted(records, key=lambda x: (x['cdate'] or dt.date(1900,1,1), x['rid'])):
    data.append([r['rid'], r['cdate_s'], r['form'], r['media_id'] or '—', r['media_name'] or '—',
                 r['media_type'] or '—', r['mclass'], r['contact_name'] or '—', r['contact_flag'],
                 r['topic'], r['result_label'], INTENT_NAME[r['intent']], r['follow'], r['sed_class'],
                 r['sla'] or '—', r['summary_m'], r['sediment_m'] or '—', r['merge_n'],
                 r['days'] if r['days'] is not None else '—', '有效' if not r['missing'] else '待补全'])
for row in data: ws.append(row)
autowidth(ws, [13, 11, 10, 8, 17, 10, 14, 13, 9, 17, 11, 9, 20, 10, 11, 46, 30, 8, 10, 9])
wrap_all(ws, 3)
ws.append([])
ws.append(['口径说明', '①归一记录ID形如CR-001+CR-002表示去重合并（登记次数=合并条数）；②"待补全"记录集中列示并以归档判定列标注；③摘要/沉淀要点已按REC-08脱敏；④意向度/跟进/沉淀/SLA按附件03规则派生，待补全记录的派生字段仅供参考不计入统计。'])
ws.merge_cells(start_row=ws.max_row, start_column=2, end_row=ws.max_row, end_column=20)
for c in ws[ws.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws2 = wb.create_sheet('结果分类统计')
ws2.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · 结果分类统计（REC-10③）'])
ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws2.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr2 = ['归一结果分类', '记录数', '占比(%)', '分母说明']
ws2.append(hdr2); style_header(ws2, 2, 4)
data2 = []
for s in RESULT_ORDER:
    n = stats['result_dist'].get(s, 0)
    data2.append([s, n, '%.1f' % (n / stats['merged_n'] * 100), '合并后全部记录%d条' % stats['merged_n']])
data2.append(['合计', stats['merged_n'], '100.0', '—'])
for row in data2: ws2.append(row)
autowidth(ws2, [16, 9, 10, 34])
wrap_all(ws2, 3)
ws2.append([])
ws2.append(['口径说明', '分母=去重合并后全部记录（含待补全）；待补全记录单列一桶；占比=该分类条数÷合并后记录总数。'])
ws2.merge_cells(start_row=ws2.max_row, start_column=2, end_row=ws2.max_row, end_column=4)
for c in ws2[ws2.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws3 = wb.create_sheet('意向度与跟进统计')
ws3.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · 意向度与跟进统计（REC-10④）'])
ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws3.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr3 = ['统计项', '类别', '记录数', '占比(%)']
ws3.append(hdr3); style_header(ws3, 2, 4)
data3 = []
for it in ['A', 'B', 'C', 'D', 'E']:
    n = stats['intent_dist'].get(it, 0)
    data3.append(['意向度', INTENT_NAME[it], n, '%.1f' % (n / stats['valid_n'] * 100)])
for f in ['确认刊发排期并回传资料包', '3个工作日内二次跟进', '记录婉拒原因，不再主动跟进',
          '纳入复盘观察名单', '更新联系人状态', '24小时内核实登记信息', '按改期日期重排沟通计划', '48小时内致歉并二次邀约']:
    n = stats['follow_dist'].get(f, 0)
    data3.append(['跟进动作', f, n, '%.1f' % (n / stats['valid_n'] * 100)])
data3.append(['分母说明', '有效记录%d条（合并后%d条-待补全%d条）' % (stats['valid_n'], stats['merged_n'], stats['pending_n']), '', ''])
for row in data3: ws3.append(row)
autowidth(ws3, [10, 30, 9, 10])
wrap_all(ws3, 3)
ws3.append([])
ws3.append(['口径说明', '分母=有效记录（合并后剔除待补全）；意向度E仅对应已失效结果；跟进动作按附件03映射表判定。'])
ws3.merge_cells(start_row=ws3.max_row, start_column=2, end_row=ws3.max_row, end_column=4)
for c in ws3[ws3.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws4 = wb.create_sheet('沟通形式统计')
ws4.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · 沟通形式统计（REC-10④）'])
ws4.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws4.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr4 = ['归一沟通形式', '记录数', '占比(%)', '说明']
ws4.append(hdr4); style_header(ws4, 2, 4)
FORM_ORDER = ['圆桌会议', '专访', '直播连线', '视频群访', '线下沙龙']
data4 = []
for f in FORM_ORDER:
    n = stats['form_dist_valid'].get(f, 0)
    data4.append([f, n, '%.1f' % (n / stats['valid_n'] * 100), '有效记录中归一沟通形式计数'])
data4.append(['有效记录合计', stats['valid_n'], '100.0', '合并后%d条-待补全%d条' % (stats['merged_n'], stats['pending_n'])])
for row in data4: ws4.append(row)
autowidth(ws4, [14, 9, 10, 44])
wrap_all(ws4, 3)
ws4.append([])
ws4.append(['口径说明', '分母=有效记录（合并后剔除待补全）；场次=有效归档记录条数（含未出席/改期/部分完成，因沟通组织行为已发生）。'])
ws4.merge_cells(start_row=ws4.max_row, start_column=2, end_row=ws4.max_row, end_column=4)
for c in ws4[ws4.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws5 = wb.create_sheet('媒体分级统计')
ws5.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · 媒体分级统计（REC-09/REC-10⑤）'])
ws5.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws5.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr5 = ['媒体分级', '记录数', '占比(%)', '说明']
ws5.append(hdr5); style_header(ws5, 2, 4)
data5 = [
 ['目标媒体', stats['target_n'], '%.1f' % (stats['target_n'] / stats['valid_n'] * 100), '母婴亲子/时尚生活/数码科技/跨境电商/本地资讯'],
 ['非目标媒体（行业观察）', stats['nontarget_n'], '%.1f' % (stats['nontarget_n'] / stats['valid_n'] * 100), '财经商业/行业垂直，保留记录不计入目标触达'],
 ['未建档', stats['unregistered_n'], '%.1f' % (stats['unregistered_n'] / stats['valid_n'] * 100), '机构库无匹配，待建档后补录'],
 ['有效记录合计', stats['valid_n'], '100.0', '合并后%d条-待补全%d条' % (stats['merged_n'], stats['pending_n'])],
]
for row in data5: ws5.append(row)
autowidth(ws5, [24, 9, 10, 50])
wrap_all(ws5, 3)
ws5.append([])
ws5.append(['口径说明', '分母=有效记录（合并后剔除待补全）；占比=该分级条数÷有效记录数。'])
ws5.merge_cells(start_row=ws5.max_row, start_column=2, end_row=ws5.max_row, end_column=4)
for c in ws5[ws5.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws6 = wb.create_sheet('知识沉淀汇总')
ws6.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · 知识沉淀汇总（REC-10④）'])
ws6.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
ws6.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr6 = ['沉淀分类', '记录数', '占比(%)', '沉淀去向']
ws6.append(hdr6); style_header(ws6, 2, 4)
SED_DEST = {'口径确认': '对外口径库', '数据引用': '数据口径库', '禁用语提醒': '禁用语清单更新',
            'FAQ新增': '媒体FAQ知识库', '媒体偏好': '媒体偏好画像更新', '无沉淀': '不沉淀'}
data6 = []
for cat in ['口径确认', '数据引用', '禁用语提醒', 'FAQ新增', '媒体偏好', '无沉淀']:
    n = stats['sed_dist'].get(cat, 0)
    data6.append([cat, n, '%.1f' % (n / stats['valid_n'] * 100), SED_DEST[cat]])
data6.append(['有效记录合计', stats['valid_n'], '100.0', '—'])
for row in data6: ws6.append(row)
ws6.append([])
ws6.append(['沉淀要点明细（有效记录）', '', '', ''])
style_header(ws6, ws6.max_row, 4)
hdr6b = ['归一记录ID', '机构', '沉淀分类', '沉淀要点（脱敏后）']
ws6.append(hdr6b); style_header(ws6, ws6.max_row, 4)
for r in sorted(valid, key=lambda x: (x['cdate'] or dt.date(1900,1,1), x['rid'])):
    if r['sediment_m'] and r['sediment_m'] != '—':
        ws6.append([r['rid'], r['media_name'], r['sed_class'], r['sediment_m']])
ws6.append([])
ws6.append(['口径说明', '分母=有效记录（合并后剔除待补全）；去重合并记录的沉淀要点合并后按附件03映射表判定分类。', '', ''])
ws6.merge_cells(start_row=ws6.max_row, start_column=2, end_row=ws6.max_row, end_column=4)
for c in ws6[ws6.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
autowidth(ws6, [12, 9, 10, 30])
wrap_all(ws6, 3)

ws7 = wb.create_sheet('KPI核对')
ws7.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · KPI核对（附件04目标 vs 实际）'])
ws7.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
ws7.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr7 = ['KPI编号', '指标', '目标值', '实际值', '达成判定']
ws7.append(hdr7); style_header(ws7, 2, 5)
kpi_rows = [
 ['KPI-1', '有效沟通记录', '≥40场', '%d场' % stats['valid_n'], '达成' if stats['valid_n'] >= 40 else '未达成'],
 ['KPI-2', '目标媒体覆盖', '≥16家', '%d家' % stats['target_orgs'], '达成' if stats['target_orgs'] >= 16 else '未达成'],
 ['KPI-3', '高意向（A级）媒体', '≥13家', '%d家' % stats['a_orgs'], '达成' if stats['a_orgs'] >= 13 else '未达成'],
 ['KPI-4', '圆桌会议场次', '≥8场', '%d场' % stats['form_dist_valid'].get('圆桌会议', 0), '达成' if stats['form_dist_valid'].get('圆桌会议', 0) >= 8 else '未达成'],
 ['KPI-5', '待补全记录', '≤4条', '%d条' % stats['pending_n'], '达成' if stats['pending_n'] <= 4 else '未达成'],
]
for row in kpi_rows: ws7.append(row)
ws7.append([])
ws7.append(['说明', '家=去重机构数（未建档按原文各计1家）；场次/条数=有效记录条数；判定口径见附件03 REC-10⑥。', '', '', ''])
ws7.merge_cells(start_row=ws7.max_row, start_column=2, end_row=ws7.max_row, end_column=5)
for c in ws7[ws7.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
autowidth(ws7, [10, 20, 10, 10, 10])
wrap_all(ws7, 3)

ws8 = wb.create_sheet('异常与待办清单')
ws8.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · 异常与待办清单'])
ws8.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws8.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr8 = ['异常类型', '记录ID', '机构', '联系人', '归一结果', '沟通日期', '距基准日(天)', '处置建议']
ws8.append(hdr8); style_header(ws8, 2, 8)
data8 = []
SLA_ADVICE = {'核实超时': '24小时内与登记人核实矛盾信息，核实后更新归档',
              '刊发确认超时': '48小时内确认刊发排期并回传资料包，超时升级PR主管',
              '改期待重排': '按改期日期重排沟通计划，纳入下周跟进日历'}
for s in ('核实超时', '刊发确认超时', '改期待重排'):
    for r in stats['sla_recs'][s]:
        data8.append([s, r['rid'], r['media_name'], r['contact_name'] or '待补全', r['result_label'],
                      r['cdate_s'], r['days'], SLA_ADVICE[s]])
for r in pending:
    data8.append(['待补全', r['rid'], r['media_name'] or r['media_raw'] or '—', r['contact_name'] or '待补全',
                  '待补全', r['cdate_s'] or '缺失', r['days'] if r['days'] is not None else '—',
                  '补齐缺失字段：' + '、'.join(r['missing'])])
for r in stats['masked_recs']:
    data8.append(['含敏感信息已脱敏', r['rid'], r['media_name'], r['contact_name'] or '待补全', r['result_label'],
                  r['cdate_s'], r['days'], '敏感信息已按REC-08脱敏，无需追加处置'])
for r in valid:
    if r['mclass'] == '未建档':
        data8.append(['未建档机构', r['rid'], r['media_name'], r['contact_name'] or '待补全', r['result_label'],
                      r['cdate_s'], r['days'], '提交PR主管审核是否建档；建档前不计入目标媒体统计'])
for r in stats['contact_pending']:
    data8.append(['联系人待补全', r['rid'], r['media_name'], '待补全（原文：' + r['contact_raw'] + '）', r['result_label'],
                  r['cdate_s'], r['days'], '向媒体机构核实对接人后补录联系人库'])
for row in data8: ws8.append(row)
autowidth(ws8, [18, 14, 18, 20, 11, 12, 10, 52])
wrap_all(ws8, 3)
ws8.append([])
ws8.append(['口径说明', '①核实超时=待核实>2天；刊发确认超时=A级意向>3天；改期待重排=改期记录全部列示；②待补全=必填字段缺失；③未建档/联系人待补全/脱敏记录全部列入本清单。'])
ws8.merge_cells(start_row=ws8.max_row, start_column=2, end_row=ws8.max_row, end_column=8)
for c in ws8[ws8.max_row]: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')

ws9 = wb.create_sheet('口径说明')
ws9.append(['棉朵BloomBaby · 双11媒体沟通结果归档台账 · 口径说明'])
ws9.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2)
ws9.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True, size=12)
hdr9 = ['项目', '口径']
ws9.append(hdr9); style_header(ws9, 2, 2)
notes9 = [
 ['归档范围', '%s；原始记录%d条，去重合并后%d条，有效记录%d条' % (CAMPAIGN, stats['raw_n'], stats['merged_n'], stats['valid_n'])],
 ['去重合并', '同一（机构+联系人+主题前8字）内日期差≤3天链式合并；保留最早日期、形式取最早、结果取优先级最高（待核实>已失效>改期>未出席>部分完成>正常完成）、摘要/沉淀/备注合并'],
 ['待补全', '必填6项（沟通日期/沟通形式/机构/沟通主题/结果摘要/沟通结果）缺一即待补全，本次%d条' % stats['pending_n']],
 ['意向度', 'E>D>A>B>C优先级，作用于合并后结果摘要；E=已失效，其余按关键词映射'],
 ['跟进动作', '结果分类特殊类优先（已失效/待核实/改期/未出席），其余按意向度A>B>D>C映射8类动作'],
 ['沉淀分类', '作用于沉淀要点文本，禁用语>口径>FAQ>数据>偏好>无沉淀首个命中'],
 ['SLA标记', '核实超时=待核实>2天；刊发确认超时=A级意向>3天；改期待重排=改期记录；基准日2025-11-15'],
 ['统计分母', '结果分类分布分母=合并后全部%d条；意向度/跟进/形式/沉淀/分级分母=有效记录%d条' % (stats['merged_n'], stats['valid_n'])],
 ['KPI', '见KPI核对sheet；家=去重机构数（未建档按原文各计1家），场次/条数=有效记录条数'],
 ['数据噪声', '机构简称/别名、重复登记（4组）、缺日期/形式无法归一/结果为空（3条）、未建档机构2家、联系人库外对接人、备注敏感信息2条'],
]
for row in notes9: ws9.append(row)
autowidth(ws9, [14, 120])
wrap_all(ws9, 3)
wb.save(os.path.join(DEL, '双11媒体沟通结果归档台账.xlsx'))
print('deliverable saved')

# ============ stats.json ============
stats_out = dict(
    raw_n=stats['raw_n'], merged_n=stats['merged_n'], pending_n=stats['pending_n'],
    valid_n=stats['valid_n'], target_n=stats['target_n'], nontarget_n=stats['nontarget_n'],
    unregistered_n=stats['unregistered_n'],
    result_dist={k: stats['result_dist'].get(k, 0) for k in RESULT_ORDER},
    form_dist_valid={k: stats['form_dist_valid'].get(k, 0) for k in FORM_ORDER},
    intent_dist={k: stats['intent_dist'].get(k, 0) for k in ['A', 'B', 'C', 'D', 'E']},
    follow_dist=dict(stats['follow_dist']), sed_dist=dict(stats['sed_dist']),
    sla={k: len(v) for k, v in stats['sla_recs'].items()},
    masked_n=len(stats['masked_recs']), contact_pending_n=len(stats['contact_pending']),
    merge_pairs=stats['merge_pairs'],
    target_orgs=stats['target_orgs'], a_orgs=stats['a_orgs'],
    kpi=dict(valid=stats['valid_n'] >= 40, target_orgs=stats['target_orgs'] >= 16,
             a_orgs=stats['a_orgs'] >= 13, lu_table=stats['form_dist_valid'].get('圆桌会议', 0) >= 8,
             pending=stats['pending_n'] <= 4),
    records=[dict(rid=r['rid'], cdate=r['cdate_s'], form=r['form'], media_id=r['media_id'],
                  media_name=r['media_name'], media_type=r['media_type'], mclass=r['mclass'],
                  contact=r['contact_name'], contact_flag=r['contact_flag'], topic=r['topic'],
                  result=r['result'], result_label=r['result_label'], intent=r['intent'],
                  follow=r['follow'], sed_class=r['sed_class'], sla=r['sla'], merge_n=r['merge_n'],
                  days=r['days'], masked=r['masked'],
                  summary=r['summary_m'], sediment=r['sediment_m']) for r in records],
)
json.dump(stats_out, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('stats.json saved; files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
