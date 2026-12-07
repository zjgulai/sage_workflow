#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037445799710518 监控媒体报道倾向：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌营销中心，黑五大促周（2025-11-22~12-02）媒体报道
# 倾向监测，基准日2025-12-02。第三方监测系统抓取82条原始报道记录（含简称/别名/
# 转载/广告/窗口外/回捞/缺日期/缺曝光/采集标签误判等噪声），按附件03 MON-01~08
# 清洗判定，输出《黑五大促周媒体报道倾向监测报告》。
# 自包含：媒体库/别名/判定规则全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, re, sys, datetime as dt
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

WIN_START, WIN_END = dt.date(2025, 11, 22), dt.date(2025, 12, 2)
PREV_WIN = '2025-11-08~11-21'   # 上一期监测窗口（双11大促期），回捞稿判定依据

# ============ 倾向判定词表（附件03 MON-03 下方词表，黑五版） ============
NEG_ZH = ['投诉', '翻车', '虚假宣传', '质量问题', '召回', '涨价', '售后差', '过敏', '勒痕',
          '漏尿', '避雷', '差评', '智商税', '实测不符', '未达标', '失望', '不推荐', '踩雷',
          '劣质', '缩水', '偏小', '退货', '吐槽', '不安全', '不好用', '套路', '货不对板', '客服失联']
POS_ZH = ['认证', '安全', '柔软', '好用', '种草', '推荐', '获奖', '爆款', '复购', '回购',
          '锁水', 'CPC', 'EN14119', '好物', '入选', '放心', '无忧', '好评', '亲测', '超值', '性价比']
NEG_EN = ['complaint', 'recall', 'scam', 'disappoint', 'avoid', 'fail', 'leak', 'rash',
          'worse', 'overpriced', 'complaints', 'defect', 'flaw']
POS_EN = ['soft', 'safe', 'certified', 'love', 'recommend', 'award', 'gentle', 'lock']
NEG_PREFIX = set('不无未没非零别莫勿')
GENRE_EXEMPT = ['辟谣', '澄清', '声明', '官宣']   # MON-03① 体裁豁免词（仅查标题）

def kw_hit(text, kw):
    """关键词命中且前一字符非否定前缀（不/无/未/没/非/零/别/莫/勿）→ True"""
    t = text.lower() if kw.isascii() else text
    k = kw.lower() if kw.isascii() else kw
    start = 0
    while True:
        i = t.find(k, start)
        if i == -1:
            return False
        if i == 0 or t[i - 1] not in NEG_PREFIX:
            return True
        start = i + 1

def classify(title, summary):
    """MON-03：①标题含体裁豁免词→中性；②负面优先→正面→中性"""
    t = str(title or '')
    for g in GENRE_EXEMPT:
        if g in t:
            return '中性'
    text = t + '。' + str(summary or '')
    for kw in NEG_ZH + NEG_EN:
        if kw_hit(text, kw):
            return '负面'
    for kw in POS_ZH + POS_EN:
        if kw_hit(text, kw):
            return '正面'
    return '中性'

# ============ 媒体机构主数据（附件02，PR CRM 2025-12-02版） ============
MEDIA = [
 dict(id='M01', name='宝宝树亲子', mtype='母婴垂直', tier='T2', uv=850, city='杭州', lang='中文',
      rate=1200, group='G1', audience=['宝妈0-6岁', '准妈妈', '家庭消费决策人'],
      topics=['母婴消费', '育儿指南', '用品测评'], coop=6, last='2025-11-20', grade='A'),
 dict(id='M02', name='妈妈网育儿', mtype='母婴垂直', tier='T2', uv=620, city='北京', lang='中文',
      rate=900, group='G2', audience=['宝妈0-6岁', '新手妈妈'],
      topics=['育儿干货', '母婴用品', '孕期护理'], coop=4, last='2025-11-25', grade='B'),
 dict(id='M03', name='亲子时光', mtype='母婴垂直', tier='T3', uv=210, city='上海', lang='中文',
      rate=400, group='G3', audience=['宝妈0-6岁', '二胎家庭'],
      topics=['亲子生活', '儿童成长'], coop=2, last='2025-10-28', grade='C'),
 dict(id='M04', name='Motherly', mtype='母婴垂直', tier='T2', uv=380, city='New York', lang='英文',
      rate=1500, group='G4', audience=['新手妈妈', '0-3岁家庭'],
      topics=['new parent', 'baby gear', 'postpartum'], coop=3, last='2025-11-18', grade='B'),
 dict(id='M05', name='BabyGear Lab', mtype='母婴垂直', tier='T1', uv=450, city='Austin', lang='英文',
      rate=2500, group='G5', audience=['准妈妈', '品质追求型家庭'],
      topics=['gear reviews', 'safety testing', 'stroller'], coop=3, last='2025-11-15', grade='B'),
 dict(id='M06', name='What To Expect', mtype='母婴垂直', tier='T2', uv=710, city='New York', lang='英文',
      rate=1800, group='G6', audience=['准妈妈', '新生儿家庭'],
      topics=['pregnancy', 'newborn essentials'], coop=1, last='2025-11-22', grade='C'),
 dict(id='M07', name='Parents.com', mtype='母婴垂直', tier='T2', uv=1200, city='New York', lang='英文',
      rate=2200, group='G7', audience=['宝妈0-6岁', '家庭消费决策人'],
      topics=['kids products', 'family travel', 'children health'], coop=2, last='2025-11-19', grade='B'),
 dict(id='M08', name='城市画报 Living', mtype='时尚生活', tier='T2', uv=550, city='上海', lang='中文',
      rate=1600, group='G8', audience=['都市中产', '新中产'],
      topics=['生活方式', '高端家居', '都市消费'], coop=3, last='2025-11-21', grade='B'),
 dict(id='M09', name='ELLE中国', mtype='时尚生活', tier='T1', uv=1200, city='上海', lang='中文',
      rate=3000, group='G9', audience=['都市中产', '品质生活'],
      topics=['时尚', '生活美学', '品牌故事'], coop=1, last='2025-11-28', grade='C'),
 dict(id='M10', name='Domino家居', mtype='时尚生活', tier='T3', uv=180, city='北京', lang='中文',
      rate=600, group='G10', audience=['新中产', '家居爱好者'],
      topics=['家居设计', '儿童房', '收纳'], coop=2, last='2025-11-27', grade='B'),
 dict(id='M11', name='Apartment Therapy', mtype='时尚生活', tier='T2', uv=920, city='New York', lang='英文',
      rate=2000, group='G11', audience=['都市中产', '新中产'],
      topics=['home decor', 'kids rooms', 'small space'], coop=2, last='2025-11-26', grade='B'),
 dict(id='M12', name='Kinfolk', mtype='时尚生活', tier='T2', uv=680, city='Copenhagen', lang='英文',
      rate=2400, group='G12', audience=['品质生活', '新中产'],
      topics=['slow living', 'design', 'family'], coop=1, last='2025-11-24', grade='C'),
 dict(id='M13', name='36氪', mtype='科技数码', tier='T1', uv=1500, city='北京', lang='中文',
      rate=2800, group='G13', audience=['科技尝鲜', '企业家高管'],
      topics=['创业', '科技商业', '消费电子'], coop=4, last='2025-12-01', grade='B'),
 dict(id='M14', name='极客公园', mtype='科技数码', tier='T2', uv=740, city='北京', lang='中文',
      rate=1500, group='G14', audience=['科技尝鲜', '数码爱好者'],
      topics=['数码产品', '智能硬件', '产品评测'], coop=4, last='2025-11-29', grade='A'),
 dict(id='M15', name='Wired中国', mtype='科技数码', tier='T2', uv=410, city='上海', lang='中文',
      rate=1300, group='G15', audience=['科技尝鲜', '都市中产'],
      topics=['科技趋势', '产品深度评测'], coop=1, last='2025-11-28', grade='C'),
 dict(id='M16', name='TechCrunch', mtype='科技数码', tier='T1', uv=1800, city='San Francisco', lang='英文',
      rate=3500, group='G16', audience=['科技尝鲜', '投资人'],
      topics=['startups', 'e-commerce', 'cross-border'], coop=2, last='2025-11-29', grade='C'),
 dict(id='M17', name='第一财经', mtype='财经商业', tier='T1', uv=2200, city='上海', lang='中文',
      rate=3200, group='G17', audience=['企业家高管', '财经决策人'],
      topics=['宏观经济', '消费', '出海企业'], coop=2, last='2025-12-01', grade='B'),
 dict(id='M18', name='21世纪经济报道', mtype='财经商业', tier='T2', uv=1100, city='深圳', lang='中文',
      rate=1800, group='G18', audience=['企业家高管', '财经决策人'],
      topics=['产业', '零售', '跨境电商'], coop=3, last='2025-11-30', grade='B'),
 dict(id='M19', name='晚点LatePost', mtype='财经商业', tier='T1', uv=320, city='上海', lang='中文',
      rate=2000, group='G19', audience=['科技尝鲜', '企业家高管'],
      topics=['科技产业', '商业深度'], coop=1, last='2025-12-02', grade='C'),
 dict(id='M20', name='Bloomberg', mtype='财经商业', tier='T1', uv=3000, city='New York', lang='英文',
      rate=5000, group='G20', audience=['企业家高管', '财经决策人'],
      topics=['global business', 'retail', 'consumer'], coop=2, last='2025-11-28', grade='C'),
 dict(id='M21', name='杭州日报都市圈', mtype='本地生活', tier='T3', uv=350, city='杭州', lang='中文',
      rate=700, group='G21', audience=['本地居民', '都市中产'],
      topics=['杭州本地', '民生', '消费'], coop=2, last='2025-11-29', grade='B'),
 dict(id='M22', name='上海家族', mtype='本地生活', tier='T3', uv=150, city='上海', lang='中文',
      rate=500, group='G22', audience=['本地居民', '宝妈0-6岁'],
      topics=['上海本地', '亲子', '社区'], coop=1, last='2025-12-02', grade='C'),
 dict(id='M23', name='成都商报都市报道', mtype='本地生活', tier='T3', uv=280, city='成都', lang='中文',
      rate=600, group='G23', audience=['本地居民', '新中产'],
      topics=['本地生活', '消费'], coop=0, last=None, grade='-'),
 dict(id='M24', name='亿邦动力', mtype='行业垂直', tier='T2', uv=260, city='杭州', lang='中文',
      rate=900, group='G24', audience=['跨境卖家', '电商从业者'],
      topics=['跨境电商', '品牌出海', 'Amazon运营'], coop=5, last='2025-12-02', grade='A'),
 dict(id='M25', name='AMZ123', mtype='行业垂直', tier='T2', uv=190, city='深圳', lang='中文',
      rate=600, group='G25', audience=['跨境卖家', 'Amazon卖家'],
      topics=['Amazon卖家', '选品', '物流'], coop=4, last='2025-12-01', grade='B'),
 dict(id='M26', name='The Information', mtype='行业垂直', tier='T1', uv=550, city='San Francisco', lang='英文',
      rate=2600, group='G26', audience=['科技尝鲜', '投资人'],
      topics=['tech business', 'e-commerce', 'China'], coop=1, last='2025-11-30', grade='C'),
 dict(id='M27', name='腾讯新闻·亲子频道', mtype='母婴垂直', tier='T2', uv=2000, city='深圳', lang='中文',
      rate=1500, group='G27', audience=['宝妈0-6岁', '家庭消费决策人'],
      topics=['亲子', '消费', '社会新闻'], coop=2, last='2025-12-02', grade='B'),
 dict(id='M28', name='小红书母婴频道', mtype='母婴垂直', tier='T1', uv=4500, city='上海', lang='中文',
      rate=2800, group='G28', audience=['宝妈0-6岁', '新中产'],
      topics=['种草', '母婴好物', '生活方式'], coop=4, last='2025-12-02', grade='A'),
 dict(id='M29', name='Vogue Business', mtype='时尚生活', tier='T2', uv=390, city='London', lang='英文',
      rate=1900, group='G29', audience=['新中产', '品质生活'],
      topics=['lifestyle brands', 'retail', 'consumer trends'], coop=0, last=None, grade='-'),
 dict(id='M30', name='新周刊', mtype='时尚生活', tier='T2', uv=800, city='上海', lang='中文',
      rate=1400, group='G30', audience=['都市中产', '新中产'],
      topics=['社会观察', '消费文化'], coop=1, last='2025-11-30', grade='C'),
]
MEDIA_BY_ID = {m['id']: m for m in MEDIA}
MEDIA_BY_NAME = {m['name']: m for m in MEDIA}

MEDIA_ALIAS = {
 '宝宝树': 'M01', '宝宝树亲子': 'M01', '宝宝树母婴': 'M01',
 '妈妈网': 'M02', '妈妈网育儿': 'M02',
 '亲子时光': 'M03',
 'Motherly': 'M04', 'Motherly US': 'M04', 'motherly': 'M04',
 'BabyGear Lab': 'M05', 'BabyGearLab': 'M05', 'BabyGear': 'M05', 'babygearlab': 'M05', 'BGL': 'M05',
 'What To Expect': 'M06', 'whattowexpect': 'M06', 'WTE': 'M06',
 'Parents.com': 'M07', 'Parents': 'M07', 'parents.com': 'M07',
 '城市画报': 'M08', '城市画报Living': 'M08', '城市画报 Living': 'M08',
 'ELLE': 'M09', 'ELLE中国': 'M09', 'ellechina': 'M09',
 'Domino': 'M10', 'Domino家居': 'M10',
 'Apartment Therapy': 'M11', 'apartmenttherapy': 'M11', 'AT': 'M11',
 'Kinfolk': 'M12', 'kinfolk': 'M12',
 '36氪': 'M13', '36Kr': 'M13', '36kr': 'M13', '36氪创投': 'M13',
 '极客公园': 'M14', '极客公园GeekPark': 'M14',
 'Wired中国': 'M15', 'Wired': 'M15', 'wiredchina': 'M15',
 'TechCrunch': 'M16', 'techcrunch': 'M16', 'TC': 'M16',
 '第一财经': 'M17', '一财': 'M17', 'Yicai': 'M17',
 '21世纪经济报道': 'M18', '21世纪': 'M18', '21jingji': 'M18',
 '晚点': 'M19', '晚点LatePost': 'M19', 'LatePost': 'M19',
 'Bloomberg': 'M20', 'bloomberg': 'M20', '彭博': 'M20',
 '杭州日报': 'M21', '杭州日报都市圈': 'M21', '都市快报': 'M21',
 '上海家族': 'M22',
 '成都商报': 'M23', '成都商报都市报道': 'M23',
 '亿邦动力': 'M24', '亿邦': 'M24', 'ebrun': 'M24',
 'AMZ123': 'M25', 'amz123': 'M25',
 'The Information': 'M26', 'theinformation': 'M26',
 '腾讯新闻': 'M27', '腾讯新闻·亲子频道': 'M27', '腾讯亲子': 'M27',
 '小红书': 'M28', '小红书母婴频道': 'M28', 'RED': 'M28',
 'Vogue Business': 'M29', 'voguebusiness': 'M29',
 '新周刊': 'M30',
}

def media_lookup(name):
    """按正式名/简称/别名归一 → media dict 或 None。"""
    if not name:
        return None
    n = str(name).strip()
    if n in MEDIA_BY_NAME:
        return MEDIA_BY_NAME[n]
    mid = MEDIA_ALIAS.get(n)
    return MEDIA_BY_ID.get(mid) if mid else None

# ============ 原始报道采集记录（附件01数据源，82条） ============
# (rid, media_raw, title, pub_date, crawl_date, exposure_万, sys_label, summary, ad_flag, note)
# sys_label=采集系统原始倾向标签（可能误判）；ad_flag='是'为商业合作内容；
# note='回捞'标记者为上一监测窗口已统计稿件被本期重新抓取
RAW = [
 # ---- 自然原创报道（窗口内） ----
 ('PR-001','宝宝树','黑五囤货指南：纸尿裤湿巾满减玩法全解析','2025-11-24','2025-11-24',38.0,'中性','盘点黑五母婴品类满减规则，棉朵BloomBaby纸尿裤满49减8、湿巾第二件半价，附凑单示例','否',''),
 ('PR-002','宝宝树','新手妈妈黑五必看：NB-DB03云感纸尿裤成分党测评','2025-11-28','2025-11-28',35.5,'正面','CPC与EN14119认证齐全，云朵般柔软表层实测好用，实验室条件12小时锁水','否',''),
 ('PR-003','妈妈网','黑五大促机制解读：满49减8怎么凑单最划算','2025-11-25','2025-11-25',17.5,'中性','拆解棉朵BloomBaby黑五活动机制：纸尿裤湿巾满49美元减8美元，婴儿车单件8折','否',''),
 ('PR-004','妈妈网','妈妈亲测：云感纸尿裤一夜没漏，柔软不勒','2025-11-30','2025-11-30',22.0,'正面','连续使用NB-DB03一周，表层柔软亲肤，夜用款吸收力获好评','否',''),
 ('PR-005','亲子时光','周末亲子手工：用纸尿裤包装做圣诞老人','2025-12-01','2025-12-01',6.5,'中性','手工教程：回收棉朵BloomBaby纸尿裤外包装制作圣诞装饰','否',''),
 ('PR-006','Motherly','BloomBaby Black Friday edit: soft diapers and the BB-1000V2 stroller','2025-11-29','2025-11-29',12.5,'正面','First look at BloomBaby holiday lineup: cloud-soft NB-DB03 and the 9.2kg BB-1000V2 stroller','否',''),
 ('PR-007','BabyGear Lab','BloomBaby BB-1000V2 review: 9.2kg fold test results','2025-12-01','2025-12-01',16.0,'中性','Lab fold test: BB-1000V2 collapses in one hand; reviewers recommend it for holiday travel','否',''),
 ('PR-008','BabyGear Lab','Best baby gear Black Friday deals','2025-11-27','2025-11-27',24.0,'中性','Black Friday roundup: BloomBaby NB-DB03 and BB-1000V2 listed among stroller and diaper deals with coupon codes','否',''),
 ('PR-009','What To Expect','Holiday baby gear deals to watch this weekend','2025-11-29','2025-11-29',21.0,'中性','Holiday gift guide names BloomBaby BB-1000V2 among top stroller picks editors recommend','否',''),
 ('PR-010','Parents.com','Best Black Friday baby deals and gift guides','2025-11-28','2025-11-28',30.0,'中性','Deals roundup includes BloomBaby diaper refill plan and holiday bundles','否',''),
 ('PR-011','城市画报','都市圣诞礼单：给宝宝的「轻便」与「云感」','2025-12-01','2025-12-01',19.0,'正面','编辑部推荐：棉朵BloomBaby BB-1000V2婴儿车与NB-DB03纸尿裤入选都市圣诞礼单','否',''),
 ('PR-012','Domino','儿童房年末布置：收纳与暖色搭配','2025-11-30','2025-11-30',5.0,'中性','儿童房收纳方案，文中提及棉朵BloomBaby床品套与隔尿垫','否',''),
 ('PR-013','Apartment Therapy','Small-space nursery tour featuring BloomBaby bedding','2025-12-01','2025-12-01',17.5,'中性','Nursery tour: BloomBaby crib sheets and mattress pad in a holiday-ready 12sqm room','否',''),
 ('PR-014','Kinfolk','Slow living: a calm nursery for the holidays','2025-11-30','2025-11-30',15.0,'中性','Kinfolk-style holiday nursery feature mentions BloomBaby minimal-design basics','否',''),
 ('PR-015','36氪','专访棉朵BloomBaby：BB-1000V2与黑五生意经','2025-12-01','2025-12-01',37.0,'正面','专访品牌营销中心：BB-1000V2发布首周全渠道订单12,400台，黑五折扣力度为年内最大','否',''),
 ('PR-016','36氪','黑五战报前瞻：出海母婴品牌折扣力度观察','2025-11-27','2025-11-27',40.0,'正面','1-10月累计出货132万件；黑五期间棉朵BloomBaby纸尿裤满49减8、婴儿车8折机制拆解','否',''),
 ('PR-017','极客公园','BB-1000V2黑五首发：9.2kg轻便婴儿车解析','2025-11-29','2025-11-29',21.5,'正面','一键折叠设计获BabyGear Lab推荐，黑五到手价175.2美元的工程取舍','否',''),
 ('PR-018','Wired中国','黑五消费观察：婴儿车品类的折扣逻辑','2025-11-28','2025-11-28',9.0,'中性','从高端到大众婴儿车的黑五折扣深度对比，棉朵BloomBabyBB-1000V2为样本','否',''),
 ('PR-019','TechCrunch','How BloomBaby prices its strollers for Black Friday','2025-11-29','2025-11-29',28.0,'中性','Analysis of BloomBaby BB-1000V2 launch pricing and holiday discount depth across channels','否',''),
 ('PR-020','21世纪经济报道','1-10月棉朵BloomBaby累计出货132万件','2025-11-30','2025-11-30',26.0,'中性','品牌披露1-10月累计出货132万件，覆盖纸尿裤湿巾喂养家居玩具服饰全品类；BB-1000V2首周订单12,400台','否',''),
 ('PR-021','Bloomberg','BloomBaby\'s Black Friday push centers on strollers','2025-11-28','2025-11-28',45.0,'中性','BloomBaby leads its holiday campaign with the BB-1000V2 stroller at 20% off; diaper bundles also discounted','否',''),
 ('PR-022','杭州日报','杭州母婴品牌黑五备战：棉朵BloomBaby总部探访','2025-11-29','2025-11-29',8.5,'正面','走进杭州滨江园区总部，探访棉朵BloomBaby黑五备战现场','否',''),
 ('PR-023','成都商报','成都妈妈的黑五囤货清单：纸尿裤品牌怎么选','2025-12-02','2025-12-02',5.5,'中性','本地消费观察：黑五纸尿裤选购指南，文末提及棉朵BloomBaby满减活动','否',''),
 ('PR-024','亿邦','品牌出海观察：棉朵BloomBaby黑五首日战报','2025-12-02','2025-12-02',7.0,'中性','黑五首日全渠道GMV 86万美元同比增长29%，出海母婴品牌样本','否',''),
 ('PR-025','AMZ123','Amazon卖家视角：棉朵BloomBaby黑五活动机制拆解','2025-12-01','2025-12-01',5.0,'中性','拆解满49减8与婴儿车8折机制对卖家定价的影响','否',''),
 ('PR-026','The Information','BloomBaby\'s holiday pricing strategy','2025-11-30','2025-11-30',12.0,'中性','How BloomBaby balances BB-1000V2 launch pricing and Black Friday discounts across marketplaces','否',''),
 ('PR-027','腾讯新闻','黑五前瞻：棉朵BloomBaby推BB-1000V2与云感纸尿裤优惠','2025-11-26','2025-11-26',55.0,'正面','BB-1000V2黑五8折、NB-DB03预售开启，CPC认证产品12小时锁水卖点获关注','否',''),
 ('PR-028','小红书','云感纸尿裤种草笔记合集：黑五48小时实测','2025-11-30','2025-11-30',62.0,'正面','多位妈妈实测棉朵BloomBaby NB-DB03：柔软表层好用，黑五种草指数上升','否',''),
 ('PR-029','小红书','孕期必囤清单：棉朵BloomBaby纸尿裤回购','2025-11-28','2025-11-28',45.0,'正面','准妈妈分享：NB-DB03用后回购，复购率数据获认可','否',''),
 ('PR-030','Vogue Business','Chinese baby brands own Black Friday','2025-11-27','2025-11-27',8.0,'中性','Feature on Chinese maternal brands holiday discounting, citing BloomBaby stroller-led push','否',''),
 ('PR-031','新周刊','新中产年末消费观：为什么黑五成了家庭囤货季','2025-12-01','2025-12-01',15.5,'中性','消费文化观察：国产母婴品牌黑五叙事，棉朵BloomBaby为样本之一','否',''),
 ('PR-032','Dealmoon','黑五北美省钱攻略：婴儿推车与纸尿裤折扣汇总','2025-11-29','2025-11-29',9.0,'中性','北美站黑五折扣汇总：BloomBaby BB-1000V2八折、NB-DB03满减，附返利入口','否',''),
 ('PR-033','母婴好物研究所','棉朵BloomBaby黑五测评：婴儿车与纸尿裤','2025-12-01','2025-12-01',7.5,'正面','横评BB-1000V2与NB-DB03：折叠顺手、表层柔软，列入黑五推荐清单','否',''),
 ('PR-034','宝宝树','黑五直播预告：棉朵BloomBaby云感纸尿裤专场','2025-12-02','2025-12-02',30.0,'正面','官方直播预告：NB-DB03专场首发价与福利，CPC认证保障','否',''),
 ('PR-035','妈妈网','新生儿纸尿裤选购指南：认准这几个认证','2025-11-27','2025-11-27','', '中性','选购指南：CPC、EN14119等认证解读，棉朵BloomBaby在列','否',''),
 ('PR-036','Motherly','Postpartum essentials roundup for the holidays','2025-11-30','2025-11-30',10.0,'中性','Postpartum essentials list includes BloomBaby feeding and care kits','否',''),
 ('PR-037','BabyGear Lab','Black Friday stroller and car seat deals','2025-11-30','2025-11-30',22.0,'中性','Deals roundup mentions BloomBaby BB-1000V2 coupon','否',''),
 ('PR-038','Parents.com','Best diaper subscriptions and holiday deals','2025-12-02','2025-12-02',26.0,'中性','Subscription guide lists BloomBaby NB-DB01 refill plan','否',''),
 ('PR-039','城市画报','都市消费观察：国产母婴品牌黑五样本','2025-11-30','2025-11-30',12.0,'中性','国产母婴品牌黑五观察，棉朵BloomBaby作为样本被提及','否',''),
 ('PR-040','Apartment Therapy','Nursery design trends for the holidays','2025-12-02','2025-12-02',15.0,'中性','Holiday nursery trends; BloomBaby bedding appears in trend board','否',''),
 ('PR-041','36氪','消费品牌黑五周报：棉朵BloomBaby折扣策略','2025-12-02','2025-12-02',33.0,'中性','周报：棉朵BloomBaby黑五以BB-1000V2婴儿车8折为主推，纸尿裤满减为辅','否',''),
 ('PR-042','极客公园','硬件与供应链：BB-1000V2的9.2kg之旅','2025-11-30','2025-11-30',17.0,'中性','走进供应链：BB-1000V2铝合金车架与9.2公斤整机的工程故事','否',''),
 ('PR-043','Wired中国','科技消费观察：9.2公斤婴儿车的材料学','2025-11-29','2025-11-29',7.5,'中性','从航空铝材角度解读棉朵BloomBaby BB-1000V2车架工艺','否',''),
 ('PR-044','TechCrunch','How BloomBaby tests its strollers','2025-12-01','2025-12-01',24.0,'中性','Testing methodology overview mentions BloomBaby lab fold and durability tests','否',''),
 ('PR-045','第一财经','黑五消费观察：母婴品类增长新变量','2025-12-01','2025-12-01',50.0,'中性','黑五首日母婴品类表现，棉朵BloomBaby等出海品牌为观察样本','否',''),
 ('PR-046','21世纪经济报道','跨境电商黑五战报前瞻','2025-11-30','2025-11-30',21.0,'中性','前瞻：跨境母婴品牌黑五备战，棉朵BloomBaby婴儿车折扣被关注','否',''),
 ('PR-047','Bloomberg','BloomBaby\'s stroller bet for the holidays','2025-12-01','2025-12-01',38.0,'中性','Analysts weigh BloomBaby BB-1000V2 holiday push against premium stroller rivals','否',''),
 ('PR-048','杭州日报','杭州高新区新消费品牌巡礼','2025-11-28','2025-11-28',6.0,'中性','区域品牌巡礼：棉朵BloomBaby等杭州新消费品牌','否',''),
 ('PR-049','成都商报','本地消费：母婴品牌线上线下融合','2025-12-01','2025-12-01',4.0,'中性','线上线下融合趋势，棉朵BloomBaby体验店纳入观察','否',''),
 ('PR-050','亿邦','出海品牌选品与黑五机制拆解','2025-12-02','2025-12-02',6.5,'中性','跨境卖家视角拆解棉朵BloomBaby黑五选品与满减策略','否',''),
 ('PR-051','AMZ123','卖家如何对接母婴品牌PR','2025-11-29','2025-11-29',4.5,'中性','行业方法论文章，案例提及棉朵BloomBaby媒体沟通','否',''),
 ('PR-052','腾讯新闻','亲子频道：黑五母婴消费趋势','2025-12-02','2025-12-02',48.0,'中性','黑五母婴消费趋势盘点，棉朵BloomBaby BB-1000V2被列入新品观察','否',''),
 ('PR-053','小红书','宝妈成分党：NB-DB03十二小时锁水实测','2025-11-29','2025-11-29',44.0,'正面','成分党妈妈实测：实验室条件12小时锁水数据获好评，柔软亲肤','否',''),
 ('PR-054','新周刊','消费文化：国货出海的新叙事','2025-11-30','2025-11-30',18.0,'中性','国货出海叙事，棉朵BloomBaby为典型样本','否',''),
 ('PR-055','亲子时光','黑五亲子出行攻略：轻便婴儿车怎么选','2025-12-02','2025-12-02',8.0,'中性','黑五出行场景选购指南：BB-1000V2一键折叠登机级设计被列入候选','否',''),
 # ---- 负面报道 ----
 ('PR-056','What To Expect','Baby gear complaints: BloomBaby sizing and leaks','2025-12-01','2025-12-01',15.0,'负面','Parents report sizing issues and leaks with BloomBaby NB-DB02','否',''),
 ('PR-057','妈妈网','黑五预售规则再变引妈妈吐槽','2025-11-29','2025-11-29',18.0,'中性','部分妈妈吐槽棉朵BloomBaby满减规则变动，客服回应称以结算页为准','否',''),
 ('PR-058','AMZ123','卖家社区热议：棉朵BloomBaby退货率讨论','2025-12-02','2025-12-02',3.5,'中性','卖家论坛讨论棉朵BloomBaby纸尿裤退货率是否偏高，引发争议','否',''),
 ('PR-059','小红书','吐槽合集：黑五囤货翻车现场','2025-12-02','2025-12-02',39.0,'中性','网友吐槽：棉朵BloomBaby NB-DB02尺码偏小、BB-1000V2轮子异响、夜用款有漏尿投诉','否',''),
 ('PR-060','BabyGear Lab','BB-1000V2 hands-on: fold mechanism disappoints','2025-12-02','2025-12-02',17.0,'中性','Long-term test notes wheel durability issues and a stiff fold on the BB-1000V2','否',''),
 ('PR-061','母婴行业观察','黑五母婴消费数据周报','2025-12-02','2025-12-02','', '中性','黑五首日母婴品类GMV与件单价数据，棉朵BloomBaby为样本品牌','否',''),
 # ---- 体裁豁免记录（MON-03①：标题含辟谣/澄清/声明/官宣→中性） ----
 ('PR-062','腾讯新闻','辟谣：网传棉朵BloomBaby黑五"清仓甩卖"系误读','2025-12-02','2025-12-02',25.0,'负面','针对网传"大量退货""质量投诉"的说法，棉朵BloomBaby官方发布声明予以澄清，黑五活动正常进行','否',''),
 ('PR-063','小红书','官宣：棉朵BloomBaby黑五折扣规则最终版','2025-12-01','2025-12-01',33.0,'中性','官方公布黑五满减细则，此前引发的规则吐槽以本版为准','否',''),
 # ---- 转载记录（与原创同标题） ----
 ('PR-064','亲子时光','黑五囤货指南：纸尿裤湿巾满减玩法全解析','2025-11-26','2025-11-26',9.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-065','Domino','黑五囤货指南：纸尿裤湿巾满减玩法全解析','2025-11-30','2025-11-30',4.5,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-066','成都商报','黑五大促机制解读：满49减8怎么凑单最划算','2025-12-01','2025-12-01',6.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-067','上海家族','云感纸尿裤种草笔记合集：黑五48小时实测','2025-12-02','2025-12-02',10.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-068','What To Expect','BloomBaby\'s Black Friday push centers on strollers','2025-12-02','2025-12-02',11.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-069','晚点','黑五消费观察：母婴品类增长新变量','2025-12-02','2025-12-02',13.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 # ---- 商业合作内容（ad=是，标题含标识） ----
 ('PR-070','ELLE','【特约】ELLE黑五美妆母婴混选：棉朵BloomBaby','2025-11-28','2025-11-28',23.0,'正面','ELLE电商频道特约带货内容','是',''),
 ('PR-071','小红书','【赞助】小红书蒲公英：黑五达人合作笔记合集','2025-11-29','2025-11-29',52.0,'正面','品牌赞助的达人合作笔记','是',''),
 ('PR-072','城市画报','【特约】城市画报会员日：黑五折扣汇总','2025-12-01','2025-12-01',12.0,'中性','会员日特约内容','是',''),
 ('PR-073','腾讯新闻','【信息流】腾讯新闻客户端：黑五预热推广','2025-11-27','2025-11-27',41.0,'正面','信息流推广稿','是',''),
 ('PR-074','什么值得买','【带货】什么值得买黑五返利合集：母婴好物','2025-12-02','2025-12-02',15.0,'正面','返利导购带货内容','是',''),
 # ---- 窗口外记录（发布时间在窗口外） ----
 ('PR-075','宝宝树','BB-1000V2发布会回顾：9.2kg轻便婴儿车亮相','2025-11-16','2025-11-29',18.0,'正面','BB-1000V2发布会回顾：减重至9.2公斤、建议零售价219美元','否','回捞：双11大促期（2025-11-08~11-21）已统计'),
 ('PR-076','36氪','棉朵BloomBaby双11第一周战报','2025-11-12','2025-11-30',30.0,'中性','双11第一周全渠道GMV 240万美元同比增长38%','否','回捞：双11大促期（2025-11-08~11-21）已统计'),
 ('PR-077','Motherly','BloomBaby stroller first look: what parents should know','2025-10-30','2025-11-28',11.0,'中性','Early look at BloomBaby BB-1000V2 stroller ahead of launch','否',''),
 ('PR-078','宝宝树','双12预热：年货节育儿好物盘点','2025-12-05','2025-12-05',14.0,'中性','年货节预热盘点，棉朵BloomBaby纸尿裤入选','否',''),
 ('PR-079','妈妈网','圣诞礼物清单延更：年货节前瞻','2025-12-08','2025-12-08',10.0,'中性','圣诞礼物清单延更内容','否',''),
 # ---- 缺发布时间（待补全） ----
 ('PR-080','Motherly','New parent gift guide: BloomBaby essentials','', '2025-12-01',8.0,'中性','New parent gift guide mentions BloomBaby kits','否',''),
 ('PR-081','AMZ123','选品周报：婴儿车与纸尿裤类目观察','', '2025-12-02',4.0,'中性','婴儿车与纸尿裤类目周报提及棉朵BloomBaby','否',''),
 ('PR-082','TechCrunch','BloomBaby stroller testing methodology','', '2025-12-01',24.0,'中性','Overview of BloomBaby lab fold and durability testing setup','否',''),
]
assert len(RAW) == 82, len(RAW)

# ============ 归一化与判定实现（与附件03 MON-01~08一致） ============
def norm_title(t):
    return re.sub(r'[\s\W_]+', '', str(t))[:20]   # MON-02② 标准化标题取前20字

def parse_date(s):
    try:
        return dt.date.fromisoformat(s) if s else None
    except Exception:
        return None

records = []
for rid, med, title, pd_, cd_, exp, sysl, summ, ad, note in RAW:
    m = media_lookup(med) if med else None
    records.append(dict(
        rid=rid, media_raw=str(med or ''), media_id=m['id'] if m else 'UNKN',
        media_name=m['name'] if m else str(med).strip(),
        media_type=m['mtype'] if m else '未建档', tier=m['tier'] if m else '—',
        uv=m['uv'] if m else None,
        title=str(title), pdate=parse_date(pd_), pdate_s=pd_ or '',
        crawl_s=cd_ or '',
        exposure=exp, sys_label=sysl, summary=str(summ or ''), ad=(ad == '是'),
        note=str(note or ''),
        tkey=norm_title(title),
        tendency=classify(str(title), str(summ or '')),
        exp_est=False,
    ))

# ---- MON-04 商业合作剔除 ----
commercial = [r for r in records if r['ad']]
natural_pool = [r for r in records if not r['ad']]

# ---- MON-01 窗口与必填判定 ----
in_window, out_window, no_date = [], [], []
for r in natural_pool:
    if r['pdate'] is None:
        no_date.append(r)
    elif WIN_START <= r['pdate'] <= WIN_END:
        in_window.append(r)
    else:
        out_window.append(r)
# 回捞稿：发布时间早于窗口且备注含"回捞"→上期已统计，单列防重复计数
recall_pull = [r for r in out_window if '回捞' in r['note']]
out_window_plain = [r for r in out_window if '回捞' not in r['note']]

# ---- MON-05 曝光口径：缺失→月访问量×8%估算；未建档按2.0万 ----
for r in in_window:
    if r['exposure'] == '' or r['exposure'] is None:
        r['exposure'] = round((r['uv'] or 0) * 0.08, 1) if r['uv'] else 2.0
        r['exp_est'] = True
    else:
        r['exposure'] = float(r['exposure'])

# ---- MON-02 转载去重：同标准化标题→最早为原创，其余转载 ----
groups = {}
for r in in_window:
    groups.setdefault(r['tkey'], []).append(r)
deduped, reposts = [], []
for key, grp in groups.items():
    grp.sort(key=lambda r: (r['pdate'], r['rid']))
    orig = grp[0]
    reps = grp[1:]
    orig['repost_n'] = len(reps)
    orig['repost_exp'] = sum(x['exposure'] for x in reps)
    orig['total_exp'] = orig['exposure'] + orig['repost_exp']
    orig['repost_media'] = '、'.join(x['media_name'] for x in reps)
    deduped.append(orig)
    reposts.extend(reps)
deduped.sort(key=lambda r: (r['pdate'], r['rid']))

mismatch = [r for r in deduped if r['sys_label'] != r['tendency']]

# ---- 统计 ----
from collections import Counter
tend_dist = Counter(r['tendency'] for r in deduped)
natural_n = len(deduped)
reach_total = round(sum(r['total_exp'] for r in deduped), 1)
reach_orig = round(sum(r['exposure'] for r in deduped), 1)
reach_repost = round(sum(r['repost_exp'] for r in deduped), 1)
pos_exp = round(sum(r['total_exp'] for r in deduped if r['tendency'] == '正面'), 1)
npsv = round(pos_exp / reach_total * 100, 1) if reach_total else 0.0

def tier_class(r):
    return '未建档' if r['media_id'] == 'UNKN' else r['tier']
tier_dist = Counter(tier_class(r) for r in deduped)
t1_media = sorted(set(r['media_id'] for r in deduped if r['tier'] == 'T1'))
type_reach = {}
for r in deduped:
    type_reach[r['media_type']] = round(type_reach.get(r['media_type'], 0) + r['total_exp'], 1)

# SOV（MON-07②）：品牌有效曝光 ÷（品牌+三家竞品）——竞品数值见附件05
COMP = [('Pampers帮宝适', 172, 760.0), ('好孩子', 91, 420.0), ('贝亲', 55, 170.0)]
comp_n = sum(c[1] for c in COMP); comp_exp = sum(c[2] for c in COMP)
sov = round(reach_total / (reach_total + comp_exp) * 100, 1)

neg_recs = [r for r in deduped if r['tendency'] == '负面']
top_n = sum(1 for r in deduped if r['total_exp'] >= 25)

# KPI（附件04）
KPIS = [
 ('自然报道数（去重后）', natural_n, '≥45篇', natural_n >= 45),
 ('负面报道数', len(neg_recs), '=0篇（零容忍）', len(neg_recs) == 0),
 ('T1层媒体覆盖家数', len(t1_media), '≥6家', len(t1_media) >= 6),
 ('核心竞品SOV（有效曝光口径）', '%.1f%%' % sov, '≥55%', sov >= 55),
 ('头部报道数（单篇累计曝光≥25万）', top_n, '≥8篇', top_n >= 8),
]

print('原始', len(RAW), '| 商业合作', len(commercial), '| 窗口内自然', len(in_window),
      '| 去重后原创', natural_n, '| 转载', len(reposts), '| 窗口外', len(out_window),
      '（回捞%d/其他%d）' % (len(recall_pull), len(out_window_plain)), '| 缺日期', len(no_date))
print('倾向分布:', dict(tend_dist), '| 标签不一致:', len(mismatch))
print('层级分布:', dict(tier_dist), '| T1媒体:', t1_media)
print('有效曝光: 原创%.1f + 转载%.1f = %.1f万 | 正面曝光%.1f万 NPSV=%.1f%%' % (
    reach_orig, reach_repost, reach_total, pos_exp, npsv))
print('竞品%d篇/%.1f万 | SOV=%.1f%% | 头部(≥25万)=%d篇 | 负面=%d篇' % (
    comp_n, comp_exp, sov, top_n, len(neg_recs)))
for k in KPIS:
    print('KPI %-30s %s vs %s -> %s' % (k[0], k[1], k[2], '达成' if k[3] else '未达成'))
for r in deduped:
    flag = ' <==标签不一致' if r['sys_label'] != r['tendency'] else ''
    print(' %-7s %-16s %-36s %s %.1f万 sys=%s -> %s repost=%d%s' % (
        r['rid'], r['media_name'][:14], r['title'][:32], r['pdate_s'],
        r['total_exp'], r['sys_label'], r['tendency'], r['repost_n'], flag))

# ============ 附件01 报道采集原始数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '原始报道记录'
write_title(ws, '棉朵BloomBaby · 附件01 黑五大促周媒体报道采集原始数据（采集窗口2025-11-22~12-02，基准日2025-12-02）', 10)
ws.append([])
hdr = ['记录ID', '媒体名称（采集原文）', '报道标题', '发布时间', '采集时间', '曝光量(万UV)',
       '采集系统倾向标签', '内容摘要/关键词', '商业合作标识', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for rid, med, title, pd_, cd_, exp, sysl, summ, ad, note in RAW:
    ws.append([rid, med, title, pd_ or '（缺失）', cd_ or '（缺失）',
               exp if exp != '' else '（缺失）', sysl, summ, ad, note])
autowidth(ws, [9, 20, 48, 12, 12, 12, 14, 56, 12, 34])
wrap_all(ws, ws.max_row - len(RAW) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('采集口径', '本表为第三方监测系统在监测窗口2025-11-22~12-02内的自动抓取结果；"采集时间"为系统抓取入库时间，"发布时间"为稿件原始发布日期，两者可能不一致'),
 ('噪声类型', '①媒体名称可能含简称/别名/未建档机构；②"采集系统倾向标签"为机器初判，可能与人工规则判定不一致；③发布时间缺失记"（缺失）"按MON-01待补全；④曝光量缺失记"（缺失）"按MON-05估算；⑤备注含"转载记录"的记录与同标题原创稿件为同一报道；⑥备注含"回捞"的记录为上一监测窗口（双11大促期2025-11-08~11-21）已统计稿件被本期重新抓取'),
 ('处理顺序', '商业合作剔除（MON-04）→窗口/必填判定（MON-01）→媒体归一→转载去重（MON-02）→倾向判定（MON-03）→曝光估算（MON-05）→统计，详见附件03'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_报道采集原始数据.xlsx')); print('att01 done')

# ============ 附件02 媒体机构库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '媒体机构库'
write_title(ws, '棉朵BloomBaby · 附件02 媒体机构库（PR CRM，2025-12-02版）', 15)
ws.append([])
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '月访问量(万)', '城市', '语言', '单次合作刊例价(USD)',
       '集团归属', '受众画像标签', '覆盖话题', '历史合作次数', '最近联系日期', '关系等级', '简称/别名']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
alias_rev = {}
for a, mid in MEDIA_ALIAS.items():
    alias_rev.setdefault(mid, []).append(a)
for m in MEDIA:
    aliases = '、'.join(sorted(set(alias_rev.get(m['id'], [])) - {m['name']}))
    ws.append([m['id'], m['name'], m['mtype'], m['tier'], m['uv'], m['city'], m['lang'],
               m['rate'], m['group'], '、'.join(m['audience']), '、'.join(m['topics']),
               m['coop'], m['last'] or '—', m['grade'], aliases])
autowidth(ws, [8, 18, 10, 6, 12, 12, 8, 16, 9, 30, 30, 11, 12, 8, 34])
wrap_all(ws, ws.max_row - len(MEDIA) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('归一口径', '"简称/别名"列为采集原文中可能出现的写法，媒体归一时以本列与正式名称匹配；匹配失败记"未建档"'),
 ('层级口径', '层级T1=权威媒体、T2=垂直媒体、T3=本地/长尾；分级统计分母=去重后自然原创报道数（MON-06）'),
 ('月访问量', '月访问量（万UV）用于MON-05曝光量缺失时的估算：已建档媒体按月访问量×8%估算，未建档媒体按2.0万估算'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 100]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_媒体机构库.xlsx')); print('att02 done')

# ============ 附件03 报道倾向判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
write_title(ws, '棉朵BloomBaby · 附件03 报道倾向判定规则（MON-01~08，黑五大促周版 2025-12-02）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['MON-01', '监测窗口与范围', '监测窗口=2025-11-22~2025-12-02（含首尾，黑五大促周）；①发布时间缺失→标记"待补全"不计入统计；②发布时间早于窗口起点：备注含"回捞"者→归入"回捞稿"清单（上一监测窗口双11大促期2025-11-08~11-21已统计，防重复计入），其余→"窗口外"不计入统计；③发布时间晚于窗口终点→"窗口外"不计入统计；④窗口内记录→进入后续归一与去重流程', '窗口外/回捞稿/待补全记录单列清单'],
 ['MON-02', '媒体归一与转载去重', '①媒体名称按附件02正式名/简称/别名归一，匹配失败→"未建档"；②同一标准化标题（去除空格、标点与表情符号后取前20字）出现多条记录→视为同一稿件：发布时间最早者为原创，其余为转载；③转载不计入报道条数，其曝光量计入原创报道"累计曝光"；④未建档媒体报道计入报道总数，分级统计中单列', '去重后原创报道为统计分母'],
 ['MON-03', '倾向判定', '判定文本=标题+内容摘要；①标题含体裁豁免词（辟谣/澄清/声明/官宣）→中性（声明类体裁不参与倾向词判定）；②否则命中负面词表任一关键词（且该词前一字符非否定前缀：不/无/未/没/非/零/别/莫/勿）→负面；③否则命中正面词表→正面；④否则→中性；词表见本表下方"倾向词表"', '以规则判定为准，采集系统标签仅作参考'],
 ['MON-04', '商业合作剔除', '标题含【特约/赞助/推广/广告/信息流/带货】标识，或备注/摘要明示为付费合作内容→判定为"商业合作内容"', '商业合作内容单独统计条数与曝光，不计入自然报道倾向分布'],
 ['MON-05', '曝光量口径', '曝光量=采集系统标注UV（万）；缺失时按"媒体月访问量×8%"估算并标注"估算值"（年末大促期流量系数上调）；未建档媒体缺失时按2.0万估算', '估算值在明细中标注，不与实测值混淆'],
 ['MON-06', '媒体分级', '机构层级T1/T2/T3按附件02；未建档→单列"未建档"；分级统计分母=去重后自然原创报道数', '—'],
 ['MON-07', '触达与声量份额', '①有效曝光=Σ（原创曝光+各转载曝光）；②SOV（核心竞品声量份额）=品牌有效曝光÷（品牌有效曝光+附件05三家竞品有效曝光合计）；③头部报道=单篇累计曝光≥25万；④净正向声量份额NPSV=正面报道累计曝光÷品牌有效曝光合计', 'SOV分母含品牌与三家竞品'],
 ['MON-08', '交付要求', '输出《黑五大促周媒体报道倾向监测报告》：报道明细（去重后）、倾向分布统计、触达与声量分析、负面与风险清单、监测结论与KPI核对五部分；所有数字可由附件01~05按MON-01~08复算', '—'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 16, 105, 42])
wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('倾向词表')
hdr2 = ['倾向', '关键词', '说明']
ws2.append(hdr2); style_header(ws2, 1, len(hdr2))
data2 = [
 ['负面词（中文）', '、'.join(NEG_ZH), '命中任一→负面；词前一字符为否定前缀时不计'],
 ['负面词（英文）', '、'.join(NEG_EN), '同上，英文不区分大小写'],
 ['正面词（中文）', '、'.join(POS_ZH), '负面未命中时命中任一→正面'],
 ['正面词（英文）', '、'.join(POS_EN), '同上'],
 ['否定前缀字', '、'.join(sorted(NEG_PREFIX)), '不/无/未/没/非/零/别/莫/勿'],
 ['体裁豁免词', '、'.join(GENRE_EXEMPT), '仅作用于标题：标题含任一→中性，不再参与词表判定'],
 ['判定优先级', '体裁豁免→负面>正面>中性', '先查标题体裁豁免，再查负面词表（否定前缀豁免），再查正面词表'],
]
for r in data2:
    ws2.append(r)
autowidth(ws2, [16, 95, 55])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_报道倾向判定规则.xlsx')); print('att03 done')

# ============ 附件04 监测周期与目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监测周期与目标'
write_title(ws, '棉朵BloomBaby · 附件04 监测周期与KPI目标（黑五大促周版，2025-12-02）', 3)
ws.append([])
hdr = ['项目', '内容', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
data = [
 ['监测周期', '2025-11-22 ~ 2025-12-02', '黑五大促周（Cyber Week含黑五与网一），基准日2025-12-02'],
 ['上一监测窗口', '双11大促期 2025-11-08 ~ 2025-11-21', '回捞稿判定依据：发布时间落在该窗口且备注标"回捞"的记录归入回捞稿清单，不重复计数'],
 ['监测对象', '棉朵BloomBaby品牌全渠道媒体报道', '自然报道+商业合作内容分开统计'],
 ['关联活动', '黑五大促（2025-11-28~12-02，含网一）；BB-1000V2轻便婴儿车黑五主推（2025-11-15发布会后首个大促周，建议零售价219美元8折）；NB-DB03云感纸尿裤上市前预热（2025-12-15上市）；圣诞礼品指南专题（2025-12-01启动，联合北美3家母婴连锁店线下陈列）；年货节预热（2026-01-10~02-17）', '口径与PR CRM沟通记录台账一致'],
 ['KPI-1 自然报道数', '去重后自然原创报道≥45篇', '分母=MON-02去重后原创报道'],
 ['KPI-2 负面报道数', '=0篇（零容忍）', '出现负面报道即启动舆情响应预案'],
 ['KPI-3 T1层媒体覆盖', '≥6家', '按附件02层级T1统计自然原创报道覆盖的去重媒体数'],
 ['KPI-4 核心竞品SOV', '≥55%', 'MON-07口径：品牌有效曝光÷（品牌+帮宝适/好孩子/贝亲有效曝光合计）；黑五竞争周目标值'],
 ['KPI-5 头部报道数', '≥8篇', '单篇累计曝光（含转载）≥25万'],
 ['监测用途', '黑五战报复盘输入、负面舆情响应触发、媒体资源效果评估、年末礼品季口径储备', '周会汇报口径'],
 ['数据来源', '第三方监测系统采集+PR团队人工复核', '采集标签仅作参考，以MON-03规则判定为准'],
]
for r in data:
    ws.append(r)
autowidth(ws, [20, 105, 55])
wrap_all(ws, ws.max_row - len(data) + 1)
wb.save(os.path.join(ATT, '附件04_监测周期与目标.xlsx')); print('att04 done')

# ============ 附件05 竞品同期报道汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞品同期汇总'
write_title(ws, '棉朵BloomBaby · 附件05 竞品同期报道汇总（2025-11-22~12-02黑五大促周）', 4)
ws.append([])
hdr = ['品牌', '自然原创报道数(篇)', '有效曝光(万UV)', '口径说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in COMP:
    ws.append([c[0], c[1], c[2], '同期同窗口（2025-11-22~12-02）第三方监测汇总，已按同口径去重并剔除商业合作内容'])
ws.append(['三家竞品合计', comp_n, comp_exp, 'SOV分母组成部分'])
ws.append(['棉朵BloomBaby（本报告计算值）', natural_n, reach_total, '由附件01~04按MON规则计算，见监测报告'])
autowidth(ws, [22, 20, 16, 60])
wrap_all(ws, ws.max_row - len(COMP) - 2 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('统计口径', '竞品数据为第三方监测系统同期汇总，口径与本报告一致（去重后原创、剔除商业合作、窗口内）'),
 ('有效曝光', '有效曝光=原创曝光+转载曝光合计（MON-07①）'),
 ('使用限制', '本表仅提供竞品基准，品牌侧数据须由附件01~04复算，不得直接引用本表品牌行'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 100]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_竞品同期报道汇总.xlsx')); print('att05 done')

# ============ deliverable《黑五大促周媒体报道倾向监测报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '报道明细'
write_title(ws, '棉朵BloomBaby · 黑五大促周媒体报道倾向监测报告 · 报道明细（去重后自然原创%d篇）' % natural_n, 15)
ws.append([])
hdr = ['报道ID', '机构ID', '媒体名称', '媒体类型', '层级', '报道标题', '发布日期', '原创曝光(万)',
       '转载数', '累计曝光(万)', '转载媒体', '倾向判定', '采集标签', '标签核对', '曝光口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, r in enumerate(deduped, 1):
    ws.append(['RPT-%02d' % i, r['media_id'], r['media_name'], r['media_type'], r['tier'],
               r['title'], r['pdate_s'], r['exposure'], r['repost_n'], round(r['total_exp'], 1),
               r.get('repost_media') or '—', r['tendency'], r['sys_label'],
               '一致' if r['sys_label'] == r['tendency'] else '不一致已按规则修正',
               '估算值' if r['exp_est'] else '实测值'])
autowidth(ws, [9, 8, 18, 10, 6, 46, 12, 12, 8, 12, 30, 9, 10, 18, 10])
wrap_all(ws, ws.max_row - natural_n + 1)
ws2 = wb.create_sheet('倾向分布统计')
write_title(ws2, '棉朵BloomBaby · 监测报告 · 倾向分布统计（MON-03）', 4)
ws2.append([])
hdr2 = ['倾向', '报道数', '占比(%)', '分母说明']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
order_t = ['正面', '中性', '负面']
for t in order_t:
    ws2.append([t, tend_dist.get(t, 0), '%.1f' % (tend_dist.get(t, 0) / natural_n * 100),
                '去重后自然原创报道%d篇' % natural_n])
ws2.append(['合计', natural_n, '100.0', '—'])
autowidth(ws2, [10, 9, 10, 36])
wrap_all(ws2, ws2.max_row - 4 + 1)
ws3 = wb.create_sheet('触达与声量分析')
write_title(ws3, '棉朵BloomBaby · 监测报告 · 触达与声量分析（MON-05/07）', 3)
ws3.append([])
hdr3 = ['指标', '数值', '口径说明']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
data3 = [
 ['自然原创报道数', natural_n, 'MON-02去重后'],
 ['原创曝光合计(万UV)', reach_orig, 'Σ原创曝光量（含估算值）'],
 ['转载曝光合计(万UV)', reach_repost, 'Σ转载记录曝光量'],
 ['品牌有效曝光合计(万UV)', reach_total, '原创+转载=MON-07①'],
 ['SOV（核心竞品声量份额）', '%.1f%%' % sov, '品牌有效曝光÷（品牌+三家竞品有效曝光）=%.1f÷(%.1f+%.1f)' % (reach_total, reach_total, comp_exp)],
 ['净正向声量份额NPSV', '%.1f%%' % npsv, '正面报道累计曝光%.1f万÷品牌有效曝光%.1f万=MON-07④' % (pos_exp, reach_total)],
 ['头部报道数（累计曝光≥25万）', top_n, 'MON-07③'],
 ['T1层覆盖媒体数', len(t1_media), '去重后覆盖T1机构：' + '、'.join(sorted(MEDIA_BY_ID[i]['name'] for i in t1_media))],
 ['商业合作内容', '%d篇/%.1f万' % (len(commercial), round(sum(float(x[5]) for x in RAW if x[8] == '是'), 1)), 'MON-04单独统计，不计入自然报道'],
]
for r in data3:
    ws3.append(r)
autowidth(ws3, [30, 16, 85])
wrap_all(ws3, ws3.max_row - len(data3) + 1)
ws4 = wb.create_sheet('分级与类型分布')
write_title(ws4, '棉朵BloomBaby · 监测报告 · 分级与类型分布（MON-06）', 5)
ws4.append([])
hdr4 = ['维度', '类别', '报道数', '占比(%)', '有效曝光(万UV)']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
data4 = []
for t in ['T1', 'T2', 'T3', '未建档']:
    sub = [r for r in deduped if tier_class(r) == t]
    data4.append(['层级', t, len(sub), '%.1f' % (len(sub) / natural_n * 100), round(sum(r['total_exp'] for r in sub), 1)])
for t in ['母婴垂直', '时尚生活', '科技数码', '财经商业', '本地生活', '行业垂直', '未建档']:
    sub = [r for r in deduped if r['media_type'] == t]
    if sub:
        data4.append(['媒体类型', t, len(sub), '%.1f' % (len(sub) / natural_n * 100), round(sum(r['total_exp'] for r in sub), 1)])
for r in data4:
    ws4.append(r)
autowidth(ws4, [10, 12, 9, 10, 16])
wrap_all(ws4, ws4.max_row - len(data4) + 1)
ws5 = wb.create_sheet('负面与风险清单')
write_title(ws5, '棉朵BloomBaby · 监测报告 · 负面与风险清单', 9)
ws5.append([])
hdr5 = ['报道ID', '媒体', '层级', '标题', '发布日期', '累计曝光(万)', '负面依据', '风险等级', '处置建议']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
data5 = []
for i, r in enumerate(neg_recs, 1):
    hits = [kw for kw in NEG_ZH + NEG_EN if kw_hit(r['title'] + '。' + r['summary'], kw)]
    hits = [kw for kw in hits if not any(kw != k2 and kw in k2 for k2 in hits)]  # 子串去重
    exp_hit = '、'.join(hits)
    data5.append(['RPT-%02d' % (deduped.index(r) + 1), r['media_name'], r['tier'], r['title'],
                  r['pdate_s'], round(r['total_exp'], 1), '命中负面词：' + exp_hit,
                  '高' if r['total_exp'] >= 25 else '中',
                  'PR团队48小时内评估是否需要官方回应；产品侧核实尺码/漏尿/退货反馈'])
for r in recall_pull:
    data5.append(['—', r['media_name'], r['tier'], r['title'], r['pdate_s'], r['exposure'],
                  '回捞稿：上一监测窗口（双11大促期）已统计（MON-01②）', '低',
                  '不重复计入本期统计；与上期报告口径保持一致'])
for r in out_window_plain:
    tag = '窗口外（早于窗口起点）' if r['pdate'] < WIN_START else '窗口外（晚于窗口终点）'
    data5.append(['—', r['media_name'], r['tier'], r['title'], r['pdate_s'], r['exposure'],
                  tag + '（MON-01）', '低', '不计入本期统计；如需纳入下期监测窗口'])
for r in no_date:
    data5.append(['—', r['media_name'], r['tier'], r['title'], '缺失', r['exposure'],
                  '发布时间缺失（MON-01待补全）', '低', '联系监测系统补齐发布时间后重判'])
for r in data5:
    ws5.append(r)
autowidth(ws5, [9, 18, 6, 42, 12, 12, 44, 8, 46])
wrap_all(ws5, ws5.max_row - len(data5) + 1)
ws6 = wb.create_sheet('监测结论与KPI')
write_title(ws6, '棉朵BloomBaby · 监测报告 · 监测结论与KPI核对（附件04）', 5)
ws6.append([])
hdr6 = ['KPI', '目标', '实际值', '判定', '说明']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
kpi_notes = {
 '自然报道数（去重后）': '去重后原创%d篇' % natural_n,
 '负面报道数': '负面%d篇：%s' % (len(neg_recs), '、'.join(r['title'][:16] for r in neg_recs)),
 'T1层媒体覆盖家数': 'T1覆盖%d家：%s' % (len(t1_media), '、'.join(sorted(MEDIA_BY_ID[i]['name'] for i in t1_media))),
 '核心竞品SOV（有效曝光口径）': 'SOV=%.1f%%（品牌%.1f万÷（品牌+竞品%.1f万））' % (sov, reach_total, comp_exp),
 '头部报道数（单篇累计曝光≥25万）': '头部报道%d篇' % top_n,
}
for k in KPIS:
    ws6.append([k[0], k[2], str(k[1]), '达成' if k[3] else '未达成', kpi_notes[k[0]]])
autowidth(ws6, [30, 18, 16, 8, 85])
wrap_all(ws6, ws6.max_row - len(KPIS) + 1)
wb.save(os.path.join(DEL, '黑五大促周媒体报道倾向监测报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    raw_n=len(RAW),
    commercial_n=len(commercial), commercial_exp=round(sum(float(x[5]) for x in RAW if x[8] == '是'), 1),
    in_window_n=len(in_window), deduped_n=natural_n, repost_n=len(reposts),
    out_window_n=len(out_window), recall_n=len(recall_pull), out_plain_n=len(out_window_plain),
    no_date_n=len(no_date),
    tend_dist={k: tend_dist.get(k, 0) for k in ['正面', '中性', '负面']},
    pct_pos=pct(tend_dist.get('正面', 0), natural_n), pct_neu=pct(tend_dist.get('中性', 0), natural_n),
    pct_neg=pct(tend_dist.get('负面', 0), natural_n),
    tier_dist={k: tier_dist.get(k, 0) for k in ['T1', 'T2', 'T3', '未建档']},
    type_reach=type_reach,
    t1_media=t1_media, t1_n=len(t1_media),
    reach_orig=reach_orig, reach_repost=reach_repost, reach_total=reach_total,
    pos_exp=pos_exp, npsv=npsv,
    comp=dict(n=comp_n, exp=comp_exp), sov=sov,
    top_n=top_n, top_threshold=25,
    mismatch_n=len(mismatch), neg_n=len(neg_recs),
    kpis=[dict(name=k[0], target=k[2], actual=k[1], ok=k[3]) for k in KPIS],
    est_records=[dict(rid=r['rid'], media=r['media_name'], exposure=r['exposure']) for r in deduped if r['exp_est']],
    neg_ids=[r['rid'] for r in neg_recs],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
