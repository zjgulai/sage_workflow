#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446130667305 监控媒体报道倾向：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌营销中心，年末双窗口媒体报道倾向对比监测——
#   窗口A圣诞季（2025-12-15~12-25，11天）+ 窗口B年货节预热（2026-01-10~02-17，39天），
#   基准日2026-02-17。第三方监测系统抓取103条原始报道记录（含简称/别名/转载/商业合作/
#   窗口间（两窗口之间空档期）/跨窗口同题/缺日期/缺曝光/采集标签误判等噪声），
#   按附件03 MON-01~09清洗判定，输出《年末双窗口媒体报道倾向对比监测报告》。
# 与姊妹题0518（黑五大促周单窗口）差异：双窗口+窗口间空档噪声、无体裁豁免、
#   标准化标题前30字、商业标识5种、曝光系数×6%、未建档估算3.0万、头部阈值15万、
#   日均归一化对比口径。
# 自包含：媒体库/别名/判定规则全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, re, sys, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all, TITLE_FONT  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# 双监测窗口（附件03 MON-01 / 附件04）
WIN_A = ('圣诞季', dt.date(2025, 12, 15), dt.date(2025, 12, 25))    # 11天
WIN_B = ('年货节预热', dt.date(2026, 1, 10), dt.date(2026, 2, 17))   # 39天
GAP_TXT = '窗口间（2025-12-26~2026-01-09，两窗口之间空档期）'
BASE_DATE_TXT = '2026-02-17'

# ============ 倾向判定词表（附件03 MON-03 下方词表，年末双窗口版） ============
NEG_ZH = ['投诉', '翻车', '虚假宣传', '质量问题', '召回', '涨价', '售后差', '过敏', '勒痕',
          '漏尿', '避雷', '差评', '智商税', '实测不符', '未达标', '失望', '不推荐', '踩雷',
          '劣质', '缩水', '偏小', '退货', '吐槽', '不安全', '不好用', '套路', '货不对板', '客服失联']
POS_ZH = ['认证', '安全', '柔软', '好用', '种草', '推荐', '获奖', '爆款', '复购', '回购',
          '锁水', 'CPC', 'EN14119', '好物', '入选', '放心', '无忧', '好评', '亲测', '超值', '性价比']
NEG_EN = ['complaint', 'recall', 'scam', 'disappoint', 'avoid', 'fail', 'leak', 'rash',
          'worse', 'overpriced', 'complaints', 'defect', 'flaw']
POS_EN = ['soft', 'safe', 'certified', 'love', 'recommend', 'award', 'gentle', 'lock']
NEG_PREFIX = set('不无未没非零别莫勿')
# 注：本任务规则体系无体裁豁免（与黑五周版不同）——辟谣/澄清/声明/官宣类体裁
# 不豁免倾向词判定，按词表命中结果如实判定。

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
    """MON-03：无体裁豁免；负面优先→正面→中性"""
    text = str(title or '') + '。' + str(summary or '')
    for kw in NEG_ZH + NEG_EN:
        if kw_hit(text, kw):
            return '负面'
    for kw in POS_ZH + POS_EN:
        if kw_hit(text, kw):
            return '正面'
    return '中性'

# ============ 媒体机构主数据（附件02，PR CRM 2026-02-17版） ============
MEDIA = [
 dict(id='M01', name='宝宝树亲子', mtype='母婴垂直', tier='T2', uv=850, city='杭州', lang='中文',
      rate=1200, group='G1', audience=['宝妈0-6岁', '准妈妈', '家庭消费决策人'],
      topics=['母婴消费', '育儿指南', '用品测评'], coop=7, last='2026-01-28', grade='A'),
 dict(id='M02', name='妈妈网育儿', mtype='母婴垂直', tier='T2', uv=620, city='北京', lang='中文',
      rate=900, group='G2', audience=['宝妈0-6岁', '新手妈妈'],
      topics=['育儿干货', '母婴用品', '孕期护理'], coop=5, last='2026-02-10', grade='B'),
 dict(id='M03', name='亲子时光', mtype='母婴垂直', tier='T3', uv=210, city='上海', lang='中文',
      rate=400, group='G3', audience=['宝妈0-6岁', '二胎家庭'],
      topics=['亲子生活', '儿童成长'], coop=3, last='2026-01-15', grade='C'),
 dict(id='M04', name='Motherly', mtype='母婴垂直', tier='T2', uv=380, city='New York', lang='英文',
      rate=1500, group='G4', audience=['新手妈妈', '0-3岁家庭'],
      topics=['new parent', 'baby gear', 'postpartum'], coop=4, last='2026-01-20', grade='B'),
 dict(id='M05', name='BabyGear Lab', mtype='母婴垂直', tier='T1', uv=450, city='Austin', lang='英文',
      rate=2500, group='G5', audience=['准妈妈', '品质追求型家庭'],
      topics=['gear reviews', 'safety testing', 'stroller'], coop=4, last='2026-02-15', grade='B'),
 dict(id='M06', name='What To Expect', mtype='母婴垂直', tier='T2', uv=710, city='New York', lang='英文',
      rate=1800, group='G6', audience=['准妈妈', '新生儿家庭'],
      topics=['pregnancy', 'newborn essentials'], coop=2, last='2026-02-14', grade='C'),
 dict(id='M07', name='Parents.com', mtype='母婴垂直', tier='T2', uv=1200, city='New York', lang='英文',
      rate=2200, group='G7', audience=['宝妈0-6岁', '家庭消费决策人'],
      topics=['kids products', 'family travel', 'children health'], coop=3, last='2026-02-17', grade='B'),
 dict(id='M08', name='城市画报 Living', mtype='时尚生活', tier='T2', uv=550, city='上海', lang='中文',
      rate=1600, group='G8', audience=['都市中产', '新中产'],
      topics=['生活方式', '高端家居', '都市消费'], coop=4, last='2026-02-11', grade='B'),
 dict(id='M09', name='ELLE中国', mtype='时尚生活', tier='T1', uv=1200, city='上海', lang='中文',
      rate=3000, group='G9', audience=['都市中产', '品质生活'],
      topics=['时尚', '生活美学', '品牌故事'], coop=2, last='2026-02-12', grade='C'),
 dict(id='M10', name='Domino家居', mtype='时尚生活', tier='T3', uv=180, city='北京', lang='中文',
      rate=600, group='G10', audience=['新中产', '家居爱好者'],
      topics=['家居设计', '儿童房', '收纳'], coop=2, last='2026-01-18', grade='B'),
 dict(id='M11', name='Apartment Therapy', mtype='时尚生活', tier='T2', uv=920, city='New York', lang='英文',
      rate=2000, group='G11', audience=['都市中产', '新中产'],
      topics=['home decor', 'kids rooms', 'small space'], coop=2, last='2025-12-28', grade='B'),
 dict(id='M12', name='Kinfolk', mtype='时尚生活', tier='T2', uv=680, city='Copenhagen', lang='英文',
      rate=2400, group='G12', audience=['品质生活', '新中产'],
      topics=['slow living', 'design', 'family'], coop=1, last='2026-01-08', grade='C'),
 dict(id='M13', name='36氪', mtype='科技数码', tier='T1', uv=1500, city='北京', lang='中文',
      rate=2800, group='G13', audience=['科技尝鲜', '企业家高管'],
      topics=['创业', '科技商业', '消费电子'], coop=5, last='2026-02-17', grade='B'),
 dict(id='M14', name='极客公园', mtype='科技数码', tier='T2', uv=740, city='北京', lang='中文',
      rate=1500, group='G14', audience=['科技尝鲜', '数码爱好者'],
      topics=['数码产品', '智能硬件', '产品评测'], coop=5, last='2026-02-09', grade='A'),
 dict(id='M15', name='Wired中国', mtype='科技数码', tier='T2', uv=410, city='上海', lang='中文',
      rate=1300, group='G15', audience=['科技尝鲜', '都市中产'],
      topics=['科技趋势', '产品深度评测'], coop=2, last='2026-02-07', grade='C'),
 dict(id='M16', name='TechCrunch', mtype='科技数码', tier='T1', uv=1800, city='San Francisco', lang='英文',
      rate=3500, group='G16', audience=['科技尝鲜', '投资人'],
      topics=['startups', 'e-commerce', 'cross-border'], coop=2, last='2026-02-13', grade='C'),
 dict(id='M17', name='第一财经', mtype='财经商业', tier='T1', uv=2200, city='上海', lang='中文',
      rate=3200, group='G17', audience=['企业家高管', '财经决策人'],
      topics=['宏观经济', '消费', '出海企业'], coop=3, last='2026-02-16', grade='B'),
 dict(id='M18', name='21世纪经济报道', mtype='财经商业', tier='T2', uv=1100, city='深圳', lang='中文',
      rate=1800, group='G18', audience=['企业家高管', '财经决策人'],
      topics=['产业', '零售', '跨境电商'], coop=4, last='2026-02-15', grade='B'),
 dict(id='M19', name='晚点LatePost', mtype='财经商业', tier='T1', uv=320, city='上海', lang='中文',
      rate=2000, group='G19', audience=['科技尝鲜', '企业家高管'],
      topics=['科技产业', '商业深度'], coop=2, last='2026-02-16', grade='C'),
 dict(id='M20', name='Bloomberg', mtype='财经商业', tier='T1', uv=3000, city='New York', lang='英文',
      rate=5000, group='G20', audience=['企业家高管', '财经决策人'],
      topics=['global business', 'retail', 'consumer'], coop=2, last='2026-02-11', grade='C'),
 dict(id='M21', name='杭州日报都市圈', mtype='本地生活', tier='T3', uv=350, city='杭州', lang='中文',
      rate=700, group='G21', audience=['本地居民', '都市中产'],
      topics=['杭州本地', '民生', '消费'], coop=3, last='2026-02-10', grade='B'),
 dict(id='M22', name='上海家族', mtype='本地生活', tier='T3', uv=150, city='上海', lang='中文',
      rate=500, group='G22', audience=['本地居民', '宝妈0-6岁'],
      topics=['上海本地', '亲子', '社区'], coop=2, last='2026-02-12', grade='C'),
 dict(id='M23', name='成都商报都市报道', mtype='本地生活', tier='T3', uv=280, city='成都', lang='中文',
      rate=600, group='G23', audience=['本地居民', '新中产'],
      topics=['本地生活', '消费'], coop=1, last='2026-02-15', grade='-'),
 dict(id='M24', name='亿邦动力', mtype='行业垂直', tier='T2', uv=260, city='杭州', lang='中文',
      rate=900, group='G24', audience=['跨境卖家', '电商从业者'],
      topics=['跨境电商', '品牌出海', 'Amazon运营'], coop=6, last='2026-02-17', grade='A'),
 dict(id='M25', name='AMZ123', mtype='行业垂直', tier='T2', uv=190, city='深圳', lang='中文',
      rate=600, group='G25', audience=['跨境卖家', 'Amazon卖家'],
      topics=['Amazon卖家', '选品', '物流'], coop=5, last='2026-02-16', grade='B'),
 dict(id='M26', name='The Information', mtype='行业垂直', tier='T1', uv=550, city='San Francisco', lang='英文',
      rate=2600, group='G26', audience=['科技尝鲜', '投资人'],
      topics=['tech business', 'e-commerce', 'China'], coop=2, last='2026-02-12', grade='C'),
 dict(id='M27', name='腾讯新闻·亲子频道', mtype='母婴垂直', tier='T2', uv=2000, city='深圳', lang='中文',
      rate=1500, group='G27', audience=['宝妈0-6岁', '家庭消费决策人'],
      topics=['亲子', '消费', '社会新闻'], coop=3, last='2026-02-17', grade='B'),
 dict(id='M28', name='小红书母婴频道', mtype='母婴垂直', tier='T1', uv=4500, city='上海', lang='中文',
      rate=2800, group='G28', audience=['宝妈0-6岁', '新中产'],
      topics=['种草', '母婴好物', '生活方式'], coop=5, last='2026-02-17', grade='A'),
 dict(id='M29', name='Vogue Business', mtype='时尚生活', tier='T2', uv=390, city='London', lang='英文',
      rate=1900, group='G29', audience=['新中产', '品质生活'],
      topics=['lifestyle brands', 'retail', 'consumer trends'], coop=1, last='2026-01-30', grade='-'),
 dict(id='M30', name='新周刊', mtype='时尚生活', tier='T2', uv=800, city='上海', lang='中文',
      rate=1400, group='G30', audience=['都市中产', '新中产'],
      topics=['社会观察', '消费文化'], coop=2, last='2026-02-15', grade='C'),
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

# ============ 原始报道采集记录（附件01数据源，103条） ============
# (rid, media_raw, title, pub_date, crawl_date, exposure_万, sys_label, summary, ad_flag, note)
# sys_label=采集系统原始倾向标签（可能误判）；ad_flag='是'为商业合作内容；
# note='转载记录'标记者为同标题转载；窗口归属由MON-01按pub_date判定
RAW = [
 # ==================== 窗口A：圣诞季（2025-12-15~12-25）自然原创 39条 ====================
 ('PR-001','宝宝树','圣诞礼物指南：纸尿裤湿巾送礼全攻略','2025-12-16','2025-12-16',40.0,'中性','盘点圣诞母婴送礼清单，棉朵BloomBaby NB-DB03云感纸尿裤上市首发、FW-80湿巾礼盒入选好物榜','否',''),
 ('PR-002','宝宝树','NB-DB03上市首周：云感纸尿裤成分党复测','2025-12-18','2025-12-18',36.0,'正面','CPC与EN14119认证齐全，云朵般柔软表层实测好用，实验室条件12小时锁水','否',''),
 ('PR-003','妈妈网','圣诞囤货机制解读：NB-DB03首发价怎么算','2025-12-17','2025-12-17',18.0,'中性','拆解棉朵BloomBaby圣诞活动机制：NB-DB03建议零售价12.9美元/包，满49减8叠加','否',''),
 ('PR-004','妈妈网','妈妈实测：圣诞礼盒里的云感纸尿裤','2025-12-20','2025-12-20',21.0,'正面','NB-DB03柔软亲肤不勒痕，夜用款一夜没漏获好评','否',''),
 ('PR-005','亲子时光','周末亲子手工：纸尿裤包装做圣诞树','2025-12-21','2025-12-21',6.0,'中性','手工教程：回收棉朵BloomBaby纸尿裤外包装制作圣诞树装饰','否',''),
 ('PR-006','Motherly','BloomBaby Christmas edit: NB-DB03 launch and gift guide','2025-12-19','2025-12-19',13.0,'正面','First look at BloomBaby cloud-soft NB-DB03 launch and holiday gifting picks','否',''),
 ('PR-007','BabyGear Lab','BloomBaby NB-DB03 review: 12-hour lock test results','2025-12-19','2025-12-19',16.5,'正面','Lab test: NB-DB03 held 12-hour lock; soft top sheet rated safe','否',''),
 ('PR-008','BabyGear Lab','Best baby gear Christmas deals','2025-12-18','2025-12-18',24.0,'中性','Christmas roundup: BloomBaby NB-DB03 and BB-1000V2 listed among holiday deals with coupon codes','否',''),
 ('PR-009','What To Expect','Holiday baby gear deals to watch','2025-12-20','2025-12-20',22.0,'中性','Holiday gift guide names BloomBaby NB-DB03 among newborn essentials','否',''),
 ('PR-010','Parents.com','Best Christmas baby deals and gift guides','2025-12-19','2025-12-19',29.0,'中性','Deals roundup includes BloomBaby diaper bundles and stroller coupons','否',''),
 ('PR-011','城市画报','都市圣诞礼单：给宝宝的「云感」与「轻便」','2025-12-24','2025-12-24',18.0,'正面','编辑部推荐：棉朵BloomBaby NB-DB03与BB-1000V2入选都市圣诞礼单','否',''),
 ('PR-012','Apartment Therapy','Holiday nursery tour featuring BloomBaby bedding','2025-12-23','2025-12-23',17.0,'中性','Nursery tour: BloomBaby crib sheets and mattress pad in a holiday-ready 12sqm room','否',''),
 ('PR-013','36氪','专访棉朵BloomBaby：NB-DB03上市与年末生意经','2025-12-22','2025-12-22',38.0,'正面','专访品牌营销中心：NB-DB03上市首周全渠道订单9,800件，圣诞专题覆盖北美3家母婴连锁店','否',''),
 ('PR-014','36氪','圣诞消费观察：出海母婴品牌礼品策略','2025-12-23','2025-12-23',39.0,'中性','1-10月累计出货136万件；圣诞期棉朵BloomBaby以NB-DB03新品与BB-1000V2礼盒为主推','否',''),
 ('PR-015','极客公园','NB-DB03上市：云感表层材料工艺解析','2025-12-17','2025-12-17',21.0,'正面','从高分子材料角度解读棉朵BloomBaby NB-DB03云朵般柔软表层的工艺','否',''),
 ('PR-016','Wired中国','圣诞消费观察：婴幼儿用品的送礼逻辑','2025-12-21','2025-12-21',9.0,'中性','从送礼场景角度分析母婴品牌圣诞策略，棉朵BloomBaby为样本','否',''),
 ('PR-017','TechCrunch','How BloomBaby prices NB-DB03 for the holidays','2025-12-18','2025-12-18',27.0,'中性','Analysis of BloomBaby NB-DB03 launch pricing and holiday bundle strategy','否',''),
 ('PR-018','21世纪经济报道','1-11月棉朵BloomBaby累计出货136万件','2025-12-24','2025-12-24',25.0,'中性','品牌披露1-11月累计出货136万件，NB-DB03上市首周贡献增量','否',''),
 ('PR-019','Bloomberg','BloomBaby\'s Christmas push centers on new diaper launch','2025-12-19','2025-12-19',44.0,'中性','BloomBaby leads holiday campaign with NB-DB03 launch; gift bundles also featured','否',''),
 ('PR-020','杭州日报','杭州母婴品牌圣诞备战：棉朵BloomBaby探访','2025-12-20','2025-12-20',8.0,'正面','走进杭州滨江园区总部，探访棉朵BloomBaby圣诞礼品专题备战现场','否',''),
 ('PR-021','成都商报','成都妈妈的圣诞囤货清单：纸尿裤怎么选','2025-12-24','2025-12-24',5.5,'中性','本地消费观察：圣诞纸尿裤选购指南，文末提及棉朵BloomBaby NB-DB03首发','否',''),
 ('PR-022','亿邦','品牌出海观察：棉朵BloomBaby圣诞首日战报','2025-12-25','2025-12-25',7.0,'中性','圣诞专题首日全渠道GMV 92万美元，出海母婴品牌样本','否',''),
 ('PR-023','AMZ123','Amazon卖家视角：NB-DB03首发定价拆解','2025-12-23','2025-12-23',5.0,'中性','拆解NB-DB03建议零售价12.9美元/包与圣诞满减叠加对卖家定价的影响','否',''),
 ('PR-024','The Information','BloomBaby\'s holiday launch strategy','2025-12-22','2025-12-22',12.0,'中性','How BloomBaby balances NB-DB03 launch pricing and holiday gifting across marketplaces','否',''),
 ('PR-025','腾讯新闻','圣诞前瞻：棉朵BloomBaby NB-DB03正式上市','2025-12-15','2025-12-15',55.0,'正面','NB-DB03今日上市，CPC认证产品12小时锁水卖点获关注，圣诞礼盒同步开售','否',''),
 ('PR-026','小红书','云感纸尿裤种草笔记合集：圣诞48小时实测','2025-12-22','2025-12-22',62.0,'正面','多位妈妈实测棉朵BloomBaby NB-DB03：柔软表层好用，圣诞种草指数上升','否',''),
 ('PR-027','小红书','孕期必囤清单：棉朵BloomBaby纸尿裤回购','2025-12-19','2025-12-19',45.0,'正面','准妈妈分享：NB-DB03用后回购，复购率数据获认可','否',''),
 ('PR-028','新周刊','新中产年末消费观：圣诞送礼与年货节前瞻','2025-12-23','2025-12-23',15.5,'中性','消费文化观察：圣诞送礼叙事向年货节过渡，棉朵BloomBaby为样本之一','否',''),
 ('PR-029','新周刊','消费文化：国货出海的新叙事','2025-12-24','2025-12-24',18.0,'中性','国货出海叙事，棉朵BloomBaby为典型样本','否',''),
 ('PR-030','圣诞囤货研究所','北美圣诞囤货攻略：母婴好物折扣汇总','2025-12-20','2025-12-20','', '中性','北美站圣诞折扣汇总：BloomBaby NB-DB03首发价、BB-1000V2礼盒，附返利入口','否',''),
 ('PR-031','妈咪讲堂','棉朵BloomBaby圣诞测评：纸尿裤与婴儿车','2025-12-21','2025-12-21',7.5,'正面','横评NB-DB03与BB-1000V2：表层柔软、折叠顺手，列入圣诞推荐清单','否',''),
 ('PR-032','宝宝树','圣诞直播预告：棉朵BloomBaby NB-DB03专场','2025-12-25','2025-12-25',30.0,'正面','官方直播预告：NB-DB03圣诞专场首发价与福利，CPC认证保障','否',''),
 ('PR-033','妈妈网','新生儿纸尿裤选购指南：认准这几个认证','2025-12-17','2025-12-17','', '中性','选购指南：CPC、EN14119等认证解读，棉朵BloomBaby在列','否',''),
 ('PR-034','Motherly','Postpartum essentials roundup for the holidays','2025-12-24','2025-12-24',10.0,'中性','Postpartum essentials list includes BloomBaby feeding and care kits','否',''),
 ('PR-035','BabyGear Lab','Christmas stroller and car seat deals','2025-12-23','2025-12-23',22.0,'中性','Deals roundup mentions BloomBaby BB-1000V2 coupon','否',''),
 # ---- 窗口A负面报道 ----
 ('PR-036','What To Expect','Baby gear complaints: BloomBaby sizing and leaks','2025-12-24','2025-12-24',15.0,'负面','Parents report sizing issues and leaks with BloomBaby NB-DB02','否',''),
 ('PR-037','妈妈网','圣诞预售规则再变引妈妈吐槽','2025-12-22','2025-12-22',18.0,'中性','部分妈妈吐槽棉朵BloomBaby满减规则变动，客服回应称以结算页为准','否',''),
 ('PR-038','小红书','吐槽合集：圣诞囤货翻车现场','2025-12-25','2025-12-25',39.0,'中性','网友吐槽：棉朵BloomBaby NB-DB02尺码偏小、夜用款有漏尿投诉','否',''),
 ('PR-039','BabyGear Lab','BB-1000V2 hands-on: fold mechanism disappoints','2025-12-24','2025-12-24',17.0,'中性','Long-term test notes wheel durability issues and a stiff fold on the BB-1000V2','否',''),
 # ---- 窗口A转载记录（与原创同标题） ----
 ('PR-040','亲子时光','圣诞礼物指南：纸尿裤湿巾送礼全攻略','2025-12-19','2025-12-19',8.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-041','上海家族','圣诞礼物指南：纸尿裤湿巾送礼全攻略','2025-12-22','2025-12-22',4.5,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-042','What To Expect','BloomBaby Christmas edit: NB-DB03 launch and gift guide','2025-12-24','2025-12-24',6.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 # ==================== 窗口B：年货节预热（2026-01-10~02-17）自然原创 44条 ====================
 ('PR-043','宝宝树','年货节囤货指南：纸尿裤湿巾年货装攻略','2026-01-15','2026-01-15',36.0,'中性','盘点年货节母婴囤货，棉朵BloomBaby NB-DB03与湿巾FW-80年货组合装入选好物榜','否',''),
 ('PR-044','妈妈网','年货节机制解读：NB-DB03年货价怎么算','2026-01-18','2026-01-18',16.0,'中性','拆解棉朵BloomBaby年货节活动机制：纸尿裤湿巾满49减8延续，年货装第二件半价','否',''),
 ('PR-045','妈妈网','妈妈实测：开工第一天的云感纸尿裤','2026-01-28','2026-01-28',20.0,'正面','NB-DB03上市满月回购率创新高，表层柔软亲肤获好评','否',''),
 ('PR-046','亲子时光','周末亲子手工：马年剪纸与纸尿裤包装','2026-02-01','2026-02-01',6.5,'中性','手工教程：丙午马年主题亲子手工，回收棉朵BloomBaby包装','否',''),
 ('PR-047','Motherly','BloomBaby CNY edit: year-of-horse gifting and NB-DB03 first month','2026-01-22','2026-01-22',12.0,'正面','First look at BloomBaby lunar new year gifting and cloud-soft NB-DB03 first-month sales','否',''),
 ('PR-048','BabyGear Lab','BloomBaby NB-DB03 first-month review: still holding up?','2026-01-25','2026-01-25',17.0,'正面','One-month test: NB-DB03 held 12-hour lock; soft top sheet rated safe','否',''),
 ('PR-049','BabyGear Lab','Best baby gear CNY deals','2026-02-05','2026-02-05',21.0,'中性','CNY roundup: BloomBaby diaper bundles and BB-1000V2 listed among holiday deals with coupon codes','否',''),
 ('PR-050','What To Expect','New Year baby gear deals to watch','2026-02-03','2026-02-03',20.0,'中性','Spring festival gift guide names BloomBaby NB-DB03 among essentials','否',''),
 ('PR-051','Parents.com','Best Chinese New Year baby deals','2026-02-02','2026-02-02',27.0,'中性','CNY deals roundup includes BloomBaby refill plan and stroller coupons','否',''),
 ('PR-052','城市画报','都市年货礼单：给宝宝的「开工」与「云感」','2026-02-10','2026-02-10',17.0,'正面','编辑部推荐：棉朵BloomBaby NB-DB03与BB-1000V2入选都市年货礼单','否',''),
 ('PR-053','36氪','专访棉朵BloomBaby：BB-1000V2上市满月与东南亚进展','2026-02-12','2026-02-12',36.0,'正面','专访品牌营销中心：BB-1000V2首月全渠道订单18,600台，泰国越南站筹备中','否',''),
 ('PR-054','36氪','年货节观察：出海母婴品牌春节策略','2026-02-11','2026-02-11',38.0,'中性','1-11月累计出货140万件；年货节棉朵BloomBaby以NB-DB03复购与BB-1000V2送礼为主推','否',''),
 ('PR-055','极客公园','BB-1000V2上市满月：9.2kg轻便婴儿车复盘','2026-02-09','2026-02-09',20.0,'正面','一键折叠设计获BabyGear Lab推荐，年货节到手价169美元的工程取舍','否',''),
 ('PR-056','Wired中国','年货节消费观察：婴幼儿用品的春节逻辑','2026-02-07','2026-02-07',8.5,'中性','从送礼场景角度分析母婴品牌春节策略，棉朵BloomBaby为样本','否',''),
 ('PR-057','TechCrunch','How BloomBaby prices for Chinese New Year','2026-02-10','2026-02-10',26.0,'中性','Analysis of BloomBaby CNY bundle pricing and marketplace strategy','否',''),
 ('PR-058','21世纪经济报道','1-12月棉朵BloomBaby累计出货144万件','2026-02-13','2026-02-13',24.0,'中性','品牌披露1-12月累计出货144万件，NB-DB03与BB-1000V2双轮驱动','否',''),
 ('PR-059','Bloomberg','BloomBaby\'s CNY push centers on strollers and diapers','2026-02-11','2026-02-11',42.0,'中性','BloomBaby leads spring festival campaign with BB-1000V2 gifting and NB-DB03 bundles','否',''),
 ('PR-060','杭州日报','杭州母婴品牌年货节备战：棉朵BloomBaby探访','2026-02-10','2026-02-10',8.5,'正面','走进杭州滨江园区总部，探访棉朵BloomBaby年货节备战现场','否',''),
 ('PR-061','成都商报','成都妈妈的年货清单：纸尿裤品牌怎么选','2026-02-15','2026-02-15',5.5,'中性','本地消费观察：年货节纸尿裤选购指南，文末提及棉朵BloomBaby年货装','否',''),
 ('PR-062','亿邦','品牌出海观察：棉朵BloomBaby年货节首周战报','2026-02-17','2026-02-17',7.0,'中性','年货节首周全渠道GMV 78万美元同比增长33%，出海母婴品牌样本','否',''),
 ('PR-063','AMZ123','Amazon卖家视角：年货节活动机制拆解','2026-02-16','2026-02-16',5.0,'中性','拆解满49减8与年货装第二件半价机制对卖家定价的影响','否',''),
 ('PR-064','The Information','BloomBaby\'s spring festival pricing strategy','2026-02-12','2026-02-12',11.5,'中性','How BloomBaby balances BB-1000V2 gifting and CNY discounts across marketplaces','否',''),
 ('PR-065','腾讯新闻','年货节前瞻：棉朵BloomBaby推BB-1000V2与NB-DB03年货礼盒','2026-02-08','2026-02-08',52.0,'正面','BB-1000V2年货8折、NB-DB03年货装上线，CPC认证产品12小时锁水卖点获关注','否',''),
 ('PR-066','小红书','云感纸尿裤种草笔记合集：年货节实测','2026-02-14','2026-02-14',58.0,'正面','多位妈妈实测棉朵BloomBaby NB-DB03：柔软表层好用，年货节种草指数上升','否',''),
 ('PR-067','小红书','开工必囤清单：棉朵BloomBaby年货礼盒回购','2026-02-11','2026-02-11',44.0,'正面','上班族妈妈分享：NB-DB03年货礼盒用后回购，复购率数据获认可','否',''),
 ('PR-068','新周刊','新中产开工消费观：年货节成了家庭囤货季','2026-02-14','2026-02-14',16.0,'中性','消费文化观察：年货节叙事，棉朵BloomBaby为样本之一','否',''),
 ('PR-069','新周刊','消费文化：国货出海的新叙事','2026-02-15','2026-02-15',17.0,'中性','国货出海叙事，棉朵BloomBaby为典型样本','否',''),
 ('PR-070','年货节消费指南','北美年货节省钱攻略：母婴好物折扣汇总','2026-02-09','2026-02-09',9.5,'中性','北美站年货节折扣汇总：BloomBaby BB-1000V2八折、NB-DB03年货装，附返利入口','否',''),
 ('PR-071','年货囤货研究所','棉朵BloomBaby年货测评：纸尿裤与婴儿车','2026-02-13','2026-02-13','', '中性','横评NB-DB03与BB-1000V2：表层柔软、折叠顺手，列入年货推荐清单','否',''),
 ('PR-072','宝宝树','年货节直播预告：棉朵BloomBaby云感纸尿裤年货专场','2026-02-17','2026-02-17',28.0,'正面','官方直播预告：NB-DB03年货专场福利，CPC认证保障','否',''),
 ('PR-073','妈妈网','新生儿纸尿裤选购指南：认准这几个认证','2026-02-06','2026-02-06','', '中性','选购指南：CPC、EN14119等认证解读，棉朵BloomBaby年货装在列','否',''),
 # ---- 窗口B负面报道 ----
 ('PR-074','What To Expect','Baby gear complaints: BloomBaby NB-DB03 rash reports','2026-02-14','2026-02-14',14.0,'负面','Parents report rash concerns and sizing issues with BloomBaby NB-DB03','否',''),
 ('PR-075','妈妈网','年货节满减规则再调整引妈妈吐槽','2026-02-13','2026-02-13',17.0,'中性','部分妈妈吐槽棉朵BloomBaby年货装满减规则变动，客服回应称以结算页为准','否',''),
 ('PR-076','小红书','吐槽合集：年货节囤货翻车现场','2026-02-16','2026-02-16',37.0,'中性','网友吐槽：棉朵BloomBaby NB-DB03尺码偏小、BB-1000V2轮子异响、夜用款有漏尿投诉','否',''),
 ('PR-077','BabyGear Lab','NB-DB03 month-one check: overnight leaks disappoint','2026-02-15','2026-02-15',16.0,'中性','One-month follow-up notes overnight leak reports and a stiff fold on NB-DB03','否',''),
 # ---- 体裁相关记录（本规则体系无体裁豁免：官宣稿含负面词→按词表判负面） ----
 ('PR-078','腾讯新闻','官宣：棉朵BloomBaby年货节折扣规则最终版','2026-02-12','2026-02-12',30.0,'中性','官方公布年货节满减细则，此前引发的规则吐槽以本版为准','否',''),
 ('PR-079','Motherly','Back-to-work essentials roundup','2026-02-11','2026-02-11',9.5,'中性','Back-to-work essentials list includes BloomBaby feeding and care kits','否',''),
 ('PR-080','BabyGear Lab','CNY stroller and car seat deals','2026-02-12','2026-02-12',20.5,'中性','Deals roundup mentions BloomBaby BB-1000V2 coupon','否',''),
 ('PR-081','Parents.com','Best diaper subscriptions and CNY deals','2026-02-17','2026-02-17',25.0,'中性','Subscription guide lists BloomBaby NB-DB01 refill plan','否',''),
 ('PR-082','城市画报','都市消费观察：国产母婴品牌年货样本','2026-02-12','2026-02-12',11.5,'中性','国产母婴品牌年货观察，棉朵BloomBaby作为样本被提及','否',''),
 ('PR-083','36氪','消费品牌年货节周报：棉朵BloomBaby礼盒策略','2026-02-17','2026-02-17',32.0,'中性','周报：棉朵BloomBaby年货节以NB-DB03年货装与BB-1000V2折扣为主推','否',''),
 ('PR-084','TechCrunch','How BloomBaby tests its strollers','2026-02-13','2026-02-13',23.0,'中性','Testing methodology overview mentions BloomBaby lab fold and durability tests','否',''),
 ('PR-085','第一财经','年货节消费观察：母婴品类增长新变量','2026-02-16','2026-02-16',49.0,'中性','年货节首周母婴品类表现，棉朵BloomBaby等出海品牌为观察样本','否',''),
 ('PR-086','21世纪经济报道','跨境电商年货节战报前瞻','2026-02-15','2026-02-15',20.0,'中性','前瞻：跨境母婴品牌年货节备战，棉朵BloomBaby年货装被关注','否',''),
 # ---- 窗口B转载记录（与原创同标题） ----
 ('PR-087','亲子时光','年货节囤货指南：纸尿裤湿巾年货装攻略','2026-02-08','2026-02-08',8.5,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-088','上海家族','年货节囤货指南：纸尿裤湿巾年货装攻略','2026-02-12','2026-02-12',4.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-089','What To Expect','BloomBaby CNY edit: year-of-horse gifting and NB-DB03 first month','2026-02-15','2026-02-15',6.5,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 ('PR-090','晚点','跨境电商年货节战报前瞻','2026-02-16','2026-02-16',12.0,'中性','同稿转载','否','转载记录：与同标题原创稿件重复采集'),
 # ---- 商业合作内容（ad=是，标题含标识，双窗口各半） ----
 ('PR-091','ELLE','【特约】ELLE圣诞臻选：棉朵BloomBaby年货预热','2025-12-23','2025-12-23',20.0,'正面','ELLE电商频道特约带货内容','是',''),
 ('PR-092','小红书','【赞助】小红书蒲公英：圣诞达人合作笔记合集','2025-12-22','2025-12-22',48.0,'正面','品牌赞助的达人合作笔记','是',''),
 ('PR-093','城市画报','【特约】城市画报会员日：圣诞折扣汇总','2025-12-24','2025-12-24',11.0,'中性','会员日特约内容','是',''),
 ('PR-094','什么值得买','【带货】什么值得买年货节返利合集：母婴好物','2026-02-14','2026-02-14',14.0,'正面','返利导购带货内容','是',''),
 ('PR-095','腾讯新闻','【推广】腾讯新闻客户端：年货节预热推广','2026-02-10','2026-02-10',39.0,'正面','客户端推广稿','是',''),
 ('PR-096','ELLE','【特约】ELLE年货节编辑精选：棉朵BloomBaby','2026-02-12','2026-02-12',19.0,'正面','ELLE电商频道特约带货内容','是',''),
 # ---- 窗口间记录（2025-12-26~2026-01-09，两窗口之间空档期，不计入统计） ----
 ('PR-097','宝宝树','元旦亲子清单：纸尿裤湿巾囤货','2025-12-30','2025-12-30',13.0,'中性','元旦亲子消费清单，棉朵BloomBaby纸尿裤湿巾入选','否',''),
 ('PR-098','36氪','跨年消费观察：母婴品牌年末收官','2026-01-02','2026-01-02',28.0,'中性','跨年消费观察：母婴品牌年末收官数据，棉朵BloomBaby为样本','否',''),
 ('PR-099','Bloomberg','BloomBaby\'s year-end review','2026-01-05','2026-01-05',30.0,'中性','Year-end review of BloomBaby holiday performance and 2026 plans','否',''),
 ('PR-100','小红书','跨年种草：圣诞礼盒开箱','2026-01-01','2026-01-01',40.0,'正面','圣诞礼盒开箱种草：NB-DB03柔软好用获好评','否',''),
 # ---- 缺发布时间（待补全） ----
 ('PR-101','Motherly','New parent gift guide: BloomBaby essentials','', '', 8.0,'中性','New parent gift guide mentions BloomBaby kits','否',''),
 ('PR-102','AMZ123','选品周报：纸尿裤类目观察','', '', 4.0,'中性','纸尿裤类目周报提及棉朵BloomBaby','否',''),
 ('PR-103','TechCrunch','BloomBaby stroller testing methodology','', '', 22.0,'中性','Overview of BloomBaby lab fold and durability testing setup','否',''),
]
assert len(RAW) == 103, len(RAW)

# ============ 归一化与判定实现（与附件03 MON-01~09一致） ============
def norm_title(t):
    return re.sub(r'[\s\W_]+', '', str(t))[:30]   # MON-02② 标准化标题取前30字

def parse_date(s):
    try:
        return dt.date.fromisoformat(s) if s else None
    except Exception:
        return None

def win_of(d):
    """MON-01：返回窗口标签 'A'/'B'/None（窗口间）"""
    if d is None:
        return None
    if WIN_A[1] <= d <= WIN_A[2]:
        return 'A'
    if WIN_B[1] <= d <= WIN_B[2]:
        return 'B'
    return 'GAP'

records = []
for rid, med, title, pd_, cd_, exp, sysl, summ, ad, note in RAW:
    m = media_lookup(med) if med else None
    d = parse_date(pd_)
    w = win_of(d)
    records.append(dict(
        rid=rid, media_raw=str(med or ''), media_id=m['id'] if m else 'UNKN',
        media_name=m['name'] if m else str(med).strip(),
        media_type=m['mtype'] if m else '未建档', tier=m['tier'] if m else '—',
        uv=m['uv'] if m else None,
        title=str(title), pdate=d, pdate_s=pd_ or '',
        crawl_s=cd_ or '',
        exposure=exp, sys_label=sysl, summary=str(summ or ''), ad=(ad == '是'),
        note=str(note or ''),
        window=('A' if w == 'A' else 'B' if w == 'B' else None),
        gap=(w == 'GAP'),
        tkey=norm_title(title),
        tendency=classify(str(title), str(summ or '')),
        exp_est=False,
    ))

# ---- MON-04 商业合作剔除 ----
commercial = [r for r in records if r['ad']]
natural_pool = [r for r in records if not r['ad']]

# ---- MON-01 窗口判定：窗口A / 窗口B / 窗口间 / 待补全 ----
winA_pool = [r for r in natural_pool if r['window'] == 'A']
winB_pool = [r for r in natural_pool if r['window'] == 'B']
gap_recs = [r for r in natural_pool if r['gap']]
no_date = [r for r in natural_pool if r['pdate'] is None]

# ---- MON-05 曝光口径：缺失→月访问量×6%估算；未建档按3.0万 ----
for r in winA_pool + winB_pool:
    if r['exposure'] == '' or r['exposure'] is None:
        r['exposure'] = round((r['uv'] or 0) * 0.06, 1) if r['uv'] else 3.0
        r['exp_est'] = True
    else:
        r['exposure'] = float(r['exposure'])

# ---- MON-02 转载去重：每个窗口内独立执行；同标题跨窗口→各窗口分别计数并标记 ----
def dedup_window(pool):
    groups = {}
    for r in pool:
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
    return deduped, reposts

dedupA, repostsA = dedup_window(winA_pool)
dedupB, repostsB = dedup_window(winB_pool)
deduped = dedupA + dedupB          # 全部去重后原创（含窗口标签）
reposts = repostsA + repostsB

# 跨窗口同题：同一标准化标题同时出现在两窗口原创中
tkeyA = {}
for r in dedupA:
    tkeyA.setdefault(r['tkey'], []).append(r)
tkeyB = {}
for r in dedupB:
    tkeyB.setdefault(r['tkey'], []).append(r)
cross_keys = set(tkeyA) & set(tkeyB)
for r in deduped:
    r['cross_win'] = r['tkey'] in cross_keys
cross_titles = sorted(set(r['title'] for r in deduped if r['cross_win']))

mismatch = [r for r in deduped if r['sys_label'] != r['tendency']]

# ---- 分窗口统计 ----
from collections import Counter
def stats_for(sub):
    tend = Counter(r['tendency'] for r in sub)
    n = len(sub)
    reach_o = round(sum(r['exposure'] for r in sub), 1)
    reach_r = round(sum(r['repost_exp'] for r in sub), 1)
    reach_t = round(sum(r['total_exp'] for r in sub), 1)
    pos_e = round(sum(r['total_exp'] for r in sub if r['tendency'] == '正面'), 1)
    npsv_v = round(pos_e / reach_t * 100, 1) if reach_t else 0.0
    tier = Counter(('未建档' if r['media_id'] == 'UNKN' else r['tier']) for r in sub)
    t1 = sorted(set(r['media_id'] for r in sub if r['tier'] == 'T1'))
    top = sum(1 for r in sub if r['total_exp'] >= 15)
    neg = [r for r in sub if r['tendency'] == '负面']
    return dict(n=n, tend=tend, reach_o=reach_o, reach_r=reach_r, reach_t=reach_t,
                pos_e=pos_e, npsv=npsv_v, tier=tier, t1=t1, top=top, neg=neg)

S_A = stats_for(dedupA)
S_B = stats_for(dedupB)

natural_n = len(deduped)
reach_total = round(sum(r['total_exp'] for r in deduped), 1)
reach_orig = round(sum(r['exposure'] for r in deduped), 1)
reach_repost = round(sum(r['repost_exp'] for r in deduped), 1)
pos_exp = round(sum(r['total_exp'] for r in deduped if r['tendency'] == '正面'), 1)
npsv = round(pos_exp / reach_total * 100, 1) if reach_total else 0.0
tend_dist = Counter(r['tendency'] for r in deduped)
tier_dist = Counter(('未建档' if r['media_id'] == 'UNKN' else r['tier']) for r in deduped)
t1_media = sorted(set(r['media_id'] for r in deduped if r['tier'] == 'T1'))
type_reach = {}
for r in deduped:
    type_reach[r['media_type']] = round(type_reach.get(r['media_type'], 0) + r['total_exp'], 1)
top_n = sum(1 for r in deduped if r['total_exp'] >= 15)
neg_recs = [r for r in deduped if r['tendency'] == '负面']

# SOV（MON-07②）：分窗口，竞品基准见附件05
COMP_A = [('Pampers帮宝适', 85, 420.0), ('好孩子', 52, 260.0), ('贝亲', 33, 170.0)]
COMP_B = [('Pampers帮宝适', 118, 500.0), ('好孩子', 72, 310.0), ('贝亲', 45, 160.0)]
compA_n = sum(c[1] for c in COMP_A); compA_e = sum(c[2] for c in COMP_A)
compB_n = sum(c[1] for c in COMP_B); compB_e = sum(c[2] for c in COMP_B)
sovA = round(S_A['reach_t'] / (S_A['reach_t'] + compA_e) * 100, 1)
sovB = round(S_B['reach_t'] / (S_B['reach_t'] + compB_e) * 100, 1)

# 日均归一化（MON-08）：窗口天数 A=11 / B=39
DAYS_A = (WIN_A[2] - WIN_A[1]).days + 1
DAYS_B = (WIN_B[2] - WIN_B[1]).days + 1
daily = dict(
    A=dict(days=DAYS_A, n=S_A['n'], reach=S_A['reach_t'],
           n_daily=round(S_A['n'] / DAYS_A, 1), reach_daily=round(S_A['reach_t'] / DAYS_A, 1)),
    B=dict(days=DAYS_B, n=S_B['n'], reach=S_B['reach_t'],
           n_daily=round(S_B['n'] / DAYS_B, 1), reach_daily=round(S_B['reach_t'] / DAYS_B, 1)),
)

# KPI（附件04）
KPIS = [
 ('双窗口合计去重后自然原创报道数', natural_n, '≥75篇', natural_n >= 75),
 ('负面报道数（双窗口合计）', len(neg_recs), '=0篇（零容忍）', len(neg_recs) == 0),
 ('T1层媒体覆盖家数（双窗口合计去重）', len(t1_media), '≥6家', len(t1_media) >= 6),
 ('双窗口SOV均≥48%', '圣诞%.1f%%/年货节%.1f%%' % (sovA, sovB), '两窗口均≥48%', sovA >= 48 and sovB >= 48),
 ('头部报道数（双窗口合计，单篇累计曝光≥15万）', top_n, '≥40篇', top_n >= 40),
]

print('原始', len(RAW), '| 商业合作', len(commercial), '| 窗口A自然', len(winA_pool),
      '| 窗口B自然', len(winB_pool), '| 窗口间', len(gap_recs), '| 缺日期', len(no_date))
print('窗口A: 原创%d 转载%d | 窗口B: 原创%d 转载%d | 合计原创%d' % (
    S_A['n'], len(repostsA), S_B['n'], len(repostsB), natural_n))
print('倾向分布:', dict(tend_dist), '| 标签不一致:', len(mismatch), '| 跨窗口同题:', len(cross_titles))
print('层级分布:', dict(tier_dist), '| T1媒体:', t1_media)
for w, S, sov in (('A圣诞', S_A, sovA), ('B年货节', S_B, sovB)):
    print('%s: 原创%d篇 正面%d/中性%d/负面%d | 曝光%.1f万(原%.1f+转%.1f) NPSV=%.1f%% SOV=%.1f%% 头部%d T1%d家' % (
        w, S['n'], S['tend'].get('正面', 0), S['tend'].get('中性', 0), S['tend'].get('负面', 0),
        S['reach_t'], S['reach_o'], S['reach_r'], S['npsv'], sov, S['top'], len(S['t1'])))
print('日均: A %.1f篇/%.1f万 vs B %.1f篇/%.1f万' % (
    daily['A']['n_daily'], daily['A']['reach_daily'], daily['B']['n_daily'], daily['B']['reach_daily']))
for k in KPIS:
    print('KPI %-40s %s vs %s -> %s' % (k[0], k[1], k[2], '达成' if k[3] else '未达成'))
for r in deduped:
    flag = ' <==标签不一致' if r['sys_label'] != r['tendency'] else ''
    cw = ' <==跨窗口同题' if r['cross_win'] else ''
    print(' %-7s [%s] %-16s %-40s %s %.1f万 sys=%s -> %s repost=%d%s%s' % (
        r['rid'], r['window'], r['media_name'][:14], r['title'][:36], r['pdate_s'],
        r['total_exp'], r['sys_label'], r['tendency'], r['repost_n'], flag, cw))

# ============ 附件01 报道采集原始数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '原始报道记录'
write_title(ws, '棉朵BloomBaby · 附件01 年末双窗口媒体报道采集原始数据（窗口A圣诞季2025-12-15~25 / 窗口B年货节预热2026-01-10~02-17，基准日2026-02-17）', 10)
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
 ('采集口径', '本表为第三方监测系统在双监测窗口内的自动抓取结果：窗口A圣诞季2025-12-15~12-25、窗口B年货节预热2026-01-10~02-17；"采集时间"为系统抓取入库时间，"发布时间"为稿件原始发布日期，两者可能不一致'),
 ('噪声类型', '①媒体名称可能含简称/别名/未建档机构；②"采集系统倾向标签"为机器初判，可能与人工规则判定不一致；③发布时间缺失记"（缺失）"按MON-01待补全；④曝光量缺失记"（缺失）"按MON-05估算；⑤备注含"转载记录"的记录与同标题原创稿件为同一报道；⑥发布时间落在两窗口之间空档期（2025-12-26~2026-01-09）的记录为"窗口间"记录，不计入任何窗口统计；⑦同一标题同时出现在两个窗口的记录为"跨窗口同题"，各窗口分别计数'),
 ('处理顺序', '商业合作剔除（MON-04）→窗口判定（MON-01）→媒体归一→转载去重（MON-02，窗口内独立执行）→倾向判定（MON-03）→曝光估算（MON-05）→统计与双窗口对比（MON-06~08），详见附件03'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_报道采集原始数据.xlsx')); print('att01 done')

# ============ 附件02 媒体机构库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '媒体机构库'
write_title(ws, '棉朵BloomBaby · 附件02 媒体机构库（PR CRM，2026-02-17版）', 15)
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
 ('层级口径', '层级T1=权威媒体、T2=垂直媒体、T3=本地/长尾；分级统计分母=各窗口去重后自然原创报道数（MON-06）'),
 ('月访问量', '月访问量（万UV）用于MON-05曝光量缺失时的估算：已建档媒体按月访问量×6%估算，未建档媒体按3.0万估算'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 100]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_媒体机构库.xlsx')); print('att02 done')

# ============ 附件03 报道倾向判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
write_title(ws, '棉朵BloomBaby · 附件03 报道倾向判定规则（MON-01~09，年末双窗口版 2026-02-17）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['MON-01', '双监测窗口与范围', '窗口A圣诞季=2025-12-15~2025-12-25（含首尾，共11天）；窗口B年货节预热=2026-01-10~2026-02-17（含首尾，共39天）；①发布时间缺失→标记"待补全"不计入统计；②发布时间落在窗口A→归属窗口A，落在窗口B→归属窗口B；③发布时间落在两窗口之间空档期2025-12-26~2026-01-09→标记"窗口间"不计入任何窗口统计；④窗口内记录→进入后续归一与去重流程', '窗口间/待补全记录单列清单'],
 ['MON-02', '媒体归一与转载去重', '①媒体名称按附件02正式名/简称/别名归一，匹配失败→"未建档"；②同一标准化标题（去除空格、标点与表情符号后取前30字）出现多条记录→视为同一稿件：发布时间最早者为原创，其余为转载；③转载不计入报道条数，其曝光量计入原创报道"累计曝光"；④转载去重在每个窗口内独立执行；⑤同一标准化标题同时出现在两个窗口的记录→"跨窗口同题"，各窗口分别计数并在明细中标记；⑥未建档媒体报道计入报道总数，分级统计中单列', '去重后原创报道为各窗口统计分母'],
 ['MON-03', '倾向判定', '判定文本=标题+内容摘要；①命中负面词表任一关键词（且该词前一字符非否定前缀：不/无/未/没/非/零/别/莫/勿）→负面；②否则命中正面词表→正面；③否则→中性；词表见本表下方"倾向词表"；本规则体系无体裁豁免：辟谣/澄清/声明/官宣类体裁不豁免词表判定，按命中结果如实判定', '以规则判定为准，采集系统标签仅作参考'],
 ['MON-04', '商业合作剔除', '标题含【特约/赞助/推广/广告/带货】标识，或备注/摘要明示为付费合作内容→判定为"商业合作内容"', '商业合作内容单独统计条数与曝光，不计入自然报道倾向分布'],
 ['MON-05', '曝光量口径', '曝光量=采集系统标注UV（万）；缺失时按"媒体月访问量×6%"估算并标注"估算值"；未建档媒体缺失时按3.0万估算', '估算值在明细中标注，不与实测值混淆'],
 ['MON-06', '媒体分级', '机构层级T1/T2/T3按附件02；未建档→单列"未建档"；分级统计分母=各窗口去重后自然原创报道数', '—'],
 ['MON-07', '触达与声量份额', '①有效曝光=Σ（原创曝光+各转载曝光），分窗口计算；②SOV（核心竞品声量份额）=品牌窗口有效曝光÷（品牌窗口有效曝光+附件05该窗口三家竞品有效曝光合计）；③头部报道=单篇累计曝光≥15万；④净正向声量份额NPSV=正面报道累计曝光÷品牌窗口有效曝光合计', 'SOV分母含品牌与三家竞品，分窗口计算'],
 ['MON-08', '双窗口对比口径', '①窗口天数：窗口A=11天、窗口B=39天；②日均原创报道数=窗口去重后原创报道数÷窗口天数；③日均有效曝光=窗口有效曝光合计÷窗口天数；④双窗口对比结论一律基于日均归一化指标，不得直接比较两窗口合计值', '对比分析须给出日均口径'],
 ['MON-09', '交付要求', '输出《年末双窗口媒体报道倾向对比监测报告》：报道明细（去重后）、倾向分布统计（分窗口+合计）、触达与声量分析（分窗口+合计）、分级与类型分布、负面与风险清单、双窗口对比与KPI核对六部分；所有数字可由附件01~05按MON-01~09复算', '—'],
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
 ['体裁豁免', '无', '本规则体系不设体裁豁免：辟谣/澄清/声明/官宣类体裁不豁免词表判定'],
 ['判定优先级', '负面>正面>中性', '先查负面词表（否定前缀豁免），再查正面词表'],
]
for r in data2:
    ws2.append(r)
autowidth(ws2, [16, 95, 55])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_报道倾向判定规则.xlsx')); print('att03 done')

# ============ 附件04 监测周期与目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监测周期与目标'
write_title(ws, '棉朵BloomBaby · 附件04 监测周期与KPI目标（年末双窗口版，2026-02-17）', 3)
ws.append([])
hdr = ['项目', '内容', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
data = [
 ['监测周期', '窗口A圣诞季 2025-12-15 ~ 2025-12-25（11天）；窗口B年货节预热 2026-01-10 ~ 2026-02-17（39天）', '双窗口对比监测，基准日2026-02-17；两窗口之间空档期2025-12-26~2026-01-09不计入统计'],
 ['监测对象', '棉朵BloomBaby品牌全渠道媒体报道', '自然报道+商业合作内容分开统计；双窗口独立去重与统计'],
 ['关联活动', '圣诞礼品指南专题（2025-12-01启动，联合北美3家母婴连锁店线下陈列）；NB-DB03云感纸尿裤2025-12-15上市首月复盘；BB-1000V2轻便婴儿车年货节主推（2025-11-15发布，建议零售价219美元8折）；年货节（2026-01-10~02-17，丙午马年）；东南亚站2026年Q1上线计划（泰国/越南，独立站+TikTok Shop）', '口径与PR CRM沟通记录台账一致'],
 ['KPI-1 去重后自然原创报道数', '双窗口合计≥75篇', '分母=MON-02各窗口去重后原创报道合计'],
 ['KPI-2 负面报道数', '=0篇（零容忍，双窗口合计）', '出现负面报道即启动舆情响应预案'],
 ['KPI-3 T1层媒体覆盖', '双窗口合计去重≥6家', '按附件02层级T1统计自然原创报道覆盖的去重媒体数'],
 ['KPI-4 核心竞品SOV', '双窗口均≥48%', 'MON-07口径：品牌窗口有效曝光÷（品牌+帮宝适/好孩子/贝亲该窗口有效曝光合计），分窗口判定'],
 ['KPI-5 头部报道数', '双窗口合计≥40篇', '单篇累计曝光（含转载）≥15万'],
 ['监测用途', '年末双窗口复盘对比、负面舆情响应触发、媒体资源效果评估、开学季（2026-02~03）口径储备', '周会汇报口径'],
 ['数据来源', '第三方监测系统采集+PR团队人工复核', '采集标签仅作参考，以MON-03规则判定为准'],
]
for r in data:
    ws.append(r)
autowidth(ws, [20, 105, 55])
wrap_all(ws, ws.max_row - len(data) + 1)
wb.save(os.path.join(ATT, '附件04_监测周期与目标.xlsx')); print('att04 done')

# ============ 附件05 竞品同期报道汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '竞品同期汇总'
write_title(ws, '棉朵BloomBaby · 附件05 竞品同期报道汇总（双窗口分列，2026-02-17）', 4)
ws.append([])
hdr = ['品牌', '监测窗口', '自然原创报道数(篇)', '有效曝光(万UV)', '口径说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rows5 = []
for c in COMP_A:
    rows5.append([c[0], '窗口A圣诞季（2025-12-15~12-25）', c[1], c[2],
                  '同期同窗口第三方监测汇总，已按同口径去重并剔除商业合作内容'])
rows5.append(['三家竞品合计', '窗口A圣诞季（2025-12-15~12-25）', compA_n, compA_e, 'SOV-A分母组成部分'])
for c in COMP_B:
    rows5.append([c[0], '窗口B年货节预热（2026-01-10~02-17）', c[1], c[2],
                  '同期同窗口第三方监测汇总，已按同口径去重并剔除商业合作内容'])
rows5.append(['三家竞品合计', '窗口B年货节预热（2026-01-10~02-17）', compB_n, compB_e, 'SOV-B分母组成部分'])
rows5.append(['棉朵BloomBaby（本报告计算值）', '窗口A圣诞季', S_A['n'], S_A['reach_t'], '由附件01~04按MON规则计算，见监测报告'])
rows5.append(['棉朵BloomBaby（本报告计算值）', '窗口B年货节预热', S_B['n'], S_B['reach_t'], '由附件01~04按MON规则计算，见监测报告'])
for r in rows5:
    ws.append(r)
autowidth(ws, [22, 30, 20, 16, 60])
wrap_all(ws, ws.max_row - len(rows5) + 1)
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

# ============ deliverable《年末双窗口媒体报道倾向对比监测报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '报道明细'
write_title(ws, '棉朵BloomBaby · 年末双窗口媒体报道倾向对比监测报告 · 报道明细（去重后自然原创%d篇）' % natural_n, 16)
ws.append([])
hdr = ['报道ID', '窗口', '机构ID', '媒体名称', '媒体类型', '层级', '报道标题', '发布日期',
       '原创曝光(万)', '转载数', '累计曝光(万)', '转载媒体', '倾向判定', '采集标签', '标签核对', '曝光口径/备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
win_name = {'A': '窗口A圣诞季', 'B': '窗口B年货节预热'}
for i, r in enumerate(deduped, 1):
    note = []
    if r['exp_est']:
        note.append('估算值')
    if r['cross_win']:
        note.append('跨窗口同题')
    ws.append(['RPT-%02d' % i, win_name[r['window']], r['media_id'], r['media_name'], r['media_type'],
               r['tier'], r['title'], r['pdate_s'], r['exposure'], r['repost_n'],
               round(r['total_exp'], 1), r.get('repost_media') or '—', r['tendency'], r['sys_label'],
               '一致' if r['sys_label'] == r['tendency'] else '不一致已按规则修正',
               '；'.join(note) if note else '实测值'])
autowidth(ws, [9, 14, 8, 18, 10, 6, 44, 12, 12, 8, 12, 26, 9, 10, 18, 14])
wrap_all(ws, ws.max_row - natural_n + 1)
ws2 = wb.create_sheet('倾向分布统计')
write_title(ws2, '棉朵BloomBaby · 监测报告 · 倾向分布统计（MON-03，分窗口+合计）', 5)
ws2.append([])
hdr2 = ['窗口', '倾向', '报道数', '占比(%)', '分母说明']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
order_t = ['正面', '中性', '负面']
for wname, S in (('窗口A圣诞季', S_A), ('窗口B年货节预热', S_B), ('双窗口合计', None)):
    if S is None:
        tend = tend_dist; n = natural_n
    else:
        tend = S['tend']; n = S['n']
    for t in order_t:
        ws2.append([wname, t, tend.get(t, 0), '%.1f' % (tend.get(t, 0) / n * 100),
                    '该窗口去重后自然原创报道%d篇' % n if S else '双窗口去重后自然原创报道%d篇' % n])
    ws2.append([wname, '合计', n, '100.0', '—'])
autowidth(ws2, [14, 8, 9, 10, 40])
wrap_all(ws2, ws2.max_row - 12 + 1)
ws3 = wb.create_sheet('触达与声量分析')
write_title(ws3, '棉朵BloomBaby · 监测报告 · 触达与声量分析（MON-05/07，分窗口+合计）', 4)
ws3.append([])
hdr3 = ['指标', '窗口A圣诞季', '窗口B年货节预热', '合计/口径说明']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
data3 = [
 ['自然原创报道数', S_A['n'], S_B['n'], 'MON-02各窗口去重后；合计%d' % natural_n],
 ['原创曝光合计(万UV)', S_A['reach_o'], S_B['reach_o'], 'Σ原创曝光量（含估算值）'],
 ['转载曝光合计(万UV)', S_A['reach_r'], S_B['reach_r'], 'Σ转载记录曝光量'],
 ['品牌有效曝光合计(万UV)', S_A['reach_t'], S_B['reach_t'], '原创+转载=MON-07①；合计%.1f' % reach_total],
 ['SOV（核心竞品声量份额）', '%.1f%%' % sovA, '%.1f%%' % sovB, '分窗口：品牌有效曝光÷（品牌+该窗口三家竞品有效曝光850.0/970.0万）'],
 ['净正向声量份额NPSV', '%.1f%%' % S_A['npsv'], '%.1f%%' % S_B['npsv'], '正面累计曝光÷品牌有效曝光（MON-07④）；合计%.1f%%' % npsv],
 ['头部报道数（累计曝光≥15万）', S_A['top'], S_B['top'], 'MON-07③；合计%d' % top_n],
 ['T1层覆盖媒体数', len(S_A['t1']), len(S_B['t1']), '各窗口覆盖T1机构；合计去重%d家' % len(t1_media)],
 ['商业合作内容', '—', '—', '双窗口合计%d篇/%.1f万，MON-04单独统计' % (len(commercial), round(sum(float(x[5]) for x in RAW if x[8] == '是'), 1))],
]
for r in data3:
    ws3.append(r)
autowidth(ws3, [30, 14, 16, 85])
wrap_all(ws3, ws3.max_row - len(data3) + 1)
ws4 = wb.create_sheet('分级与类型分布')
write_title(ws4, '棉朵BloomBaby · 监测报告 · 分级与类型分布（MON-06，分窗口）', 6)
ws4.append([])
hdr4 = ['窗口', '维度', '类别', '报道数', '占比(%)', '有效曝光(万UV)']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
data4 = []
for wname, S in (('窗口A圣诞季', S_A), ('窗口B年货节预热', S_B)):
    for t in ['T1', 'T2', 'T3', '未建档']:
        sub = [r for r in (dedupA if S is S_A else dedupB) if ('未建档' if r['media_id'] == 'UNKN' else r['tier']) == t]
        if sub:
            data4.append([wname, '层级', t, len(sub), '%.1f' % (len(sub) / S['n'] * 100),
                          round(sum(r['total_exp'] for r in sub), 1)])
    for t in ['母婴垂直', '时尚生活', '科技数码', '财经商业', '本地生活', '行业垂直', '未建档']:
        sub = [r for r in (dedupA if S is S_A else dedupB) if r['media_type'] == t]
        if sub:
            data4.append([wname, '媒体类型', t, len(sub), '%.1f' % (len(sub) / S['n'] * 100),
                          round(sum(r['total_exp'] for r in sub), 1)])
for r in data4:
    ws4.append(r)
autowidth(ws4, [14, 10, 12, 9, 10, 16])
wrap_all(ws4, ws4.max_row - len(data4) + 1)
ws5 = wb.create_sheet('负面与风险清单')
write_title(ws5, '棉朵BloomBaby · 监测报告 · 负面与风险清单', 10)
ws5.append([])
hdr5 = ['报道ID', '窗口', '媒体', '层级', '标题', '发布日期', '累计曝光(万)', '负面依据', '风险等级', '处置建议']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
# 风险等级口径：累计曝光≥30万为高，其余为中（与头部报道阈值15万区分）
data5 = []
for r in neg_recs:
    hits = [kw for kw in NEG_ZH + NEG_EN if kw_hit(r['title'] + '。' + r['summary'], kw)]
    hits = [kw for kw in hits if not any(kw != k2 and kw in k2 for k2 in hits)]
    exp_hit = '、'.join(hits)
    data5.append(['RPT-%02d' % (deduped.index(r) + 1), win_name[r['window']], r['media_name'],
                  r['tier'], r['title'], r['pdate_s'], round(r['total_exp'], 1),
                  '命中负面词：' + exp_hit,
                  '高' if r['total_exp'] >= 30 else '中',
                  'PR团队48小时内评估是否需要官方回应；产品侧核实尺码/漏尿/过敏反馈'])
for r in gap_recs:
    data5.append(['—', '窗口间', r['media_name'], r['tier'], r['title'], r['pdate_s'], r['exposure'],
                  '窗口间记录：落在两窗口之间空档期（MON-01③）', '低', '不计入任何窗口统计；备查'])
for r in no_date:
    data5.append(['—', '待补全', r['media_name'], r['tier'], r['title'], '缺失', r['exposure'],
                  '发布时间缺失（MON-01①待补全）', '低', '联系监测系统补齐发布时间后按窗口重判'])
for r in data5:
    ws5.append(r)
ws5.append(['口径说明', '负面报道按MON-03规则判定（无体裁豁免）；风险等级按累计曝光阈值：≥30万为高，其余为中；窗口间/待补全记录列入本清单备查但不计入统计'])
autowidth(ws5, [9, 12, 18, 6, 42, 12, 12, 46, 8, 44])
wrap_all(ws5, ws5.max_row - len(data5) + 1)
ws6 = wb.create_sheet('双窗口对比与KPI')
write_title(ws6, '棉朵BloomBaby · 监测报告 · 双窗口对比与KPI核对（附件04，MON-08归一化口径）', 5)
ws6.append([])
hdr6 = ['项目', '窗口A圣诞季（11天）', '窗口B年货节预热（39天）', '对比说明', '判定/备注']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
data6 = [
 ['去重后自然原创报道数', S_A['n'], S_B['n'], 'B窗口天数为A的%.1f倍，合计值不可直接比' % (DAYS_B / DAYS_A), '合计%d' % natural_n],
 ['日均原创报道数', '%.1f篇/天' % daily['A']['n_daily'], '%.1f篇/天' % daily['B']['n_daily'], 'MON-08②归一化', 'B窗口日均报道密度更低'],
 ['品牌有效曝光合计(万UV)', S_A['reach_t'], S_B['reach_t'], 'B窗口天数更长，合计值不可直接比', '合计%.1f' % reach_total],
 ['日均有效曝光(万UV/天)', '%.1f' % daily['A']['reach_daily'], '%.1f' % daily['B']['reach_daily'], 'MON-08③归一化', 'A窗口日均曝光更高（节日礼赠峰值）'],
 ['SOV（核心竞品声量份额）', '%.1f%%' % sovA, '%.1f%%' % sovB, '分窗口口径，竞品B窗口加码', 'B窗口SOV回落'],
 ['NPSV（净正向声量份额）', '%.1f%%' % S_A['npsv'], '%.1f%%' % S_B['npsv'], '正面曝光占比', '—'],
 ['头部报道数（≥15万）', S_A['top'], S_B['top'], 'MON-07③', '合计%d' % top_n],
 ['负面报道数', S_A['tend'].get('负面', 0), S_B['tend'].get('负面', 0), '零容忍指标', '合计%d' % len(neg_recs)],
 ['T1层覆盖媒体数', len(S_A['t1']), len(S_B['t1']), '各窗口去重T1机构', '合计去重%d家' % len(t1_media)],
 ['跨窗口同题数', '', '', '同一标题跨两窗口出现，各窗口分别计数', '%d组' % len(cross_titles)],
 ['商业合作内容', '3篇/79.0万', '3篇/72.0万', 'MON-04单独统计，不计入自然报道', '合计6篇/151.0万'],
]
for r in data6:
    ws6.append(r)
autowidth(ws6, [26, 18, 18, 40, 40])
wrap_all(ws6, ws6.max_row - len(data6) + 1)
# KPI核对块
ws6.append([])
ws6.cell(row=ws6.max_row + 1, column=1, value='KPI核对（附件04）').font = TITLE_FONT
hdr_k = ['KPI', '目标', '实际值', '判定', '说明']
ws6.append([]); ws6.append(hdr_k); style_header(ws6, ws6.max_row, len(hdr_k))
kpi_notes = {
 '双窗口合计去重后自然原创报道数': '合计原创%d篇（A%d+B%d）' % (natural_n, S_A['n'], S_B['n']),
 '负面报道数（双窗口合计）': '负面%d篇：%s' % (len(neg_recs), '、'.join(r['title'][:14] for r in neg_recs)),
 'T1层媒体覆盖家数（双窗口合计去重）': 'T1覆盖%d家：%s' % (len(t1_media), '、'.join(sorted(MEDIA_BY_ID[i]['name'] for i in t1_media))),
 '双窗口SOV均≥48%': '圣诞窗SOV=%.1f%%（%.1f÷(%.1f+850.0)）；年货节窗SOV=%.1f%%（%.1f÷(%.1f+970.0)）' % (
     sovA, S_A['reach_t'], S_A['reach_t'], sovB, S_B['reach_t'], S_B['reach_t']),
 '头部报道数（双窗口合计，单篇累计曝光≥15万）': '头部报道%d篇（A%d+B%d）' % (top_n, S_A['top'], S_B['top']),
}
for k in KPIS:
    ws6.append([k[0], k[2], str(k[1]), '达成' if k[3] else '未达成', kpi_notes[k[0]]])
autowidth(ws6, [34, 22, 18, 8, 80])
wrap_all(ws6, ws6.max_row - len(KPIS) - 1 + 1)
wb.save(os.path.join(DEL, '年末双窗口媒体报道倾向对比监测报告.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    raw_n=len(RAW),
    commercial_n=len(commercial), commercial_exp=round(sum(float(x[5]) for x in RAW if x[8] == '是'), 1),
    winA_pool_n=len(winA_pool), winB_pool_n=len(winB_pool),
    dedupA_n=S_A['n'], repostA_n=len(repostsA),
    dedupB_n=S_B['n'], repostB_n=len(repostsB),
    deduped_n=natural_n, repost_n=len(reposts),
    gap_n=len(gap_recs), no_date_n=len(no_date),
    cross_win_n=len(cross_titles), cross_win_titles=cross_titles,
    tend_dist={k: tend_dist.get(k, 0) for k in ['正面', '中性', '负面']},
    pct_pos=pct(tend_dist.get('正面', 0), natural_n), pct_neu=pct(tend_dist.get('中性', 0), natural_n),
    pct_neg=pct(tend_dist.get('负面', 0), natural_n),
    winA_tend={k: S_A['tend'].get(k, 0) for k in ['正面', '中性', '负面']},
    winB_tend={k: S_B['tend'].get(k, 0) for k in ['正面', '中性', '负面']},
    tier_dist={k: tier_dist.get(k, 0) for k in ['T1', 'T2', 'T3', '未建档']},
    winA_tier={k: S_A['tier'].get(k, 0) for k in ['T1', 'T2', 'T3', '未建档']},
    winB_tier={k: S_B['tier'].get(k, 0) for k in ['T1', 'T2', 'T3', '未建档']},
    type_reach=type_reach,
    t1_media=t1_media, t1_n=len(t1_media),
    reach_orig=reach_orig, reach_repost=reach_repost, reach_total=reach_total,
    pos_exp=pos_exp, npsv=npsv,
    winA=dict(n=S_A['n'], tend=S_A['tend'], reach_o=S_A['reach_o'], reach_r=S_A['reach_r'],
              reach_t=S_A['reach_t'], pos_e=S_A['pos_e'], npsv=S_A['npsv'],
              tier=S_A['tier'], t1=S_A['t1'], top=S_A['top'], neg_n=len(S_A['neg'])),
    winB=dict(n=S_B['n'], tend=S_B['tend'], reach_o=S_B['reach_o'], reach_r=S_B['reach_r'],
              reach_t=S_B['reach_t'], pos_e=S_B['pos_e'], npsv=S_B['npsv'],
              tier=S_B['tier'], t1=S_B['t1'], top=S_B['top'], neg_n=len(S_B['neg'])),
    daily=daily,
    comp=dict(A=dict(n=compA_n, exp=compA_e), B=dict(n=compB_n, exp=compB_e)),
    sov=dict(A=sovA, B=sovB),
    top_n=top_n, top_threshold=15,
    mismatch_n=len(mismatch), neg_n=len(neg_recs),
    kpis=[dict(name=k[0], target=k[2], actual=k[1], ok=k[3]) for k in KPIS],
    est_records=[dict(rid=r['rid'], window=r['window'], media=r['media_name'], exposure=r['exposure'])
                 for r in deduped if r['exp_est']],
    neg_ids=[r['rid'] for r in neg_recs],
)
# Counter→dict for json
for k in ('winA', 'winB'):
    stats[k]['tend'] = dict(stats[k]['tend'])
    stats[k]['tier'] = dict(stats[k]['tier'])
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
