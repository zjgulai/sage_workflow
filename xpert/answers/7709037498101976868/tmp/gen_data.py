#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037498101976868 媒体关系工作流 > 匹配媒体沟通对象
场景：棉朵BloomBaby TikTok Shop 双11「达人-媒体联动传播」媒体侧匹配。
  品牌已与15位达人签约（达人运营团队管理），PR团队需从「联动传播对象池」
  （44对象=30媒体机构+8达人创作者+3MCN机构+3线下零售门店，基准日2025-11-12，
  双11进行中11-08~11-21）中仅匹配媒体侧沟通对象，覆盖三个内容包：
    PKG-1 双11战报解读稿 / PKG-2 达人内容二创专题 / PKG-3 TikTok Shop生态观察
与姊妹题7709037477776461604（BB-1000V2三波次新品匹配）及参考题
  7705057389087166242（Q4四任务匹配）差异：
  - 对象池混合四类对象，新增"对象类型准入"硬闸（仅媒体机构入候选，
    达人/MCN/零售列对象类型剔除——达人由达人运营、MCN由商务、零售由渠道管理）；
  - 新增"内容形态能力"匹配维度（专题稿/榜单盘点/产品测评/数据解读/短视频嵌入/
    达人合集/平台观察等受控词）；
  - 品类词表改为{母婴用品/家居生活/数码科技/电商零售/服饰消费/玩具/喂养健康/
    跨境出海}，品类分主推20/关联10/无0；
  - 状态排除窗口改为14/45/3天（姊妹题21/60/5，参考题30/90/7）；状态修正-8/+5；
  - 匹配分8分项（主题≤30+形态≤30+品类≤20+受众≤20+层级15/5+合作15/10/5+
    等级10/6/3/0+状态修正），优先级阈值110/80；
  - 同分排序键=形态命中数→品类贴合度→层级→合作报价→对象ID；
  - 合作分按"近12个月合作次数"（≥3→15/1-2→10/0→5）。
输入：附件01三内容包任务、附件02联动传播对象库（44对象）、附件03媒体联系人库
  （18人）、附件04媒体沟通状态快照（双11联动触达轮归一，基准日2025-11-12）、
  附件05规则LNK-01~08+词表。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime as dt

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
import wave50_common as W50   # 共享媒体宇宙：MEDIA/JOURNALISTS/MEDIA_BY_ID/MEDIA_ALIAS

BASE = os.path.join(ROOT, "answers", "7709037498101976868")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

MEDIA = W50.MEDIA
JOURNALISTS = W50.JOURNALISTS
MEDIA_BY_ID = W50.MEDIA_BY_ID

BASE_DATE = dt.date(2025, 11, 12)          # 匹配基准日（双11进行中，达人联动触达轮归一后）
CAMPAIGN = "TikTok Shop双11达人-媒体联动传播"

# ============ 附件02 增量维度：覆盖话题 / 内容形态能力 / 品类专长 / 近12月合作 ============
# 内容形态词表：专题稿/榜单盘点/产品测评/数据解读/短视频嵌入/达人合集/平台观察
# （达人/MCN/零售对象使用各自内容形态：短视频笔记/直播带货/图文笔记/产品测评视频/
#   达人矩阵投放/直播专场/内容共创/线下陈列/门店活动——均不在媒体形态词表内）
TOPICS = {
 'M01': ['母婴消费', '用品测评', '母婴好物', '种草', '宝宝用品'],
 'M02': ['育儿干货', '母婴用品', '孕期护理', '母婴好物', '宝宝用品', '育儿'],
 'M03': ['亲子生活', '儿童成长', '育儿', '生活方式'],
 'M04': ['new parent', 'baby gear', 'postpartum', 'mother & baby'],
 'M05': ['gear reviews', 'safety testing', 'stroller', 'baby gear'],
 'M06': ['pregnancy', 'newborn essentials', 'baby products'],
 'M07': ['kids products', 'family travel', 'children health', 'baby gear'],
 'M08': ['生活方式', '高端家居', '都市消费', '种草'],
 'M09': ['时尚', '生活美学', '品牌故事', '种草'],
 'M10': ['家居设计', '儿童房', '收纳', '生活方式'],
 'M11': ['home decor', 'kids rooms', 'small space', '家居生活'],
 'M12': ['slow living', 'design', 'family', '生活方式'],
 'M13': ['创业', '科技商业', '消费电子', '电商平台', '跨境电商', '内容电商', '电商大促'],
 'M14': ['数码产品', '智能硬件', '产品评测', '内容电商', '电商平台', '短视频电商'],
 'M15': ['科技趋势', '产品深度评测', '数码产品', '内容电商'],
 'M16': ['startups', 'e-commerce', 'cross-border', 'tech business', 'TikTok Shop'],
 'M17': ['宏观经济', '消费', '出海企业', '大促战报', '电商大促'],
 'M18': ['产业', '零售', '跨境电商', '电商大促', '大促战报', 'TikTok Shop'],
 'M19': ['科技产业', '商业深度', '平台生态', '电商平台', '内容电商', '电商大促'],
 'M20': ['global business', 'retail', 'consumer', 'e-commerce', 'live commerce'],
 'M21': ['杭州本地', '民生', '消费'],
 'M22': ['上海本地', '亲子', '社区', '育儿'],
 'M23': ['本地生活', '消费'],
 'M24': ['跨境电商', '品牌出海', 'Amazon运营', '电商大促', 'TikTok Shop', '达人带货', '短视频电商', '大促战报'],
 'M25': ['Amazon卖家', '选品', '物流', '电商大促', '短视频电商', 'TikTok Shop', '大促战报'],
 'M26': ['tech business', 'e-commerce', 'China', 'platform', 'TikTok Shop', 'cross-border'],
 'M27': ['亲子', '消费', '社会新闻', '母婴好物'],
 'M28': ['种草', '母婴好物', '生活方式', '达人测评', '短视频电商'],
 'M29': ['lifestyle brands', 'retail', 'consumer trends', 'e-commerce'],
 'M30': ['社会观察', '消费文化', '种草'],
}
CAPS = {
 'M01': ['专题稿', '榜单盘点', '产品测评', '短视频嵌入'],
 'M02': ['专题稿', '产品测评', '榜单盘点'],
 'M03': ['专题稿'],
 'M04': ['专题稿', '产品测评'],
 'M05': ['产品测评', '榜单盘点'],
 'M06': ['专题稿', '产品测评'],
 'M07': ['专题稿', '榜单盘点', '产品测评'],
 'M08': ['专题稿', '榜单盘点'],
 'M09': ['专题稿'],
 'M10': ['专题稿'],
 'M11': ['专题稿', '榜单盘点'],
 'M12': ['专题稿'],
 'M13': ['专题稿', '数据解读'],
 'M14': ['专题稿', '产品测评', '数据解读'],
 'M15': ['专题稿', '产品测评', '数据解读'],
 'M16': ['专题稿', '数据解读'],
 'M17': ['专题稿', '数据解读', '榜单盘点'],
 'M18': ['专题稿', '数据解读', '榜单盘点'],
 'M19': ['专题稿', '数据解读', '平台观察'],
 'M20': ['专题稿', '数据解读'],
 'M21': ['专题稿', '榜单盘点'],
 'M22': ['专题稿'],
 'M23': ['专题稿'],
 'M24': ['专题稿', '数据解读', '平台观察'],
 'M25': ['专题稿', '数据解读', '榜单盘点'],
 'M26': ['专题稿', '数据解读'],
 'M27': ['专题稿', '榜单盘点', '短视频嵌入', '达人合集'],
 'M28': ['专题稿', '短视频嵌入', '达人合集', '榜单盘点'],
 'M29': ['专题稿'],
 'M30': ['专题稿', '榜单盘点'],
}
# 品类词表：母婴用品/家居生活/数码科技/电商零售/服饰消费/玩具/喂养健康/跨境出海
LINES = {
 'M01': ['母婴用品', '玩具', '家居生活'], 'M02': ['母婴用品', '喂养健康'],
 'M03': ['母婴用品', '家居生活'], 'M04': ['母婴用品', '家居生活'],
 'M05': ['母婴用品'], 'M06': ['母婴用品', '喂养健康'],
 'M07': ['母婴用品', '家居生活'], 'M08': ['家居生活', '服饰消费'],
 'M09': ['服饰消费', '家居生活'], 'M10': ['家居生活'],
 'M11': ['家居生活', '母婴用品'], 'M12': ['家居生活', '服饰消费'],
 'M13': ['数码科技', '电商零售'], 'M14': ['数码科技', '电商零售'],
 'M15': ['数码科技'], 'M16': ['数码科技', '电商零售', '跨境出海'],
 'M17': ['电商零售', '跨境出海'], 'M18': ['电商零售', '跨境出海'],
 'M19': ['数码科技', '电商零售'], 'M20': ['电商零售', '跨境出海'],
 'M21': ['家居生活', '服饰消费'], 'M22': ['母婴用品', '家居生活'],
 'M23': ['家居生活', '服饰消费'], 'M24': ['电商零售', '跨境出海'],
 'M25': ['电商零售', '跨境出海'], 'M26': ['数码科技', '电商零售', '跨境出海'],
 'M27': ['母婴用品', '服饰消费'], 'M28': ['母婴用品', '服饰消费', '家居生活'],
 'M29': ['服饰消费', '家居生活'], 'M30': ['服饰消费', '家居生活'],
}
# 近12个月合作次数（区别于历史合作总次数coop）
COOP12 = {
 'M01': 5, 'M02': 3, 'M03': 1, 'M04': 2, 'M05': 1, 'M06': 0, 'M07': 2,
 'M08': 2, 'M09': 0, 'M10': 1, 'M11': 2, 'M12': 0, 'M13': 3, 'M14': 2,
 'M15': 1, 'M16': 1, 'M17': 2, 'M18': 3, 'M19': 1, 'M20': 0, 'M21': 1,
 'M22': 0, 'M23': 0, 'M24': 4, 'M25': 3, 'M26': 0, 'M27': 2, 'M28': 3,
 'M29': 0, 'M30': 1,
}

# ============ 非媒体对象（达人创作者/MCN机构/线下零售门店） ============
# 字段: id/name/otype(对象类型)/subtype(细分标签)/power(影响力量级)/city/lang/rate/
#       group_mcn/audience/topics/caps/lines/coop12/last/grade/alias
NON_MEDIA = [
 # ---- 达人创作者 8 ----
 dict(id='C01', name='Lily宝妈日记', otype='达人创作者', subtype='母婴育儿', power='头部(86万粉)',
      city='杭州', lang='中文', rate=3200, group_mcn='母婴星球MCN',
      audience=['宝妈0-6岁', '新手妈妈'], topics=['母婴好物', '种草', '育儿', '宝宝用品'],
      caps=['短视频笔记', '图文笔记', '直播带货'], lines=['母婴用品', '喂养健康'],
      coop12=2, last='2025-11-05', grade='A', alias='Lily妈咪记'),
 dict(id='C02', name='Vincent跨境说', otype='达人创作者', subtype='跨境电商', power='腰部(42万粉)',
      city='深圳', lang='中文', rate=1800, group_mcn='星耀传媒MCN',
      audience=['跨境卖家', '电商从业者'], topics=['TikTok Shop', '跨境电商', '电商大促', '达人带货'],
      caps=['短视频笔记', '直播带货'], lines=['电商零售', '跨境出海'],
      coop12=1, last='2025-10-28', grade='B', alias='Vincent'),
 dict(id='C03', name='奶爸阿哲', otype='达人创作者', subtype='母婴喂养', power='腰部(28万粉)',
      city='上海', lang='中文', rate=1200, group_mcn='—',
      audience=['新手妈妈', '宝妈0-6岁'], topics=['宝宝用品', '育儿', '母婴好物'],
      caps=['短视频笔记', '图文笔记'], lines=['母婴用品', '喂养健康'],
      coop12=1, last='2025-09-15', grade='B', alias='阿哲育儿'),
 dict(id='C04', name='MommyVlog UK', otype='达人创作者', subtype='母婴育儿(英文)', power='腰部(15万粉)',
      city='London', lang='英文', rate=900, group_mcn='热浪MCN',
      audience=['新手妈妈', '0-3岁家庭'], topics=['baby gear', 'mother & baby', 'kids products'],
      caps=['短视频笔记'], lines=['母婴用品', '家居生活'],
      coop12=0, last='2025-08-20', grade='C', alias='MommyVlog'),
 dict(id='C05', name='小鹿测评', otype='达人创作者', subtype='科技数码', power='头部(120万粉)',
      city='北京', lang='中文', rate=2800, group_mcn='星耀传媒MCN',
      audience=['科技尝鲜', '数码爱好者'], topics=['TikTok Shop', '内容电商', '达人带货', '产品评测'],
      caps=['短视频笔记', '产品测评视频', '直播带货'], lines=['数码科技', '电商零售'],
      coop12=3, last='2025-11-08', grade='A', alias='小鹿'),
 dict(id='C06', name='宝妈优选官', otype='达人创作者', subtype='母婴好物', power='头部(55万粉)',
      city='广州', lang='中文', rate=2400, group_mcn='母婴星球MCN',
      audience=['宝妈0-6岁', '新中产'], topics=['种草', '母婴好物', '生活方式'],
      caps=['短视频笔记', '图文笔记'], lines=['母婴用品', '服饰消费'],
      coop12=2, last='2025-10-30', grade='A', alias='优选官'),
 dict(id='C07', name='艾比的育儿日记', otype='达人创作者', subtype='母婴育儿', power='尾部(9万粉)',
      city='成都', lang='中文', rate=500, group_mcn='—',
      audience=['宝妈0-6岁'], topics=['育儿', '宝宝用品', '亲子生活'],
      caps=['短视频笔记'], lines=['母婴用品'],
      coop12=0, last='2025-07-12', grade='C', alias='艾比日记'),
 dict(id='C08', name='TK小店研究所', otype='达人创作者', subtype='电商运营', power='腰部(33万粉)',
      city='杭州', lang='中文', rate=1500, group_mcn='星耀传媒MCN',
      audience=['电商从业者', '跨境卖家'], topics=['TikTok Shop', '短视频电商', '电商平台', '跨境电商'],
      caps=['短视频笔记', '直播带货'], lines=['电商零售', '跨境出海'],
      coop12=1, last='2025-10-15', grade='B', alias='小店研究所'),
 # ---- MCN机构 3 ----
 dict(id='N01', name='星耀传媒MCN', otype='MCN机构', subtype='电商带货型MCN', power='签约达人34位',
      city='深圳', lang='中文', rate=8000, group_mcn='—',
      audience=['电商从业者', '跨境卖家'], topics=['TikTok Shop', '达人带货', '短视频电商', '电商大促'],
      caps=['达人矩阵投放', '直播专场'], lines=['电商零售', '跨境出海'],
      coop12=1, last='2025-10-20', grade='B', alias='星耀MCN'),
 dict(id='N02', name='母婴星球MCN', otype='MCN机构', subtype='母婴垂类MCN', power='签约达人21位',
      city='杭州', lang='中文', rate=5500, group_mcn='—',
      audience=['宝妈0-6岁', '新手妈妈'], topics=['母婴好物', '种草', '达人测评', '育儿'],
      caps=['达人矩阵投放', '直播专场'], lines=['母婴用品', '喂养健康'],
      coop12=2, last='2025-11-02', grade='B', alias='母婴星球'),
 dict(id='N03', name='热浪MCN', otype='MCN机构', subtype='生活方式种草型MCN', power='签约达人28位',
      city='上海', lang='中文', rate=6200, group_mcn='—',
      audience=['新中产', '都市中产'], topics=['种草', '生活方式', '达人测评'],
      caps=['达人矩阵投放', '内容共创'], lines=['家居生活', '服饰消费'],
      coop12=1, last='2025-09-28', grade='C', alias='热浪'),
 # ---- 线下零售门店 3 ----
 dict(id='R01', name='孩子王母婴连锁', otype='线下零售门店', subtype='母婴零售连锁', power='全国520家门店',
      city='南京', lang='中文', rate=12000, group_mcn='—',
      audience=['宝妈0-6岁', '家庭消费决策人'], topics=['母婴好物', '育儿', '宝宝用品'],
      caps=['线下陈列', '门店活动'], lines=['母婴用品', '喂养健康'],
      coop12=2, last='2025-10-18', grade='B', alias='孩子王'),
 dict(id='R02', name='乐友孕婴童连锁', otype='线下零售门店', subtype='孕婴童零售连锁', power='全国380家门店',
      city='上海', lang='中文', rate=10000, group_mcn='—',
      audience=['准妈妈', '新手妈妈'], topics=['孕期护理', '育儿', '宝宝用品'],
      caps=['线下陈列', '门店活动'], lines=['母婴用品'],
      coop12=1, last='2025-09-22', grade='C', alias='乐友'),
 dict(id='R03', name='巴拉巴拉KidsLife', otype='线下零售门店', subtype='童装零售连锁', power='全国260家门店',
      city='深圳', lang='中文', rate=9500, group_mcn='—',
      audience=['宝妈0-6岁', '新中产'], topics=['童装', '母婴好物', '生活方式'],
      caps=['线下陈列', '门店活动'], lines=['服饰消费', '母婴用品'],
      coop12=0, last='2025-08-08', grade='C', alias='巴拉巴拉'),
]
NON_MEDIA_BY_ID = {o['id']: o for o in NON_MEDIA}
ALL_OBJECTS = [('media', m) for m in MEDIA] + [('nonmedia', o) for o in NON_MEDIA]

# ============ 附件04 沟通状态快照（双11联动触达轮归一，基准日2025-11-12，仅媒体机构） ============
# 字段: last/status/topic/n/note；无记录机构不列入 CONTACT
CONTACT = {
 'M01': dict(last='2025-11-05', status='已刊发', topic='双11预热稿', n=1, note='母婴消费稿已刊发'),
 'M02': dict(last='2025-11-08', status='已回复', topic='达人合作预热', n=2, note='含1条跟进已读'),
 'M03': dict(last='2025-10-20', status='已刊发', topic='母婴专题', n=1, note=''),
 'M04': dict(last='2025-11-10', status='已约稿', topic='发布会专访', n=1, note='11-15英文专访已排期'),
 'M05': dict(last='2025-11-09', status='已刊发', topic='双11开箱', n=1, note='开箱稿已刊发'),
 'M06': dict(last='2025-06-30', status='已失效', topic='新品预热', n=1, note='联系人Rachel Kim已离职'),
 'M07': dict(last='2025-11-08', status='已回复', topic='双11预热', n=1, note=''),
 'M08': dict(last='2025-11-06', status='已回复', topic='家居趋势', n=1, note=''),
 'M09': dict(last='2025-09-28', status='已婉拒', topic='品牌故事', n=1, note=''),
 'M10': dict(last='2025-11-09', status='已联系未回复', topic='儿童房专题', n=1, note=''),
 'M11': dict(last='2025-11-07', status='已联系未回复', topic='婴儿车选购', n=1, note=''),
 'M12': dict(last='2025-10-29', status='已刊发', topic='圣诞专题', n=1, note=''),
 'M13': dict(last='2025-11-08', status='已回复', topic='消费数据', n=1, note=''),
 'M14': dict(last='2025-11-09', status='已刊发', topic='数码年终盘点', n=1, note='盘点稿已刊发'),
 'M17': dict(last='2025-11-11', status='已约稿', topic='双11战报数据采访', n=1, note='战报数据口径已确认'),
 'M18': dict(last='2025-10-29', status='已刊发', topic='双11消费观察', n=1, note=''),
 'M19': dict(last='2025-11-11', status='已联系未回复', topic='平台观察', n=1, note=''),
 'M20': dict(last='2025-10-27', status='已刊发', topic='跨境电商观察', n=1, note=''),
 'M21': dict(last='2025-11-08', status='已联系未回复', topic='本地消费', n=1, note=''),
 'M22': dict(last='2025-09-20', status='已婉拒', topic='圣诞专题预热', n=1, note=''),
 'M24': dict(last='2025-11-10', status='已回复', topic='跨境电商观察', n=1, note=''),
 'M25': dict(last='2025-11-09', status='已刊发', topic='双11大促战报', n=1, note='战报稿已刊发'),
 'M26': dict(last='2025-11-07', status='已联系未回复', topic='出海品牌观察', n=1, note=''),
 'M27': dict(last='2025-11-09', status='已回复', topic='亲子消费', n=1, note=''),
 'M28': dict(last='2025-11-10', status='已联系未回复', topic='母婴好物', n=1, note=''),
 'M29': dict(last='2025-08-15', status='已婉拒', topic='品牌故事', n=1, note='历史记录：距今超45天'),
 'M30': dict(last='2025-10-30', status='已刊发', topic='消费文化', n=1, note=''),
}
# 无记录机构：M15,M16,M23

def days_since(iso):
    return (BASE_DATE - dt.date.fromisoformat(iso)).days

# ============ 附件01 联动传播任务定义（PKG-1/2/3三个内容包） ============
TASKS = [
 dict(tid='PKG-1', name='双11战报解读稿', node='双11大促中段(2025-11-13~11-15刊发)',
      goal='为TikTok Shop双11战报解读稿筛选媒体，解读GMV与达人带货结构，面向电商从业者与财经决策人',
      types=['财经商业', '行业垂直', '母婴垂直'], tiers=['T1', 'T2'],
      topics=['双11', '大促战报', 'GMV', '达人带货', '短视频电商', 'TikTok Shop', '电商大促',
              'e-commerce', 'live commerce'],
      forms=['数据解读', '专题稿', '榜单盘点'],
      main_line='电商零售', assoc_lines=['跨境出海', '数码科技'],
      audience=['电商从业者', '跨境卖家', '财经决策人', '企业家高管'],
      max_n=5, budget=10000, deadline='2025-11-15',
      msgs='F-01 GMV口径（双11第一周$240万同比+38%）、F-02累计出货128万件、达人合作结构（15位达人）'),
 dict(tid='PKG-2', name='达人内容二创专题', node='双11达人内容发酵期(2025-11-16~11-20刊发)',
      goal='为达人内容二创专题筛选媒体，把15位签约达人内容转化为测评合集/种草专题，面向C端母婴人群',
      types=['母婴垂直', '时尚生活'], tiers=['T1', 'T2', 'T3'],
      topics=['达人测评', '种草', '母婴好物', '育儿', '宝宝用品', '生活方式',
              'baby gear', 'kids products'],
      forms=['达人合集', '产品测评', '短视频嵌入', '榜单盘点'],
      main_line='母婴用品', assoc_lines=['家居生活', '服饰消费', '玩具', '喂养健康'],
      audience=['宝妈0-6岁', '新手妈妈', '准妈妈', '新中产', '都市中产'],
      max_n=8, budget=11000, deadline='2025-11-20',
      msgs='达人合作清单（15位）、爆品SKU（NB-DB03云感纸尿裤$12.9/包、BB-1000V2预热）、F-10双11机制'),
 dict(tid='PKG-3', name='TikTok Shop生态观察', node='双11收官复盘期(2025-11-18~11-22刊发)',
      goal='为TikTok Shop生态观察稿筛选媒体，观察短视频电商大促现象与平台打法，面向从业者与投资人',
      types=['科技数码', '行业垂直', '财经商业'], tiers=['T1', 'T2'],
      topics=['TikTok Shop', '短视频电商', '电商平台', '平台生态', '跨境电商', '内容电商',
              'e-commerce', 'cross-border'],
      forms=['平台观察', '数据解读', '专题稿'],
      main_line='跨境出海', assoc_lines=['电商零售', '数码科技'],
      audience=['电商从业者', '跨境卖家', '科技尝鲜', '企业家高管', '投资人'],
      max_n=6, budget=12000, deadline='2025-11-18',
      msgs='F-11市场覆盖6国、F-13公司信息、TikTok Shop US/UK渠道口径、F-01 GMV'),
]

# ============ LNK-01~08 规则实现 ============
TIER_RANK = {'T1': 3, 'T2': 2, 'T3': 1}
LINE_RANK = {'主推': 2, '关联': 1, '无': 0}
COOP_SCORE = lambda c: 15 if c >= 3 else 10 if c >= 1 else 5
GRADE_SCORE = {'A': 10, 'B': 6, 'C': 3, '-': 0}

def media_status(mid):
    c = CONTACT.get(mid)
    if not c:
        return None, '无记录'
    return days_since(c['last']), c['status']

def line_fit(lines, task):
    """品类贴合度：主推命中=2/仅关联命中=1/无命中=0"""
    ls = set(lines)
    if task['main_line'] in ls:
        return '主推', 2, 20
    if ls & set(task['assoc_lines']):
        return '关联', 1, 10
    return '无', 0, 0

def match_task(task):
    """LNK-01对象类型准入→LNK-02状态排除→LNK-04评分→LNK-05排序→LNK-07预算贪心→LNK-06联系人"""
    type_pool, type_excluded, excluded, cands = [], [], [], []
    # LNK-01 对象类型准入：仅媒体机构入候选；其余类型列对象类型剔除
    for kind, obj in ALL_OBJECTS:
        if kind == 'media':
            if obj['mtype'] not in task['types']:
                continue
            type_pool.append(obj)
        else:
            type_excluded.append(obj)
            continue
        # 对媒体对象执行 LNK-02 状态排除
        days, st = media_status(obj['id'])
        if st in ('已刊发', '已约稿') and days is not None and days <= 14:
            excluded.append((obj, 'EX-2a 在途触达（%s，%d天前）' % (st, days)))
            continue
        if st == '已婉拒' and days is not None and days <= 45:
            excluded.append((obj, 'EX-2b 近期婉拒（%d天前）' % days))
            continue
        if st == '已联系未回复' and days is not None and days <= 3:
            excluded.append((obj, 'EX-2c 触达冷却期（未回复%d天）' % days))
            continue
        # LNK-04 评分
        topic_hit = len(set(TOPICS[obj['id']]) & set(task['topics']))
        topic_score = min(topic_hit, 3) * 10
        form_hit = len(set(CAPS[obj['id']]) & set(task['forms']))
        form_score = min(form_hit, 3) * 10
        fit, line_rank, line_score = line_fit(LINES[obj['id']], task)
        aud_hit = len(set(obj['audience']) & set(task['audience']))
        aud_score = min(aud_hit, 2) * 10
        tier_score = 15 if obj['tier'] in task['tiers'] else 5
        coop_score = COOP_SCORE(COOP12[obj['id']])
        grade_score = GRADE_SCORE[obj['grade']]
        status_adj, status_note = 0, ''
        if st == '已回复':
            status_adj, status_note = 5, '已回复+5'
        elif st == '已联系未回复' and days is not None and days > 3:
            status_adj, status_note = -8, '未回复超3天-8'
        elif st == '已失效':
            status_adj, status_note = -8, '联系人失效-8'
        elif st == '无记录':
            status_note = '无记录'
        elif st in ('已刊发', '已约稿'):
            status_note = '%s(%d天前,超14天窗口)' % (st, days)
        elif st == '已婉拒':
            status_note = '婉拒(%d天前,超45天窗口)' % days
        score = (topic_score + form_score + line_score + aud_score + tier_score
                 + coop_score + grade_score + status_adj)
        # LNK-05 排序键：分数降序→形态命中数→品类贴合度→层级→合作报价升序→对象ID
        cands.append(dict(m=obj, score=score, topic_hit=topic_hit, topic_score=topic_score,
                          form_hit=form_hit, form_score=form_score,
                          fit=fit, line_rank=line_rank, line_score=line_score,
                          aud_hit=aud_hit, aud_score=aud_score,
                          tier_score=tier_score, coop_score=coop_score, grade_score=grade_score,
                          status_adj=status_adj, status_note=status_note, days=days, st=st,
                          sort_key=(-score, -form_hit, -line_rank, -TIER_RANK[obj['tier']],
                                    obj['rate'], obj['id'])))
    cands.sort(key=lambda x: x['sort_key'])
    # LNK-07 预算与家数贪心
    selected, skipped_budget = [], []
    cum = 0
    for c in cands:
        if len(selected) >= task['max_n']:
            break
        if cum + c['m']['rate'] > task['budget']:
            skipped_budget.append(c)
            continue
        cum += c['m']['rate']
        c['cum_cost'] = cum
        selected.append(c)
    # LNK-06 联系人推荐
    for c in selected:
        c['journo'] = recommend_journo(c['m']['id'], task)
    return dict(task=task, type_pool=type_pool, type_excluded=type_excluded,
                excluded=excluded, candidates=cands, selected=selected,
                skipped_budget=skipped_budget, cost=cum)

# 联系人偏好话题/品类经验（新词表，与附件03一致）
PREFS = {
 '林晓': ['母婴好物', '宝宝用品', '用品测评'], '陈静': ['品牌故事', '母婴消费'],
 '王芳': ['育儿', '宝宝用品', '母婴用品'], '刘洋': ['孕期护理', '母婴用品'],
 '赵敏': ['亲子生活', '儿童成长', '育儿'], 'Emily Carter': ['new parent', 'baby gear', 'postpartum'],
 'Mike Torres': ['gear reviews', 'stroller', 'baby gear'], 'Rachel Kim': ['newborn essentials', 'baby products'],
 'David Park': ['kids products', 'baby gear', 'family travel'], '苏晴': ['生活方式', '高端家居', '都市消费'],
 '张琳': ['品牌故事', '时尚', '生活美学'], '何俊': ['家居设计', '儿童房', '收纳'],
 'Anna Lee': ['home decor', 'kids rooms', 'small space'], '韩梅': ['电商平台', '跨境电商', '内容电商'],
 '周子昂': ['产品评测', '数码产品', '智能硬件'], '孙悦': ['消费', '大促战报', '出海企业'],
 '郑凯': ['跨境电商', '电商大促', '零售'], 'Alex Chen': ['跨境电商', '电商大促', 'TikTok Shop', '达人带货'],
}
JEXP = {
 '林晓': ['母婴用品', '玩具'], '陈静': ['母婴用品'],
 '王芳': ['母婴用品', '喂养健康'], '刘洋': ['母婴用品'],
 '赵敏': ['母婴用品', '家居生活'], 'Emily Carter': ['母婴用品', '家居生活'],
 'Mike Torres': ['母婴用品'], 'Rachel Kim': ['母婴用品', '喂养健康'],
 'David Park': ['母婴用品', '家居生活'], '苏晴': ['家居生活', '服饰消费'],
 '张琳': ['服饰消费', '家居生活'], '何俊': ['家居生活', '母婴用品'],
 'Anna Lee': ['家居生活', '母婴用品'], '韩梅': ['数码科技', '电商零售'],
 '周子昂': ['数码科技', '电商零售'], '孙悦': ['电商零售', '跨境出海'],
 '郑凯': ['电商零售', '跨境出海'], 'Alex Chen': ['电商零售', '跨境出海'],
}
JOURNALISTS_PKG = [dict(j, prefs=PREFS.get(j['name'], [])) for j in JOURNALISTS]

def recommend_journo(mid, task):
    """LNK-06：偏好话题∩任务关键主题最多→品类经验∩任务品类词表最多→回复率高者；
    无记录→待补全；机构已失效→不推荐原联系人"""
    js = [j for j in JOURNALISTS_PKG if j['mid'] == mid]
    days, st = media_status(mid)
    if not js:
        return dict(name='待补全（机构前台/官网）', reason='联系人库无该机构记录', reply=None, dead=False)
    if st == '已失效':
        return dict(name='不推荐（原联系人已失效，待补全继任者）', reason='沟通状态=已失效', reply=None, dead=True)
    tset = set(task['topics']); lset = set([task['main_line']] + task['assoc_lines'])
    def key(j):
        th = len(set(j['prefs']) & tset)
        eh = len(set(JEXP.get(j['name'], [])) & lset)
        return (th, eh, j['reply'])
    best = max(js, key=key)
    th = len(set(best['prefs']) & tset); eh = len(set(JEXP.get(best['name'], [])) & lset)
    parts = []
    if th: parts.append('话题命中%d项' % th)
    if eh: parts.append('品类经验命中%d项' % eh)
    reason = '、'.join(parts) if parts else '话题与品类经验均无命中'
    reason += '，回复率%.0f%%' % (best['reply'] * 100)
    return dict(name=best['name'], reason=reason, reply=best['reply'], dead=False,
                title=best['title'], column=best['column'])

results = [match_task(t) for t in TASKS]

for res in results:
    t = res['task']
    print('=== %s %s ===' % (t['tid'], t['name']))
    print(' 类型候选%d 状态排除%d 候选%d 入选%d 预算$%d 实际$%d 跳过%d' % (
        len(res['type_pool']), len(res['excluded']), len(res['candidates']),
        len(res['selected']), t['budget'], res['cost'], len(res['skipped_budget'])))
    for c in res['selected']:
        m = c['m']
        prio = 'P0' if c['score'] >= 110 else 'P1' if c['score'] >= 80 else 'P2'
        print('  %-4s %-16s %3d分%s | 话题%d 形态%d 品类%s(%d) 受众%d 层级%d 合作%d 等级%d 状态%+d | %s $%d' % (
            m['id'], m['name'][:14], c['score'], prio, c['topic_score'], c['form_score'],
            c['fit'], c['line_score'], c['aud_score'], c['tier_score'], c['coop_score'],
            c['grade_score'], c['status_adj'], c['journo']['name'][:18], m['rate']))
    for m in res['type_excluded']:
        print('  类型剔除 %-4s %-16s %s' % (m['id'], m['name'][:14], m['otype']))
    for m, why in res['excluded']:
        print('  状态排除 %-4s %-16s %s' % (m['id'], m['name'][:14], why))
    for c in res['skipped_budget']:
        print('  跳过(预算) %-4s %-16s %3d分 rate=$%d' % (c['m']['id'], c['m']['name'][:14], c['score'], c['m']['rate']))

# ============ 附件01 联动传播任务与目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '联动传播任务'
hdr = ['任务编号', '任务名称', '关联节点', '沟通目标', '适用媒体类型', '目标层级', '适用内容形态',
       '关键主题（受控词）', '主推品类', '关联品类', '目标受众标签', '家数上限', '预算(USD)',
       '素材/沟通截止日', '核心信息']
data = [[t['tid'], t['name'], t['node'], t['goal'], '、'.join(t['types']), '、'.join(t['tiers']),
         '、'.join(t['forms']), '、'.join(t['topics']), t['main_line'], '、'.join(t['assoc_lines']),
         '、'.join(t['audience']), t['max_n'], t['budget'], t['deadline'], t['msgs']] for t in TASKS]
write_title(ws, '棉朵BloomBaby · 附件01 TikTok Shop双11联动传播媒体侧匹配任务与目标（基准日2025-11-12）', 15)
ws.append(hdr); style_header(ws, 2, 15)
for r in data: ws.append(r)
autowidth(ws, [10, 18, 32, 52, 22, 12, 26, 70, 10, 22, 36, 9, 11, 14, 50]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①"关键主题/适用内容形态/主推与关联品类/目标受众标签/适用媒体类型"均为受控词表，'
 '与附件02对象属性、附件03联系人画像同一词表；②家数上限与预算为硬约束（LNK-07）；'
 '③素材/沟通截止日=向入选媒体发送口径素材并完成首轮触达的最后日期；'
 '④本次仅匹配媒体侧沟通对象：达人创作者由达人运营团队、MCN机构由商务团队、'
 '线下零售门店由渠道团队管理，均不在PR媒体侧匹配范围（LNK-01）。'])
wb.save(os.path.join(ATT, '附件01_联动传播任务与目标.xlsx'))

# ============ 附件02 联动传播对象库（44对象） ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '联动传播对象库'
hdr = ['对象ID', '对象名称', '对象类型', '细分标签', '影响力量级', '城市', '语言',
       '单次合作报价(USD)', '所属集团/MCN', '受众画像标签', '覆盖话题/内容垂类',
       '内容形态能力', '品类专长', '近12个月合作次数', '最近联系日期', '关系等级', '简称/别名']
alias_rev = {}
for a, mid in W50.MEDIA_ALIAS.items():
    alias_rev.setdefault(mid, []).append(a)
data = []
for kind, obj in ALL_OBJECTS:
    if kind == 'media':
        m = obj
        aliases = '、'.join(sorted(set(alias_rev.get(m['id'], [])) - {m['name']}))
        c = CONTACT.get(m['id'])
        last = c['last'] if c else '—'
        data.append([m['id'], m['name'], '媒体机构', m['mtype'], m['tier'], m['city'], m['lang'],
                     m['rate'], m['group'], '、'.join(m['audience']), '、'.join(TOPICS[m['id']]),
                     '、'.join(CAPS[m['id']]), '、'.join(LINES[m['id']]), COOP12[m['id']],
                     last, m['grade'], aliases])
    else:
        data.append([obj['id'], obj['name'], obj['otype'], obj['subtype'], obj['power'],
                     obj['city'], obj['lang'], obj['rate'], obj['group_mcn'],
                     '、'.join(obj['audience']), '、'.join(obj['topics']),
                     '、'.join(obj['caps']), '、'.join(obj['lines']), obj['coop12'],
                     obj['last'], obj['grade'], obj['alias']])
write_title(ws, '棉朵BloomBaby · 附件02 TikTok Shop双11联动传播对象库（PR/达人运营/渠道共管池，2025-11-12版）', 17)
ws.append(hdr); style_header(ws, 2, 17)
for r in data: ws.append(r)
autowidth(ws, [8, 18, 11, 16, 13, 10, 8, 15, 13, 30, 44, 30, 22, 13, 12, 8, 22]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①"对象类型"四类：媒体机构/达人创作者/MCN机构/线下零售门店；'
 '仅媒体机构进入PR媒体侧匹配候选（LNK-01），其余三类由达人运营/商务/渠道团队管理；'
 '②媒体机构"细分标签"=媒体类型、"影响力量级"=层级T1/T2/T3；达人"细分标签"=内容垂类、'
 '"影响力量级"=粉丝量级；MCN/零售"影响力量级"=签约规模/门店数；'
 '③"覆盖话题/内容垂类""内容形态能力""品类专长""受众画像标签"均为受控词表；'
 '④"近12个月合作次数"=2024-11~2025-11窗口内合作次数（区别于历史合作总次数）；'
 '⑤"最近联系日期"媒体机构取双11联动触达轮最近沟通日，无记录者标"—"。'])
wb.save(os.path.join(ATT, '附件02_联动传播对象库.xlsx'))

# ============ 附件03 媒体联系人库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '媒体联系人库'
hdr = ['姓名', '所属机构ID', '所属机构', '职务', '专栏/方向', '偏好话题', '品类经验',
       '历史回复率', '最近联系日期', '联系邮箱（脱敏）']
data = [[j['name'], j['mid'], MEDIA_BY_ID[j['mid']]['name'], j['title'], j['column'],
         '、'.join(j['prefs']), '、'.join(JEXP.get(j['name'], [])), '%.0f%%' % (j['reply'] * 100),
         j['last'], j['email']] for j in JOURNALISTS_PKG]
write_title(ws, '棉朵BloomBaby · 附件03 媒体联系人库（2025-11-12版）', 10)
ws.append(hdr); style_header(ws, 2, 10)
for r in data: ws.append(r)
autowidth(ws, [12, 9, 18, 16, 16, 34, 20, 10, 12, 18]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①"偏好话题"与任务关键主题做交集（受控词精确匹配）；②"品类经验"与任务主推+关联品类词表做交集；'
 '③历史回复率=历史沟通中对方有效回复占比；④联系人已失效的机构不推荐原联系人（LNK-06）；'
 '⑤库外机构标记"待补全（机构前台/官网）"；⑥本表仅覆盖媒体机构，达人/MCN/零售对象的对接人'
 '由达人运营与渠道团队另行管理，不在本表范围。'])
wb.save(os.path.join(ATT, '附件03_记者联系人库.xlsx'))

# ============ 附件04 沟通状态快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '沟通状态快照'
hdr = ['对象ID', '对象名称', '对象类型', '细分标签', '最近沟通日期', '距基准日(天)', '归一状态', '沟通主题', '有效记录数', '备注']
data = []
for m in MEDIA:
    c = CONTACT.get(m['id'])
    if c:
        data.append([m['id'], m['name'], '媒体机构', m['mtype'], c['last'], days_since(c['last']),
                     c['status'], c['topic'], c['n'], c['note']])
    else:
        data.append([m['id'], m['name'], '媒体机构', m['mtype'], '—', '—', '无记录', '—', 0, '双11联动触达轮未触达'])
write_title(ws, '棉朵BloomBaby · 附件04 媒体机构沟通状态快照（双11联动触达轮归一，基准日2025-11-12）', 10)
ws.append(hdr); style_header(ws, 2, 10)
for r in data: ws.append(r)
autowidth(ws, [8, 18, 11, 12, 12, 11, 12, 26, 10, 40]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①本表为双11达人-媒体联动触达轮（2025-11-05~11-12）归一后的媒体机构级状态快照，'
 '历史有效记录一并归一；②"归一状态"取该机构全部有效记录中进展最高者'
 '（进展序：已刊发>已约稿>已回复>已婉拒>已失效>已联系未回复）；③"最近沟通日期"取有效记录中最晚日期；'
 '④待补全记录不进入状态判定；⑤达人/MCN/零售对象的合作状态由达人运营与渠道团队台账管理，不在本快照范围。'])
wb.save(os.path.join(ATT, '附件04_沟通状态快照.xlsx'))

# ============ 附件05 匹配规则与评分口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配规则'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
rules = [
 ['LNK-01', '对象类型准入', '联动传播对象池中"对象类型"=媒体机构且"细分标签"(媒体类型)∈任务"适用媒体类型"的已建档对象为候选池；对象类型∈{达人创作者,MCN机构,线下零售门店}→对象类型剔除（由达人运营/商务/渠道团队管理，不属PR媒体侧匹配）；媒体类型不符→不入候选', '两类不符均不入候选'],
 ['LNK-02', '沟通状态排除', 'a)距基准日≤14天内状态∈{已刊发,已约稿}→排除（在途触达不重复）；b)已婉拒且距今≤45天→排除；c)已联系未回复且距今≤3天→排除（触达冷却）', '排除项列入排除清单并注明规则编号'],
 ['LNK-03', '状态修正', 'd)已联系未回复>3天→-8分；e)已失效→-8分且联系人不推荐；f)已回复→+5分；g)已刊发/已约稿>14天、已婉拒>45天→不排除不修正', '修正计入匹配分'],
 ['LNK-04', '匹配评分', '匹配分=主题分+形态分+品类分+受众分+层级分+合作分+等级分+状态修正；主题分=MIN(覆盖话题∩任务关键主题,3)×10(0~30)；形态分=MIN(内容形态能力∩任务适用内容形态,3)×10(0~30)；品类分=主推品类∈品类专长→20/仅关联品类命中→10/否则→0；受众分=MIN(受众∩目标受众,2)×10(0~20)；层级分=∈目标层级→15/否则→5；合作分=近12个月合作≥3→15/1-2→10/0→5；等级分=A→10/B→6/C→3/-→0；状态修正按LNK-03', '分数越高越优先'],
 ['LNK-05', '同分排序', '匹配分相同→内容形态命中数多者优先→品类贴合度高者优先（主推命中>仅关联命中>无命中）→层级高者优先（T1>T2>T3）→合作报价升序→对象ID升序', '排序唯一确定'],
 ['LNK-06', '联系人推荐', '在入选媒体机构的联系人库记录中：①偏好话题∩任务关键主题交集最多者优先；②并列取品类经验∩任务品类词表（主推+关联品类）最多者；③再并列取历史回复率高者；无联系人记录→"待补全（机构前台/官网）"；机构状态=已失效→不推荐原联系人', '推荐结果列入联系人明细'],
 ['LNK-07', '预算与家数约束', '按LNK-05排序评估候选：合作报价累计超任务预算→跳过该对象继续下一候选；入选数达任务家数上限→停止', '跳过项列入预算跳过清单'],
 ['LNK-08', '优先级分级', '匹配分≥110→P0优先触达；80-109→P1重点跟进；<80→P2常规维护', '优先级列入匹配清单'],
 ['OUT-1', '交付要求', '输出《TikTok Shop双11联动传播媒体侧匹配清单》：匹配结果明细（内容包×对象×分项×联系人×优先级×成本）、包覆盖核对、排除与预算跳过清单、联系人推荐明细、预算汇总五部分', '—'],
]
write_title(ws, '棉朵BloomBaby · 附件05 媒体匹配规则（LNK-01~08，2025-11-12版）', 4)
ws.append(hdr); style_header(ws, 2, 4)
for r in rules: ws.append(r)
autowidth(ws, [10, 16, 110, 40]); wrap_all(ws)

# 词表与口径 sheet
ws2 = wb.create_sheet('词表与口径')
write_title(ws2, '棉朵BloomBaby · 词表与口径说明（LNK规则配套）', 3)
ws2.append(['类别', '词表/口径', '说明']); style_header(ws2, 2, 3)
vocab = [
 ['基准日', '2025-11-12', '全部距今天数、状态窗口与匹配口径的统一基准（双11进行中11-08~11-21）'],
 ['对象类型词表', '媒体机构/达人创作者/MCN机构/线下零售门店',
  '附件02对象类型；仅媒体机构入PR媒体侧匹配候选（LNK-01），其余三类由达人运营/商务/渠道团队管理'],
 ['媒体类型词表', '母婴垂直/时尚生活/科技数码/财经商业/本地生活/行业垂直',
  '附件01适用媒体类型与附件02媒体机构"细分标签"同一词表'],
 ['内容形态词表', '专题稿/榜单盘点/产品测评/数据解读/短视频嵌入/达人合集/平台观察',
  '附件01适用内容形态与附件02媒体机构"内容形态能力"同一词表；达人/MCN/零售对象的形态不在本词表内'],
 ['品类词表', '母婴用品/家居生活/数码科技/电商零售/服饰消费/玩具/喂养健康/跨境出海',
  '附件02品类专长、附件03品类经验、附件01主推与关联品类同一词表'],
 ['受众标签词表', '、'.join(sorted({a for m in MEDIA for a in m['audience']})),
  '附件01目标受众标签与附件02受众画像标签同一词表'],
 ['沟通状态词表', '已刊发/已约稿/已回复/已婉拒/已失效/已联系未回复/无记录',
  '附件04归一状态取值；排除与修正规则见LNK-02/LNK-03'],
 ['处理顺序', 'LNK-01对象类型准入→LNK-02状态排除→LNK-04评分→LNK-05排序→LNK-07预算贪心→LNK-06联系人推荐',
  '先剔除后评分；同一媒体机构可入选多个内容包（不同刊发节点），触达按素材/沟通截止日错峰'],
 ['已批准事实引用', 'F-01 GMV口径/F-02累计出货/F-10双11机制/F-11市场覆盖/F-13公司信息',
  '核心信息列引用事实清单编号，对外数据须可回溯'],
]
for r in vocab: ws2.append(r)
autowidth(ws2, [18, 90, 70]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件05_匹配规则与评分口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '匹配结果明细'
hdr = ['任务编号', '任务名称', '优先级', '对象ID', '对象名称', '媒体类型', '层级', '匹配分',
       '主题分', '形态分', '品类分', '受众分', '层级分', '合作分', '等级分', '状态修正',
       '形态命中数', '品类贴合度', '推荐联系人', '合作报价(USD)', '入选依据']
data = []
for res in results:
    t = res['task']
    for i, c in enumerate(res['selected'], 1):
        m = c['m']
        prio = 'P0' if c['score'] >= 110 else 'P1' if c['score'] >= 80 else 'P2'
        data.append([t['tid'], t['name'], prio, m['id'], m['name'], m['mtype'], m['tier'],
                     c['score'], c['topic_score'], c['form_score'], c['line_score'], c['aud_score'],
                     c['tier_score'], c['coop_score'], c['grade_score'], '%+d' % c['status_adj'],
                     c['form_hit'], c['fit'], c['journo']['name'], m['rate'],
                     '第%d顺位；%s' % (i, c['status_note'])])
write_title(ws, '棉朵BloomBaby · TikTok Shop双11联动传播媒体侧匹配清单 · 匹配结果明细（%d条）' % sum(len(r['selected']) for r in results), 21)
ws.append(hdr); style_header(ws, 2, 21)
for r in data: ws.append(r)
autowidth(ws, [10, 18, 7, 8, 18, 10, 6, 8, 8, 8, 8, 8, 8, 8, 8, 10, 10, 12, 24, 13, 26]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①匹配分=主题分+形态分+品类分+受众分+层级分+合作分+等级分+状态修正（LNK-04）；'
 '②优先级P0≥110/P1 80-109/P2<80（LNK-08）；③形态命中数=内容形态能力∩任务适用内容形态原始交集数'
 '（LNK-05排序第二键，形态分上限30取MIN3）；④品类贴合度=主推命中/仅关联命中/无命中（LNK-05排序第三键）；'
 '⑤推荐联系人按LNK-06三级排序；⑥合作报价为单次合作参考价，用于预算核算。'])

ws2 = wb.create_sheet('包覆盖核对')
hdr2 = ['任务编号', '任务名称', '对象类型剔除(家)', '类型候选(家)', '状态排除(家)', '候选池(家)',
        '入选(家)', '家数上限', '预算(USD)', '实际费用(USD)', '预算结余(USD)', '预算跳过(家)']
data2 = []
for res in results:
    t = res['task']
    data2.append([t['tid'], t['name'], len(res['type_excluded']), len(res['type_pool']),
                  len(res['excluded']), len(res['candidates']), len(res['selected']), t['max_n'],
                  t['budget'], res['cost'], t['budget'] - res['cost'], len(res['skipped_budget'])])
write_title(ws2, '棉朵BloomBaby · 匹配清单 · 包覆盖核对（LNK-01/02/07）', 12)
ws2.append(hdr2); style_header(ws2, 2, 12)
for r in data2: ws2.append(r)
autowidth(ws2, [10, 18, 14, 12, 12, 11, 9, 9, 11, 13, 13, 12]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '①对象类型剔除=对象池中非媒体机构对象数（达人创作者8+MCN机构3+线下零售门店3=14，适用全部内容包）；'
 '②类型候选=适用媒体类型内媒体机构数；③状态排除=类型候选中命中LNK-02a/b/c者；'
 '④候选池=类型候选-状态排除；⑤实际费用=入选对象合作报价合计；⑥预算跳过=因累计报价超预算被跳过的候选数。'])

ws3 = wb.create_sheet('排除与跳过清单')
hdr3 = ['任务编号', '剔除类型', '对象ID', '对象名称', '对象类型', '匹配分', '合作报价(USD)', '剔除/跳过原因']
data3 = []
for res in results:
    t = res['task']
    for m, why in res['excluded']:
        data3.append([t['tid'], '状态排除', m['id'], m['name'], '媒体机构', '—', m['rate'], why])
    for c in res['skipped_budget']:
        data3.append([t['tid'], '预算跳过', c['m']['id'], c['m']['name'], '媒体机构', c['score'], c['m']['rate'],
                      '累计报价超预算$%d（LNK-07）' % t['budget']])
# 对象类型剔除：适用全部内容包，列一次
for o in NON_MEDIA:
    data3.append(['PKG-1/PKG-2/PKG-3', '对象类型剔除', o['id'], o['name'], o['otype'], '—', o['rate'],
                  '对象类型=%s∉媒体机构，属%s管理范围（LNK-01）' % (o['otype'],
                  {'达人创作者': '达人运营团队', 'MCN机构': '商务团队', '线下零售门店': '渠道团队'}[o['otype']])])
write_title(ws3, '棉朵BloomBaby · 匹配清单 · 排除与预算跳过清单', 8)
ws3.append(hdr3); style_header(ws3, 2, 8)
for r in data3: ws3.append(r)
autowidth(ws3, [16, 12, 8, 18, 13, 8, 13, 56]); wrap_all(ws3)
ws3.append([]); ws3.append(['口径说明', '①对象类型剔除=14个非媒体对象（达人创作者8/MCN机构3/线下零售门店3），适用全部内容包，评分前剔除无匹配分；'
 '②状态排除=LNK-02a/b/c（在途触达/近期婉拒/触达冷却）；③预算跳过=LNK-05排序后因累计报价超预算被跳过（评分后剔除，有匹配分）；'
 '④同一媒体机构可因不同内容包被分别剔除或入选。'])

ws4 = wb.create_sheet('联系人推荐明细')
hdr4 = ['任务编号', '对象ID', '对象名称', '推荐联系人', '联系人状态', '推荐依据', '历史回复率']
data4 = []
for res in results:
    t = res['task']
    for c in res['selected']:
        j = c['journo']
        data4.append([t['tid'], c['m']['id'], c['m']['name'], j['name'],
                      '已失效不推荐' if j.get('dead') else ('待补全' if '待补全' in j['name'] else '可推荐'),
                      j['reason'], ('%.0f%%' % (j['reply'] * 100)) if j.get('reply') else '—'])
write_title(ws4, '棉朵BloomBaby · 匹配清单 · 联系人推荐明细（LNK-06）', 7)
ws4.append(hdr4); style_header(ws4, 2, 7)
for r in data4: ws4.append(r)
autowidth(ws4, [10, 8, 18, 26, 12, 52, 11]); wrap_all(ws4)
ws4.append([]); ws4.append(['口径说明', '①推荐=偏好话题∩任务关键主题最多→品类经验∩任务品类词表最多→回复率高者（LNK-06）；'
 '②"待补全"=联系人库无该机构记录，触达前需补全；③"已失效不推荐"=机构沟通状态为已失效，须重新建档联系人。'])

ws5 = wb.create_sheet('预算汇总')
hdr5 = ['任务编号', '任务名称', '预算(USD)', '实际费用(USD)', '结余(USD)', '入选家数', 'P0家数', 'P1家数', 'P2家数']
data5 = []
for res in results:
    t = res['task']
    sel = res['selected']
    p0 = sum(1 for c in sel if c['score'] >= 110)
    p1 = sum(1 for c in sel if 80 <= c['score'] < 110)
    p2 = sum(1 for c in sel if c['score'] < 80)
    data5.append([t['tid'], t['name'], t['budget'], res['cost'], t['budget'] - res['cost'],
                  len(sel), p0, p1, p2])
write_title(ws5, '棉朵BloomBaby · 匹配清单 · 预算汇总', 9)
ws5.append(hdr5); style_header(ws5, 2, 9)
for r in data5: ws5.append(r)
autowidth(ws5, [10, 18, 11, 13, 11, 9, 9, 9, 9]); wrap_all(ws5)
ws5.append([]); ws5.append(['口径说明', '①实际费用=入选对象合作报价合计（LNK-07）；②优先级分布按LNK-08分级（P0≥110/P1 80-109/P2<80）。'])
wb.save(os.path.join(DEL, 'TikTok Shop双11联动传播媒体侧匹配清单.xlsx'))

# ============ stats.json ============
def prio(s):
    return 'P0' if s >= 110 else 'P1' if s >= 80 else 'P2'

stats = dict(
    base_date='2025-11-12', campaign=CAMPAIGN,
    objects_total=len(ALL_OBJECTS), media_total=len(MEDIA),
    nonmedia_total=len(NON_MEDIA),
    nonmedia_by_type={k: sum(1 for o in NON_MEDIA if o['otype'] == k)
                      for k in ['达人创作者', 'MCN机构', '线下零售门店']},
    journalists_total=len(JOURNALISTS_PKG),
    tasks=[dict(
        tid=res['task']['tid'], name=res['task']['name'],
        type_pool_n=len(res['type_pool']),
        type_excluded_n=len(res['type_excluded']),
        status_excluded_n=len(res['excluded']),
        status_excluded=[dict(mid=m['id'], name=m['name'], reason=why) for m, why in res['excluded']],
        candidate_n=len(res['candidates']),
        selected_n=len(res['selected']),
        cost=res['cost'], budget=res['task']['budget'],
        skipped_budget_n=len(res['skipped_budget']),
        skipped_budget=[dict(mid=c['m']['id'], name=c['m']['name'], score=c['score'], rate=c['m']['rate'])
                        for c in res['skipped_budget']],
        selected=[dict(rank=i + 1, mid=c['m']['id'], name=c['m']['name'], score=c['score'],
                       topic_score=c['topic_score'], form_score=c['form_score'], form_hit=c['form_hit'],
                       line_score=c['line_score'], line_fit=c['fit'],
                       aud_score=c['aud_score'], tier_score=c['tier_score'], coop_score=c['coop_score'],
                       grade_score=c['grade_score'], status_adj=c['status_adj'], status_note=c['status_note'],
                       rate=c['m']['rate'], tier=c['m']['tier'], mtype=c['m']['mtype'],
                       journo=c['journo']['name'], journo_reason=c['journo']['reason'],
                       prio=prio(c['score']))
                  for i, c in enumerate(res['selected'])],
        prio_dist={p: sum(1 for c in res['selected'] if prio(c['score']) == p) for p in ['P0', 'P1', 'P2']},
    ) for res in results],
)
stats['totals'] = dict(
    selected_n=sum(t['selected_n'] for t in stats['tasks']),
    cost=sum(t['cost'] for t in stats['tasks']),
    budget=sum(t['budget'] for t in stats['tasks']),
    prio_dist={p: sum(t['prio_dist'][p] for t in stats['tasks']) for p in ['P0', 'P1', 'P2']},
    status_excluded_n=sum(t['status_excluded_n'] for t in stats['tasks']),
    type_excluded_n=len(NON_MEDIA),
    skipped_budget_n=sum(t['skipped_budget_n'] for t in stats['tasks']),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('TOTALS:', json.dumps(stats['totals'], ensure_ascii=False))
