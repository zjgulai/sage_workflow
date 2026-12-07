#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037473922109247 编辑内容脚本结构（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌内容中心，新品BB-1000V2（轻便折叠婴儿车，2025-11-15上市）
# 双12主推短视频brief：3个投放位（抖音旗舰店主推/小红书种草/TikTok Shop美区），
# 每投放位6条候选稿（自营组/橙意内容/星桥传媒各2稿，共18稿、108个分镜）。
# 编辑组按《短视频脚本结构评分规约SC-EDIT-02》D-01~D-06六维百分制打分 +
# R-01~R-05定级/红线/择优规则，每投放位择优1条上线稿+1条备选稿，
# 输出《BB-1000V2上市短视频脚本结构评审与择优报告》。
# 自包含：脚本/词表/规则全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = '2025-12-05'        # 评审基准日（双12大促期2025-12-06~12-12前）

# ============ 投放位（附件04） ============
# slot: (slot_id, 名称, 要求语言, 时长窗口min/max(秒), 目标时长, 上线日期, 受众)
SLOTS = OrderedDict([
 ('SLOT-A', ('抖音旗舰店主推位', 'zh', 25, 40, 30, '2025-12-08', '0-3岁宝宝妈妈、双12囤货人群')),
 ('SLOT-B', ('小红书种草位',     'zh', 40, 60, 45, '2025-12-09', '新手妈妈、母婴好物种草人群')),
 ('SLOT-C', ('TikTok Shop美区', 'en', 25, 40, 30, '2025-12-10', 'US moms 0-3y、holiday shoppers')),
])
SLOT_NAME = {k: v[0] for k, v in SLOTS.items()}

# ============ 判定词表（附件02 SC-EDIT-02 附表） ============
HOOK_ZH = ['别再', '后悔', '千万', '为什么', '原来', '居然', '真相', '踩坑',
           '听我一句', '用了一年', '新手妈妈', '谁懂', '破防', '忍不住', '求求', '劝你']
HOOK_EN = ['stop', 'wait', 'why', 'the truth', 'nobody', 'regret', 'game changer',
           'pov', 'before you buy', "don't buy", 'you need', 'listen', 'still using']
NEWPRODUCT = ['BB-1000V2', '新品', '新款', '升级款', '首发',
              'new', 'upgrade', 'v2', 'launch', 'just dropped']
PAIN_ZH = ['抱不动', '收车', '手忙脚乱', '塞不进', '塞不下', '太重', '狼狈',
           '崩溃', '一个人带娃', '累到', '抓狂', '放不下', '搬不动', '难收']
PAIN_EN = ['heavy', 'struggle', "can't fold", 'wont fold', 'trunk', 'sweat',
           'tired', 'bulky', 'stuck', 'hassle', 'both hands', 'stairs', 'dreaded']
DEMO_ZH = ['实测', '演示', '教你', '看好了', '一按', '3秒', '试一下', '开箱', '手把手']
DEMO_EN = ['watch', 'test', 'tested', 'demo', 'fold it', 'one hand',
           '3 seconds', 'see how', 'try', 'show']
# 商品核对关键词（命中分镜画面描述即算卖点镜，附件03）
PRODUCT_KW = ['BB-1000V2', '婴儿车', '推车', '车架', '航空铝', '遮阳棚',
              '五点式', '避震轮', '车篷', 'stroller', 'buggy']
# 参数词表（口播/字幕命中即算参数镜）
PARAM_KW = ['9.2kg', '9.2公斤', '9.2 kg', '3秒', '3 seconds', '一键', '单手',
            '航空铝', 'aluminum', '承重', '四轮避震', 'suspension', 'UPF50',
            '登机', 'carry-on', '旅行袋', 'one hand', 'one-click', 'folds flat']
CTA_ZH = ['点下方', '点击下方', '购物车', '小黄车', '下单', '直播间', '领券',
          '评论区', '私信', '点关注', '进店', '拍下']
CTA_EN = ['link in bio', 'shop now', 'tap the link', 'add to cart', 'comment',
          'follow', 'grab yours', 'check it out', 'link below']
INTEREST = ['立减', '券', '优惠', '前100', '赠品', '包邮', '限时', '双12',
            '首发价', '直降', '满减', '折上折', 'discount', 'promo', 'free shipping',
            'limited', 'deal', 'on sale', 'offer']
DISCLOSURE = ['#ad', '#sponsored', 'paid partnership', '广告', '赞助',
              '#广告', '合作推广', 'brand deal']
BANNED = ['全网第一', '销量第一', '最强', '最安全', '100%', '治愈', '治疗',
          '绝对', '永不', '防摔', '零侧漏', 'best stroller', 'no.1', 'safest',
          'guaranteed', 'clinically', 'never leaks']


def hit_any(text, words):
    t = str(text).lower()
    return [w for w in words if w.lower() in t]


def is_zh(text):
    return any('一' <= c <= '鿿' for c in str(text))


def zh_chars(text):
    return sum(1 for c in str(text) if not c.isspace())


# ============ 候选脚本库（附件01数据源，18稿108镜） ============
# (shot时长秒, 画面描述[中文制作备注], 口播[目标市场语言], 字幕[目标市场语言])
SCRIPTS = OrderedDict()
def S(sid, slot, agency, shots):
    SCRIPTS[sid] = dict(slot=slot, agency=agency, shots=shots)

# ---- SLOT-A 抖音旗舰店主推位（zh, 25~40s） ----
S('SC-A01', 'SLOT-A', '自营组', [
 (3, '宝妈单肩背包单手抱娃入镜，字幕压屏', '别再一手抱娃一手收车了！BB-1000V2直接3秒折叠', '别再一手抱娃一手收车 #广告'),
 (5, '老款车子双手费力收车，宝妈表情狼狈', '老款收车要双手，后备箱塞不进，抱着娃真崩溃', '老款收车双手搞不定'),
 (6, '演示：一只手按下收车键，车身三秒折起', '实测单手一按就折好，整车才9.2公斤', '单手一按 3秒折叠'),
 (6, '特写BB-1000V2航空铝车架，折叠后与登机箱并排对比', '再演示，航空铝轻到能登机，和登机箱一样小', '9.2kg航空铝 可登机'),
 (5, '宝妈推车过减速带，四轮避震特写，宝宝安睡', '四轮避震过减速带都不醒，遮阳棚防晒到位', '四轮避震 宝宝安睡'),
 (5, 'BB-1000V2折叠立放，价格贴片加购物车动效', '双12首发直降300，点小黄车领券下单，前100赠旅行袋', '点小黄车领券下单'),
])
S('SC-A02', 'SLOT-A', '橙意内容', [
 (3, '宝妈抱娃开门上车位，表情着急', '后悔没早点换车！一个人带娃出门真的累', '后悔没早换 #广告'),
 (6, '旧车收起来体积大，后备箱放不下', '以前那台收完还是一大坨，后备箱根本塞不进', '后备箱塞不进'),
 (7, '演示：双手演示BB-1000V2收车动作，车架折叠过程特写', '演示一下收车，按住卡扣一推就收起来', '按住一推收起'),
 (6, 'BB-1000V2整车入镜，遮阳棚展开', '车重9.2公斤，单手就能拎上楼梯', '9.2kg 单手拎'),
 (5, 'BB-1000V2折叠放入后备箱', '收完直接放进后备箱，还能再塞两个行李箱', '折叠后备箱实测'),
 (5, '价格贴片，箭头指向购物车图标', '想要同款点下方链接，评论区告诉我你家的车多重', '点下方链接'),
])
S('SC-A03', 'SLOT-A', '星桥传媒', [
 (4, '产品棚拍图集轮播', '大家好今天给大家介绍BB-1000V2', 'BB-1000V2介绍 #广告'),
 (8, 'BB-1000V2整车展示，宝妈推行', '这台婴儿车9.2公斤，航空铝车架，一个人带娃搬不动的日子结束了', '9.2kg航空铝车架'),
 (8, '演示折叠：一按卡扣车身收起', '演示收车，按住一推三秒折好，登机没问题', '按住一推3秒折叠'),
 (9, 'BB-1000V2折叠放后备箱，妈妈挥手', '出门带上它啥都方便，喜欢可以点下方链接看看', '点下方链接看看'),
])
S('SC-A04', 'SLOT-A', '自营组', [
 (6, '快递箱开箱，宝妈抱着宝宝', '听我一句劝！这台车让我后悔没早买', '听我一句劝'),
 (5, '室内，宝妈抱着宝宝对比旧车', '以前那台太重，抱娃搬车两步就喘', '太重搬不动'),
 (6, '演示：单手按卡扣收车动作特写', '演示单手收车，一按一推三秒搞定，航空铝很轻', '单手收车'),
 (7, 'BB-1000V2推过石板路，遮阳棚拉开', '四轮避震石板路也稳，遮阳棚大太阳也不怕', '避震遮阳都在线'),
 (5, '折叠后体积展示，登机箱在旁边', '折起来就登机箱大小，单手提走很轻松', '登机箱大小'),
 (9, 'BB-1000V2立在玄关，价格标签', '现在双12价格很香，想要的点下方', '点下方了解'),
])
S('SC-A05', 'SLOT-A', '橙意内容', [
 (5, '宝妈在客厅和宝宝玩', '今天分享一个带娃好物', '带娃好物分享'),
 (8, '聊天记录截图翻页', '很多姐妹问我出门怎么轻松点', '姐妹提问'),
 (9, 'BB-1000V2推出门，公园石板路', '这台车推起来挺顺，宝宝坐着也乖', '推行顺滑'),
 (7, '折叠演示在结尾，车架收起', '演示一下，一个人带娃收车真不难', '一推折叠'),
 (6, 'BB-1000V2折叠放后备箱', '整体用下来还不错', '后备箱放下'),
])
S('SC-A06', 'SLOT-A', '星桥传媒', [
 (3, '宝妈推车进电梯', '千万别买这台车！BB-1000V2我后悔了', '千万别买 #广告'),
 (6, '回忆：旧车卡电梯门', '以前那台车太重，每次出门搬不动', '太重搬不动'),
 (6, '演示BB-1000V2单手折叠过程', '演示单手一按三秒折叠，9.2公斤上楼梯不喘', '单手折叠'),
 (6, 'BB-1000V2避震轮过草地', '四轮避震草地也稳，遮阳棚UPF50防晒', '避震防晒都在线'),
 (5, 'BB-1000V2折叠与登机箱对比', '收起来登机箱大小，全小区最安全的婴儿车', '登机大小'),
 (6, '价格贴片加购物车', '双12领券立减，点下方小黄车', '点下方小黄车'),
])
# ---- SLOT-B 小红书种草位（zh, 40~60s） ----
S('SC-B01', 'SLOT-B', '橙意内容', [
 (3, '宝妈拎着车子下楼梯', '用了一年，这台车我逢人就推', '用了一年才敢说 #广告'),
 (8, '旧车收车狼狈回忆', '以前收车要折腾半天，后备箱塞不进', '收车太折腾'),
 (7, '演示：BB-1000V2单手折叠到自立', '实测单手一按收车，三秒折完自己站住', '单手3秒折叠自立'),
 (8, 'BB-1000V2航空铝车架特写，旁边放着称重秤', '9.2公斤航空铝，拎着上五楼不费劲', '9.2kg航空铝'),
 (7, '宝宝坐BB-1000V2里，遮阳棚加避震过砖路', '四轮避震过砖路很稳，遮阳棚防晒UPF50', '避震防晒'),
 (8, '折叠放后备箱加登机箱对比', '收完比登机箱还小，后备箱随便放', '比登机箱小'),
 (6, 'BB-1000V2靠玄关收纳', '占地小，玄关一靠就行', '收纳不占地'),
 (8, '评论区提问截图加链接贴片', '链接放评论区啦，双12还有立减，需要的姐妹冲', '评论区有链接'),
])
S('SC-B02', 'SLOT-B', '星桥传媒', [
 (3, '三胎宝妈全家福', '为什么三胎我还选这台车', '三胎妈妈的选择 #广告'),
 (8, '前两台旧车合影', '前两台一台太重一台收车难，都踩过坑', '都踩过坑'),
 (6, '收纳柜前三台车对比', '直到遇到BB-1000V2才算上岸', '直到遇到它'),
 (7, '演示单手折叠动作', '演示单手收车，一按一推三秒', '单手收车'),
 (8, 'BB-1000V2避震轮加车架特写', '航空铝车架加四轮避震，才9.2公斤', '航空铝9.2kg'),
 (8, '宝宝在BB-1000V2里睡着', '宝宝躺里面秒睡，五点式安全带很稳', '秒睡'),
 (8, '机场登机托运场景', '上周带它飞了三亚，登机无压力，链接也在评论区', '登机无压力'),
 (7, '双12价签加评论区截图', '双12有优惠，评论区放了链接，自己去看', '评论区链接'),
])
S('SC-B03', 'SLOT-B', '自营组', [
 (3, '宝妈素颜抱娃坐沙发', '破防了，带娃三年才发现这台车', '破防了 #广告'),
 (7, '旧车把手断裂特写', '之前那台太重还难收，用一年就坏', '用一年就坏'),
 (7, '演示BB-1000V2折叠收纳', '演示折叠，一按就收', '一按折叠'),
 (8, 'BB-1000V2细节：车架加遮阳棚', '航空铝车架很轻，9.2公斤提着不喘', '9.2kg航空铝'),
 (8, '宝宝坐车喝奶瓶', '宝宝坐着很稳，五点式安全带', '五点式很稳'),
 (8, 'BB-1000V2折叠放入后备箱', '收完塞后备箱，还能放婴儿床', '后备箱实测'),
 (6, '链接贴片特写', '链接在评论区，自己去翻', '评论区链接'),
])
S('SC-B04', 'SLOT-B', '橙意内容', [
 (4, '开箱纸箱特写', '千万别急着买婴儿车！BB-1000V2开箱', 'BB-1000V2开箱'),
 (8, '车架零件摆一地', '组装花了十分钟才搞定', '要组装'),
 (8, '演示组装后小区推行', '装好了推起来挺顺', '装好试推'),
 (9, 'BB-1000V2整车小区推行', '车是航空铝的，9.2公斤', '9.2kg'),
 (8, '折叠收车入后备箱', '收车一按一推，后备箱放得下，我这台趁双12活动买的', '一按收车'),
 (6, '购物袋加手机订单截图', '划算，链接放评论区', '还挺划算'),
])
S('SC-B05', 'SLOT-B', '星桥传媒', [
 (4, '宝妈在母婴店', '姐妹们帮我看看这台行不行', '帮我看看 #广告'),
 (8, 'BB-1000V2货架陈列', '店里看到BB-1000V2，看着还行', '看着还行'),
 (8, '宝妈试推BB-1000V2', '推了两圈还挺顺', '试推两圈'),
 (8, '价签特写', '就是有点贵，想买又怕收车麻烦', '有点贵'),
 (8, '和别的车对比', '比隔壁那台轻不少，9.2公斤单手拿得动', '轻不少'),
 (7, '走出母婴店', '等我做做功课再说，链接先放评论区', '再想想'),
])
S('SC-B06', 'SLOT-B', '自营组', [
 (3, '宝妈抱娃在小区门口', '原来带娃出门可以这么轻松', '原来这么轻松 #广告'),
 (9, '旧车塞后备箱费劲', '以前那台收完还是塞不进后备箱', '塞不进'),
 (9, '演示BB-1000V2收车', '演示收车，一按一推就好', '一按收车'),
 (9, 'BB-1000V2推行过坎', '推着很顺，宝宝坐着舒服', '推行顺'),
 (9, 'BB-1000V2遮阳棚细节', '遮阳棚大太阳够用', '遮阳棚'),
 (9, '折叠放后备箱', '折叠完放后备箱', '折叠放后备箱'),
 (9, '小区遛弯全景', '今天遛弯半小时没喊累', '遛弯'),
 (8, '订单截图', '我趁双12活动入的，链接在评论区', '评论区链接'),
])
# ---- SLOT-C TikTok Shop美区（en, 25~40s） ----
S('SC-C01', 'SLOT-C', '自营组', [
 (3, '妈妈单手抱娃拎包出门', 'stop carrying your stroller like that', 'stop doing this #ad'),
 (5, '旧款推车双手费力收车，停车场', 'my old stroller needs both hands and still wont fit the trunk', 'both hands wont fit'),
 (6, '演示：单手按下收车键，车架三秒折起', 'watch this, one click and it folds in 3 seconds', 'one click fold'),
 (6, 'BB-1000V2航空铝车架特写，折叠后放后备箱', 'it weighs only 9.2 kg, aluminum frame, slides in the trunk', '9.2 kg aluminum'),
 (5, '推车过减速带，宝宝熟睡', 'the suspension handles bumps, canopy blocks the sun', 'smooth ride'),
 (6, 'BB-1000V2折叠立在行李箱旁', 'it folds smaller than a carry-on, takes zero space', 'carry-on size'),
 (5, '价格贴片加购物车图标', 'holiday deal live now, tap the link and grab yours', 'tap the link'),
])
S('SC-C02', 'SLOT-C', '橙意内容', [
 (3, '宝宝在安全座椅里哭', 'why does nobody talk about this stroller', 'why nobody talks #ad'),
 (5, '妈妈抬着笨重推车进SUV', 'i was tired of hauling a heavy bulky thing everywhere', 'heavy and bulky'),
 (6, '演示单手折叠在玄关', 'tested it myself, one hand fold, done', 'one hand fold test'),
 (6, '铝合金材质特写', 'the BB-1000V2 aluminum frame is only 9.2 kg', 'only 9.2 kg'),
 (6, '推车进后备箱', 'folds flat and slides right into the trunk', 'trunk friendly'),
 (6, '机场登机托运', 'took it through the airport, fits carry-on size', 'carry-on size'),
 (4, '购物车图标动效', 'grab yours while the holiday deal lasts', 'grab yours'),
])
S('SC-C03', 'SLOT-C', '星桥传媒', [
 (3, '开箱大纸箱', 'wait, this stroller folds HOW small', 'folds how small #ad'),
 (5, '妈妈看手机对比评测', 'spent weeks comparing strollers, mine was so heavy', 'comparing'),
 (6, '折叠机构特写', 'the fold mechanism clicks once, watch', 'the fold click'),
 (7, 'BB-1000V2推行公园步道', 'the BB-1000V2 aluminum frame rolls smooth', 'smooth ride'),
 (7, '车架细节特写', 'it weighs 9.2 kg, easy to lift upstairs', '9.2 kg easy'),
 (6, '宝宝在车里睡着', 'baby naps in it, the seat is comfy', 'nap approved'),
 (4, '购物车贴片', 'link in bio if you want it', 'link in bio'),
])
S('SC-C04', 'SLOT-C', '自营组', [
 (4, '产品棚拍旋转展示', 'here is the BB-1000V2 stroller', 'BB-1000V2 #ad'),
 (6, 'BB-1000V2整车旋转展示', '9.2 kg aluminum frame, one hand fold', '9.2 kg one hand'),
 (6, '推行城市人行道', 'rolls over curbs fine, suspension helps', 'smooth enough'),
 (6, '折叠状态立在墙边', 'folds flat, fits the trunk', 'folds flat'),
 (6, '宝宝坐着喝水', 'baby likes the seat, canopy is wide', 'comfy seat'),
 (6, '购物车加价格贴片', 'on sale this week, tap the link', 'tap the link'),
])
S('SC-C05', 'SLOT-C', '橙意内容', [
 (3, '宝妈抱娃出门', '谁懂啊，带宝宝出门收车太崩溃', '谁懂啊 #广告'),
 (5, '旧车收车狼狈', '收车要双手，后备箱塞不下', '收车要双手'),
 (6, '演示BB-1000V2折叠', '单手一按就折叠，才9.2公斤', '单手折叠9.2kg'),
 (6, 'BB-1000V2推行过减速带', '四轮避震很稳，航空铝很轻', '很稳很轻'),
 (5, '折叠放后备箱', '后备箱随便放', '折叠收纳'),
 (5, '价格加购物车', '双12立减，点下方链接', '点下方链接'),
])
S('SC-C06', 'SLOT-C', '星桥传媒', [
 (4, '宝宝在推车里睡觉', 'cute baby moments', 'cute baby #ad'),
 (6, '推车停在玄关', 'here is our stroller at home', 'our stroller'),
 (6, '妈妈慢慢推车', 'it rolls okay on flat ground', 'rolls okay'),
 (6, '宝宝玩玩具', 'the seat looks comfy', 'comfy'),
 (6, '折叠后靠在门边', 'and it folds when you need it', 'folds up'),
 (6, '购物app截图', 'check it out if interested', 'check it out'),
])
assert len(SCRIPTS) == 18

# ============ 评分引擎（附件02 SC-EDIT-02 实现） ============
def score_script(sid):
    sc = SCRIPTS[sid]
    slot = sc['slot']
    req_lang, wmin, wmax = SLOTS[slot][1], SLOTS[slot][2], SLOTS[slot][3]
    shots = sc['shots']
    n = len(shots)
    dur = sum(s[0] for s in shots)
    vo_all = ''.join(s[2] for s in shots)
    lang = 'zh' if is_zh(vo_all) else 'en'
    # 语速：中文按非空白字符数/秒，英文按词数/秒
    if lang == 'zh':
        rate = round(zh_chars(vo_all) / dur, 2)
        rate_ok = rate <= 4.5
        rate_disp = f'{rate}字/s(≤4.5)'
    else:
        words = sum(len(str(s[2]).split()) for s in shots)
        rate = round(words / dur, 2)
        rate_ok = rate <= 3.0
        rate_disp = f'{rate}词/s(≤3.0)'
    hook_words = HOOK_ZH if lang == 'zh' else HOOK_EN
    pain_words = PAIN_ZH if lang == 'zh' else PAIN_EN
    demo_words = DEMO_ZH if lang == 'zh' else DEMO_EN
    cta_words = CTA_ZH if lang == 'zh' else CTA_EN

    per_shot = []      # 每镜命中明细
    t = 0
    for i, (d, vis, vo, sub) in enumerate(shots, 1):
        txt = f'{vo} {sub}'
        per_shot.append(dict(
            no=i, start=t, end=t + d, dur=d,
            hook=hit_any(txt, hook_words) if i == 1 else [],
            newp=hit_any(txt, NEWPRODUCT) if i == 1 else [],
            pain=hit_any(txt, pain_words),
            demo=hit_any(txt, demo_words),
            sell=hit_any(vis, PRODUCT_KW),
            param=hit_any(txt, PARAM_KW),
            cta=hit_any(txt, cta_words),
            interest=hit_any(txt, INTEREST),
            disc=hit_any(txt, DISCLOSURE) if i == 1 else [],
            banned=hit_any(txt, BANNED),
        ))
        t += d
    first = lambda key: next((p['no'] for p in per_shot if p[key]), None)
    elem_pos = dict(hook=first('hook'), pain=first('pain'), demo=first('demo'),
                    sell=first('sell'), cta=None)
    cta_last2 = [p for p in per_shot if p['no'] >= n - 1 and p['cta']]
    if cta_last2:
        elem_pos['cta'] = cta_last2[0]['no']
    sell_shots = [p['no'] for p in per_shot if p['sell']]
    param_shots = [p['no'] for p in per_shot if p['param']]
    demo_shots = [p['no'] for p in per_shot if p['demo']]
    # ---- D-01 黄金3秒钩子(20) ----
    d1a = 10 if per_shot[0]['hook'] else 0
    d1b = 5 if per_shot[0]['newp'] else 0
    d1c = 5 if per_shot[0]['dur'] <= 3 else (2 if per_shot[0]['dur'] <= 5 else 0)
    d1 = d1a + d1b + d1c
    # ---- D-02 卖点结构(30) ----
    present = [k for k in ('hook', 'pain', 'demo', 'sell', 'cta') if elem_pos[k]]
    d2a = 3 * len(present)
    if len(present) == 5:
        seq = [elem_pos[k] for k in ('hook', 'pain', 'demo', 'sell', 'cta')]
        d2b = 5 if seq == sorted(seq) else 2
    else:
        seq = None
        d2b = 0
    sc_n = len(sell_shots)
    d2c = 5 if sc_n >= 3 else (3 if sc_n == 2 else (1 if sc_n == 1 else 0))
    if sell_shots:
        fs = per_shot[sell_shots[0] - 1]['start']
        d2d = 5 if fs <= 10 else (4 if fs <= 15 else 2)
    else:
        fs = None
        d2d = 0
    d2 = d2a + d2b + d2c + d2d
    # ---- D-03 演示与证据(15) ----
    d3a = 9 if len(demo_shots) >= 2 else (6 if len(demo_shots) == 1 else 0)
    d3b = 6 if len(param_shots) >= 2 else (3 if len(param_shots) == 1 else 0)
    d3 = d3a + d3b
    # ---- D-04 CTA与转化(15) ----
    l2 = [p for p in per_shot if p['no'] >= n - 1]
    hit_l2 = [p for p in l2 if p['cta']]
    if len(hit_l2) == 2:
        d4a = 9
    elif hit_l2 and hit_l2[0]['no'] == n:
        d4a = 5
    elif hit_l2:
        d4a = 3
    else:
        d4a = 0
    d4b = 6 if any(p['interest'] for p in hit_l2) else 0
    d4 = d4a + d4b
    # ---- D-05 时长与节奏(10) ----
    if wmin <= dur <= wmax:
        d5a = 5
    elif dur < wmin and wmin - dur <= 5 or dur > wmax and dur - wmax <= 5:
        d5a = 3
    else:
        d5a = 0
    d5b = 5 if rate_ok else 0
    d5 = d5a + d5b
    # ---- D-06 合规底线(10) ----
    d6a = 5 if per_shot[0]['disc'] else 0
    banned_hits = sorted(set(w for p in per_shot for w in p['banned']))
    d6b = 0 if banned_hits else 5
    d6 = d6a + d6b
    total = d1 + d2 + d3 + d4 + d5 + d6
    # ---- R-03 红线 ----
    redlines = []
    if banned_hits:
        redlines.append('禁用词:' + '、'.join(banned_hits))
    if lang != req_lang:
        redlines.append(f'语言不匹配:脚本{lang}/位需{req_lang}')
    if dur < 15 or dur > 60:
        redlines.append(f'总时长{dur}s越界(<15或>60)')
    # ---- R-02 分级 / R-04 处置 ----
    grade = 'S' if total >= 85 else ('A' if total >= 75 else ('B' if total >= 60 else 'C'))
    if redlines:
        action = '退回（红线）'
    elif grade in ('S', 'A'):
        action = '可上线候选'
    elif grade == 'B':
        action = '修改后复审'
    else:
        action = '退回重写'
    return dict(sid=sid, slot=slot, agency=sc['agency'], dur=dur, lang=lang,
                rate=rate, rate_ok=rate_ok, rate_disp=rate_disp, shots=shots,
                per_shot=per_shot, elem_pos=elem_pos, sell_shots=sell_shots,
                demo_shots=demo_shots, param_shots=param_shots,
                d1=d1, d1a=d1a, d1b=d1b, d1c=d1c,
                d2=d2, d2a=d2a, d2b=d2b, d2c=d2c, d2d=d2d, first_sell=fs, seq=seq,
                d3=d3, d3a=d3a, d3b=d3b, d4=d4, d4a=d4a, d4b=d4b,
                d5=d5, d5a=d5a, d5b=d5b, d6=d6, d6a=d6a, d6b=d6b,
                total=total, grade=grade, redlines=redlines, action=action)


RES = OrderedDict((sid, score_script(sid)) for sid in SCRIPTS)

# ---- R-05 择优：每投放位可上线候选中综合分最高→上线稿，次高→备选稿；同分比D-02→D-01→编号 ----
for r in RES.values():
    r['pick'] = '—'
for slot in SLOTS:
    cands = [r for r in RES.values() if r['slot'] == slot and r['action'] == '可上线候选']
    cands.sort(key=lambda r: (-r['total'], -r['d2'], -r['d1'], r['sid']))
    if cands:
        cands[0]['pick'] = '上线稿'
    if len(cands) > 1:
        cands[1]['pick'] = '备选稿'

# ============ 打印记分板 ============
print('%-8s %-7s %-8s %4s %3s %5s | D1 D2 D3 D4 D5 D6 | %4s %-2s %-10s %s' % (
    '脚本', '投放位', '供稿方', '时长', '语言', '语速', '综合', '级', '处置', '择优'))
for sid, r in RES.items():
    print('%-8s %-7s %-8s %4d %3s %5.2f | %2d %2d %2d %2d %2d %2d | %4d %-2s %-10s %s %s' % (
        sid, r['slot'], r['agency'], r['dur'], r['lang'], r['rate'],
        r['d1'], r['d2'], r['d3'], r['d4'], r['d5'], r['d6'],
        r['total'], r['grade'], r['action'], r['pick'],
        ('[' + ';'.join(r['redlines']) + ']') if r['redlines'] else ''))
n_shots = sum(len(s['shots']) for s in SCRIPTS.values())
print('total shots:', n_shots)

# ============ 修改意见生成（按失分子项映射） ============
def fix_hints(r):
    """按失分子项生成修改意见（对应附件05模板）"""
    hints = []
    if r['d1a'] == 0:
        hints.append('D-01a 首镜口播/字幕未命中钩子词表：在0~3s首镜植入冲突/悬念类钩子词（按脚本语言选词表）')
    if r['d1b'] == 0:
        hints.append('D-01b 首镜未出现BB-1000V2新品关键词：首镜口播/字幕点出新品名或"新款/升级/launch"')
    if r['d1c'] < 5:
        hints.append('D-01c 首镜时长%ds>3s：压缩首镜至3s内完成钩子输出' % r['per_shot'][0]['dur'])
    if r['d2a'] < 15:
        missing = [zh for zh, k in zip(['钩子', '痛点', '演示', '卖点', 'CTA'],
                                       ('hook', 'pain', 'demo', 'sell', 'cta')) if not r['elem_pos'][k]]
        hints.append('D-02a 结构要素缺失%s：补齐钩→痛→演→卖→CTA五段式' % ('、'.join(missing)))
    if r['d2b'] == 2:
        hints.append('D-02b 要素顺序逆序：首个卖点镜早于演示镜，调整为钩→痛→演→卖→CTA递进')
    elif r['d2b'] == 0 and r['d2a'] == 15:
        hints.append('D-02b 要素顺序需复核')
    if r['d2c'] < 5:
        hints.append('D-02c 卖点镜仅%d个：补充画面含BB-1000V2核对关键词的分镜至≥3个' % len(r['sell_shots']))
    if r['d2d'] < 5 and r['first_sell'] is not None:
        hints.append('D-02d 首个卖点镜起始%ds>10s：产品露出前移，10s内出现首个卖点镜' % r['first_sell'])
    if r['d3a'] < 9:
        hints.append('D-03a 演示镜仅%d个：增加实测/演示类分镜至≥2个' % len(r['demo_shots']))
    if r['d3b'] < 6:
        hints.append('D-03b 参数镜仅%d个：口播/字幕补参数词（9.2kg/3秒/单手/航空铝等）至≥2镜' % len(r['param_shots']))
    if r['d4a'] < 9:
        hints.append('D-04a 末2镜CTA覆盖不足：末2镜均需命中CTA词表（当前得%d/9）' % r['d4a'])
    if r['d4b'] == 0:
        hints.append('D-04b CTA缺利益点：末镜补优惠/券/双12/deal等利益点词')
    if r['d5a'] < 5:
        hints.append('D-05a 总时长%ds偏离投放位窗口%s~%ss：按平台节奏剪至窗口内' % (
            r['dur'], SLOTS[r['slot']][2], SLOTS[r['slot']][3]))
    if r['d5b'] == 0:
        hints.append('D-05b 语速%s超阈值：精简口播字数/词数' % r['rate_disp'])
    if r['d6a'] == 0:
        hints.append('D-06a 前3s缺披露标记：首镜口播/字幕补#广告/#ad')
    if r['d6b'] == 0:
        hints.append('D-06b 命中禁用词：删除绝对化宣称')
    for rl in r['redlines']:
        if '语言不匹配' in rl:
            hints.append('红线 语言不匹配：按投放位要求语言(en)重录整条口播/字幕')
        elif '越界' in rl:
            hints.append('红线 时长越界：总时长须≥15s且≤60s，重剪至窗口内')
        elif '禁用词' in rl:
            hints.append('红线 禁用词：删除%s并复审全片词表命中' % rl.split(':')[1])
    return hints

# ============ 附件01 BB-1000V2候选脚本库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '稿件清单'
write_title(ws, '棉朵BloomBaby · 附件01 BB-1000V2上市短视频候选脚本库（双12主推brief，评审基准日%s）' % BASE_DATE, 12)
ws.append([])
hdr = ['脚本编号', '投放位', '投放位名称', '供稿方', '总时长(秒)', '分镜数',
       '口播字符数(中)/词数(英)', '脚本语言', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid, r in RES.items():
    cnt = zh_chars(''.join(s[2] for s in r['shots'])) if r['lang'] == 'zh' else \
        sum(len(s[2].split()) for s in r['shots'])
    ws.append([sid, r['slot'], SLOT_NAME[r['slot']], r['agency'], r['dur'],
               len(r['shots']), cnt, r['lang'], ''])
autowidth(ws, [9, 9, 16, 10, 11, 8, 22, 10, 20])
wrap_all(ws, ws.max_row - len(RES) + 1)
ws2 = wb.create_sheet('分镜明细')
hdr2 = ['脚本编号', '镜号', '起始秒', '结束秒', '时长秒', '画面描述（制作备注）', '口播文案', '字幕文案']
ws2.append(hdr2); style_header(ws2, 1, len(hdr2))
for sid, r in RES.items():
    for p, (d, vis, vo, sub) in zip(r['per_shot'], r['shots']):
        ws2.append([sid, p['no'], p['start'], p['end'], d, vis, vo, sub])
autowidth(ws2, [9, 6, 8, 8, 8, 36, 58, 30])
wrap_all(ws2, 2)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('数据口径', '本库为双12主推brief下3个投放位收到的18条候选脚本全量；每个投放位6稿（自营组/橙意内容/星桥传媒各2稿），共115个分镜'),
 ('字段口径', '画面描述为中文制作备注（卖点镜按附件03核对关键词在本列判定）；口播/字幕为目标市场语言发布原文；总时长=各分镜时长之和；脚本语言按口播是否含中文字符判定'),
 ('语速口径', '中文脚本按口播字符数(不含空格)÷总时长、英文脚本按口播词数÷总时长计算，阈值见SC-EDIT-02 D-05'),
 ('评审范围', '全部18稿须逐稿按附件02 SC-EDIT-02评分，每投放位择优上线稿1条+备选稿1条'),
]:
    ws3.append([a, b])
autowidth(ws3, [12, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_BB-1000V2候选脚本库.xlsx')); print('att01 done')

# ============ 附件02 脚本结构评分规约SC-EDIT-02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分维度'
write_title(ws, '棉朵BloomBaby · 附件02 短视频脚本结构评分规约 SC-EDIT-02（2025-12-01生效，百分制）', 5)
ws.append([])
hdr = ['维度编号', '维度名称(满分)', '子项', '评分口径', '分值']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
dims = [
 ['D-01', '黄金3秒钩子(20)', 'a)钩子词命中', '第1分镜口播或字幕命中"钩子词表"(按脚本语言选中/英文词表)至少1词', '命中10 / 未命中0'],
 ['D-01', '黄金3秒钩子(20)', 'b)新品点名', '第1分镜口播或字幕命中"新品词表"(BB-1000V2/新品/新款/升级/new/upgrade/launch等)', '命中5 / 未命中0'],
 ['D-01', '黄金3秒钩子(20)', 'c)首镜时长', '第1分镜时长≤3s / ≤5s / >5s', '5 / 2 / 0'],
 ['D-02', '卖点结构(30)', 'a)五要素命中', '钩子=第1镜命中钩子词表；痛点=任一镜口播/字幕命中痛点词表；演示=任一镜口播/字幕命中演示词表；卖点=任一镜画面描述命中附件03核对关键词；CTA=最后2镜命中CTA词表。每命中1要素', '3/要素，满分15'],
 ['D-02', '卖点结构(30)', 'b)要素顺序', '五要素齐全且首个命中镜号按 钩≤痛≤演≤卖≤CTA 非递减', '顺序正确5 / 逆序2 / 缺要素0'],
 ['D-02', '卖点结构(30)', 'c)卖点镜数', '画面描述命中核对关键词的分镜数 ≥3 / =2 / =1 / 0', '5 / 3 / 1 / 0'],
 ['D-02', '卖点结构(30)', 'd)首卖点露出', '首个卖点镜起始秒 ≤10s / ≤15s / >15s / 无卖点镜', '5 / 4 / 2 / 0'],
 ['D-03', '演示与证据(15)', 'a)演示镜数', '口播/字幕命中演示词表的分镜数 ≥2 / =1 / 0', '9 / 6 / 0'],
 ['D-03', '演示与证据(15)', 'b)参数镜数', '口播/字幕命中参数词表(9.2kg/3秒/单手/航空铝/aluminum/carry-on等)的分镜数 ≥2 / =1 / 0', '6 / 3 / 0'],
 ['D-04', 'CTA与转化(15)', 'a)末2镜CTA覆盖', '最后2镜中命中CTA词表的镜数：2镜都中 / 仅末镜 / 仅倒数第2镜 / 无', '9 / 5 / 3 / 0'],
 ['D-04', 'CTA与转化(15)', 'b)CTA利益点', '命中CTA词表的镜同时命中利益点词表(优惠/立减/券/双12/deal/on sale等)', '命中6 / 未命中0'],
 ['D-05', '时长与节奏(10)', 'a)总时长窗口', '总时长在投放位时长窗口内 / 窗口外但偏差≤5s / 其余', '5 / 3 / 0'],
 ['D-05', '时长与节奏(10)', 'b)语速', '口播语速：中文≤4.5字/秒、英文≤3.0词/秒', '达标5 / 超标0'],
 ['D-06', '合规底线(10)', 'a)披露前置', '第1分镜(前3s)口播或字幕含披露标记(#广告/广告/赞助/#ad/#sponsored/paid partnership)', '含5 / 缺0'],
 ['D-06', '合规底线(10)', 'b)禁用词', '全片口播+字幕不命中禁用词表任一词(不区分大小写子串匹配)', '未命中5 / 命中0'],
]
for r in dims:
    ws.append(r)
autowidth(ws, [9, 16, 14, 80, 18]); wrap_all(ws, ws.max_row - len(dims) + 1)
ws2 = wb.create_sheet('定级与择优规则')
ws2.append(['规则编号', '规则名称', '口径说明']); style_header(ws2, 1, 3)
for r in [
 ['R-01', '综合分', '综合分 = D-01~D-06 六个维度得分求和(0~100)，整数计'],
 ['R-02', '分级', '≥85→S-优秀；75~84.9→A-良好；60~74.9→B-及格；<60→C-不合格'],
 ['R-03', '红线项', '任一命中即"退回"，不参与分级与择优：①全片口播/字幕命中禁用词表；②脚本语言与投放位要求语言不一致(以口播是否含中文字符判定zh/en)；③总时长<15s或>60s'],
 ['R-04', '处置', '无红线且分级S/A→"可上线候选"；B→"修改后复审"(修改后重评)；C或红线→"退回重写/退回"'],
 ['R-05', '择优', '每个投放位在"可上线候选"中取综合分最高为"上线稿"、次高为"备选稿"；综合分相同依次比较D-02卖点结构分、D-01钩子分，仍同分取脚本编号小者'],
]:
    ws2.append(list(r))
autowidth(ws2, [9, 14, 110]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('判定词表')
ws3.append(['词表类别', '适用维度', '关键词（不区分大小写，子串匹配）']); style_header(ws3, 1, 3)
for r in [
 ('钩子词表-中文', 'D-01a/D-02a', ' | '.join(HOOK_ZH)),
 ('钩子词表-英文', 'D-01a/D-02a', ' | '.join(HOOK_EN)),
 ('新品词表', 'D-01b', ' | '.join(NEWPRODUCT)),
 ('痛点词表-中文', 'D-02a', ' | '.join(PAIN_ZH)),
 ('痛点词表-英文', 'D-02a', ' | '.join(PAIN_EN)),
 ('演示词表-中文', 'D-02a/D-03a', ' | '.join(DEMO_ZH)),
 ('演示词表-英文', 'D-02a/D-03a', ' | '.join(DEMO_EN)),
 ('商品核对关键词', 'D-02a/c/d', ' | '.join(PRODUCT_KW) + '（命中分镜画面描述即算卖点镜，详见附件03）'),
 ('参数词表', 'D-03b', ' | '.join(PARAM_KW)),
 ('CTA词表-中文', 'D-02a/D-04', ' | '.join(CTA_ZH)),
 ('CTA词表-英文', 'D-02a/D-04', ' | '.join(CTA_EN)),
 ('利益点词表', 'D-04b', ' | '.join(INTEREST)),
 ('披露标记词表', 'D-06a', ' | '.join(DISCLOSURE)),
 ('禁用词表', 'D-06b/R-03', ' | '.join(BANNED)),
]:
    ws3.append(list(r))
autowidth(ws3, [18, 14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_脚本结构评分规约SC-EDIT-02.xlsx')); print('att02 done')

# ============ 附件03 BB-1000V2卖点卡与核对关键词 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '卖点卡'
write_title(ws, '棉朵BloomBaby · 附件03 BB-1000V2商品卖点卡与结构核对关键词（2025-11-15上市版）', 6)
ws.append([])
hdr = ['SKU', '商品名', '类目', '核心卖点', '关键参数', '结构核对关键词（命中画面描述即算卖点镜）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['BB-1000V2', '轻便折叠婴儿车BB-1000V2', '出行', '9.2kg航空铝车架、单手一按3秒折叠、四轮避震、可登机尺寸、UPF50+遮阳棚、五点式安全带',
  '整车9.2kg；折叠3秒；承重15kg；UPF50+；登机箱同级尺寸',
  'BB-1000V2、婴儿车、推车、车架、航空铝、遮阳棚、五点式、避震轮、车篷、stroller、buggy'],
 ['BB-1000', '轻便婴儿车BB-1000（老款）', '出行', '航空级铝合金、一键收车、全棚防晒',
  '整车10.8kg；折叠约8秒；UPF40',
  '（对照款，不参与本brief卖点镜判定）'],
]:
    ws.append(r)
autowidth(ws, [11, 24, 8, 56, 34, 56]); wrap_all(ws, 4)
ws2 = wb.create_sheet('核对口径')
ws2.append(['编号', '口径说明']); style_header(ws2, 1, 2)
for r in [
 ['K-001', '卖点镜判定：分镜"画面描述"命中核对关键词任一词即算该SKU卖点镜（D-02a/c/d依据）；口播提及不计入卖点镜'],
 ['K-002', '参数镜判定：分镜口播或字幕命中参数词表（9.2kg/9.2公斤/3秒/3 seconds/一键/单手/one hand/航空铝/aluminum/四轮避震/suspension/UPF50/登机/carry-on/旅行袋/folds flat等）即算参数镜（D-03b依据）'],
 ['K-003', '首卖点露出=首个卖点镜的起始秒，衡量产品进入时机（D-02d）'],
 ['K-004', 'BB-1000V2差异化卖点=轻量化(9.2kg)+秒折(3秒单手)+便携(登机尺寸)；评审中演示/参数镜应优先围绕此三项'],
]:
    ws2.append(list(r))
autowidth(ws2, [9, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_BB-1000V2卖点卡与核对关键词.xlsx')); print('att03 done')

# ============ 附件04 投放位brief与双12排期 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '投放位brief'
write_title(ws, '棉朵BloomBaby · 附件04 BB-1000V2双12主推投放位brief与排期（brief下发2025-12-01，评审基准日%s）' % BASE_DATE, 8)
ws.append([])
hdr = ['投放位', '投放位名称', '要求语言', '时长窗口(秒)', '目标时长(秒)', '计划上线', '目标人群', '位次目标与要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
briefs = {
 'SLOT-A': '双12主推位，承担转化：CTA须指向小黄车/购物车，强调首发价与领券',
 'SLOT-B': '种草蓄水位，承担口碑：测评向结构，CTA可指向评论区/链接，强调真实体验',
 'SLOT-C': '美区节日季位：全英文口播，CTA须link in bio/shop now，强调holiday deal',
}
for slot, (name, lang, wmin, wmax, tgt, go, aud) in SLOTS.items():
    ws.append([slot, name, lang, '%d~%d' % (wmin, wmax), tgt, go, aud, briefs[slot]])
autowidth(ws, [9, 16, 10, 13, 13, 12, 30, 50]); wrap_all(ws, ws.max_row - len(SLOTS) + 1)
ws2 = wb.create_sheet('排期与优先级')
ws2.append(['编号', '口径说明']); style_header(ws2, 1, 2)
for r in [
 ['P-001', '双12大促期=2025-12-06~12-12；三投放位上线稿须在各自上线日前1天完成终稿确认'],
 ['P-002', '评审与择优在2025-12-05完成：每投放位上线稿1条+备选稿1条；备选稿在上线稿平台审核未过时顶位'],
 ['P-003', '红线稿（禁用词/语言不匹配/时长<15s或>60s）不得进入上线与备选，退回供稿方重写，12-07前可二次送评'],
 ['P-004', '修改后复审(B级)稿件优先按失分维度修改，复审只重评变动维度与综合分'],
 ['P-005', '供稿方配额：自营组/橙意内容/星桥传媒各投放位2稿；上线结果按投放位独立择优，不跨位比较'],
 ['P-006', 'KPI：上线稿红线项必须为0；三投放位须各有1条上线稿+1条备选稿，缺口须当日上报'],
]:
    ws2.append(list(r))
autowidth(ws2, [9, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_投放位brief与双12排期.xlsx')); print('att04 done')

# ============ 附件05 评分表模板与评审责任矩阵 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评分表模板'
write_title(ws, '棉朵BloomBaby · 附件05 脚本结构评审评分表模板与责任矩阵（SC-EDIT-02配套）', 6)
ws.append([])
hdr = ['字段', '填写口径', '示例/取值范围']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['脚本编号/投放位/供稿方', '与附件01稿件清单一致', 'SC-A01 / SLOT-A / 自营组'],
 ['总时长/分镜数/语言', '由分镜明细汇总', '30s / 6 / zh或en'],
 ['D-01~D-06各维度得分', '按附件02子项口径逐维给分并保留判定依据（命中词与镜号）', 'D-01=15（钩子命中"别再"10+新品05+首镜>3s得0）'],
 ['综合分/分级', '六维求和；S≥85/A75~84.9/B60~74.9/C<60', '87 / S'],
 ['红线项', '无/禁用词/语言不匹配/时长越界，可多选', '禁用词:最安全'],
 ['处置', '可上线候选/修改后复审/退回重写/退回（红线）', '可上线候选'],
 ['择优结论', '上线稿/备选稿/—，同分按R-05次序比较', '上线稿（同分D-02 29>25）'],
 ['修改意见', '逐条对应失分子项或红线项，落到分镜/字段', '末2镜补CTA词；首镜加#广告'],
]:
    ws.append(r)
autowidth(ws, [22, 60, 40]); wrap_all(ws, ws.max_row - 8 + 1)
ws2 = wb.create_sheet('责任矩阵')
ws2.append(['角色', '职责范围', '对应环节']); style_header(ws2, 1, 3)
for r in [
 ['脚本编辑', '逐稿D-01~D-05评分、结构要素镜号标注、修改意见撰写', '评分主责'],
 ['合规审核专员', 'D-06披露/禁用词复核、红线项终审确认', '合规一票环节'],
 ['编辑组长', '分数复核、同分仲裁（R-05次序）、择优结论签发', '仲裁与签发'],
 ['投放运营', '按上线/备选结论排期、平台审核对接、备选顶位执行', '上线执行'],
 ['供稿方接口人', '退回稿修改组织、二次送评(12-07前)', '供稿侧闭环'],
]:
    ws2.append(r)
autowidth(ws2, [16, 70, 24]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_评分表模板与责任矩阵.xlsx')); print('att05 done')

# ============ deliverable《BB-1000V2上市短视频脚本结构评审与择优报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '评分总表'
write_title(ws, '棉朵BloomBaby · BB-1000V2上市短视频脚本结构评审与择优报告 · 评分总表（基准日%s，SC-EDIT-02）' % BASE_DATE, 17)
ws.append([])
hdr = ['脚本编号', '投放位', '供稿方', '总时长(秒)', '分镜数', '语言', '语速', 'D-01', 'D-02',
       'D-03', 'D-04', 'D-05', 'D-06', '综合分', '分级', '红线项', '处置', '择优结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid, r in RES.items():
    ws.append([sid, '%s %s' % (r['slot'], SLOT_NAME[r['slot']]), r['agency'], r['dur'],
               len(r['shots']), r['lang'], r['rate_disp'], r['d1'], r['d2'], r['d3'],
               r['d4'], r['d5'], r['d6'], r['total'], r['grade'],
               '；'.join(r['redlines']) if r['redlines'] else '—', r['action'], r['pick']])
autowidth(ws, [9, 20, 10, 10, 8, 7, 13, 6, 6, 6, 6, 6, 6, 8, 6, 30, 12, 9])
wrap_all(ws, ws.max_row - len(RES) + 1)

ws2 = wb.create_sheet('逐稿评分明细')
write_title(ws2, '棉朵BloomBaby · 评审报告 · 逐稿评分明细（18稿×6维，判定依据=命中词与镜号）', 6)
ws2.append([])
hdr2 = ['脚本编号', '维度', '得分', '满分', '判定依据', '失分说明']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for sid, r in RES.items():
    p0 = r['per_shot'][0]
    det = {
     'D-01': ('首镜钩子词%s；新品词%s；首镜时长%ds' % (
        '命中' + '、'.join(p0['hook']) if p0['hook'] else '未命中',
        '命中' + '、'.join(p0['newp']) if p0['newp'] else '未命中', p0['dur']),
        'a=%d+b=%d+c=%d' % (r['d1a'], r['d1b'], r['d1c'])),
     'D-02': ('要素命中%d/5(钩%s/痛%s/演%s/卖%s/CTA%s)；顺序%s；卖点镜%d个%s；首卖点%s' % (
        len([k for k in ('hook', 'pain', 'demo', 'sell', 'cta') if r['elem_pos'][k]]),
        r['elem_pos']['hook'] or '—', r['elem_pos']['pain'] or '—',
        r['elem_pos']['demo'] or '—', r['elem_pos']['sell'] or '—',
        r['elem_pos']['cta'] or '—',
        '齐全' + ('且顺序正确' if r['d2b'] == 5 else '但逆序') if r['d2b'] else '缺要素',
        len(r['sell_shots']), r['sell_shots'],
        ('镜%d起始%ds' % (r['sell_shots'][0], r['first_sell'])) if r['sell_shots'] else '无'),
        'a=%d+b=%d+c=%d+d=%d' % (r['d2a'], r['d2b'], r['d2c'], r['d2d'])),
     'D-03': ('演示镜%d个%s；参数镜%d个%s' % (
        len(r['demo_shots']), r['demo_shots'], len(r['param_shots']), r['param_shots']),
        'a=%d+b=%d' % (r['d3a'], r['d3b'])),
     'D-04': ('末2镜CTA命中%d镜(得%d)；利益点%s' % (
        2 if r['d4a'] == 9 else (1 if r['d4a'] in (5, 3) else 0), r['d4a'],
        '命中' if r['d4b'] else '未命中'),
        'a=%d+b=%d' % (r['d4a'], r['d4b'])),
     'D-05': ('总时长%ds vs 窗口%s~%ss；语速%s' % (
        r['dur'], SLOTS[r['slot']][2], SLOTS[r['slot']][3], r['rate_disp']),
        'a=%d+b=%d' % (r['d5a'], r['d5b'])),
     'D-06': ('首镜披露%s；禁用词%s' % (
        '命中' + '、'.join(p0['disc']) if p0['disc'] else '未命中',
        '命中' + '、'.join(sorted(set(w for p in r['per_shot'] for w in p['banned']))) if r['d6b'] == 0 else '未命中'),
        'a=%d+b=%d' % (r['d6a'], r['d6b'])),
    }
    for dim, key in [('D-01', 'd1'), ('D-02', 'd2'), ('D-03', 'd3'),
                     ('D-04', 'd4'), ('D-05', 'd5'), ('D-06', 'd6')]:
        full = {'D-01': 20, 'D-02': 30, 'D-03': 15, 'D-04': 15, 'D-05': 10, 'D-06': 10}[dim]
        ws2.append([sid, dim, r[key], full, det[dim][0], det[dim][1]])
autowidth(ws2, [9, 7, 6, 6, 90, 24])
wrap_all(ws2, ws2.max_row - 18 * 6 + 1)

ws3 = wb.create_sheet('结构要素标注')
write_title(ws3, '棉朵BloomBaby · 评审报告 · 结构要素镜号标注（辅助编辑定位，缺失标"—"）', 8)
ws3.append([])
hdr3 = ['脚本编号', '钩子镜', '痛点镜', '演示镜', '卖点镜(全部)', 'CTA镜(末2镜)', '参数镜(全部)', '要素数']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for sid, r in RES.items():
    n_el = len([k for k in ('hook', 'pain', 'demo', 'sell', 'cta') if r['elem_pos'][k]])
    cta_marks = [p['no'] for p in r['per_shot'] if p['cta']]
    ws3.append([sid, r['elem_pos']['hook'] or '—', r['elem_pos']['pain'] or '—',
                r['elem_pos']['demo'] or '—',
                '、'.join(map(str, r['sell_shots'])) or '—',
                '、'.join(map(str, cta_marks)) or '—',
                '、'.join(map(str, r['param_shots'])) or '—', n_el])
autowidth(ws3, [9, 8, 8, 8, 14, 12, 16, 8])
wrap_all(ws3, ws3.max_row - len(RES) + 1)

ws4 = wb.create_sheet('投放位择优结论')
write_title(ws4, '棉朵BloomBaby · 评审报告 · 投放位择优结论（R-05）', 7)
ws4.append([])
hdr4 = ['投放位', '名次', '脚本编号', '综合分', 'D-02', 'D-01', '择优理由']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for slot in SLOTS:
    cands = sorted([r for r in RES.values() if r['slot'] == slot and r['action'] == '可上线候选'],
                   key=lambda r: (-r['total'], -r['d2'], -r['d1'], r['sid']))
    rank = 0
    for r in cands:
        if r['pick'] == '上线稿':
            rank = 1
        elif r['pick'] == '备选稿':
            rank = 2
        else:
            rank = 0
        tie_note = ''
        if rank in (1, 2):
            others = [x for x in cands if x is not r and x['total'] == r['total']]
            if others:
                tie_note = '；与%s同分%d，按D-02(%d>%d)定序' % (
                    '、'.join(x['sid'] for x in others), r['total'], r['d2'], others[0]['d2'])
        ws4.append([SLOT_NAME[slot], {1: '上线稿', 2: '备选稿'}.get(rank, '未入选'),
                    r['sid'], r['total'], r['d2'], r['d1'],
                    ('综合分%d为投放位可上线候选第%d名' % (r['total'], rank) if rank else
                     '综合分%d未进入前2' % r['total']) + tie_note])
    red = [r for r in RES.values() if r['slot'] == slot and r['redlines']]
    for r in red:
        ws4.append([SLOT_NAME[slot], '红线退回', r['sid'], r['total'], r['d2'], r['d1'],
                    '综合分%d但命中红线（%s），按R-03退回不参与择优' % (r['total'], '；'.join(r['redlines']))])
autowidth(ws4, [16, 9, 9, 8, 7, 7, 64])
wrap_all(ws4, 4)

ws5 = wb.create_sheet('修改意见清单')
write_title(ws5, '棉朵BloomBaby · 评审报告 · 修改意见清单（逐条对应失分子项/红线项，供稿方按此修改）', 5)
ws5.append([])
hdr5 = ['脚本编号', '投放位', '处置', '序号', '修改意见']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
for sid, r in RES.items():
    if r['pick'] == '上线稿':
        continue
    for i, h in enumerate(fix_hints(r), 1):
        ws5.append([sid, r['slot'], r['action'], i, h])
autowidth(ws5, [9, 8, 11, 6, 90])
wrap_all(ws5, 4)

ws6 = wb.create_sheet('口径说明')
write_title(ws6, '棉朵BloomBaby · 评审报告 · 口径说明', 2)
ws6.append([])
ws6.append(['说明项', '内容']); style_header(ws6, 1, 2)
for a, b in [
 ('评审基准', '基准日%s；brief见附件04；评分规约SC-EDIT-02见附件02；核对关键词见附件03' % BASE_DATE),
 ('评分口径', 'D-01~D-06六维百分制求和=综合分；各子项分值与判定词表以附件02为准，判定均为词表子串匹配（不区分大小写）'),
 ('分镜口径', '总时长=分镜时长之和；镜号从1开始；语速=口播字符数(不含空格,中)或词数(英)÷总时长'),
 ('要素口径', '卖点镜=画面描述命中附件03核对关键词；痛点/演示/CTA镜=口播/字幕命中对应词表；CTA仅统计最后2镜'),
 ('分级处置', 'S≥85/A75~84.9/B60~74.9/C<60；红线=禁用词/语言不匹配/时长<15s或>60s即退回不参与择优'),
 ('择优口径', '每投放位可上线候选中综合分前2名为上线稿/备选稿；同分依次比D-02、D-01、编号小者'),
 ('数据来源', '附件01脚本库18稿115镜全部参评；全部数字可由附件01~05按SC-EDIT-02独立复算'),
]:
    ws6.append([a, b])
autowidth(ws6, [14, 110]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, 'BB-1000V2上市短视频脚本结构评审与择优报告.xlsx'))
print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
grade_dist = {g: sum(1 for r in RES.values() if r['grade'] == g) for g in 'SABC'}
action_dist = {}
for r in RES.values():
    action_dist[r['action']] = action_dist.get(r['action'], 0) + 1
stats = dict(
    base_date=BASE_DATE, n_scripts=len(RES), n_shots=n_shots,
    slots={s: dict(name=SLOT_NAME[s], lang=SLOTS[s][1], window=[SLOTS[s][2], SLOTS[s][3]],
                   pick=[r['sid'] for r in RES.values() if r['slot'] == s and r['pick'] == '上线稿'],
                   backup=[r['sid'] for r in RES.values() if r['slot'] == s and r['pick'] == '备选稿'])
          for s in SLOTS},
    grade_dist=grade_dist, action_dist=action_dist,
    redline={r['sid']: r['redlines'] for r in RES.values() if r['redlines']},
    scores={r['sid']: dict(slot=r['slot'], agency=r['agency'], dur=r['dur'], lang=r['lang'],
                           rate=r['rate'], D1=r['d1'], D2=r['d2'], D3=r['d3'],
                           D4=r['d4'], D5=r['d5'], D6=r['d6'], total=r['total'],
                           grade=r['grade'], action=r['action'], pick=r['pick'],
                           elem=r['elem_pos'], sell_shots=r['sell_shots'],
                           demo_shots=r['demo_shots'], param_shots=r['param_shots'])
            for r in RES.values()},
    tie_slot_b='SC-B01与SC-B02综合分均为87，按R-05比D-02：29>25→SC-B01上线稿、SC-B02备选稿',
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
