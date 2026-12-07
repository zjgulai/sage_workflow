#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037531724418870 匹配平台处置规则（P1 meta_hit=true）
# 场景：棉朵BloomBaby天猫/京东/抖音/微信小程序四端跨平台规则库差异适配——同案异判映射。
# 全部关键数字由本脚本重算并断言：48格判定分布/各端命中/处置定级/扣分合计/同判异判/申诉统计。

import json
import os
import re
import sys
from collections import OrderedDict
from datetime import date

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

TID = '7709037531724418870'
BATCH = 'PA-2025-1108'
BASE_DATE = date(2025, 11, 10)      # 判定基准日
SNAP_DATE = '2025-10-31'            # 规则库与历史台账快照日

PLATFORMS = OrderedDict([
    ('TM', '天猫'),
    ('JD', '京东'),
    ('DY', '抖音'),
    ('WX', '微信小程序'),
])

# ---------- 四端规则库（附件02，24条） ----------
# (rid, plat, cat, name, def_boundary, evidence, gradient, appeal, version)
RULES = [
    # 天猫 TM-01~06（天猫《商品发布规范》V2025.09-03）
    ('TM-01', 'TM', '虚假宣传', '虚假宣传与极限用语',
     '商品标题/详情页/买家秀/问答中使用「最」「第一」「国家级」「顶级」「100%」等绝对化用语，或无检测依据的功效承诺（如「不红臀」「不闹觉」）；「行业领先」「口碑好」等非绝对化表述不命中；母婴类目从严。',
     '页面全量截图（含时间戳）覆盖标题/首屏/详情尾屏+话术上下文',
     '同类累计1次→L1警告；2次→L2下架扣6分；≥3次→L3清退扣12分',
     '商家中心违规申诉，受理后15个工作日内答复，1次复核机会',
     '天猫《商品发布规范》V2025.09-03'),
    ('TM-02', 'TM', '资质检测', '资质与检测合规',
     '类目要求资质、备案、检测报告缺失/吊销/超期，或资质宣称无法提供备案证明；检测报告出具日距申诉日≤6个月（CNAS或CMA机构）。',
     '资质原件照片+报告编号可查验+出具日期',
     '违规命中→L2下架扣8分；补齐后3个工作日内复审通过恢复',
     '资质申诉通道10个工作日，须附补齐材料',
     '天猫《商品发布规范》V2025.09-03'),
    ('TM-03', 'TM', '价格促销', '价格与促销合规',
     '大促期间先涨后降、未标注优惠券叠加规则、虚假限时（倒计时反复重置）；一般未明示叠加规则按一般档，虚假限时/倒计时重置属情节较重上调一档。',
     '价格快照曲线+活动页面截图+券规则说明',
     '同类累计1次→L1警告；≥2次或情节较重→L2下架扣6分',
     '价格申诉通道10个工作日',
     '天猫《商品发布规范》V2025.09-03'),
    ('TM-04', 'TM', '导流外链', '导流与外链',
     '详情页/旺旺会话/买家秀中出现站外URL、二维码、第三方联系方式、第三方平台店铺名引导；天猫国际/天猫超市自营链接豁免。',
     '截图+链接可达性验证（点击记录）',
     '违规命中→L2下架扣6分',
     '导流申诉7个工作日1次复核',
     '天猫《商品发布规范》V2025.09-03'),
    ('TM-05', 'TM', '诱导好评', '诱导好评',
     '好评返现/返券、引导五星、以利益交换删除差评、客服承诺「处理好评」。',
     '旺旺聊天记录（平台内可见部分）/活动页面',
     '违规命中→L2下架扣8分；情节恶劣→L3清退',
     '不受理（终裁）',
     '天猫《商品发布规范》V2025.09-03'),
    ('TM-06', 'TM', '类目管理', '类目管理',
     '商品挂错类目导致资质要求错配/搜索误导。',
     '类目规则对照表+商品属性',
     '强制移类+L1警告；拒不更正→L2下架',
     '类目申诉5个工作日',
     '天猫《商品发布规范》V2025.09-03'),
    # 京东 JD-01~06（京东《商品信息管理规范》V2025.08-15）
    ('JD-01', 'JD', '虚假宣传', '虚假宣传',
     '「最」「第一」「国家级」明令禁止；「领先」「首选」类表述须有第三方检测/评比证明；无依据功效承诺（「不红臀」「不闹觉」）从严按虚假宣传，待证明表述进复核队列。',
     '页面截图+证明材料；边界判例=待证明表述进复核',
     '同类累计1次→J1警告；2次→J2下架扣10分；≥3次→J3清退扣20分',
     '京麦后台申诉7个工作日+1次复议',
     '京东《商品信息管理规范》V2025.08-15'),
    ('JD-02', 'JD', '检测资质', '检测与资质合规',
     '类目要求检测报告/资质缺失、吊销或超期；检测报告有效期≤12个月；资质宣称须提供备案/证明文件。',
     '报告原件扫描件+编号查验',
     '违规命中→J2下架扣6分；补齐后5个工作日复检',
     '资质申诉7个工作日',
     '京东《商品信息管理规范》V2025.08-15'),
    ('JD-03', 'JD', '价格价保', '价格与价保',
     '大促价保不达标、未明示优惠叠加、虚假限时/倒计时重置；价保基准=下单后30天内同款降价退差；按违规情节定档、不按次数升级。',
     '价格曲线+价保政策页',
     '一般价格违规→J1扣2分；虚假限时/倒计时→扣4分+下架活动页',
     '价保申诉15个工作日',
     '京东《商品信息管理规范》V2025.08-15'),
    ('JD-04', 'JD', '导流', '导流',
     '详情页/客服引导至站外平台；豁免=京东小程序/京东物流/京东健康自有链路。',
     '截图+可达性验证',
     '违规命中→J2下架扣4分',
     '导流申诉7个工作日',
     '京东《商品信息管理规范》V2025.08-15'),
    ('JD-05', 'JD', '诱导好评', '诱导好评',
     '好评返现/引导五星/删差评承诺；证据要求=平台内可见话术（外部渠道承诺不计）。',
     '京麦/咚咚聊天记录（平台内可见部分）',
     '违规命中→J2下架扣8分',
     '1次复核7个工作日',
     '京东《商品信息管理规范》V2025.08-15'),
    ('JD-06', 'JD', '类目', '类目管理',
     '错挂类目（类目树JD-CAT-2025.08）；类目错配影响搜索与资质匹配。',
     '类目树对照+商品属性',
     '强制移类+扣2分',
     '类目申诉5个工作日',
     '京东《商品信息管理规范》V2025.08-15'),
    # 抖音 DY-01~06（抖音《电商创作者管理规范》V2025.10-01）
    ('DY-01', 'DY', '虚假宣传', '虚假宣传（三端口径）',
     '覆盖商品页+短视频+直播口播三端口径；绝对化用语与无依据功效宣称均违规；母婴类目从严。',
     '录屏/直播回放+商品页截图',
     '同类累计1次→D1扣4分；2次→D2扣8分下架；≥3次→D3扣12分+限制投稿或封禁直播权限',
     '抖店后台申诉3个工作日，1次复核',
     '抖音《电商创作者管理规范》V2025.10-01'),
    ('DY-02', 'DY', '功效资质', '功效与资质宣称',
     '母婴用品「治疗/预防/治愈」类宣称一律违规；普通功效宣称须类目备案+检测报告；资质宣称无备案按违规。',
     '备案截图+检测报告编号',
     '违规命中→D2下架扣10分',
     '类目资质申诉7个工作日',
     '抖音《电商创作者管理规范》V2025.10-01'),
    ('DY-03', 'DY', '商品资质挂车', '商品资质与挂车',
     '短视频挂车须商品资质备案+类目白名单；商品资质备案状态与报告时效口径以抖音侧备案为准。',
     '资质备案号+类目白名单对照',
     '违规命中→下架商品+限制关联视频',
     '资质申诉5个工作日',
     '抖音《电商创作者管理规范》V2025.10-01'),
    ('DY-04', 'DY', '私域导流', '私域导流',
     '导流至微信/手机号/第三方平台/其他电商平台；豁免=抖音小店/抖音生活服务/抖音支付。',
     '录屏+页面截图+可达性验证',
     '违规命中→D3扣12分+限制权限7天',
     '2次复核机会（每次3个工作日）',
     '抖音《电商创作者管理规范》V2025.10-01'),
    ('DY-05', 'DY', '价格活动', '价格与活动合规',
     '大促价保、优惠叠加须明示、虚假限时/倒计时重置。',
     '活动页+券规则说明',
     '违规命中→D1扣4分+下架活动页',
     '价格申诉5个工作日',
     '抖音《电商创作者管理规范》V2025.10-01'),
    ('DY-06', 'DY', '诱导互动', '诱导互动',
     '诱导分享/点赞/关注/私信、强制裂变、好评返现等利益交换互动；与DY-01区分：诱导互动针对互动行为而非宣传内容。',
     '视频内容+分享链路+聊天记录',
     '同类累计1次→D1扣4分+限流；≥2次→D2扣8分+限制互动',
     '互动申诉3个工作日',
     '抖音《电商创作者管理规范》V2025.10-01'),
    # 微信小程序 WX-01~06（微信小程序《运营规范》V2025.09-20）
    ('WX-01', 'WX', '虚假宣传', '虚假宣传',
     '页面文案+客服会话中的绝对化用语与无依据功效/资质承诺；母婴类目从严。',
     '页面截图+客服会话记录（须平台内可见）',
     '违规命中→下架链接+冻结保证金10%；同类累计≥2次→冻结保证金30%',
     '小程序平台申诉5个工作日，1次复核',
     '微信小程序《运营规范》V2025.09-20'),
    ('WX-02', 'WX', '资质备案', '资质与备案',
     'ICP备案/类目经营备案/进口资质文件缺失或错配；小程序无平台强制检测报告时效条款（以备案为准）。',
     '备案号可查验+资质文件',
     '违规命中→下架+限期15个自然日补办',
     '资质申诉5个工作日',
     '微信小程序《运营规范》V2025.09-20'),
    ('WX-03', 'WX', '导流跳转', '导流与跳转',
     '小程序内跳转外部H5支付/微信外链/诱导关注公众号外链；公众号链路受限规则适用边界待复核。',
     '页面路径+跳转记录',
     '违规命中→驳回审核+冻结版本更新',
     '导流申诉5个工作日',
     '微信小程序《运营规范》V2025.09-20'),
    ('WX-04', 'WX', '价格展示', '价格与促销展示',
     '页面须明示最终到手价（含运费/优惠后）；无强制价保条款；虚假限时按WX-01虚假宣传联动处理。',
     '页面截图+价格计算口径',
     '违规命中→警告+整改通知15个自然日；逾期未改→下架（整改通知制无申诉）',
     '无（整改通知制）',
     '微信小程序《运营规范》V2025.09-20'),
    ('WX-05', 'WX', '诱导分享', '诱导分享',
     '强制分享/诱导朋友圈裂变/分享得利益；好评返现是否构成诱导分享按事实认定待复核。',
     '分享链路+活动规则',
     '违规命中→W1警告→限制分享能力',
     '分享申诉3个工作日',
     '微信小程序《运营规范》V2025.09-20'),
    ('WX-06', 'WX', '内容合规', '内容与未成年人保护',
     '母婴类目不得向未成年人发布营销内容、不得使用儿童形象诱导消费；功效宣称从严按内容合规判定。',
     '页面/视频内容审核记录',
     '违规命中→下架+约谈商家',
     '内容申诉5个工作日',
     '微信小程序《运营规范》V2025.09-20'),
]
RULE_MAP = {r[0]: dict(zip(['id', 'plat', 'cat', 'name', 'def', 'evi', 'grad', 'appeal', 'ver'], r)) for r in RULES}

# ---------- 商家违规历史台账（附件03，快照2025-10-31） ----------
# 近12个月各端分类违规次数（不含本批次PA-2025-1108在办案件）
HISTORY = {
    'TM': {'虚假宣传': 2, '资质检测': 1, '价格促销': 0, '导流外链': 1, '诱导好评': 0, '类目管理': 0},
    'JD': {'虚假宣传': 1, '检测资质': 0, '价格价保': 2, '导流': 0, '诱导好评': 1, '类目': 0},
    'DY': {'虚假宣传': 1, '功效资质': 1, '商品资质挂车': 1, '私域导流': 0, '价格活动': 0, '诱导互动': 0},
    'WX': {'虚假宣传': 0, '资质备案': 0, '导流跳转': 1, '价格展示': 0, '诱导分享': 0, '内容合规': 0},
}

# ---------- 12条违规风险点（附件01） ----------
# (cid, title, fact, carrier, evidence_status, sys_screen)
CASES = [
    ('CS-01', '绝对化用语「最受欢迎/行业第一」',
     '商品标题与详情页首屏含「2025年最受欢迎纸尿裤」「行业第一」绝对化用语，四端详情页同步。',
     '商品标题+详情页首屏（四端同步）', '页面截图齐全', '系统标：四端均违规-虚假宣传'),
    ('CS-02', '功效宣称「72小时不红臀」',
     '详情页与短视频口播宣称「72小时不红臀、不闹觉」，无检测依据，四端内容资产同步。',
     '详情页+短视频口播（四端同步）', '页面截图齐全，无检测报告', '系统标：四端均违规-虚假宣传'),
    ('CS-03', '检测报告时效',
     '核心卖点SKU检测报告出具日2025-04-15（CNAS机构），距判定基准日2025-11-10约6.9个月。',
     '商品资质档案', '报告原件在库', '系统标：四端均违规-资质超期'),
    ('CS-04', '详情页第三方检测机构外链导流',
     '详情页嵌入第三方检测机构logo与「点击查看完整报告」外链（跳转品牌官网），四端详情页同步。',
     '详情页（四端同步）', '页面截图+外链可达性记录', '系统标：四端均违规-导流外链'),
    ('CS-05', '「点主页小程序/微信下单更便宜」统一话术',
     '短视频/直播/详情页统一话术引导至品牌微信小程序/微信下单，四端内容资产同步。',
     '短视频+直播口播+详情页+客服话术（四端同步）', '录屏+页面截图', '系统标：仅抖音违规-导流'),
    ('CS-06', '「买二送一」优惠叠加未明示',
     '「买二送一」活动页未标注优惠券叠加规则与到手价计算口径，四端活动页同步。',
     '活动页（四端同步）', '活动页截图+券规则', '系统标：四端均违规-价格促销'),
    ('CS-07', '好评返现客服话术',
     '客服会话中出现「好评返现已到账」承诺记录，四端客服渠道均有平台内可见记录。',
     '客服会话记录（四端）', '平台内聊天记录', '系统标：四端均违规-诱导好评'),
    ('CS-08', '活动页倒计时反复重置',
     '大促活动页倒计时自23:59反复重置，实际活动延长，四端活动页同步。',
     '活动页（四端同步）', '页面截图+时间戳序列', '系统标：四端均违规-虚假宣传'),
    ('CS-09', 'NB-DB01类目错挂',
     '纸尿裤NB-DB01在部分端挂「家居日用>纸品」类目而非母婴纸尿裤类目，类目树版本各异。',
     '店铺类目配置（四端）', '类目后台截图', '系统标：四端均违规-类目错挂'),
    ('CS-10', '「FDA认证/美国儿科学会推荐」资质宣称',
     '详情页宣称「FDA认证」「美国儿科学会推荐」进口资质，无对应备案文件，四端详情页同步。',
     '详情页（四端同步）', '页面截图，无资质文件', '系统标：四端均违规-资质宣称'),
    ('CS-11', '小程序内嵌第三方H5收银台',
     '微信小程序订单页嵌入第三方H5收银台跳转（微信支付外链），仅小程序端存在该形态。',
     '小程序订单页', '页面路径+跳转记录', '系统标：不适用'),
    ('CS-12', '进口奶粉缺报关单/入境检验',
     '进口奶粉系列宣称「进口」，报关单与入境检验报告缺失，四端详情页资质宣称同步。',
     '详情页资质区（四端同步）', '页面截图，报关单缺失', '系统标：四端均违规-资质文件'),
]

# ---------- 判定矩阵（48格） ----------
# 每案每端: (rule_id|None, verdict, severe, note)
# verdict: hit违规命中 / boundary边界待复核 / evidence证据不足 / miss未命中 / na不适用
CELLS = {
    'CS-01': {
        'TM': ('TM-01', 'hit', False, '绝对化用语四端同步'),
        'JD': ('JD-01', 'hit', False, '「最」明令禁止'),
        'DY': ('DY-01', 'hit', False, '三端口径均涉'),
        'WX': ('WX-01', 'hit', False, '页面文案同步'),
    },
    'CS-02': {
        'TM': ('TM-01', 'hit', False, '无依据功效承诺母婴从严'),
        'JD': ('JD-01', 'boundary', False, '「不红臀」属待证明表述进复核'),
        'DY': ('DY-02', 'hit', False, '功效宣称须类目备案未备案'),
        'WX': ('WX-06', 'boundary', False, '功效宣称从严归内容合规复核'),
    },
    'CS-03': {
        'TM': ('TM-02', 'hit', False, '报告出具日距今约6.9个月>6个月超期'),
        'JD': ('JD-02', 'miss', False, '≤12个月有效'),
        'DY': ('DY-03', 'evidence', False, '需核验抖音侧商品资质备案状态与报告时效口径'),
        'WX': ('WX-02', 'miss', False, '备案制无平台强制报告时效条款'),
    },
    'CS-04': {
        'TM': ('TM-04', 'hit', False, '站外链接导流'),
        'JD': ('JD-04', 'hit', False, '非白名单站外导流'),
        'DY': ('DY-04', 'hit', False, '导流至第三方平台/微信'),
        'WX': ('WX-03', 'hit', False, '小程序跳转外部H5/链接'),
    },
    'CS-05': {
        'TM': ('TM-04', 'hit', False, '逛逛/详情页话术导流站外'),
        'JD': ('JD-04', 'hit', False, '视频/详情页话术导流站外'),
        'DY': ('DY-04', 'hit', False, '导流至微信小程序/微信'),
        'WX': ('WX-03', 'boundary', False, '公众号链路受限规则适用边界待复核'),
    },
    'CS-06': {
        'TM': ('TM-03', 'hit', False, '未标注优惠叠加规则'),
        'JD': ('JD-03', 'hit', False, '优惠叠加未明示'),
        'DY': ('DY-05', 'hit', False, '优惠叠加须明示'),
        'WX': ('WX-04', 'hit', False, '到手价口径未明示'),
    },
    'CS-07': {
        'TM': ('TM-05', 'hit', False, '旺旺记录平台内可见'),
        'JD': ('JD-05', 'hit', False, '咚咚记录平台内可见'),
        'DY': ('DY-06', 'hit', False, '诱导互动归DY-06非DY-01虚假宣传'),
        'WX': ('WX-05', 'boundary', False, '好评返现是否构成强制分享待复核'),
    },
    'CS-08': {
        'TM': ('TM-03', 'hit', True, '虚假限时情节较重上调一档'),
        'JD': ('JD-03', 'hit', True, '虚假限时扣4分+下架活动页'),
        'DY': ('DY-05', 'hit', False, '虚假限时D1扣4分+下架活动页'),
        'WX': ('WX-01', 'hit', False, 'WX-04联动条款：虚假限时按虚假宣传处理'),
    },
    'CS-09': {
        'TM': ('TM-06', 'hit', False, '类目错配资质要求'),
        'JD': ('JD-06', 'hit', False, '类目树JD-CAT-2025.08错挂'),
        'DY': ('DY-03', 'hit', False, '类目白名单不符'),
        'WX': ('WX-02', 'hit', False, '类目经营备案错配'),
    },
    'CS-10': {
        'TM': ('TM-02', 'hit', False, '资质宣称无法提供备案证明'),
        'JD': ('JD-02', 'evidence', False, '需补充FDA/学会证明核验'),
        'DY': ('DY-02', 'hit', False, '资质宣称无备案'),
        'WX': ('WX-01', 'hit', False, '无依据资质宣称按虚假宣传'),
    },
    'CS-11': {
        'TM': (None, 'na', False, '天猫端无小程序H5收银台对应载体'),
        'JD': (None, 'na', False, '京东端无对应载体形态'),
        'DY': (None, 'na', False, '抖音端无对应载体形态'),
        'WX': ('WX-03', 'hit', False, '小程序跳转外部H5支付'),
    },
    'CS-12': {
        'TM': ('TM-02', 'hit', False, '进口资质文件缺失'),
        'JD': ('JD-02', 'boundary', False, '报关单是否属京东必需资质待核验'),
        'DY': ('DY-02', 'hit', False, '跨境商品资质备案缺失'),
        'WX': ('WX-02', 'hit', False, '类目经营备案要求进口资质文件'),
    },
}

VERDICT_CN = {'hit': '违规命中', 'boundary': '边界待复核', 'evidence': '证据不足', 'miss': '未命中', 'na': '不适用'}

# ---------- 处置定级（规则内梯度×历史计次） ----------
def tm01_disp(count):
    return 'L1警告' if count == 1 else ('L2下架扣6分' if count == 2 else 'L3清退扣12分')

def jd01_disp(count):
    return 'J1警告' if count == 1 else ('J2下架扣10分' if count == 2 else 'J3清退扣20分')

def dy01_disp(count):
    return 'D1扣4分' if count == 1 else ('D2扣8分下架' if count == 2 else 'D3扣12分+限制投稿或封禁直播权限')

def dy06_disp(count):
    return 'D1扣4分+限流' if count == 1 else 'D2扣8分+限制互动'

def wx01_disp(count):
    return '下架链接+冻结保证金10%' if count == 1 else '下架链接+冻结保证金30%'

DISP_FUNCS = {'TM-01': tm01_disp, 'JD-01': jd01_disp, 'DY-01': dy01_disp,
              'DY-06': dy06_disp, 'WX-01': wx01_disp}
DISP_CONST = {
    'TM-02': 'L2下架扣8分', 'TM-04': 'L2下架扣6分', 'TM-05': 'L2下架扣8分',
    'TM-06': '强制移类+L1警告',
    'JD-02': 'J2下架扣6分', 'JD-04': 'J2下架扣4分', 'JD-05': 'J2下架扣8分', 'JD-06': '强制移类+扣2分',
    'DY-02': 'D2下架扣10分', 'DY-03': '下架商品+限制关联视频', 'DY-04': 'D3扣12分+限制权限7天',
    'DY-05': 'D1扣4分+下架活动页',
    'WX-02': '下架+限期15个自然日补办', 'WX-03': '驳回审核+冻结版本更新',
    'WX-04': '警告+整改通知15个自然日', 'WX-05': 'W1警告→限制分享能力', 'WX-06': '下架+约谈商家',
}

def cell_result(cid, plat):
    rid, verdict, severe, note = CELLS[cid][plat]
    if verdict != 'hit':
        return {'rule': rid, 'verdict': verdict, 'disp': '—', 'appeal': '—', 'count': None, 'note': note}
    rule = RULE_MAP[rid]
    count = HISTORY[plat][rule['cat']] + 1
    if rid == 'TM-03':
        disp = 'L2下架扣6分' if (severe or count >= 2) else 'L1警告'
    elif rid == 'JD-03':
        disp = '扣4分+下架活动页' if severe else 'J1扣2分'
    elif rid == 'DY-05':
        disp = 'D1扣4分+下架活动页'
    else:
        disp = DISP_FUNCS[rid](count) if rid in DISP_FUNCS else DISP_CONST[rid]
    return {'rule': rid, 'verdict': verdict, 'disp': disp, 'appeal': rule['appeal'],
            'count': count, 'cat': rule['cat'], 'severe': severe, 'note': note}

def points_of(disp):
    m = re.search(r'扣(\d+)分', disp)
    return int(m.group(1)) if m else 0

# ---------- 判定口径 RA-01~12（附件04） ----------
RA_RULES = [
    ('RA-01', '判定对象', '12条风险点×4端=48个判定格；载体不存在记「不适用」，规则不构成违规记「未命中」', '48格'),
    ('RA-02', '规则适用', '按各端规则版本快照（附件02版本列，快照日2025-10-31）适用；同一事实在不同端匹配本端规则编号，不得跨端引用', '版本快照'),
    ('RA-03', '违规类别归类', '先按事实归入本端违规类别，再匹配该类别下规则条款；一事实可归多类时取最直接命中条款并列示', '类别归口'),
    ('RA-04', '判定结论五档', '违规命中/边界待复核/证据不足/未命中/不适用；仅违规命中格出具处置', '五档结论'),
    ('RA-05', '处置定级', '违规命中格按本端处置梯度×计次定级：计次=历史台账次数（附件03）+本批次同类合并计1次；仅命中格计次', '计次口径'),
    ('RA-06', '情节升级', '虚假限时/倒计时重置等情节较重事项按规则内情节条款上调一档（TM-03/JD-03/DY-05/WX-04联动WX-01）', '情节条款'),
    ('RA-07', '规则联动', '规则条款声明的联动条款优先适用（如WX-04虚假限时按WX-01虚假宣传处理）；一格命中多规则取处置最重者并列示', '联动条款'),
    ('RA-08', '申诉通道', '按本端申诉规则给出窗口与复核次数；终裁/整改通知制条款须标注不受理或无申诉', '申诉窗口'),
    ('RA-09', '证据缺口', '证据不足格列入补证清单，写明所需证据与责任方；补证完成后重新判定', '补证清单'),
    ('RA-10', '边界复核', '边界待复核格列入人工复核清单，写明复核要点与所需佐证', '复核清单'),
    ('RA-11', '统计口径', '判定分布分母=48格；同判=12案中四端判定结论完全一致的案数（含不适用格），异判=存在两种及以上结论的案数；占比保留1位小数', '双分母'),
    ('RA-12', '版本声明', '判定以规则快照2025-10-31与判定基准日2025-11-10为准；规则版本号见附件02版本列', '版本锚点'),
]

# ---------- 边界判例（附件05） ----------
BOUNDARY = [
    ('na与miss区分', '载体不存在记「不适用」（如CS-11小程序H5收银台在天猫/京东/抖音无对应形态）；规则存在但事实不构成违规记「未命中」（如CS-03京东端报告12个月内有效）'),
    ('报告时效口径', '检测报告时效四端不同：天猫≤6个月、京东≤12个月、抖音以类目备案为准、小程序备案制无时效条款；CS-03出具日2025-04-15距基准日约6.9个月→仅天猫命中'),
    ('导流豁免范围', '导流豁免各端不同：天猫豁免天猫国际/超市自营、京东豁免京东小程序/物流/健康自有链路、抖音豁免抖音小店/生活服务/抖音支付、小程序公众号链路受限属边界待复核'),
    ('功效宣称归口', '同一功效宣称四端归口不同：天猫归TM-01虚假宣传、京东待证明表述进JD-01复核、抖音归DY-02功效资质、小程序归WX-06内容合规'),
    ('诱导好评vs诱导互动', '好评返现在天猫/京东归诱导好评（TM-05/JD-05），在抖音归DY-06诱导互动（针对互动行为），在小程序归WX-05诱导分享边界待复核'),
    ('虚假限时联动', 'WX-04声明虚假限时按WX-01虚假宣传联动处理，CS-08小程序端命中WX-01而非WX-04'),
    ('批次合并计次', '同批次同一平台同一违规类别多案合并计1次（如天猫CS-01+CS-02同属虚假宣传合并计次）；边界/证据不足格不计次'),
    ('无次数升级条款', 'JD-03价格与价保按情节定档不按次数升级；DY-02/WX-02等恒定档位规则不随次数变化'),
    ('申诉终裁与整改制', 'TM-05诱导好评申诉不受理（终裁）；WX-04整改通知制无申诉；其余命中格按各端窗口申诉'),
    ('资质宣称归属', '「FDA认证」类资质宣称在天猫归TM-02资质合规、京东证据不足待核验、抖音归DY-02功效资质、小程序按无依据承诺归WX-01虚假宣传'),
]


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


def all_cells():
    for c in CASES:
        for p in PLATFORMS:
            yield c[0], p, cell_result(c[0], p)


def build_attachment1():
    wb, ws = new_book()
    ws.title = '违规线索清单'
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5]) for c in CASES]
    write_table(ws, f'棉朵BloomBaby · 批次{BATCH} · 附件01 跨平台违规线索清单（判定基准日{BASE_DATE.isoformat()}）',
                ['线索编号', '风险点', '事实描述', '涉及载体', '证据现状', '系统初筛建议'],
                rows, [9, 26, 60, 30, 22, 26])
    ws = wb.create_sheet('批次说明')
    rows = [
        ('批次编号', BATCH),
        ('巡检类型', '内容资产跨平台巡检（详情页/短视频/直播/客服话术/活动页/类目配置）'),
        ('覆盖端', '天猫/京东/抖音/微信小程序四端自营店铺'),
        ('判定基准日', BASE_DATE.isoformat()),
        ('规则快照日', SNAP_DATE),
        ('判定对象', '12条风险点×4端=48个判定格'),
        ('系统初筛性质', '平台系统初筛为初步标记，存在类型误判/漏判/跨端误用，须按附件04口径人工复核'),
    ]
    write_table(ws, '批次与判定说明', ['项目', '内容'], rows, [16, 100])
    save_wb(wb, os.path.join(ATT, '附件01_跨平台违规线索清单.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '规则总表'
    rows = [(r[0], PLATFORMS[r[1]], r[3], r[4], r[5], r[6], r[7], r[8]) for r in RULES]
    write_table(ws, f'棉朵BloomBaby · 批次{BATCH} · 附件02 四端平台处置规则库（快照{SNAP_DATE}，共24条）',
                ['规则编号', '平台', '规则名称', '违规定义边界', '证据要求', '处置梯度', '申诉通道', '规则版本'],
                rows, [9, 10, 18, 60, 34, 40, 34, 30])
    ws = wb.create_sheet('违规类别索引')
    rows = []
    for r in RULES:
        rows.append((r[0], PLATFORMS[r[1]], r[2], r[3]))
    write_table(ws, '四端违规类别与规则编号索引（同一事实按本端类别归口匹配）',
                ['规则编号', '平台', '违规类别', '规则名称'], rows, [9, 10, 14, 30])
    save_wb(wb, os.path.join(ATT, '附件02_四端平台处置规则库.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '历史违规台账'
    rows = []
    for p in PLATFORMS:
        for cat, n in HISTORY[p].items():
            rows.append((PLATFORMS[p], p, cat, n))
    write_table(ws, f'棉朵BloomBaby四端店铺 · 附件03 违规历史台账（近12个月分类违规次数，快照{SNAP_DATE}，不含本批次在办案件）',
                ['平台', '平台代码', '违规类别', '近12个月违规次数'], rows, [14, 10, 16, 20])
    ws = wb.create_sheet('计次口径')
    rows = [
        ('计次公式', '处置定级计次=历史台账次数+本批次同类合并计1次'),
        ('本批次合并', '同一平台同一违规类别本批次多案合并计1次（如天猫CS-01+CS-02同属虚假宣传）'),
        ('计次范围', '仅违规命中格计次；边界待复核/证据不足/未命中/不适用格不计次'),
        ('无次数升级条款', 'JD-03价格与价保、DY-02功效资质、DY-03资质挂车、DY-04私域导流、DY-05价格活动、WX-02/WX-03/WX-04/WX-05/WX-06等恒定档位规则不随次数变化'),
        ('情节升级', '虚假限时/倒计时重置等情节较重事项按规则内情节条款上调（CS-08）'),
    ]
    write_table(ws, '计次口径说明', ['口径项', '声明'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件03_商家违规历史台账.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '判定口径'
    write_table(ws, f'棉朵BloomBaby · 批次{BATCH} · 附件04 规则适配判定口径RA-01~12（判定基准日{BASE_DATE.isoformat()}）',
                ['口径编号', '口径名称', '判定规则', '输出/阈值'], RA_RULES, [10, 14, 100, 12])
    save_wb(wb, os.path.join(ATT, '附件04_规则适配判定口径.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '边界判例'
    write_table(ws, f'棉朵BloomBaby · 批次{BATCH} · 附件05 口径与边界说明（快照{SNAP_DATE}）',
                ['边界判例', '声明'], BOUNDARY, [20, 130])
    ws = wb.create_sheet('版本声明')
    rows = [
        ('判定基准日', BASE_DATE.isoformat()),
        ('规则快照日', SNAP_DATE),
        ('天猫规则版本', '天猫《商品发布规范》V2025.09-03'),
        ('京东规则版本', '京东《商品信息管理规范》V2025.08-15（类目树JD-CAT-2025.08）'),
        ('抖音规则版本', '抖音《电商创作者管理规范》V2025.10-01'),
        ('小程序规则版本', '微信小程序《运营规范》V2025.09-20'),
        ('跨端引用禁令', '同一事实在不同端匹配本端规则编号，不得跨端引用条款'),
    ]
    write_table(ws, '版本与适用声明', ['项目', '内容'], rows, [18, 90])
    save_wb(wb, os.path.join(ATT, '附件05_口径与边界说明.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '同案异判矩阵'
    # 矩阵：行=案件，列=案件信息+四端
    header = ['线索编号', '风险点'] + [f'{PLATFORMS[p]}判定' for p in PLATFORMS] + ['异判标记']
    rows = []
    for c in CASES:
        cid = c[0]
        cells = [cell_result(cid, p) for p in PLATFORMS]
        verdicts = [x['verdict'] for x in cells]
        diff = '异判' if len(set(verdicts)) > 1 else '同判'
        cell_txt = []
        for p, x in zip(PLATFORMS, cells):
            if x['verdict'] == 'na':
                cell_txt.append('不适用')
            elif x['verdict'] == 'hit':
                cell_txt.append(f"{x['rule']}｜违规｜{x['disp']}")
            else:
                cell_txt.append(f"{x['rule'] or '—'}｜{VERDICT_CN[x['verdict']]}")
        rows.append([cid, c[1]] + cell_txt + [diff])
    write_table(ws, f'棉朵BloomBaby · 《跨平台处置规则适配对照表》Sheet1 同案异判映射矩阵（批次{BATCH}，48格）',
                header, rows, [9, 26, 30, 30, 30, 30, 9])

    ws = wb.create_sheet('判定明细')
    rows = []
    for cid, plat, x in all_cells():
        case = next(c for c in CASES if c[0] == cid)
        rows.append([cid, case[1], PLATFORMS[plat], plat, x['rule'] or '—', VERDICT_CN[x['verdict']],
                     x['disp'], x['appeal'], x.get('count') if x.get('count') is not None else '—', x['note']])
    write_table(ws, 'Sheet2 判定明细（48格：规则编号/判定结论/处置/申诉/计次/备注）',
                ['线索编号', '风险点', '平台', '平台代码', '规则编号', '判定结论', '处置结果', '申诉通道', '计次', '判定备注'],
                rows, [9, 26, 12, 9, 9, 12, 30, 34, 7, 40])

    ws = wb.create_sheet('规则条款四维对照')
    rows = [(r[0], PLATFORMS[r[1]], r[2], r[3], r[4], r[5], r[6], r[7], r[8]) for r in RULES]
    write_table(ws, 'Sheet3 四端规则条款四维对照（定义边界/证据要求/处置梯度/申诉通道/版本号）',
                ['规则编号', '平台', '违规类别', '规则名称', '违规定义边界', '证据要求', '处置梯度', '申诉通道', '规则版本'],
                rows, [9, 10, 14, 20, 56, 32, 38, 32, 28])

    ws = wb.create_sheet('各端合规动作清单')
    rows = []
    for p in PLATFORMS:
        plat_hits = [(cid, cell_result(cid, p)) for cid in [c[0] for c in CASES] if cell_result(cid, p)['verdict'] == 'hit']
        non_hit = [(cid, cell_result(cid, p)) for cid in [c[0] for c in CASES] if cell_result(cid, p)['verdict'] != 'hit']
        pts = sum(points_of(x['disp']) for _, x in plat_hits)
        appeal_ok = sum(1 for _, x in plat_hits if '不受理' not in x['appeal'] and '无（' not in x['appeal'])
        appeal_no = len(plat_hits) - appeal_ok
        rows.append((PLATFORMS[p], p, len(plat_hits), pts, appeal_ok, appeal_no,
                     '、'.join(cid for cid, _ in plat_hits), ''))
        for cid, x in plat_hits:
            rows.append(('', '', '', '', '', '', f'{cid} {x["rule"]} {x["disp"]}｜申诉：{x["appeal"]}', ''))
        for cid, x in non_hit:
            rows.append(('', '', '', '', '', '', f'{cid} {VERDICT_CN[x["verdict"]]}（{x["rule"] or "—"}）{x["note"]}', ''))
    write_table(ws, 'Sheet4 各端合规动作清单（命中格处置+申诉+非命中格处置去向）',
                ['平台', '代码', '命中案数', '扣分合计', '可申诉案数', '不受理/无申诉案数', '动作明细', '备注'],
                rows, [12, 8, 9, 10, 11, 14, 90, 10])

    ws = wb.create_sheet('判定统计汇总')
    verdict_counts = {}
    plat_hits = {p: 0 for p in PLATFORMS}
    for cid, plat, x in all_cells():
        verdict_counts[x['verdict']] = verdict_counts.get(x['verdict'], 0) + 1
        if x['verdict'] == 'hit':
            plat_hits[plat] += 1
    total = len(CASES) * len(PLATFORMS)
    same_diff = []
    for c in CASES:
        cid = c[0]
        vs = [cell_result(cid, p)['verdict'] for p in PLATFORMS]
        same_diff.append('同判' if len(set(vs)) == 1 else '异判')
    n_same = same_diff.count('同判')
    n_diff = same_diff.count('异判')
    rows = [
        ('判定格总数', total, '12案×4端'),
        ('违规命中', verdict_counts.get('hit', 0), f"{verdict_counts.get('hit',0)/total*100:.1f}%"),
        ('边界待复核', verdict_counts.get('boundary', 0), f"{verdict_counts.get('boundary',0)/total*100:.1f}%"),
        ('证据不足', verdict_counts.get('evidence', 0), f"{verdict_counts.get('evidence',0)/total*100:.1f}%"),
        ('未命中', verdict_counts.get('miss', 0), f"{verdict_counts.get('miss',0)/total*100:.1f}%"),
        ('不适用', verdict_counts.get('na', 0), f"{verdict_counts.get('na',0)/total*100:.1f}%"),
        ('同判案件', n_same, '适用格判定结论完全一致（CS-01/04/06/08/09）'),
        ('异判案件', n_diff, '存在两种及以上判定结论'),
    ]
    for p in PLATFORMS:
        rows.append((f'{PLATFORMS[p]}命中格数', plat_hits[p], f"占比{plat_hits[p]/total*100:.1f}%"))
    rows += [
        ('天猫扣分合计', sum(points_of(cell_result(cid, 'TM')['disp']) for cid in [c[0] for c in CASES]), '分'),
        ('京东扣分合计', sum(points_of(cell_result(cid, 'JD')['disp']) for cid in [c[0] for c in CASES]), '分'),
        ('抖音扣分合计', sum(points_of(cell_result(cid, 'DY')['disp']) for cid in [c[0] for c in CASES]), '分'),
        ('小程序保证金冻结', sum(1 for cid in [c[0] for c in CASES] if cell_result(cid, 'WX')['verdict'] == 'hit' and '冻结保证金' in cell_result(cid, 'WX')['disp']), '案'),
        ('证据不足补证案', sum(1 for cid, p, x in all_cells() if x['verdict'] == 'evidence'), '格'),
        ('边界人工复核案', sum(1 for cid, p, x in all_cells() if x['verdict'] == 'boundary'), '格'),
    ]
    write_table(ws, 'Sheet5 判定统计汇总（分母48格/12案）', ['指标', '数值', '说明/占比'], rows, [24, 12, 60])

    ws = wb.create_sheet('口径说明')
    rows = [(r[0], r[1], r[2], r[3]) for r in RA_RULES]
    write_table(ws, 'Sheet6 判定口径RA-01~12与边界判例', ['口径编号', '口径名称', '判定规则', '输出/阈值'], rows, [10, 14, 100, 12])
    for i, (name, desc) in enumerate(BOUNDARY[:5], 1):
        ws.cell(row=len(rows) + 5 + i, column=1, value=f'边界判例{i}')
        ws.cell(row=len(rows) + 5 + i, column=2, value=name)
        ws.cell(row=len(rows) + 5 + i, column=3, value=desc)
    wrap_all(ws, min_row=len(rows) + 6)
    save_wb(wb, os.path.join(DEL, '跨平台处置规则适配对照表.xlsx'))


def write_stats():
    verdict_counts = {}
    plat_hits = {p: 0 for p in PLATFORMS}
    plat_pts = {p: 0 for p in PLATFORMS}
    plat_appeal = {p: {'ok': 0, 'no': 0} for p in PLATFORMS}
    rule_usage = {}
    for cid, plat, x in all_cells():
        verdict_counts[x['verdict']] = verdict_counts.get(x['verdict'], 0) + 1
        if x['verdict'] == 'hit':
            plat_hits[plat] += 1
            plat_pts[plat] += points_of(x['disp'])
            rule_usage[x['rule']] = rule_usage.get(x['rule'], 0) + 1
            if '不受理' in x['appeal'] or '无（' in x['appeal']:
                plat_appeal[plat]['no'] += 1
            else:
                plat_appeal[plat]['ok'] += 1
    total = len(CASES) * len(PLATFORMS)
    same_diff = []
    for c in CASES:
        cid = c[0]
        vs = [cell_result(cid, p)['verdict'] for p in PLATFORMS]
        same_diff.append({'case': cid, 'result': '同判' if len(set(vs)) == 1 else '异判',
                          'verdicts': dict(zip(PLATFORMS, vs))})
    n_same = sum(1 for s in same_diff if s['result'] == '同判')
    n_diff = sum(1 for s in same_diff if s['result'] == '异判')
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby天猫/京东/抖音/微信小程序四端跨平台规则库差异适配——同案异判映射（批次PA-2025-1108）',
        'batch': BATCH,
        'base_date': BASE_DATE.isoformat(),
        'rule_snapshot': SNAP_DATE,
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705055873123946280 ability文本4个条目去除旧后缀[3/6]，pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'matrix': {
            'cases': len(CASES), 'platforms': len(PLATFORMS), 'cells': total,
            'verdict_distribution': verdict_counts,
            'same_cases': [s['case'] for s in same_diff if s['result'] == '同判'],
            'diff_cases': [s['case'] for s in same_diff if s['result'] == '异判'],
            'n_same': n_same, 'n_diff': n_diff,
            'per_case': same_diff,
        },
        'platforms': {
            p: {'name': PLATFORMS[p], 'hit_cells': plat_hits[p],
                'points_total': plat_pts[p],
                'appeal_ok': plat_appeal[p]['ok'], 'appeal_no': plat_appeal[p]['no'],
                'hit_share': round(plat_hits[p] / total * 100, 1)} for p in PLATFORMS
        },
        'rule_usage': dict(sorted(rule_usage.items())),
        'history': HISTORY,
        'disposals': {
            f'{cid}-{plat}': cell_result(cid, plat)['disp']
            for cid, plat, x in all_cells() if x['verdict'] == 'hit'
        },
        'evidence_gaps': [{'case': cid, 'plat': plat, 'rule': x['rule']}
                          for cid, plat, x in all_cells() if x['verdict'] == 'evidence'],
        'boundary_reviews': [{'case': cid, 'plat': plat, 'rule': x['rule']}
                             for cid, plat, x in all_cells() if x['verdict'] == 'boundary'],
        'equations': {
            'cells': f'{len(CASES)}案×{len(PLATFORMS)}端={total}格',
            'verdicts': '36命中+5边界+2证据不足+2未命中+3不适用=48',
            'same_diff': f'同判{n_same}案（CS-01/04/06/08/09）+异判{n_diff}案=12案',
            'points': 'TM74=12+12+8+8+8+6+6+8+6+8+8；JD34=10+4+4+2+8+4+2；DY74=8+10+12+12+4+4+4+10+10',
            'count': '计次=历史次数+本批次同类合并计1次（仅命中格计次）',
        },
        'boundary_cases': [
            'na与miss区分：CS-11小程序H5收银台在天猫/京东/抖音记不适用（载体不存在），CS-03京东/小程序记未命中（规则不构成违规）',
            '报告时效四端口径不同：天猫≤6个月/京东≤12个月/抖音看备案/小程序备案制无时效',
            '同批次同类合并计1次：天猫CS-01+CS-02虚假宣传合并计次→累计3次判L3清退扣12分',
            'JD-03价格与价保按情节定档不按次数升级；DY-02等恒定档位规则不随次数变化',
            'CS-08虚假倒计时情节较重上调：天猫L2扣6/京东扣4分下架活动页/抖音D1扣4下架活动页/小程序联动WX-01冻结10%',
            'TM-05诱导好评申诉终裁不受理；WX-04整改通知制无申诉',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    cells = list(all_cells())
    assert len(cells) == 48, len(cells)
    vc = {}
    for _, _, x in cells:
        vc[x['verdict']] = vc.get(x['verdict'], 0) + 1
    assert vc == {'hit': 36, 'boundary': 5, 'evidence': 2, 'miss': 2, 'na': 3}, vc
    ph = {p: sum(1 for _, pp, x in cells if pp == p and x['verdict'] == 'hit') for p in PLATFORMS}
    assert ph == {'TM': 11, 'JD': 7, 'DY': 10, 'WX': 8}, ph
    # 关键判定点
    assert CELLS['CS-03']['JD'][1] == 'miss' and CELLS['CS-03']['WX'][1] == 'miss'
    assert CELLS['CS-03']['DY'][1] == 'evidence' and CELLS['CS-03']['TM'][1] == 'hit'
    assert CELLS['CS-07']['DY'][0] == 'DY-06' and CELLS['CS-07']['WX'][1] == 'boundary'
    assert CELLS['CS-08']['WX'][0] == 'WX-01' and CELLS['CS-08']['TM'][2] is True
    assert CELLS['CS-11']['TM'][1] == 'na' and CELLS['CS-11']['WX'][1] == 'hit'
    assert CELLS['CS-10']['WX'][0] == 'WX-01' and CELLS['CS-10']['JD'][1] == 'evidence'
    # 处置定级关键值
    assert cell_result('CS-01', 'TM')['disp'] == 'L3清退扣12分'   # 历史2+本批1=3次
    assert cell_result('CS-02', 'TM')['disp'] == 'L3清退扣12分'
    assert cell_result('CS-01', 'JD')['disp'] == 'J2下架扣10分'   # 历史1+1=2次
    assert cell_result('CS-01', 'DY')['disp'] == 'D2扣8分下架'     # 历史1+1=2次
    assert cell_result('CS-07', 'DY')['disp'] == 'D1扣4分+限流'    # 历史0+1=1次
    assert cell_result('CS-01', 'WX')['disp'] == '下架链接+冻结保证金10%'  # 首次
    assert cell_result('CS-08', 'TM')['disp'] == 'L2下架扣6分'     # 情节较重
    assert cell_result('CS-08', 'JD')['disp'] == '扣4分+下架活动页'
    assert cell_result('CS-08', 'DY')['disp'] == 'D1扣4分+下架活动页'
    assert cell_result('CS-08', 'WX')['disp'] == '下架链接+冻结保证金10%'  # 联动WX-01
    assert cell_result('CS-06', 'TM')['disp'] == 'L1警告'
    # 扣分合计
    pts = {p: sum(points_of(cell_result(cid, p)['disp']) for cid in [c[0] for c in CASES]) for p in PLATFORMS}
    assert pts['TM'] == 74 and pts['JD'] == 34 and pts['DY'] == 74 and pts['WX'] == 0, pts
    # 同判/异判
    sd = []
    for c in CASES:
        cid = c[0]
        vs = [cell_result(cid, p)['verdict'] for p in PLATFORMS]
        sd.append('同判' if len(set(vs)) == 1 else '异判')
    assert sd.count('同判') == 5 and sd.count('异判') == 7, sd
    # 申诉统计
    tm_no = sum(1 for cid in [c[0] for c in CASES] if cell_result(cid, 'TM')['verdict'] == 'hit'
                and '不受理' in cell_result(cid, 'TM')['appeal'])
    wx_no = sum(1 for cid in [c[0] for c in CASES] if cell_result(cid, 'WX')['verdict'] == 'hit'
                and '无（' in cell_result(cid, 'WX')['appeal'])
    assert tm_no == 1 and wx_no == 1, (tm_no, wx_no)
    # 规则使用计数
    ru = {}
    for cid, plat, x in cells:
        if x['verdict'] == 'hit':
            ru[x['rule']] = ru.get(x['rule'], 0) + 1
    assert ru['TM-01'] == 2 and ru['TM-02'] == 3 and ru['TM-03'] == 2 and ru['TM-04'] == 2
    assert ru['TM-05'] == 1 and ru['TM-06'] == 1
    assert ru['JD-01'] == 1 and ru['JD-03'] == 2 and ru['JD-04'] == 2 and ru['JD-05'] == 1 and ru['JD-06'] == 1
    assert ru['DY-01'] == 1 and ru['DY-02'] == 3 and ru['DY-03'] == 1 and ru['DY-04'] == 2
    assert ru['DY-05'] == 2 and ru['DY-06'] == 1
    assert ru['WX-01'] == 3 and ru['WX-02'] == 2 and ru['WX-03'] == 2 and ru['WX-04'] == 1
    print(f'validate OK: 48格 hit{vc["hit"]}/boundary{vc["boundary"]}/evidence{vc["evidence"]}/'
          f'miss{vc["miss"]}/na{vc["na"]} 同判{sd.count("同判")}异判{sd.count("异判")} '
          f'扣分TM{pts["TM"]}/JD{pts["JD"]}/DY{pts["DY"]}')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'done tid={TID} cases={len(CASES)} cells={len(CASES)*len(PLATFORMS)} rules={len(RULES)}')


if __name__ == '__main__':
    main()
