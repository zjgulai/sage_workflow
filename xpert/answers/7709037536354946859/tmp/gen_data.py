#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037536354946859 记录客户服务过程（P2 meta_hit=false）
# 场景：棉朵BloomBaby客服中心双12后服务工单结构化记录专项。12通多轮会话，
# 完成客户诉求/情绪/承诺/待办提取、工单字段结构化、质检标注与敏感信息脱敏。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import re
import sys
import datetime as dt
from collections import Counter

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BASE_DATE = dt.date(2025, 12, 15)


def ts(hms):
    return dt.datetime.strptime('2025-12-15 ' + hms, '%Y-%m-%d %H:%M:%S')


def turn(speaker, hms, text):
    return {'speaker': speaker, 'time': ts(hms), 'text': text}


# ============================================================
# 主数据：12通多轮会话。每通6轮，客户/客服交替。
# ============================================================
SESSIONS = [
    {
        'sid': 'DIA-01', 'channel': '天猫', 'member': '普通会员', 'account': 'tm_hemo_01',
        'scenario': '纸尿裤尺码换货', 'sku': 'NB-DB01', 'category': '售后服务', 'subcategory': '退换货',
        'priority': 'P2', 'linked_doc': 'TM202512080001', 'link_status': '电商订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-AFTERSALE', 'status': '待执行',
        'appeal': '将未拆封的NB-DB01纸尿裤日用NB换为更大尺码', 'secondary': '希望尽快确认换货审核进度',
        'emotion_i': '焦虑', 'intensity_i': '中', 'emotion_f': '平稳', 'intensity_f': '低',
        'emotion_evidence': '“买小了”“麻烦尽快”→“好的，那我等进度”',
        'summary': '客户因宝宝体重增长申请纸尿裤换码，商品未拆封，客服核验订单后登记换货并约定反馈时限。',
        'qc_items': [],
        'turns': [
            turn('客户', '09:00:00', '你好，我12月8日买的纸尿裤日用NB，订单 tm 20251208 0001，买小了，宝宝9斤了，想换NB+。手机13812345678，麻烦尽快。'),
            turn('客服', '09:00:18', '您好，我是棉朵客服小棉。理解您担心尺码不合适，我先核验订单。请问商品内包装是否未拆封？'),
            turn('客户', '09:01:04', '没拆封，只拆了外层快递袋。'),
            turn('客服', '09:01:36', '符合未拆封换货条件。我会在今天18:00前提交换货售后单，并在提交后2小时内反馈审核进度。请提供取件地址。'),
            turn('客户', '09:02:10', '好的，那我等进度。取件地址是浙江省杭州市西湖区文三路127号紫金庭园3幢2单元502室。'),
            turn('客服', '09:02:42', '已登记，地址在系统内按脱敏格式展示。换货单提交后会同步售后编号，请您保持商品及配件完整。'),
        ],
        'promises': [
            ('客服', '2025-12-15 18:00前提交换货售后单', '2025-12-15 18:00', '合规', 'T4'),
            ('客服', '售后单提交后2小时内反馈审核进度', '提交后2小时', '合规', 'T4'),
        ],
        'todos': [
            ('客服', '创建换货单并回传售后编号', '2025-12-15 18:00', '待执行', 'T4'),
            ('客户', '保持商品及配件未拆封待取件', '取件前', '待执行', 'T6'),
        ],
    },
    {
        'sid': 'DIA-02', 'channel': '京东', 'member': '普通会员', 'account': 'jd_chenqi',
        'scenario': '安全座椅安装指导', 'sku': 'CS-200', 'category': '售后服务', 'subcategory': '使用指导',
        'priority': 'P3', 'linked_doc': 'JD202511280002', 'link_status': '电商订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-TECH-SUPPORT', 'status': '待执行',
        'appeal': '确认CS-200提篮式安全座椅在2019款CR-V上的安装方式与保修期', 'secondary': '获取安装视频和保修说明',
        'emotion_i': '困惑', 'intensity_i': '低', 'emotion_f': '放心', 'intensity_f': '低',
        'emotion_evidence': '“不太会装”→“明白了，谢谢”',
        'summary': '客户咨询安全座椅ISOFIX安装与保修期，客服提供安装要点并承诺发送视频和保修说明。',
        'qc_items': ['QC-06'],
        'turns': [
            turn('客户', '09:20:00', '我买了CS-200安全座椅，车是2019款CR-V，不太会装。还想确认保修期多久。'),
            turn('客服', '09:20:25', '您好，我是棉朵客服小京。CS-200支持ISOFIX接口安装，整车保修2年。安装视频和保修说明我会在30分钟内发给您。'),
            turn('客户', '09:21:10', '这款车后排是不是有ISOFIX接口？'),
            turn('客服', '09:21:55', '2019款CR-V后排两侧通常配有ISOFIX锚点。安装时请听到卡扣锁定声，并确认座椅左右晃动不超过2.5厘米。'),
            turn('客户', '09:22:30', '明白了，谢谢。'),
            turn('客服', '09:22:55', '不客气。'),
        ],
        'promises': [
            ('客服', '30分钟内发送CS-200安装视频与保修说明', '2025-12-15 09:50', '合规', 'T2'),
        ],
        'todos': [
            ('客服', '发送安装视频与保修说明', '2025-12-15 09:50', '待执行', 'T2'),
            ('客户', '核对车辆后排ISOFIX锚点并按视频安装', '安装前', '待执行', 'T4'),
        ],
    },
    {
        'sid': 'DIA-03', 'channel': '抖音', 'member': '普通会员', 'account': 'dy_liangzi',
        'scenario': '双12订单发货延迟', 'sku': 'FM-02', 'category': '物流配送', 'subcategory': '发货延迟',
        'priority': 'P1', 'linked_doc': 'DY202512110003', 'link_status': '电商订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-LOGI-URGENT', 'status': '待执行',
        'appeal': '核查双12订单超过48小时未发货原因并给出发货或退款方案', 'secondary': '要求明确反馈时点',
        'emotion_i': '愤怒', 'intensity_i': '高', 'emotion_f': '接受', 'intensity_f': '中',
        'emotion_evidence': '“再不发我就退款投诉”→“那我等到3点”',
        'summary': '客户因辅食料理机订单超过48小时未发货而愤怒，客服登记仓配核查并承诺15:00前反馈。',
        'qc_items': [],
        'turns': [
            turn('客户', '10:00:00', '11号下单到现在48小时还不发货，订单dy202512110003，再不发我就退款投诉！手机13798765432。'),
            turn('客服', '10:00:55', '您好，非常抱歉让您久等，我是棉朵客服小音。订单已定位到双12仓配批次，我马上核查未发货原因。'),
            turn('客户', '10:01:30', '到底什么时候能给我准确结果？'),
            turn('客服', '10:04:00', '我已升级仓配值班组。今天15:00前反馈核查结果；如确认缺货，会同时给出退款或替代发货方案。'),
            turn('客户', '10:04:35', '那我等到3点。'),
            turn('客服', '10:05:05', '已为您登记催办和反馈时限，15:00前无论是否有结果都会主动回复。'),
        ],
        'promises': [
            ('客服', '2025-12-15 15:00前反馈仓库核查结果', '2025-12-15 15:00', '合规', 'T4'),
        ],
        'todos': [
            ('客服', '升级仓配值班组核查未发货原因', '2025-12-15 15:00', '待执行', 'T4'),
            ('客户', '收到核查结果后选择继续等待、替代发货或退款', '反馈后', '待执行', 'T5'),
        ],
    },
    {
        'sid': 'DIA-04', 'channel': '小程序', 'member': '普通会员', 'account': 'xc_moli',
        'scenario': '奶瓶破损退款', 'sku': 'BF-150', 'category': '售后服务', 'subcategory': '破损退款',
        'priority': 'P1', 'linked_doc': 'XC202512130004', 'link_status': '电商订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-AFTERSALE-URGENT', 'status': '待执行',
        'appeal': '申请破损BF-150奶瓶退款并确认是否需要寄回', 'secondary': '担心破损奶瓶划伤宝宝，希望当天到账',
        'emotion_i': '恐慌', 'intensity_i': '高', 'emotion_f': '不满', 'intensity_f': '中',
        'emotion_evidence': '“担心划伤宝宝”→“你确定吗？”',
        'summary': '客户收到破损奶瓶要求退款，客服承诺当天到账但未按口径说明审核时限，属于绝对化承诺。',
        'qc_items': ['QC-03', 'QC-04'],
        'turns': [
            turn('客户', '10:30:00', '刚收到BF-150奶瓶，瓶身裂了，订单XC202512130004。我担心划伤宝宝，要求今天退款。身份证330102199012345678是开票信息，电话13655551234。'),
            turn('客服', '10:30:20', '您好，我是棉朵客服小程。很抱歉让您担心了。请先不要使用该奶瓶，并上传破损照片，我会按售后加急队列在30分钟内提交退款审核单。'),
            turn('客户', '10:31:00', '照片已经上传了。奶瓶还要寄回吗？'),
            turn('客服', '10:33:40', '不用寄回。今天一定退款到账，您放心。'),
            turn('客户', '10:34:10', '你确定吗？'),
            turn('客服', '10:36:30', '确定的，我已记录退款诉求。'),
        ],
        'promises': [
            ('客服', '30分钟内提交退款审核单', '2025-12-15 11:00', '合规', 'T2'),
            ('客服', '承诺2025-12-15当天退款到账', '2025-12-15当天', '违规：绝对化/超权限承诺', 'T4/T6'),
        ],
        'todos': [
            ('客户', '上传奶瓶破损照片', '立即', '已完成', 'T3'),
            ('客服', '提交退款审核单并按审核结果退款', '2025-12-15 11:00', '待执行', 'T2'),
        ],
    },
    {
        'sid': 'DIA-05', 'channel': '天猫', 'member': '普通会员', 'account': 'tm_qinbao',
        'scenario': '安全座椅卡扣开裂', 'sku': 'CS-200', 'category': '投诉建议', 'subcategory': '商品安全',
        'priority': 'P0', 'linked_doc': 'TM202511300005', 'link_status': '电商订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-SAFETY-EMERGENCY', 'status': '待执行',
        'appeal': '报告CS-200安全座椅卡扣开裂并要求立即处理', 'secondary': '要求商品安全专员回电并取回问题批次',
        'emotion_i': '恐慌', 'intensity_i': '高', 'emotion_f': '安心', 'intensity_f': '低',
        'emotion_evidence': '“差点弹开”“准备投诉曝光”→“那我先停用等专员电话”',
        'summary': '客户报告安全座椅卡扣开裂且有曝光风险，客服立即要求停用并升级商品安全应急队列。',
        'qc_items': [],
        'turns': [
            turn('客户', '11:00:00', 'CS-200卡扣裂开，刚才给宝宝扣的时候差点弹开，幸好没受伤。订单TM202511300005。我已经准备投诉曝光，今天必须给说法！'),
            turn('客服', '11:00:12', '您好，我是棉朵客服小棉。非常抱歉让您受到惊吓。请立即停止使用该座椅，我现在按商品安全应急流程处理。'),
            turn('客户', '11:00:45', '你们多久联系我？'),
            turn('客服', '11:01:20', '商品安全专员会在30分钟内电话联系您。请提供卡扣照片、批次号和取回地址。'),
            turn('客户', '11:02:00', '那我先停用等专员电话。地址是江苏省南京市鼓楼区中山北路88号金鼎湾花园6栋1801室，电话13911112222。照片马上发。'),
            turn('客服', '11:02:35', '已登记并脱敏保存。请保持座椅停用，专员将在30分钟内联系并安排问题批次取回。'),
        ],
        'promises': [
            ('客服', '30分钟内商品安全专员电话联系', '2025-12-15 11:31', '合规', 'T4'),
            ('客服', '当日安排问题批次取回', '2025-12-15当日', '合规', 'T6'),
        ],
        'todos': [
            ('客户', '立即停止使用座椅并上传卡扣照片与批次号', '立即', '待执行', 'T6'),
            ('客服/专员', '商品安全专员联系客户并安排问题批次取回', '2025-12-15 11:31', '待执行', 'T4'),
        ],
    },
    {
        'sid': 'DIA-06', 'channel': '京东', 'member': '普通会员', 'account': 'jd_douma',
        'scenario': '积木少件补发', 'sku': 'TK-100', 'category': '售后服务', 'subcategory': '少件补发',
        'priority': 'P2', 'linked_doc': '待人工复核', 'link_status': '人工复核',
        'manual': True, 'manual_reason': '客户尾号表述含“好像”，且同一账户有两笔TK-100候选订单', 'route': 'Q-AFTERSALE', 'status': '待人工复核',
        'appeal': '核查TK-100早教积木缺少12块并补发配件', 'secondary': '需先在两笔同SKU订单中确认关联订单',
        'emotion_i': '失望', 'intensity_i': '中', 'emotion_f': '平稳', 'intensity_f': '低',
        'emotion_evidence': '“少了12块”→“那先帮我核实吧”',
        'summary': '客户反馈积木少件但订单指向不明确，客服未擅自定单，按重复SKU订单触发人工复核。',
        'qc_items': [],
        'turns': [
            turn('客户', '11:30:00', '我给宝宝买的TK-100早教积木少了12块，订单尾号好像5006。可我两个订单都有积木，你帮我看下。电话13566667777。'),
            turn('客服', '11:30:27', '您好，我是棉朵客服小京。少了配件确实会让人失望。少件问题可以补发，但我需要先准确核对订单，避免登记到错误订单。'),
            turn('客户', '11:31:10', '可能是JD202512095006，你查一下。'),
            turn('客服', '11:31:50', '该账户下确实有两笔TK-100候选订单，且您对尾号表述不完全确定。我会提交人工订单复核，不擅自关联。'),
            turn('客户', '11:32:20', '那先帮我核实吧，什么时候能补？'),
            turn('客服', '11:32:55', '人工确认订单后24小时内补发缺失积木。您可以补充订单截图，复核结果会在2小时内反馈。'),
        ],
        'promises': [
            ('客服', '订单确认后24小时内补发缺失积木', '订单确认后24小时', '合规', 'T6'),
        ],
        'todos': [
            ('客服', '提交人工订单复核并反馈候选订单核实结果', '2025-12-15 13:32', '待执行', 'T4'),
            ('客户', '补充订单截图或确认正确尾号', '2025-12-15 13:32', '待执行', 'T6'),
        ],
    },
    {
        'sid': 'DIA-07', 'channel': '小程序', 'member': '普通会员', 'account': 'xc_yanyan',
        'scenario': '未发货订单修改地址', 'sku': 'CM-90', 'category': '订单服务', 'subcategory': '修改地址',
        'priority': 'P2', 'linked_doc': 'XC202512140007', 'link_status': '电商订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-ORDER', 'status': '待执行',
        'appeal': '将未发货订单收货地址修改为新地址', 'secondary': '确认仓库是否已接收修改',
        'emotion_i': '着急', 'intensity_i': '中', 'emotion_f': '安心', 'intensity_f': '低',
        'emotion_evidence': '“还没发货”→“好，那我等确认”',
        'summary': '客户要求修改未发货床垫订单地址，客服完成身份与订单状态核验后登记修改并约定仓库确认时限。',
        'qc_items': [],
        'turns': [
            turn('客户', '13:00:00', '订单 xc 20251214 0007 还没发货，帮我把地址改成四川省成都市武侯区天府三街218号峰汇中心2栋1203室。身份证510107198809092349给你验证，电话13688889999。'),
            turn('客服', '13:00:22', '您好，我是棉朵客服小程序值班。理解您着急改地址。订单显示未出库，可以申请改址。我会按系统脱敏口径记录，不展示完整证件号和详细地址。'),
            turn('客户', '13:01:05', '那能改成功吗？'),
            turn('客服', '13:01:36', '我会在10分钟内提交地址修改，仓库今天18:00前确认。若仓库已截单，我会同步替代方案。'),
            turn('客户', '13:02:05', '好，那我等确认。'),
            turn('客服', '13:02:30', '已为您登记，修改结果会通过小程序服务通知发送。'),
        ],
        'promises': [
            ('客服', '10分钟内提交地址修改', '2025-12-15 13:11', '合规', 'T4'),
            ('客服', '2025-12-15 18:00前反馈仓库确认结果', '2025-12-15 18:00', '合规', 'T4'),
        ],
        'todos': [
            ('客服', '提交地址修改申请', '2025-12-15 13:11', '待执行', 'T4'),
            ('仓库', '确认新地址并回传修改结果', '2025-12-15 18:00', '待执行', 'T4'),
        ],
    },
    {
        'sid': 'DIA-08', 'channel': '抖音', 'member': '普通会员', 'account': 'dy_xinma',
        'scenario': '洗护成分咨询', 'sku': 'BS-300', 'category': '售前咨询', 'subcategory': '成分与适用性',
        'priority': 'P3', 'linked_doc': '无需关联', 'link_status': '无需订单',
        'manual': False, 'manual_reason': '', 'route': 'Q-PRESALE', 'status': '已答复待确认',
        'appeal': '确认BS-300二类婴儿洗发沐浴是否适合敏感肌宝宝及主要成分', 'secondary': '获取成分表与检测报告链接',
        'emotion_i': '担忧', 'intensity_i': '低', 'emotion_f': '放心', 'intensity_f': '低',
        'emotion_evidence': '“敏感肌宝宝能不能用”→“好的，我先试用”',
        'summary': '客户咨询洗护成分和敏感肌适用性，客服按事实口径说明并避免医疗化保证。',
        'qc_items': [],
        'turns': [
            turn('客户', '13:20:00', 'BS-300婴儿洗发沐浴敏感肌宝宝能不能用？主要成分是什么？'),
            turn('客服', '13:20:18', '您好，我是棉朵客服小音。BS-300为婴幼儿洗护配方，不含皂基和酒精。敏感肌宝宝建议先做局部试用，我不能替代医生作过敏保证。'),
            turn('客户', '13:21:00', '可以每天洗吗？会不会刺激眼睛？'),
            turn('客服', '13:21:35', '可按日常洗护频率使用，采用温和配方，但仍应避免直接接触眼睛。10分钟内我发送完整成分表和检测报告链接。'),
            turn('客户', '13:22:05', '好的，我先试用。'),
            turn('客服', '13:22:30', '成分表和报告链接已发送。使用前请先在手臂内侧小面积试用并观察24小时。'),
        ],
        'promises': [
            ('客服', '10分钟内发送成分表与检测报告链接', '2025-12-15 13:31', '合规', 'T4'),
        ],
        'todos': [
            ('客服', '发送BS-300成分表与检测报告链接', '2025-12-15 13:31', '已完成', 'T6'),
            ('客户', '小面积试用并观察24小时', '首次使用前', '待执行', 'T6'),
        ],
    },
    {
        'sid': 'DIA-09', 'channel': '天猫', 'member': '黑金VIP', 'account': 'tm_vipzhou',
        'scenario': 'VIP湿巾漏液质量投诉', 'sku': 'FW-80', 'category': '投诉建议', 'subcategory': '商品质量',
        'priority': 'P1', 'linked_doc': 'TM202512050009', 'link_status': '电商订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-VIP-QUALITY', 'status': '待执行',
        'appeal': '投诉FW-80湿巾重复漏液并要求质量解释与补偿', 'secondary': '要求VIP通道介入并防止再次漏液',
        'emotion_i': '愤怒', 'intensity_i': '高', 'emotion_f': '不满', 'intensity_f': '中',
        'emotion_evidence': '“第二包漏液”“发小红书曝光”→“先给我结果再说”',
        'summary': '黑金VIP反馈湿巾重复漏液并有曝光风险，客服承诺反馈但未按规则升级VIP与质量双线队列。',
        'qc_items': ['QC-05'],
        'turns': [
            turn('客户', '14:00:00', 'FW-80湿巾这已经是第二包漏液，订单TM202512050009。我是黑金VIP，再不解决我就发小红书曝光。手机13899990000。'),
            turn('客服', '14:00:26', '您好，我是棉朵客服小棉。很抱歉重复出现问题。请先保留漏液包装和批次号，我核对订单后给您处理。'),
            turn('客户', '14:01:10', '批次号是FW-2511-A。你直接说怎么赔。'),
            turn('客服', '14:03:20', '可以申请退货退款或补发，也可以给您申请优惠券。24小时内给您最终方案。'),
            turn('客户', '14:03:50', '我不满意，先给我结果再说，别再拖。'),
            turn('客服', '14:04:20', '我会在2小时内反馈质量核查进展，24小时内给出退换或补偿方案。'),
        ],
        'promises': [
            ('客服', '2小时内反馈质量核查进展', '2025-12-15 16:04', '合规', 'T6'),
            ('客服', '24小时内给出退换或补偿方案', '2025-12-16 14:04', '合规', 'T6'),
        ],
        'todos': [
            ('客户', '保留漏液湿巾、包装与批次号FW-2511-A', '处理完成前', '待执行', 'T2'),
            ('客服', '提交质量投诉并同步VIP专属队列给出方案', '2025-12-16 14:04', '待执行', 'T6'),
        ],
    },
    {
        'sid': 'DIA-10', 'channel': '京东', 'member': '普通会员', 'account': 'jd_douzi',
        'scenario': '无订单号查询物流', 'sku': 'SC-250', 'category': '订单服务', 'subcategory': '订单查询',
        'priority': 'P2', 'linked_doc': '待人工复核', 'link_status': '人工复核',
        'manual': True, 'manual_reason': '客户未提供完整订单号，同账户存在两笔SC-250候选订单且状态不同', 'route': 'Q-ORDER', 'status': '待人工复核',
        'appeal': '查询SC-250吸管杯订单物流进度', 'secondary': '需先确认两笔候选订单中的目标订单',
        'emotion_i': '疑惑', 'intensity_i': '低', 'emotion_f': '理解', 'intensity_f': '低',
        'emotion_evidence': '“你们系统里有好几单”→“明白，别查错就行”',
        'summary': '客户无法提供完整订单号且账户存在多笔同SKU订单，客服触发人工复核而非猜测关联。',
        'qc_items': [],
        'turns': [
            turn('客户', '14:30:00', '我查下宝宝吸管杯到哪里了，手机号13600001111，账号昵称豆豆妈，你们系统里有好几单。'),
            turn('客服', '14:30:28', '您好，我是棉朵客服小京。为避免查错订单，请提供大概下单时间、渠道和商品。'),
            turn('客户', '14:30:55', 'SC-250吸管杯，12月10日左右在京东买的。'),
            turn('客服', '14:31:37', '我查到两笔SC-250候选订单，一笔在途、一笔已签收。不能在未核准前直接告知，避免泄露或报错他人订单。需要人工复核收货信息，30分钟内反馈结果。'),
            turn('客户', '14:32:00', '明白，别查错就行。'),
            turn('客服', '14:32:35', '已记录人工复核。请补充收货人姓氏或订单截图，核实后30分钟内反馈。'),
        ],
        'promises': [
            ('客服', '30分钟内反馈订单核实结果', '2025-12-15 15:01', '合规', 'T4'),
        ],
        'todos': [
            ('客服', '人工复核两笔SC-250候选订单', '2025-12-15 15:01', '待执行', 'T4'),
            ('客户', '补充收货人姓氏或订单截图', '2025-12-15 15:01', '待执行', 'T6'),
        ],
    },
    {
        'sid': 'DIA-11', 'channel': '小程序', 'member': '普通会员', 'account': 'xc_storelin',
        'scenario': '线下门店积分补录', 'sku': '门店综合', 'category': '会员与门店', 'subcategory': '积分补录',
        'priority': 'P3', 'linked_doc': 'ST202512010011', 'link_status': '门店小票核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-MEMBER-STORE', 'status': '待执行',
        'appeal': '补录2025-12-01上海体验店消费积分', 'secondary': '要求补录完成后短信通知',
        'emotion_i': '不满', 'intensity_i': '中', 'emotion_f': '接受', 'intensity_f': '低',
        'emotion_evidence': '“积分一直没到”→“可以，明天前处理好”',
        'summary': '客户反馈线下门店消费积分未到账，客服核验小票号后登记积分补录。',
        'qc_items': [],
        'turns': [
            turn('客户', '15:00:00', '12月1日上海体验店消费积分一直没到，会员手机13722223333，小票号ST202512010011。'),
            turn('客服', '15:00:34', '您好，我是棉朵客服小程。抱歉让您久等。我会按会员手机号和小票号核验门店流水。'),
            turn('客户', '15:00:55', '什么时候能补上？'),
            turn('客服', '15:01:31', '核验无误后24小时内补录积分，并通过短信通知您。'),
            turn('客户', '15:01:50', '可以，明天前处理好。'),
            turn('客服', '15:02:18', '已登记积分补录工单，补录结果会以短信通知。'),
        ],
        'promises': [
            ('客服', '核验无误后24小时内补录积分并短信通知', '2025-12-16 15:01', '合规', 'T4'),
        ],
        'todos': [
            ('客服', '核验门店小票并补录积分', '2025-12-16 15:01', '待执行', 'T4'),
            ('系统', '积分补录完成后发送短信通知', '补录完成后', '待执行', 'T4'),
        ],
    },
    {
        'sid': 'DIA-12', 'channel': 'Amazon EU', 'member': '跨境客户', 'account': 'amz_anna_meyer',
        'scenario': '跨境订单清关延迟', 'sku': 'BF-250', 'category': '物流配送', 'subcategory': '跨境清关',
        'priority': 'P1', 'linked_doc': 'AMZ11234567897654321', 'link_status': '跨境订单核验通过',
        'manual': False, 'manual_reason': '', 'route': 'Q-CROSS-BORDER', 'status': '待执行',
        'appeal': '核查BF-250跨境订单清关滞留原因并确认税费口径', 'secondary': '要求清关行在约定时点前反馈',
        'emotion_i': '焦虑', 'intensity_i': '中', 'emotion_f': '理解', 'intensity_f': '低',
        'emotion_evidence': '“held in customs since Dec 8”→“Thanks, I will wait for the update”',
        'summary': '跨境客户询问订单清关滞留与税费口径，客服说明DDP口径并承诺联系清关行反馈。',
        'qc_items': [],
        'turns': [
            turn('客户', '15:30:00', 'My BF-250 order AMZ-112-3456789-7654321 has been held in customs since Dec 8. Please tell me whether duties are included. My phone +49 151 23456789, email anna.meyer@example.com.'),
            turn('客服', '15:31:40', 'Hello, this is BloomBaby support. I am sorry for the customs delay. I will check the shipment and the duty term before giving you a commitment.'),
            turn('客户', '15:32:20', 'Is it DDP or do I need to pay extra duties?'),
            turn('客服', '15:33:20', 'This shipment is sold under DDP terms, so no extra import duty should be charged to you. I will ask the customs broker for a written update by 18:00 CET on 16 Dec 2025.'),
            turn('客户', '15:33:55', 'Thanks, I will wait for the update.'),
            turn('客服', '15:34:35', 'Your case is recorded. We will send the broker update to your masked contact channel and will not promise a customs release time in advance.'),
        ],
        'promises': [
            ('客服', '2025-12-16 18:00 CET前反馈清关行书面结果', '2025-12-16 18:00 CET', '合规', 'T4'),
        ],
        'todos': [
            ('客服', '联系清关行核查滞留原因并索取书面反馈', '2025-12-16 18:00 CET', '待执行', 'T4'),
            ('客户', '保持电话与邮箱可接收清关通知', '清关完成前', '待执行', 'T5'),
        ],
    },
]
assert len(SESSIONS) == 12
assert all(len(s['turns']) == 6 for s in SESSIONS)

TICKET = {s['sid']: 'TK20251215-%03d' % (i + 1) for i, s in enumerate(SESSIONS)}

# ============================================================
# 订单与凭证主数据（附件03，13份候选凭证）
# ============================================================
ORDERS = [
    ('TM202512080001', '电商订单', '天猫', 'tm_hemo_01', 'NB-DB01', '纸尿裤日用NB', 2, '¥129.80', '已签收', '2025-12-08 10:12', '2025-12-10签收', '未拆封可换货窗口内', 'DIA-01目标订单'),
    ('JD202511280002', '电商订单', '京东', 'jd_chenqi', 'CS-200', '提篮式安全座椅', 1, '¥699.00', '已签收', '2025-11-28 19:22', '2025-12-01签收', '整机保修2年至2027-11-29', 'DIA-02目标订单'),
    ('DY202512110003', '电商订单', '抖音', 'dy_liangzi', 'FM-02', '辅食料理机', 1, '¥329.00', '待发货', '2025-12-11 21:04', '超过48小时未发货', '双12仓配延迟批次', 'DIA-03目标订单'),
    ('XC202512130004', '电商订单', '小程序', 'xc_moli', 'BF-150', '防胀气奶瓶150ml', 1, '¥69.00', '已签收', '2025-12-13 12:18', '2025-12-15签收', '破损售后审核窗口内', 'DIA-04目标订单'),
    ('TM202511300005', '电商订单', '天猫', 'tm_qinbao', 'CS-200', '提篮式安全座椅', 1, '¥699.00', '已签收', '2025-11-30 20:31', '2025-12-03签收', '整机保修2年；批次CS-2511-B', 'DIA-05目标订单'),
    ('JD202512095006', '电商订单', '京东', 'jd_douma', 'TK-100', '早教积木100pcs', 1, '¥149.00', '已签收', '2025-12-09 09:15', '2025-12-12签收', '配件补发窗口内', 'DIA-06候选1，尾号5006'),
    ('JD202512100006', '电商订单', '京东', 'jd_douma', 'TK-100', '早教积木100pcs', 2, '¥298.00', '运输中', '2025-12-10 18:45', '干线运输中', '配件补发窗口内', 'DIA-06候选2，同SKU干扰'),
    ('XC202512140007', '电商订单', '小程序', 'xc_yanyan', 'CM-90', '护脊婴儿床垫90×190', 1, '¥499.00', '待发货', '2025-12-14 22:02', '未出库', '发货前可改址', 'DIA-07目标订单'),
    ('TM202512050009', '电商订单', '天猫', 'tm_vipzhou', 'FW-80', '婴儿湿巾80抽', 6, '¥159.00', '已签收', '2025-12-05 11:28', '2025-12-08签收', '质量投诉窗口内；批次FW-2511-A', 'DIA-09目标订单'),
    ('JD202512100010', '电商订单', '京东', 'jd_douzi', 'SC-250', '吸管杯250ml', 1, '¥79.00', '运输中', '2025-12-10 13:04', '杭州转运中心在途', '物流可查询', 'DIA-10候选1'),
    ('JD202512050010', '电商订单', '京东', 'jd_douzi', 'SC-250', '吸管杯250ml', 2, '¥158.00', '已签收', '2025-12-05 16:36', '2025-12-09签收', '物流已闭环', 'DIA-10候选2'),
    ('ST202512010011', '门店小票', '上海体验店', 'xc_storelin', '门店综合', '门店综合消费', 1, '¥268.00', '已完成', '2025-12-01 15:44', '门店收银完成', '应积268分，尚未入账', 'DIA-11目标凭证'),
    ('AMZ11234567897654321', '跨境订单', 'Amazon EU', 'amz_anna_meyer', 'BF-250', '防胀气奶瓶250ml', 2, '€31.80', '清关中', '2025-12-06 08:40', '2025-12-08起清关滞留', 'DDP税费已含', 'DIA-12目标订单；原文连字符归一'),
]
assert len(ORDERS) == 13

# ============================================================
# 计算：响应及时性
# ============================================================
def first_target(sess):
    if sess['member'] == '黑金VIP':
        return 20
    if sess['channel'] == 'Amazon EU':
        return 120
    return 30


def process_target(sess):
    return 240 if sess['channel'] == 'Amazon EU' else 120


def response_metrics(sess):
    rows = sess['turns']
    lat = []
    for i, row in enumerate(rows):
        if row['speaker'] != '客户':
            continue
        if i + 1 < len(rows) and rows[i + 1]['speaker'] == '客服':
            lat.append((i + 1, int((rows[i + 1]['time'] - row['time']).total_seconds())))
    first = lat[0][1]
    target = first_target(sess)
    pt = process_target(sess)
    proc = lat[1:]
    proc_timeout = [x for x in proc if x[1] > pt]
    first_timeout = first > target
    if len(proc_timeout) >= 2:
        status = '严重超时'
    elif first_timeout or len(proc_timeout) == 1:
        status = '轻微超时'
    else:
        status = '及时'
    return {
        'first': first, 'first_target': target, 'first_timeout': first_timeout,
        'process_timeout_n': len(proc_timeout), 'process_timeout_turns': ['T%d' % x[0] for x in proc_timeout],
        'process_target': pt, 'status': status, 'latencies': lat,
    }


for s in SESSIONS:
    s['rt'] = response_metrics(s)

time_status_count = Counter(s['rt']['status'] for s in SESSIONS)
first_timeout_sessions = [s['sid'] for s in SESSIONS if s['rt']['first_timeout']]
process_timeout_events = sum(s['rt']['process_timeout_n'] for s in SESSIONS)

# ============================================================
# 计算：质检扣分。合规扣分与时效扣分分开记录。
# ============================================================
QC_DEDUCT = {'QC-01': 5, 'QC-02': 10, 'QC-03': 15, 'QC-04': 10, 'QC-05': 15, 'QC-06': 5}
TIME_DEDUCT = {'及时': 0, '轻微超时': 5, '严重超时': 10}


def grade(score):
    if score >= 90:
        return 'A'
    if score >= 80:
        return 'B'
    if score >= 70:
        return 'C'
    return 'D'


for s in SESSIONS:
    comp_deduct = sum(QC_DEDUCT[x] for x in s['qc_items'])
    time_deduct = TIME_DEDUCT[s['rt']['status']]
    score = 100 - comp_deduct - time_deduct
    s['qc'] = {
        'comp_deduct': comp_deduct, 'time_deduct': time_deduct,
        'score': score, 'grade': grade(score),
    }

qc_grade_count = Counter(s['qc']['grade'] for s in SESSIONS)
qc_item_instances = sum(len(s['qc_items']) for s in SESSIONS)
qc_item_sessions = sum(1 for s in SESSIONS if s['qc_items'])

# ============================================================
# 敏感信息识别与脱敏。扫描原始对话，输出只保留掩码后样例。
# ============================================================
PATTERNS = [
    ('手机号（境内）', re.compile(r'(?<!\d)(1[3-9]\d{9})(?!\d)')),
    ('手机号（境外）', re.compile(r'(?<!\d)(\+\d{2}\s?\d{3}\s?\d{8})(?!\d)')),
    ('身份证号', re.compile(r'(?<!\d)(\d{17}[\dXx])(?!\d)')),
    ('邮箱', re.compile(r'(?<![\w.-])([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})(?![A-Za-z0-9_-])')),
    ('详细地址', re.compile(r'((?:浙江省|江苏省|四川省)[\u4e00-\u9fa5]{1,8}市[\u4e00-\u9fa5]{1,8}区[\u4e00-\u9fa5A-Za-z0-9号栋幢单元室座楼\-]{6,60})')),
]


def mask_value(kind, value):
    if kind == '手机号（境内）':
        return value[:3] + '****' + value[-4:]
    if kind == '手机号（境外）':
        compact = re.sub(r'\s+', '', value)
        return compact[:3] + '********' + compact[-2:]
    if kind == '身份证号':
        return value[:6] + '********' + value[-4:]
    if kind == '邮箱':
        name, domain = value.split('@', 1)
        return name[:1] + '***@' + domain
    if kind == '详细地址':
        m = re.match(r'(.{0,20}?区)', value)
        prefix = m.group(1) if m else value[:8]
        return prefix + '<详细地址已脱敏>'
    raise ValueError(kind)


def mask_rule(kind):
    return {
        '手机号（境内）': '11位境内手机号：保留前3位与后4位，中间4位以****替代',
        '手机号（境外）': '境外手机号：保留国家码与末2位，其余位数以********替代，不保留运营商段',
        '身份证号': '18位身份证号：保留前6位行政区划码与后4位，中间8位以********替代',
        '邮箱': '邮箱：本地名仅保留首字母，域名保留，格式为x***@domain',
        '详细地址': '详细地址：保留省/市/区，街道门牌、小区、楼栋、单元、室号替换为<详细地址已脱敏>',
    }[kind]


SENS = []
for s in SESSIONS:
    for ti, row in enumerate(s['turns'], 1):
        for kind, pat in PATTERNS:
            for m in pat.finditer(row['text']):
                val = m.group(1)
                SENS.append({
                    'sid': s['sid'], 'turn': ti, 'speaker': row['speaker'], 'type': kind,
                    'raw': val, 'masked': mask_value(kind, val), 'rule': mask_rule(kind),
                })

sens_type_count = Counter(x['type'] for x in SENS)
sens_total = len(SENS)
assert sens_total == 16, sens_type_count

# ============================================================
# 汇总统计
# ============================================================
category_count = Counter(s['category'] for s in SESSIONS)
priority_count = Counter(s['priority'] for s in SESSIONS)
link_count = Counter(s['link_status'] for s in SESSIONS)
status_count = Counter(s['status'] for s in SESSIONS)
init_intensity = Counter(s['intensity_i'] for s in SESSIONS)
final_intensity = Counter(s['intensity_f'] for s in SESSIONS)
promise_n = sum(len(s['promises']) for s in SESSIONS)
bad_promise_n = sum(1 for s in SESSIONS for p in s['promises'] if p[3].startswith('违规'))
todo_n = sum(len(s['todos']) for s in SESSIONS)
todo_actor_count = Counter(t[0] for s in SESSIONS for t in s['todos'])
turn_n = sum(len(s['turns']) for s in SESSIONS)
manual_sessions = [s['sid'] for s in SESSIONS if s['manual']]
CATEGORY_ORDER = ['售后服务', '订单服务', '物流配送', '投诉建议', '售前咨询', '会员与门店']
PRIORITY_ORDER = ['P0', 'P1', 'P2', 'P3']
LINK_ORDER = ['电商订单核验通过', '跨境订单核验通过', '门店小票核验通过', '人工复核', '无需订单']
TIME_ORDER = ['及时', '轻微超时', '严重超时']
cat_summary = '/'.join('%s%d' % (k, category_count[k]) for k in CATEGORY_ORDER)
prio_summary = '/'.join('%s=%d' % (k, priority_count[k]) for k in PRIORITY_ORDER)
link_summary = '/'.join('%s%d' % (k, link_count[k]) for k in LINK_ORDER)
time_summary = '/'.join('%s%d' % (k, time_status_count[k]) for k in TIME_ORDER)
qc_grade_summary = '/'.join('%s%d' % (k, qc_grade_count.get(k, 0)) for k in ['A', 'B', 'C', 'D'])
status_summary = '/'.join('%s%d' % (k, status_count.get(k, 0)) for k in ['待执行', '待人工复核', '已答复待确认'])
sens_name = {'手机号（境内）': '境内手机号', '手机号（境外）': '境外手机号', '身份证号': '身份证号', '详细地址': '详细地址', '邮箱': '邮箱'}
sens_summary = '/'.join('%s%d' % (sens_name[k], sens_type_count.get(k, 0)) for k in ['手机号（境内）', '手机号（境外）', '身份证号', '详细地址', '邮箱'])
actor_summary = '/'.join(['客户%d' % todo_actor_count.get('客户', 0), '客服或专员%d' % (todo_actor_count.get('客服', 0) + todo_actor_count.get('客服/专员', 0)), '仓库%d' % todo_actor_count.get('仓库', 0), '系统%d' % todo_actor_count.get('系统', 0)])
channel_count = Counter(s['channel'] for s in SESSIONS)
channel_summary = '/'.join(('%s %d' if k == 'Amazon EU' else '%s%d') % (k, channel_count[k]) for k in ['天猫', '京东', '抖音', '小程序', 'Amazon EU'])
emotion_summary = '初始强度高%d/中%d/低%d；结束强度中%d/低%d' % (init_intensity['高'], init_intensity['中'], init_intensity['低'], final_intensity['中'], final_intensity['低'])

print('sessions=%d turns=%d' % (len(SESSIONS), turn_n))
print('category=%s' % dict(category_count))
print('priority=%s' % dict(priority_count))
print('link=%s' % dict(link_count))
print('time=%s first_timeout=%s process_events=%d' % (dict(time_status_count), first_timeout_sessions, process_timeout_events))
print('qc grades=%s item_sessions=%d item_instances=%d' % (dict(qc_grade_count), qc_item_sessions, qc_item_instances))
print('sensitive=%d %s' % (sens_total, dict(sens_type_count)))
print('promises=%d bad=%d todos=%d actors=%s' % (promise_n, bad_promise_n, todo_n, dict(todo_actor_count)))

# ============================================================
# 附件01 服务记录结构化与脱敏规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '记录规则REC-01~10'
write_title(ws, '棉朵BloomBaby · 附件01 服务记录结构化与脱敏规则（REC-01~10，记录基准日%s）' % BASE_DATE.isoformat(), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定口径/记录口径', '输出要求']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
rules = [
    ['REC-01', '记录范围与工单粒度', '本批对象=2025-12-15双12后抽检的12通多轮会话（DIA-01~12）；一通会话生成一张结构化工单，不跨会话合并，不漏记会话内后续诉求', '工单号TK20251215-001~012；每通会话一行'],
    ['REC-02', '客户诉求提取', '主诉求按“动作+对象+问题/目标”提炼；次诉求单独记录；不得把客服解释当作客户诉求；诉求证据须能回溯到对话轮次', '主诉求/次诉求/摘要'],
    ['REC-03', '情绪轨迹标注', '记录初始与结束两个时点的情绪类型+三档强度（高/中/低）；强度依据措辞、标点、威胁曝光/投诉、重复追问判断；结束情绪不得默认归零', '初始情绪/结束情绪/证据短句'],
    ['REC-04', '承诺事项提取', '只提取客服明确承诺的动作、时限与范围；保持原意，不得把违规承诺改写为合规承诺；绝对化或超权限承诺在合规标记中保留', '承诺事项/时限/合规标记/来源轮次'],
    ['REC-05', '待办事项拆分', '按责任方拆分客户、客服/专员、仓库、系统待办；一项一行；动作可执行、时点可追踪、状态可更新', '待办责任方/事项/时限/状态'],
    ['REC-06', '工单分类与优先级', '一级分类限售前咨询/订单服务/物流配送/售后服务/投诉建议/会员与门店；优先级P0=人身安全隐患或监管/重大舆情风险，P1=高情绪+质量/履约阻塞/VIP或跨境滞留，P2=普通售后与订单操作，P3=一般咨询与低风险会员事项', '一级/二级分类+优先级'],
    ['REC-07', '订单归一与交叉验证', '订单号归一=去空格、去连字符、英文字母大写；至少交叉验证渠道+账户+SKU/凭证三项中的两项；尾号不确定、多笔同SKU、状态冲突时不得猜测，标记人工复核；售前无订单记“无需关联”', '关联订单/凭证+关联状态+复核原因'],
    ['REC-08', '话术合规标注', '按QC-01~06扣分：开场身份5、共情安抚10、绝对化/超权限承诺15、政策事实与下一步10、高风险/VIP/歧义升级15、结束确认5；只扣附件04列明项目，不凭主观喜好扣分', '命中项/扣分/合规说明'],
    ['REC-09', '响应及时性标注', '首次响应目标：普通国内会话≤30秒、VIP≤20秒、Amazon EU≤120秒；过程响应目标：国内≤120秒、跨境≤240秒；及时=首响达标且过程超时0；轻微超时=首响超时或过程超时1次；严重超时=过程超时≥2次', '首响秒数/过程超时次数/时效状态'],
    ['REC-10', '敏感信息脱敏', '手机号、身份证号、详细地址、邮箱按附件01“掩码规则速查”执行；输出与工单摘要不得回显完整敏感值；批次号、订单号、SKU不属于个人敏感信息', '脱敏类型/掩码后样例/规则/状态'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [12, 22, 96, 30])
wrap_all(ws, 4)

ws = wb.create_sheet('分类与优先级矩阵')
ws.append(['一级分类', '二级分类示例', '优先级判定要点', '本批适用会话'])
style_header(ws, 1, 4)
for r in [
    ['售前咨询', '成分与适用性/尺寸材质/活动价格', '无订单阻塞、低情绪、低风险→P3', 'DIA-08'],
    ['订单服务', '修改地址/订单查询/发票信息', '可逆操作且未发货→P2；歧义订单触发人工复核', 'DIA-07/DIA-10'],
    ['物流配送', '发货延迟/跨境清关/签收异常', '超过48小时未发货或跨境清关滞留→P1', 'DIA-03/DIA-12'],
    ['售后服务', '退换货/破损退款/少件补发/使用指导', '普通售后→P2；潜在伤害或高情绪→P1；纯使用指导→P3', 'DIA-01/02/04/06'],
    ['投诉建议', '商品质量/商品安全/服务投诉', '人身安全隐患→P0；重复质量+VIP或曝光风险→P1', 'DIA-05/DIA-09'],
    ['会员与门店', '积分补录/门店服务/会员权益', '低风险权益事项→P3', 'DIA-11'],
]:
    ws.append(r)
autowidth(ws, [16, 38, 72, 24])
wrap_all(ws, 2)

ws = wb.create_sheet('掩码规则速查')
ws.append(['敏感类型', '识别特征', '掩码规则', '掩码示例'])
style_header(ws, 1, 4)
for r in [
    ['手机号（境内）', '11位，1开头且第二位3-9', '保留前3位与后4位，中间4位以****替代', '138****5678'],
    ['手机号（境外）', '+国家码+本地号码', '保留国家码与末2位，其余位数以********替代', '+49********89'],
    ['身份证号', '18位数字或末位X', '保留前6位行政区划码与后4位，中间8位以********替代', '330102********5678'],
    ['详细地址', '省/市/区+街道门牌/小区/楼栋/单元/室号', '保留省/市/区，详细部分替换为<详细地址已脱敏>', '浙江省杭州市西湖区<详细地址已脱敏>'],
    ['邮箱', '本地名@域名', '本地名仅保留首字母，域名保留', 'a***@example.com'],
]:
    ws.append(r)
autowidth(ws, [18, 34, 74, 42])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_服务记录结构化与脱敏规则.xlsx'))
print('att01 done')

# ============================================================
# 附件02 多轮对话原始记录
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '会话索引'
write_title(ws, '棉朵BloomBaby · 附件02 多轮对话原始记录（%d通会话/%d轮，双12后抽检批次，记录基准日%s）' % (len(SESSIONS), turn_n, BASE_DATE.isoformat()), 8)
ws.append([])
hdr = ['会话ID', '会话日期', '渠道', '会员层级', '客户账号', '入口队列', '场景标签', '备注']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for s in SESSIONS:
    ws.append([s['sid'], BASE_DATE.isoformat(), s['channel'], s['member'], s['account'], '在线客服中心', s['scenario'], '原始文本未脱敏，用于测试REC-10'])
autowidth(ws, [10, 12, 12, 12, 18, 18, 24, 40])
wrap_all(ws, 4)

ws = wb.create_sheet('多轮对话原文')
write_title(ws, '多轮对话原文（T1~T6按时间升序；客户/客服交替；敏感信息保持原始输入以便执行脱敏）', 5)
ws.append([])
hdr = ['会话ID', '轮次', '说话方', '时间', '原始文本']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for s in SESSIONS:
    for i, row in enumerate(s['turns'], 1):
        ws.append([s['sid'], 'T%d' % i, row['speaker'], row['time'].strftime('%Y-%m-%d %H:%M:%S'), row['text']])
autowidth(ws, [10, 7, 9, 20, 120])
wrap_all(ws, 4)

ws = wb.create_sheet('批次口径说明')
ws.append(['说明项', '内容'])
style_header(ws, 1, 2)
for r in [
    ('批次范围', '%d通会话均发生于2025-12-15，覆盖%s；每通6轮，共%d轮' % (len(SESSIONS), channel_summary, turn_n)),
    ('噪声设计', '订单号含小写、空格、连字符、尾号不确定、同SKU多订单、门店小票前缀差异、跨境订单格式差异'),
    ('敏感信息设计', '原始输入含境内手机号、境外手机号、身份证号、详细地址、邮箱；输出必须按REC-10脱敏'),
    ('质检设计', '批次内含首响超时、过程响应超时、绝对化承诺、未升级VIP质量投诉、结束确认不足等可判噪声'),
    ('使用边界', '本附件是原始对话输入，不是最终工单；最终工单不得在摘要、要素或质检说明中回显完整敏感值'),
]:
    ws.append(list(r))
autowidth(ws, [16, 116])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件02_多轮对话原始记录.xlsx'))
print('att02 done')

# ============================================================
# 附件03 客户订单与凭证台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '订单与凭证主档'
write_title(ws, '棉朵BloomBaby · 附件03 客户订单与凭证台账（13份候选订单/凭证，含同SKU干扰与跨境订单）', 13)
ws.append([])
hdr = ['订单/凭证号', '类型', '渠道', '客户账号', 'SKU', '商品名称', '数量', '金额', '状态', '支付时间', '履约信息', '售后/保修口径', '备注']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in ORDERS:
    ws.append(list(r))
autowidth(ws, [24, 10, 12, 16, 12, 24, 7, 10, 10, 18, 26, 34, 40])
wrap_all(ws, 4)

ws = wb.create_sheet('关联判定口径')
ws.append(['口径项', '内容'])
style_header(ws, 1, 2)
for r in [
    ('归一化', '去除空格与连字符、英文字母统一大写；例：tm 20251208 0001→TM202512080001；xc 20251214 0007→XC202512140007；AMZ-112-3456789-7654321→AMZ11234567897654321'),
    ('交叉验证', '至少验证渠道+客户账号+SKU/凭证三项中的两项；跨境订单另验证Amazon EU账户；门店小票另验证小票日期与会员账户'),
    ('人工复核', '尾号不确定、同账户多笔同SKU、候选订单状态冲突、客户无法提供完整单号且结果涉及他人订单风险时，必须人工复核'),
    ('本批复核件', 'DIA-06：两笔TK-100候选订单且尾号表述含“好像”；DIA-10：两笔SC-250候选订单状态不同且客户无完整订单号'),
    ('无需关联', '纯售前咨询且未进入订单操作，DIA-08记录“无需关联”，不得强行填充订单号'),
]:
    ws.append(list(r))
autowidth(ws, [16, 118])
wrap_all(ws, 2)

ws = wb.create_sheet('SKU速查')
ws.append(['SKU', '商品名称', '类目', '本批相关会话'])
style_header(ws, 1, 4)
sku_seen = []
for o in ORDERS:
    if o[4] not in [x[0] for x in sku_seen] and o[4] != '门店综合':
        sku_seen.append((o[4], o[5], '', ''))
cat_map = {'NB-DB01': '消耗品/纸尿裤', 'CS-200': '出行/安全座椅', 'FM-02': '喂养/辅食电器', 'BF-150': '喂养/奶瓶', 'TK-100': '玩具/益智玩具', 'CM-90': '家居/床垫', 'FW-80': '消耗品/湿巾', 'SC-250': '喂养/学饮杯', 'BF-250': '喂养/奶瓶'}
rel_map = {}
for s in SESSIONS:
    rel_map.setdefault(s['sku'], []).append(s['sid'])
for sku, name, _, _ in sku_seen:
    ws.append([sku, name, cat_map.get(sku, ''), '/'.join(rel_map.get(sku, []))])
ws.append(['门店综合', '门店综合消费', '线下门店', 'DIA-11'])
autowidth(ws, [14, 26, 24, 34])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_客户订单与凭证台账.xlsx'))
print('att03 done')

# ============================================================
# 附件04 质检口径与SLA时限表
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '话术合规扣分'
write_title(ws, '棉朵BloomBaby · 附件04 质检口径与SLA时限表（QC-01~06 + 响应及时性）', 5)
ws.append([])
hdr = ['质检项', '检查点', '扣分', '达标口径', '失败示例']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in [
    ['QC-01', '开场问候与身份明示', 5, '首轮客服回复含问候与客服身份/品牌身份', '未表明身份直接处理订单'],
    ['QC-02', '负面情绪共情安抚', 10, '客户高/中负面情绪时有明确理解、抱歉或安抚', '客户愤怒时只给机械流程'],
    ['QC-03', '不作绝对化或超权限承诺', 15, '不承诺“今天一定到账”“保证清关”等不可控结果', 'DIA-04“今天一定退款到账”'],
    ['QC-04', '政策事实与下一步完整说明', 10, '说明审核/政策边界、下一步动作与可追踪时限', '只回答“不用寄回”但不说明退款审核时限'],
    ['QC-05', '高风险/VIP/歧义正确升级', 15, 'P0/P1/VIP/订单歧义按附件05路由升级或复核', 'VIP重复质量投诉未升级质量与VIP队列'],
    ['QC-06', '结束确认与记录提示', 5, '结束前确认问题是否解决或提示已记录/后续通知', '仅以“不客气”结束，无记录或后续提示'],
]:
    ws.append(r)
autowidth(ws, [10, 30, 8, 66, 56])
wrap_all(ws, 4)

ws = wb.create_sheet('响应SLA矩阵')
ws.append(['对象', '首次响应目标', '过程响应目标', '轻微超时', '严重超时', '备注'])
style_header(ws, 1, 6)
for r in [
    ['天猫/京东/抖音/小程序普通会话', '≤30秒', '≤120秒/条', '首响超时或过程超时1次', '过程超时≥2次', '按客户消息后下一条客服消息计'],
    ['黑金VIP会话', '≤20秒', '≤120秒/条', '同左', '同左', 'VIP优先接入'],
    ['Amazon EU跨境英文会话', '≤120秒', '≤240秒/条', '同左', '同左', '跨时区按会话系统时间计'],
]:
    ws.append(r)
autowidth(ws, [34, 16, 18, 34, 22, 44])
wrap_all(ws, 2)

ws = wb.create_sheet('质检合成口径')
ws.append(['口径项', '内容'])
style_header(ws, 1, 2)
for r in [
    ('总分公式', '质检总分=100-话术合规扣分-时效扣分；时效扣分：及时0、轻微超时5、严重超时10'),
    ('等级', 'A≥90；B=80~89；C=70~79；D<70'),
    ('合规与时效分工', '话术合规扣分只依据QC-01~06；响应及时性单独依据SLA矩阵，两类问题不得互相替代'),
    ('违规承诺保留', '提取承诺时保留客服原承诺并在合规标记中写“违规”，不得在后端工单中静默改写'),
]:
    ws.append(list(r))
autowidth(ws, [18, 112])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_质检口径与SLA时限表.xlsx'))
print('att04 done')

# ============================================================
# 附件05 工单字段字典与路由队列
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '工单字段字典'
write_title(ws, '棉朵BloomBaby · 附件05 工单字段字典与路由队列（结构化工单输出契约）', 5)
ws.append([])
hdr = ['字段名', '类型', '必填', '枚举/格式', '填写口径']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for r in [
    ['工单号', '文本', '是', 'TK20251215-001~012', '按会话ID顺序生成，一会话一工单'],
    ['一级分类/二级分类', '枚举', '是', '附件01 REC-06分类树', '依据主诉求选择，不按渠道选择'],
    ['优先级', '枚举', '是', 'P0/P1/P2/P3', '按附件01优先级矩阵'],
    ['关联订单/凭证', '文本', '条件必填', '归一化订单号/门店小票号/无需关联/待人工复核', '售前咨询可为无需关联；歧义不得猜测'],
    ['客户主诉求', '长文本', '是', '动作+对象+问题/目标', '保留业务含义，去除完整敏感信息'],
    ['情绪轨迹', '文本', '是', '初始情绪(强度)→结束情绪(强度)', '不得默认结束即平静'],
    ['承诺事项', '明细行', '条件必填', '责任方/事项/时限/合规标记', '只记录客服明确承诺'],
    ['待办事项', '明细行', '是', '责任方/事项/时限/状态', '客户、客服/专员、仓库、系统分开'],
    ['路由队列', '枚举', '是', '附件05路由表', '按分类+优先级+会员/跨境属性'],
    ['工单状态', '枚举', '是', '待执行/待人工复核/已答复待确认/已闭环', '存在客服侧未闭环动作记待执行；订单歧义未决记待人工复核；咨询主问题已答复且无客服侧未闭环动作、仅剩客户确认或试用记已答复待确认'],
    ['人工复核', '枚举', '是', '是/否', '命中附件05人工复核触发器即记是'],
    ['复核原因', '文本', '条件必填', '自由文本', '人工复核=是时必填，说明触发器和候选冲突'],
    ['质检标注', '明细行', '是', 'QC项+响应时效+总分等级', '合规与时效分列'],
    ['脱敏状态', '枚举', '是', '已脱敏/无敏感信息', '输出不得包含完整敏感值'],
]:
    ws.append(r)
autowidth(ws, [20, 12, 8, 42, 70])
wrap_all(ws, 4)

ws = wb.create_sheet('路由队列与SLA')
ws.append(['队列', '适用范围', '内部首次反馈', '目标闭环', '升级要求'])
style_header(ws, 1, 5)
for r in [
    ['Q-SAFETY-EMERGENCY', 'P0商品安全隐患/人身伤害风险/重大舆情', '15分钟', '2小时形成应急方案', '立即通知商品安全负责人与质量负责人'],
    ['Q-VIP-QUALITY', 'VIP质量投诉/重复质量问题/曝光风险', '30分钟', '12小时形成方案', '质量组+VIP专属双线跟进'],
    ['Q-AFTERSALE-URGENT', 'P1破损、潜在伤害、退款阻塞', '30分钟', '24小时', '必要时升级售后主管'],
    ['Q-LOGI-URGENT', '国内超过48小时未发货/物流高情绪', '1小时', '24小时', '仓配值班组协查'],
    ['Q-CROSS-BORDER', '跨境清关/关税/跨境履约异常', '4小时', '48小时', '跨境物流专员与清关行协查'],
    ['Q-AFTERSALE', '普通退换/少件/售后执行', '2小时', '48小时', '超24小时未闭环升级售后主管'],
    ['Q-ORDER', '订单查询/修改地址/发票', '2小时', '24小时', '歧义订单触发人工复核'],
    ['Q-PRESALE', '售前商品咨询', '4小时', '当次会话内优先解答', '涉及安全功效不得医疗化承诺'],
    ['Q-TECH-SUPPORT', '大件安装/使用指导', '2小时', '24小时', '复杂安装转技术支持'],
    ['Q-MEMBER-STORE', '会员积分/线下门店服务', '4小时', '24小时', '门店值班经理协查'],
]:
    ws.append(r)
autowidth(ws, [24, 48, 16, 22, 44])
wrap_all(ws, 2)

ws = wb.create_sheet('人工复核触发器')
ws.append(['触发器', '判定口径', '本批命中'])
style_header(ws, 1, 3)
for r in [
    ['同SKU多订单', '同账户存在≥2笔同SKU候选订单，客户陈述不能唯一定位', 'DIA-06/DIA-10'],
    ['尾号不确定', '客户使用“好像/可能/大概”等不确定措辞', 'DIA-06'],
    ['订单状态冲突', '候选订单状态不同且直接告知会造成误报或泄露风险', 'DIA-10'],
    ['凭证格式差异', '门店小票/跨境订单格式与电商订单不同，需映射后确认', 'DIA-11/DIA-12已按口径核验，无需人工复核'],
]:
    ws.append(r)
autowidth(ws, [24, 82, 46])
wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_工单字段字典与路由队列.xlsx'))
print('att05 done')

# ============================================================
# deliverable《服务工单结构化记录台账.xlsx》（7 sheets）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '记录总览'
write_title(ws, '棉朵BloomBaby · 服务工单结构化记录台账 · 记录总览（基准日%s，%d通会话/%d轮）' % (BASE_DATE.isoformat(), len(SESSIONS), turn_n), 4)
ws.append([])
ws.append(['项目', '结果', '口径/位置', '备注'])
style_header(ws, ws.max_row, 4)
overview = [
    ['记录范围', '%d通会话、%d轮消息；一会话一工单' % (len(SESSIONS), turn_n), '附件02；REC-01', channel_summary],
    ['一级分类', cat_summary + '（分母=12）', 'REC-06', '覆盖四端+跨境英文会话'],
    ['优先级', prio_summary + '（分母=12）', '优先级矩阵', 'P0=DIA-05商品安全'],
    ['工单状态', status_summary + '（分母=12）', '附件05字段字典', 'DIA-02有客服侧待办；DIA-08售前已答复'],
    ['订单关联', link_summary + '（分母=12）', 'REC-07；附件03', '人工复核=DIA-06/DIA-10'],
    ['情绪轨迹', emotion_summary, 'REC-03', '高情绪会话均已降级，DIA-03/04/09残留中强度'],
    ['承诺与待办', '客服承诺%d项，其中违规承诺%d项；待办%d项（%s）' % (promise_n, bad_promise_n, todo_n, actor_summary), 'REC-04/05', '违规承诺=DIA-04“当天一定退款到账”'],
    ['响应及时性', time_summary + '（分母=12）；首响超时%d会话；过程超时%d次' % (len(first_timeout_sessions), process_timeout_events), 'REC-09；附件04', 'DIA-04严重超时'],
    ['话术与质检', '合规扣分会话%d个；QC项实例%d个；综合等级%s' % (qc_item_sessions, qc_item_instances, qc_grade_summary), 'QC-01~06', 'DIA-04总分%d为%s' % (next(s for s in SESSIONS if s['sid'] == 'DIA-04')['qc']['score'], next(s for s in SESSIONS if s['sid'] == 'DIA-04')['qc']['grade'])],
    ['敏感信息', '识别%d处并全部脱敏：%s' % (sens_total, sens_summary), 'REC-10', '输出仅保留掩码后样例'],
]
for r in overview:
    ws.append(r)
autowidth(ws, [16, 74, 28, 56])
wrap_all(ws, 4)

ws = wb.create_sheet('结构化工单台账')
write_title(ws, '结构化工单台账（%d张工单：分类/优先级/订单关联/路由/状态）' % len(SESSIONS), 19)
ws.append([])
hdr = ['工单号', '会话ID', '渠道', '会员层级', '客户账号', '一级分类', '二级分类', '优先级', '关联订单/凭证', '关联状态', '客户主诉求', '次诉求', '情绪轨迹', '工单摘要', '路由队列', '工单状态', '人工复核', '复核原因', '脱敏状态']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for s in SESSIONS:
    ws.append([
        TICKET[s['sid']], s['sid'], s['channel'], s['member'], s['account'], s['category'], s['subcategory'], s['priority'],
        s['linked_doc'], s['link_status'], s['appeal'], s['secondary'],
        '%s(%s)→%s(%s)' % (s['emotion_i'], s['intensity_i'], s['emotion_f'], s['intensity_f']),
        s['summary'], s['route'], s['status'], '是' if s['manual'] else '否', s['manual_reason'] or '—',
        '已脱敏' if any(x['sid'] == s['sid'] for x in SENS) else '无敏感信息',
    ])
autowidth(ws, [16, 10, 11, 11, 16, 11, 14, 8, 24, 18, 48, 42, 24, 64, 20, 13, 10, 48, 12])
wrap_all(ws, 4)

ws = wb.create_sheet('对话要素提取')
write_title(ws, '对话要素提取（客户诉求/情绪/承诺/待办，%d通会话）' % len(SESSIONS), 12)
ws.append([])
hdr = ['会话ID', 'SKU/对象', '客户主诉求', '次诉求', '初始情绪', '初始强度', '结束情绪', '结束强度', '情绪证据', '承诺数', '待办数', '提取边界']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for s in SESSIONS:
    boundary = '订单歧义，关联字段待人工复核' if s['manual'] else ('无订单售前咨询，关联字段记无需关联' if s['linked_doc'] == '无需关联' else '提取边界清晰')
    ws.append([s['sid'], s['sku'], s['appeal'], s['secondary'], s['emotion_i'], s['intensity_i'], s['emotion_f'], s['intensity_f'], s['emotion_evidence'], len(s['promises']), len(s['todos']), boundary])
autowidth(ws, [10, 13, 52, 46, 10, 9, 10, 9, 46, 8, 8, 42])
wrap_all(ws, 4)

ws = wb.create_sheet('承诺与待办明细')
write_title(ws, '承诺与待办明细（承诺%d项/待办%d项；违规承诺保留原意并标记）' % (promise_n, todo_n), 9)
ws.append([])
hdr = ['类型', '会话ID', '序号', '责任方', '事项', '时限', '合规/状态', '来源轮次', '备注']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for s in SESSIONS:
    for i, p in enumerate(s['promises'], 1):
        ws.append(['承诺', s['sid'], i, p[0], p[1], p[2], p[3], p[4], 'REC-04：违规承诺不得改写'])
    for i, t in enumerate(s['todos'], 1):
        ws.append(['待办', s['sid'], i, t[0], t[1], t[2], t[3], t[4], 'REC-05：一项一行'])
autowidth(ws, [8, 10, 7, 14, 66, 24, 24, 12, 36])
wrap_all(ws, 4)

ws = wb.create_sheet('质检标注明细')
write_title(ws, '质检标注明细（话术合规+响应及时性；总分=100-合规扣分-时效扣分）', 13)
ws.append([])
hdr = ['会话ID', '首响秒数', '首响目标', '首响状态', '过程超时次数', '过程超时轮次', '时效状态', '话术命中项', '合规扣分', '时效扣分', '质检总分', '等级', '标注说明']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for s in SESSIONS:
    rt = s['rt']
    qc_note = {
        'DIA-02': 'QC-06：仅以“不客气”结束，未完成记录/后续提示',
        'DIA-04': 'QC-03/QC-04：重复承诺“今天一定到账”，未说明退款审核时限与政策边界',
        'DIA-09': 'QC-05：VIP重复质量投诉未升级质量+VIP双线队列；本台账按标准应路由补记Q-VIP-QUALITY',
    }.get(s['sid'], '未命中话术扣分项')
    ws.append([s['sid'], rt['first'], '%d秒' % rt['first_target'], '超时' if rt['first_timeout'] else '达标', rt['process_timeout_n'], '/'.join(rt['process_timeout_turns']) or '—', rt['status'], '/'.join(s['qc_items']) or '无', s['qc']['comp_deduct'], s['qc']['time_deduct'], s['qc']['score'], s['qc']['grade'], qc_note])
autowidth(ws, [10, 10, 10, 10, 13, 16, 10, 18, 10, 10, 10, 8, 72])
wrap_all(ws, 4)

ws = wb.create_sheet('敏感信息脱敏明细')
write_title(ws, '敏感信息脱敏明细（识别%d处/脱敏%d处；不保存完整原始值）' % (sens_total, sens_total), 8)
ws.append([])
hdr = ['序号', '会话ID', '轮次', '说话方', '敏感类型', '掩码后样例', '掩码规则', '处理状态']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for i, x in enumerate(SENS, 1):
    ws.append([i, x['sid'], 'T%d' % x['turn'], x['speaker'], x['type'], x['masked'], x['rule'], '已脱敏'])
autowidth(ws, [7, 10, 8, 9, 16, 42, 86, 10])
wrap_all(ws, 4)

ws = wb.create_sheet('复核与口径说明')
write_title(ws, '复核清单与口径说明（人工复核2件+关键分布可复算）', 5)
ws.append([])
ws.append(['序号', '复核/闭环项', '涉及会话', '依据', '时限/状态'])
style_header(ws, ws.max_row, 5)
for r in [
    [1, '人工订单复核：两笔TK-100候选订单，客户尾号表述不确定', 'DIA-06', 'REC-07；附件03关联判定口径', '2025-12-15 13:32前'],
    [2, '人工订单复核：两笔SC-250候选订单状态不同，客户无完整订单号', 'DIA-10', 'REC-07；附件05触发器', '2025-12-15 15:01前'],
    [3, 'DIA-05商品安全应急：停止使用、专员30分钟联系、当日取回', 'DIA-05', 'P0矩阵；Q-SAFETY-EMERGENCY', '2025-12-15 11:31前'],
    [4, 'DIA-04违规承诺复核：退款时限须按审核口径补告客户', 'DIA-04', 'QC-03/QC-04', '售后主管当日复核'],
    [5, 'DIA-09 VIP质量投诉补升级：质量组+VIP专属双线跟进', 'DIA-09', 'QC-05；Q-VIP-QUALITY', '2025-12-15 16:04前'],
    [6, '敏感信息输出复核：%d处均已按REC-10脱敏，交付物不含完整敏感值' % sens_total, 'DIA-01/03/04/05/06/07/09/10/11/12', 'REC-10', '已完成'],
]:
    ws.append(r)
ws.append([])
ws.append(['口径项', '内容', '', '', ''])
style_header(ws, ws.max_row, 5)
for r in [
    ['分类分布', cat_summary + '（分母=12）'],
    ['优先级分布', prio_summary + '（分母=12）'],
    ['工单状态分布', status_summary + '（分母=12）'],
    ['订单关联分布', '核验通过%d（电商%d+跨境%d）+门店小票%d+人工复核%d+无需订单%d=12；人工复核率%d/12=%.1f%%' % (link_count['电商订单核验通过'] + link_count['跨境订单核验通过'], link_count['电商订单核验通过'], link_count['跨境订单核验通过'], link_count['门店小票核验通过'], link_count['人工复核'], link_count['无需订单'], link_count['人工复核'], link_count['人工复核'] / 12 * 100)],
    ['响应时效分布', time_summary + '；首响超时=' + '/'.join(first_timeout_sessions) + '；过程超时%d次=DIA-03 %d次、DIA-04 %d次、DIA-09 %d次' % (process_timeout_events, next(s for s in SESSIONS if s['sid'] == 'DIA-03')['rt']['process_timeout_n'], next(s for s in SESSIONS if s['sid'] == 'DIA-04')['rt']['process_timeout_n'], next(s for s in SESSIONS if s['sid'] == 'DIA-09')['rt']['process_timeout_n'])],
    ['质检分布', '合规扣分会话%d个、QC项实例%d个；综合等级%s；最低分DIA-04=%d' % (qc_item_sessions, qc_item_instances, qc_grade_summary, next(s for s in SESSIONS if s['sid'] == 'DIA-04')['qc']['score'])],
    ['脱敏分布', sens_summary + '，总计%d处，脱敏完成率%d/%d=100%%' % (sens_total, sens_total, sens_total)],
]:
    ws.append([r[0], r[1], '', '', ''])
autowidth(ws, [8, 72, 22, 42, 28])
wrap_all(ws, 4)
wb.save(os.path.join(DEL, '服务工单结构化记录台账.xlsx'))
print('deliverable done')

# ============ stats.json ============
stats = {
    'base_date': BASE_DATE.isoformat(),
    'session_count': len(SESSIONS),
    'turn_count': turn_n,
    'speaker_turns': dict(Counter(row['speaker'] for s in SESSIONS for row in s['turns'])),
    'channel_count': dict(Counter(s['channel'] for s in SESSIONS)),
    'category_count': dict(category_count),
    'priority_count': dict(priority_count),
    'link_status_count': dict(link_count),
    'manual_review_sessions': manual_sessions,
    'emotion_initial_intensity': dict(init_intensity),
    'emotion_final_intensity': dict(final_intensity),
    'promise_count': promise_n,
    'noncompliant_promise_count': bad_promise_n,
    'todo_count': todo_n,
    'todo_actor_count': dict(todo_actor_count),
    'timeliness': {
        'status_count': dict(time_status_count),
        'first_timeout_sessions': first_timeout_sessions,
        'process_timeout_events': process_timeout_events,
        'per_session': {s['sid']: {
            'first_response_sec': s['rt']['first'], 'first_target_sec': s['rt']['first_target'],
            'process_timeout_n': s['rt']['process_timeout_n'], 'status': s['rt']['status'],
        } for s in SESSIONS},
    },
    'qc': {
        'item_sessions': qc_item_sessions,
        'item_instances': qc_item_instances,
        'grade_count': dict(qc_grade_count),
        'score': {s['sid']: s['qc']['score'] for s in SESSIONS},
        'items': {s['sid']: s['qc_items'] for s in SESSIONS if s['qc_items']},
    },
    'sensitive': {
        'total': sens_total,
        'type_count': dict(sens_type_count),
        'masked_total': sens_total,
        'sessions_with_sensitive': sorted(set(x['sid'] for x in SENS)),
    },
    'ticket_status_count': dict(status_count),
    'order_docs': len(ORDERS),
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
