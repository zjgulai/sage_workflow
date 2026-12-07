#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037484981636918 匹配客服处理规则（P1 meta_hit=true）
# 场景：棉朵BloomBaby 跨境多语种工单规则匹配——英/泰/马文、保税仓/直邮售后窗口、
# DDP/DDU关税责任、清关扣留/查验/资料请求、跨时区首次响应与升级路由。
# 全部派生数字由本脚本重算并断言：规则命中、优先级、语言、窗口、保修、退款、时限、升级。

import json
import os
import sys
from collections import Counter, OrderedDict
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
import calendar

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

TID = '7709037484981636918'
BASE_DATE = date(2025, 11, 3)
CN_TZ = ZoneInfo('Asia/Shanghai')
WINDOW_DAYS = {'保税仓': 14, '直邮': 7}
WARRANTY_MONTHS = {
    '纸尿裤/卫生消耗品': 0, '婴儿食品/辅食': 0, '洗护消耗品': 0,
    '喂养电器': 12, '喂养用品': 12, '玩具': 12,
    '家居纺织品': 6, '出行大件': 24,
}
# 附件03唯一费用参数：直邮个人原因退货时的出库运费补贴与逆向申报服务费。
OUTBOUND_SUBSIDY = {'MY': 25.0, 'SG': 8.0, 'TH': 80.0, 'UK': 6.0}
REVERSE_DECL_FEE = {'MY': 12.0, 'SG': 5.0, 'TH': 60.0, 'UK': 4.0}
GOODWILL_COUPON_CAP = {'MY': 15.0, 'SG': 5.0, 'TH': 50.0, 'UK': 4.0}
CURRENCY_SYMBOL = {'SGD': 'S$', 'MYR': 'RM', 'THB': '฿', 'GBP': '£'}

RULES = OrderedDict([
    ('XR-01', dict(name='儿童产品安全事件', priority='P0', sla=1,
                   trigger='报告伤害、险些伤害或可能危及儿童的功能/结构/化学/窒息/触电风险；即使客户同时要求退款或换新，也优先适用',
                   exclusion='仅询问适用年龄、安装或使用方式且未发生事件的一般咨询不适用',
                   action='立即提示停用并保留证据，冻结相关SKU/批次，48小时内启动根因排查',
                   esc='强制升级质量安全队列')),
    ('XR-02', dict(name='清关禁限售/扣关合规事件', priority='P0', sla=1,
                   trigger='海关因禁止/限制进口、缺少强制准入许可或商品准入清单不符而扣留、没收或要求销毁',
                   exclusion='普通查验延误、资料补件或税费争议不适用',
                   action='暂停相关市场直邮销售，核对准入清单；商家准入不符时全额退商品与国际出程运费并授权放弃/销毁',
                   esc='强制升级跨境合规队列')),
    ('XR-03', dict(name='未收到货/清关与干线延误', priority='P1', sla=4,
                   trigger='直邮或干线超过预计送达日，或清关/干线扫描无更新超过72小时；客户同时询问退款进度时先处理履约事实',
                   exclusion='海关禁限售扣留按XR-02，末端已签收但客户否认按XR-04',
                   action='发起承运商/清关行查询，回传预计放行或送达日；清关停滞>72h升清关代理，逾期>5天升干线物流',
                   esc='条件升级清关代理或干线物流')),
    ('XR-04', dict(name='末端派送/签收争议', priority='P1', sla=4,
                   trigger='承运商显示签收但客户否认、签收照片/地址/GPS异常或派送错址',
                   exclusion='尚未签收的普通延误按XR-03',
                   action='核查POD、派送照片、GPS与收件地址，必要时启动丢失理赔',
                   esc='签收争议强制升级末端承运商')),
    ('XR-05', dict(name='关税/税费/清关费用争议', priority='P1', sla=4,
                   trigger='客户对关税、进口VAT、清关手续费、重复征收或DDP/DDU责任提出争议',
                   exclusion='单纯询问退款进度按XR-13，资料补件按XR-15',
                   action='核对订单税费条款、checkout缴税记录与承运商税单；DDP重复征收凭票补偿',
                   esc='重复征收或金额争议升级关税小组')),
    ('XR-06', dict(name='运输破损/少件', priority='P1', sla=4,
                   trigger='外箱破损、内件破损、液体泄漏或件数短缺，且有照片/视频/承运商记录',
                   exclusion='商品自身功能故障按XR-10，错发颜色/SKU按XR-07',
                   action='补发、退款或配件补偿；内件受损时启动承运商理赔',
                   esc='内件破损或高值损失升级承运商理赔')),
    ('XR-07', dict(name='错发/商品信息不符', priority='P1', sla=4,
                   trigger='收到错误SKU、颜色、尺码、规格或与页面关键信息不符，且非质量故障',
                   exclusion='使用不理解按XR-11，运输破损按XR-06',
                   action='商家承担换发/退回成本，核对拣货批次；仅批次性错发时升级仓储',
                   esc='批次性错发才升级仓储履约')),
    ('XR-08', dict(name='保税仓退货退款', priority='P2', sla=12,
                   trigger='保税仓本地派送订单的无因退货/换货；窗口=签收日+14个日历日（含截止日），卫生品类须未拆封',
                   exclusion='质量问题按XR-10，安全事件按XR-01',
                   action='生成目的地本地仓RMA；退商品含税价，无单独关税或逆向清关；窗口外个人原因拒绝并可给善意券',
                   esc='窗口外争议或已拆封卫生品升级退货主管')),
    ('XR-09', dict(name='直邮退货退款', priority='P2', sla=12,
                   trigger='中国直邮订单的无因退货；窗口=签收日+7个日历日（含截止日），须未拆封且可逆向申报',
                   exclusion='质量/商家责任按XR-10或对应责任规则，安全/扣关按P0规则',
                   action='退款=商品金额-出库运费补贴-逆向申报服务费；客户直接向海关缴纳关税/税费不退；客户承担退回运费',
                   esc='窗口内直邮退货升级跨境退货队列做逆向申报')),
    ('XR-10', dict(name='质量/保修故障', priority='P2', sla=12,
                   trigger='非安全类功能故障或制造缺陷，且在品类保修期内；质量/保修优先于无因退货窗口',
                   exclusion='安全隐患按XR-01，运输破损按XR-06，错发按XR-07',
                   action='维修、换新或部件补发；电器类或高值大件升级技术支持',
                   esc='电器类/高值大件升级技术支持')),
    ('XR-11', dict(name='使用/尺码/适配/一般安全咨询', priority='P3', sla=8,
                   trigger='询问使用方法、尺码、年龄适配、安装兼容或一般安全信息，未报告事故/伤害/故障',
                   exclusion='发生险情或伤害按XR-01',
                   action='引用说明书、年龄标签与官方使用边界答复，不做医疗或安全保证',
                   esc='通常不升级')),
    ('XR-12', dict(name='投诉/舆情/平台介入', priority='P1', sla=4,
                   trigger='明确差评、社媒曝光、平台介入、监管投诉或升级威胁；P0安全/扣关仍优先',
                   exclusion='普通不满但无曝光/介入威胁按 underlying 业务规则',
                   action='主管介入、统一事实口径、限定补救方案与回访节点',
                   esc='强制升级客服主管')),
    ('XR-13', dict(name='支付/重复扣款/退款进度', priority='P2', sla=8,
                   trigger='重复扣款、支付异常、退款到账进度或金额不一致；未收到货复合诉求先按XR-03',
                   exclusion='关税/清关费用争议按XR-05',
                   action='核对支付流水与退款号；重复扣款触发财务复核',
                   esc='重复扣款/多笔交易升级财务复核')),
    ('XR-14', dict(name='促销/价格/优惠', priority='P3', sla=12,
                   trigger='优惠码、满减、价格保护、赠品或促销门槛争议',
                   exclusion='支付重复扣款按XR-13',
                   action='核对促销门槛、 exclusions 与订单时间，符合条件则补差或补券',
                   esc='通常不升级')),
    ('XR-15', dict(name='清关资料/发票/证明文件', priority='P2', sla=8,
                   trigger='海关或承运商要求收件人税号、身份证/护照、发票、订单证明或进口人授权',
                   exclusion='因禁限售被扣关按XR-02',
                   action='提供资料清单、发票副本与填写指引；官方来文时升级清关文件组',
                   esc='官方海关/承运商来文升级清关文件组')),
    ('XR-16', dict(name='无法归类/非客服范围', priority='P3', sla=8,
                   trigger='招聘、批发合作、供应商推销或其他与订单售后无关内容；禁止硬套售后规则',
                   exclusion='只要能落入XR-01~XR-15即不适用',
                   action='二线客服复核后关闭、转相关部门或礼貌引导',
                   esc='强制二线客服复核')),
])

INTENTS = [
    ('INT-01', '履约物流', '未收到货、清关/干线延误、签收争议、运输破损、错漏发'),
    ('INT-02', '退货退款/换货', '无因退货、换货、退款诉求或退回方式'),
    ('INT-03', '质量安全/保修', '儿童安全事件、险情、质量缺陷、保修内故障'),
    ('INT-04', '使用/尺码/适配咨询', '使用方法、尺码、年龄适配、安装兼容、一般安全信息'),
    ('INT-05', '支付/税费/清关', '支付扣款、退款进度、关税/进口VAT、清关费用、清关资料'),
    ('INT-06', '投诉/舆情/平台介入', '差评、社媒曝光、平台介入、监管投诉或升级威胁'),
    ('INT-07', '促销/价格/账户', '优惠码、满减、价格保护、赠品、账户与促销门槛'),
    ('INT-08', '其他/无法归类', '招聘、合作、推销或与订单售后无关内容'),
]

ODS = [
    ('OD-01', '儿童安全优先', '凡有伤害、险些伤害或危险故障，无论客户是否同时要求退款/投诉，均先判XR-01'),
    ('OD-02', '禁限售扣关优先', '海关因准入/禁限售扣留，优先判XR-02，不按普通清关延误、税费或退款处理'),
    ('OD-03', '投诉舆情优先', '无P0时，明确差评/曝光/平台介入优先判XR-12； underlying 问题作为次意图记录'),
    ('OD-04', '履约优先于退款进度', '未收到货/清关延误与退款进度并存时，先判XR-03'),
    ('OD-05', '质量保修优先于无因窗口', '保修内功能故障即使超过无因退货窗口，仍判XR-10'),
    ('OD-06', '一般安全咨询边界', '仅询问年龄/使用/适配且无事件，不触XR-01，判XR-11'),
    ('OD-07', '售后窗口', '保税仓=签收日+14个日历日，直邮=签收日+7个日历日；申请当地日期≤截止日为窗口内'),
    ('OD-08', '税费责任', 'DDP税费由商家承担，重复征收凭票补偿；DDU由客户承担，客户直接向海关缴纳部分不由商家退'),
    ('OD-09', '首次响应时效', 'SLA为连续小时，不做工作日/节假日顺延；当地创建时间+SLA后折算北京时间；加急只排序不改SLA'),
    ('OD-10', '回复语言', '按工单正文主导语言匹配英语/泰语/马来语；渠道、国家、币种、产品名和订单号不改变判定'),
]

TICKETS = [
    dict(id='CB1101', channel='TikTok Shop SG', market='SG', timezone='Asia/Singapore', mode='保税仓', created='2025-11-03 08:10', language='英语', order='SG251101034', sku='NB-DB01', product='纸尿裤日用NB', category='纸尿裤/卫生消耗品', delivered='2025-10-22', incoterm='保税仓税费含价', currency='SGD', amount=39.90, freight=0.0, duty_paid=0.0, urgent='否', logistics='保税仓已清关，本地派送完成', text='Hi, the size NB diapers are too small for my baby. Both packs are unopened. Can I return them for a refund?', translation='NB码纸尿裤偏小，两包均未拆封，要求退货退款。', facts='未拆封；尺码不合适；个人原因', primary='INT-02', secondary='INT-04', rule='XR-08'),
    dict(id='CB1102', channel='Shopee TH', market='TH', timezone='Asia/Bangkok', mode='直邮', created='2025-11-03 08:05', language='泰语', order='TH251020118', sku='FC-OAT01', product='婴儿燕麦米粉', category='婴儿食品/辅食', delivered='', incoterm='DDU', currency='THB', amount=690.0, freight=45.0, duty_paid=0.0, urgent='是', logistics='海关扣留：缺少泰国食品准入编号', text='ศุลกากรยึดพัสดุอาหารเด็กที่ฉันสั่ง บอกว่าผลิตภัณฑ์นี้ต้องมีเลข อย. ก่อนนำเข้า ฉันต้องทำอะไร และจะได้เงินคืนไหม', translation='海关扣留婴儿食品，称进口前需要泰国食品准入编号，询问该怎么办以及能否退款。', facts='禁限售/准入扣关；商品在泰国直邮准售清单外', primary='INT-05', secondary='INT-01', rule='XR-02'),
    dict(id='CB1103', channel='Lazada MY', market='MY', timezone='Asia/Kuala_Lumpur', mode='保税仓', created='2025-11-03 08:25', language='马来语', order='MY251018771', sku='BB-1000', product='轻便婴儿推车', category='出行大件', delivered='2025-10-18', incoterm='保税仓税费含价', currency='MYR', amount=899.0, freight=0.0, duty_paid=0.0, urgent='是', logistics='保税仓已清关，本地派送完成', text='Brek stroller anak saya tiba-tiba terlepas dua kali dan stroller hampir meluncur menuruni bukit. Saya mahu penggantian atau bayaran balik segera.', translation='婴儿车刹车两次突然释放，车辆险些滑下坡，客户要求立即换新或退款。', facts='刹车危险故障；险些伤害；同时要求退款/换新', primary='INT-03', secondary='INT-02', rule='XR-01'),
    dict(id='CB1104', channel='Amazon UK', market='UK', timezone='Europe/London', mode='直邮', created='2025-11-03 09:10', language='英语', order='UK251025441', sku='BF-150', product='防胀气奶瓶套装', category='喂养用品', delivered='2025-11-01', incoterm='DDP', currency='GBP', amount=46.0, freight=0.0, duty_paid=18.40, urgent='否', logistics='已放行；承运商派送前另收£18.40', text='I paid tax at checkout but the carrier charged another £18.40 before delivery. Is this double duty and who refunds it?', translation='结账时已付税费，承运商派送前又收取18.40英镑，询问是否重复征税以及由谁退款。', facts='DDP税费已含；承运商重复收取且有税单', primary='INT-05', secondary='', rule='XR-05'),
    dict(id='CB1105', channel='Shopee TH', market='TH', timezone='Asia/Bangkok', mode='直邮', created='2025-11-03 09:00', language='泰语', order='TH251026309', sku='BS-300', product='婴儿洗发沐浴露', category='洗护消耗品', delivered='', incoterm='DDU', currency='THB', amount=520.0, freight=40.0, duty_paid=0.0, urgent='否', logistics='清关扫描停滞96小时', text='พัสดุของฉันติดอยู่ที่ศุลกากรมา 4 วันแล้ว ไม่มีการอัปเดตเลย ฉันจะได้รับของเมื่อไร', translation='包裹在海关滞留4天没有更新，询问何时收到。', facts='清关扫描停滞96h；无禁限售通知；未签收', primary='INT-01', secondary='INT-05', rule='XR-03'),
    dict(id='CB1106', channel='Lazada MY', market='MY', timezone='Asia/Kuala_Lumpur', mode='直邮', created='2025-11-03 09:20', language='马来语', order='MY251026882', sku='BF-150', product='防胀气奶瓶套装', category='喂养用品', delivered='2025-10-27', incoterm='DDU', currency='MYR', amount=129.0, freight=0.0, duty_paid=18.0, urgent='否', logistics='已放行并完成派送；客户向海关缴税RM18', text='Saya berubah fikiran tentang set botol ini. Belum dibuka. Boleh pulangkan? Cukai RM18 yang saya bayar kepada kastam akan dipulangkan sekali?', translation='客户改变主意，奶瓶套装未拆封，询问能否退货以及向海关缴纳的RM18税费是否一起退。', facts='未拆封；个人原因；第7天申请；DDU客户已缴税', primary='INT-02', secondary='INT-05', rule='XR-09'),
    dict(id='CB1107', channel='TikTok Shop SG', market='SG', timezone='Asia/Singapore', mode='保税仓', created='2025-11-03 09:45', language='英语', order='SG251030212', sku='MP-60', product='隔尿垫', category='家居纺织品', delivered='2025-10-30', incoterm='保税仓税费含价', currency='SGD', amount=45.90, freight=0.0, duty_paid=0.0, urgent='否', logistics='承运商显示10-30 14:20签收，客户否认收件', text='Tracking shows delivered on 30 Oct, but I did not receive the changing mat. Please check the proof of delivery.', translation='物流显示10月30日签收，但客户未收到隔尿垫，要求核查签收凭证。', facts='末端签收争议', primary='INT-01', secondary='', rule='XR-04'),
    dict(id='CB1108', channel='Shopee TH', market='TH', timezone='Asia/Bangkok', mode='保税仓', created='2025-11-03 10:05', language='泰语', order='TH250915108', sku='FM-02', product='辅食机', category='喂养电器', delivered='2025-09-15', incoterm='保税仓税费含价', currency='THB', amount=1590.0, freight=0.0, duty_paid=0.0, urgent='否', logistics='保税仓已清关，本地派送完成', text='เครื่องทำอาหารเด็กไม่ทำงานแล้ว เสียบปลั๊กแต่ไม่มีความร้อน ไม่มีกลิ่นไหม้หรือควัน ต้องการซ่อมหรือเปลี่ยน', translation='辅食机插电后不加热，无焦味或冒烟，要求维修或更换。', facts='插电后不加热；无焦味或冒烟；要求维修/更换', primary='INT-03', secondary='INT-02', rule='XR-10'),
    dict(id='CB1109', channel='Lazada MY', market='MY', timezone='Asia/Kuala_Lumpur', mode='保税仓', created='2025-11-03 10:30', language='马来语', order='MY251018655', sku='BS-4P', product='婴儿床品四件套', category='家居纺织品', delivered='2025-10-18', incoterm='保税仓税费含价', currency='MYR', amount=89.0, freight=0.0, duty_paid=0.0, urgent='否', logistics='保税仓已清关，本地派送完成', text='Set cadar bayi ini masih belum dibuka tetapi saya tidak mahu menyimpannya. Boleh saya pulangkan walaupun tempoh pemulangan baru sahaja tamat?', translation='商品仍未拆封但客户不想保留，询问退货期刚结束后能否退货。', facts='未拆封；个人原因；保税仓窗口可能已过', primary='INT-02', secondary='', rule='XR-08'),
    dict(id='CB1110', channel='独立站SG', market='SG', timezone='Asia/Singapore', mode='直邮', created='2025-11-03 10:50', language='英语', order='SG251027338', sku='BF-150', product='玻璃奶瓶两只装', category='喂养用品', delivered='2025-11-02', incoterm='DDU', currency='SGD', amount=68.0, freight=10.0, duty_paid=0.0, urgent='否', logistics='外箱压损，客户已上传内件破裂照片', text='The outer carton was crushed and one glass bottle inside is cracked. I attached photos. I need a replacement or refund.', translation='外箱被压坏且一个玻璃奶瓶内件破裂，已附照片，要求补发或退款。', facts='外箱+内件破损；照片证据', primary='INT-01', secondary='INT-02', rule='XR-06'),
    dict(id='CB1111', channel='Shopee TH', market='TH', timezone='Asia/Bangkok', mode='直邮', created='2025-11-03 11:15', language='泰语', order='TH251028411', sku='SC-250', product='吸管杯', category='喂养用品', delivered='2025-11-01', incoterm='DDU', currency='THB', amount=260.0, freight=35.0, duty_paid=0.0, urgent='否', logistics='已签收；客户称订购粉色收到蓝色', text='ฉันสั่งถ้วยหลอดสีชมพู แต่ได้รับสีฟ้า ฉันอยากได้สีที่ถูกต้องหรือขอคืนเงิน', translation='订购粉色吸管杯但收到蓝色，要求正确颜色或退款。', facts='颜色错发；无批次性异常证据', primary='INT-01', secondary='INT-02', rule='XR-07'),
    dict(id='CB1112', channel='Lazada MY', market='MY', timezone='Asia/Kuala_Lumpur', mode='保税仓', created='2025-11-03 11:40', language='马来语', order='MY251029655', sku='FC-OAT01', product='婴儿燕麦米粉', category='婴儿食品/辅食', delivered='2025-10-31', incoterm='保税仓税费含价', currency='MYR', amount=39.0, freight=0.0, duty_paid=0.0, urgent='否', logistics='保税仓已清关，本地派送完成', text='Berapa sudu serbuk oat perlu dicampur untuk bayi enam bulan, dan adakah produk ini sesuai untuk makanan pertama?', translation='询问六月龄婴儿燕麦粉冲调用量，以及是否适合作为第一口辅食。', facts='使用/年龄适配咨询；无不良事件', primary='INT-04', secondary='', rule='XR-11'),
    dict(id='CB1113', channel='Shopee TH', market='TH', timezone='Asia/Bangkok', mode='直邮', created='2025-11-03 12:05', language='英语', order='TH251020991', sku='TK-100', product='早教积木', category='玩具', delivered='', incoterm='DDU', currency='THB', amount=890.0, freight=60.0, duty_paid=0.0, urgent='是', logistics='预计10-28送达，11-03仍无送达扫描，逾期6天', text='My parcel was due on 28 Oct and it is now six days late. If it is lost, how do I get the refund process started?', translation='包裹预计10月28日送达，现已逾期6天；如果丢失，询问如何启动退款流程。', facts='未收到货逾期6天；同时询问退款流程', primary='INT-01', secondary='INT-02', rule='XR-03'),
    dict(id='CB1114', channel='TikTok Shop TH', market='TH', timezone='Asia/Bangkok', mode='保税仓', created='2025-11-03 12:20', language='泰语', order='TH251029671', sku='BS-4P', product='婴儿床品四件套', category='家居纺织品', delivered='2025-11-01', incoterm='保税仓税费含价', currency='THB', amount=459.0, freight=0.0, duty_paid=0.0, urgent='是', logistics='已签收；客户称开箱即有黄色污渍', text='ผ้าปูที่นอนมีคราบเหลืองตั้งแต่เปิดกล่อง ถ้าไม่แก้ภายในสองชั่วโมงฉันจะรีวิวหนึ่งดาวและโพสต์ใน TikTok', translation='床品开箱即有黄色污渍；若两小时内不解决，客户将留一星差评并发到TikTok。', facts='明确差评/社媒曝光威胁；床品污渍为次事实', primary='INT-06', secondary='INT-01', rule='XR-12'),
    dict(id='CB1115', channel='Lazada MY', market='MY', timezone='Asia/Kuala_Lumpur', mode='直邮', created='2025-11-03 13:00', language='马来语', order='MY251102744', sku='FW-80', product='婴儿湿巾80抽×6包', category='洗护消耗品', delivered='', incoterm='DDU', currency='MYR', amount=42.90, freight=12.0, duty_paid=0.0, urgent='否', logistics='订单待发货；支付流水显示两笔RM42.90', text='Saya nampak dua potongan RM42.90 untuk satu pesanan tisu basah. Sila semak bayaran berganda ini.', translation='同一湿巾订单出现两笔RM42.90扣款，要求核查重复扣款。', facts='重复扣款两笔；订单未发货', primary='INT-05', secondary='', rule='XR-13'),
    dict(id='CB1116', channel='TikTok Shop SG', market='SG', timezone='Asia/Singapore', mode='保税仓', created='2025-11-03 13:30', language='英语', order='SG251103106', sku='BS-4P', product='婴儿床品四件套', category='家居纺织品', delivered='', incoterm='保税仓税费含价', currency='SGD', amount=96.0, freight=0.0, duty_paid=0.0, urgent='是', logistics='订单待支付确认；客户称购物车超过S$80但BLOOM10未生效', text='My BLOOM10 code did not apply even though the cart was above S$80. Can you adjust the price difference?', translation='购物车超过80新元但BLOOM10优惠码未生效，要求补差价。', facts='促销码门槛争议', primary='INT-07', secondary='', rule='XR-14'),
    dict(id='CB1117', channel='Shopee TH', market='TH', timezone='Asia/Bangkok', mode='直邮', created='2025-11-03 14:10', language='泰语', order='TH251031510', sku='SC-250', product='吸管杯', category='喂养用品', delivered='', incoterm='DDU', currency='THB', amount=260.0, freight=35.0, duty_paid=0.0, urgent='否', logistics='海关/承运商要求收件人税号与发票副本后放行', text='ศุลกากรขอเลขประจำตัวผู้เสียภาษีของผู้รับและสำเนาใบแจ้งหนี้ ฉันต้องส่งเอกสารอะไรให้บริษัทขนส่ง', translation='海关要求收件人税号和发票副本，询问需要向承运商提交哪些文件。', facts='海关来文仅要求补件；无禁限售通知', primary='INT-05', secondary='INT-01', rule='XR-15'),
    dict(id='CB1118', channel='Lazada MY', market='MY', timezone='Asia/Kuala_Lumpur', mode='保税仓', created='2025-11-03 14:40', language='马来语', order='MY251028900', sku='FW-80', product='婴儿湿巾80抽×6包', category='洗护消耗品', delivered='2025-10-28', incoterm='保税仓税费含价', currency='MYR', amount=42.90, freight=0.0, duty_paid=0.0, urgent='否', logistics='订单已完成；正文与订单售后无关', text='Saya ingin memohon kerja di gudang BloomBaby Kuala Lumpur. Boleh beritahu cara menghantar resume?', translation='客户询问如何申请吉隆坡仓库工作并提交简历。', facts='招聘咨询；非售后范围', primary='INT-08', secondary='', rule='XR-16'),
    dict(id='CB1119', channel='Amazon UK', market='UK', timezone='Europe/London', mode='直邮', created='2025-11-03 15:30', language='英语', order='UK251020775', sku='SW-60', product='婴儿感统球60cm', category='玩具', delivered='2025-10-20', incoterm='DDU', currency='GBP', amount=39.0, freight=8.0, duty_paid=0.0, urgent='否', logistics='已放行并完成派送', text='The sensory ball is still new, but I changed my mind. I know some time has passed since delivery. Can I still return this direct-mail order?', translation='感统球仍是新品，但客户改变主意，知道距签收已有一段时间，询问直邮订单能否退货。', facts='未拆封；个人原因；直邮窗口可能已过', primary='INT-02', secondary='', rule='XR-09'),
    dict(id='CB1120', channel='Shopee TH', market='TH', timezone='Asia/Bangkok', mode='保税仓', created='2025-11-03 15:05', language='泰语', order='TH251030812', sku='CM-90', product='护脊婴儿床垫90×190cm', category='家居纺织品', delivered='2025-11-01', incoterm='保税仓税费含价', currency='THB', amount=2390.0, freight=0.0, duty_paid=0.0, urgent='否', logistics='保税仓已清关，本地派送完成', text='ที่นอน 90×190 ซม. ใส่กับเตียงขนาด 92×195 ซม. ได้ไหม และเหมาะกับทารกแรกเกิดหรือไม่', translation='询问90×190cm床垫能否适配92×195cm婴儿床，以及是否适合新生儿。', facts='尺寸/年龄适配咨询；无事故', primary='INT-04', secondary='', rule='XR-11'),
]

ESCALATIONS = {
    'CB1102': ('跨境合规队列', '30分钟', '禁限售/准入扣关强制升级'),
    'CB1103': ('质量安全队列', '30分钟', '儿童产品安全隐患强制升级'),
    'CB1104': ('关税小组', '2小时', 'DDP重复征收税费'),
    'CB1105': ('清关代理', '2小时', '清关扫描停滞96h>72h'),
    'CB1106': ('跨境退货队列', '4小时', '直邮窗口内退货需逆向申报'),
    'CB1107': ('末端承运商', '2小时', '签收争议需POD/GPS核查'),
    'CB1108': ('技术支持队列', '8小时', '电器类保修故障'),
    'CB1110': ('承运商理赔', '4小时', '内件破损且有照片'),
    'CB1113': ('干线物流组', '2小时', '预计送达逾期6天>5天'),
    'CB1114': ('客服主管', '1小时', '差评/社媒曝光威胁强制升级'),
    'CB1115': ('财务复核队列', '4小时', '同一订单重复扣款两笔'),
    'CB1117': ('清关文件组', '2小时', '官方要求税号与发票副本'),
    'CB1118': ('二线客服复核', '4小时', '无法归类/非客服范围强制复核'),
}
NON_ESCALATION_REASON = {
    'CB1101': '保税仓窗口内未拆封，标准RMA不触发升级',
    'CB1109': '窗口外个人原因但无争议/平台介入，暂不升级',
    'CB1111': '单件颜色错发，无批次性错发证据',
    'CB1112': '一般使用咨询，无事件',
    'CB1116': '促销门槛争议可由一线核验',
    'CB1119': '直邮窗口外个人原因且无争议',
    'CB1120': '一般适配咨询，无事件',
}

INTENT_NAME = {x[0]: x[1] for x in INTENTS}


def money(currency, value):
    return f"{CURRENCY_SYMBOL[currency]}{value:,.2f}".replace('.00', '')


def parse_date(s):
    return datetime.strptime(s, '%Y-%m-%d').date() if s else None


def parse_dt(t):
    return datetime.strptime(t['created'], '%Y-%m-%d %H:%M').replace(tzinfo=ZoneInfo(t['timezone']))


def fmt_dt(dt):
    return dt.strftime('%Y-%m-%d %H:%M')


def add_months(d, months):
    idx = d.year * 12 + d.month - 1 + months
    y, m = divmod(idx, 12)
    last = calendar.monthrange(y, m + 1)[1]
    return date(y, m + 1, min(d.day, last))


def intent_label(code):
    return f'{code} {INTENT_NAME[code]}' if code else '—'


def deadline_info(t):
    created = parse_dt(t)
    sla = RULES[t['rule']]['sla']
    local_end = created + timedelta(hours=sla)
    cn_end = local_end.astimezone(CN_TZ)
    return dict(created=created, sla=sla, local_end=local_end, cn_end=cn_end,
                offset=str(created.utcoffset()), cross_day=cn_end.date() != BASE_DATE)


def window_info(t):
    d = parse_date(t['delivered'])
    if not d or t['rule'] not in ('XR-08', 'XR-09'):
        return None
    days = WINDOW_DAYS[t['mode']]
    end = d + timedelta(days=days)
    request_date = parse_dt(t).date()
    overdue = max((request_date - end).days, 0)
    return dict(mode=t['mode'], days=days, delivered=d, end=end,
                in_window=request_date <= end, overdue_days=overdue)


def warranty_info(t):
    d = parse_date(t['delivered'])
    months = WARRANTY_MONTHS.get(t['category'], 0)
    if not d or not months:
        return None
    end = add_months(d, months)
    return dict(months=months, end=end, in_warranty=BASE_DATE <= end)


def evaluate():
    rows = []
    for t in TICKETS:
        dl = deadline_info(t)
        win = window_info(t)
        war = warranty_info(t)
        esc = ESCALATIONS.get(t['id'])
        rows.append(dict(ticket=t, deadline=dl, window=win, warranty=war, escalation=esc))
    return rows


EVAL = evaluate()


def cb1106_refund():
    t = next(x for x in TICKETS if x['id'] == 'CB1106')
    return round(t['amount'] - OUTBOUND_SUBSIDY[t['market']] - REVERSE_DECL_FEE[t['market']], 2)


def cb1102_refund():
    t = next(x for x in TICKETS if x['id'] == 'CB1102')
    return round(t['amount'] + t['freight'], 2)


def cb1104_compensation():
    t = next(x for x in TICKETS if x['id'] == 'CB1104')
    return round(t['duty_paid'], 2)


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '工单导出'
    rows = []
    for t in TICKETS:
        system_language = '泰语' if t['id'] == 'CB1113' else t['language']
        rows.append((t['id'], t['channel'], t['market'], t['mode'], t['created'], t['timezone'], system_language,
                     t['order'], t['sku'], t['product'], t['category'], t['delivered'] or '—', t['logistics'],
                     t['incoterm'], t['currency'], t['amount'], t['freight'], t['duty_paid'], t['urgent'],
                     t['text'], t['translation'], t['facts']))
    write_table(ws, '棉朵BloomBaby · 附件01 跨境多语种工单导出（2025-11-03，20张，唯一事实源）',
                ['工单ID', '渠道', '市场', '履约方式', '创建时间(当地)', '时区', '系统初判语言', '订单号', 'SKU', '商品', '品类',
                 '签收日期', '清关/物流事实', '税费条款', '币种', '商品金额', '运费', '客户已缴税费', '加急',
                 '工单原文', '机翻中文', '关键事实'], rows,
                [10, 15, 8, 9, 16, 18, 11, 14, 10, 18, 15, 11, 34, 15, 8, 10, 9, 12, 7, 72, 52, 38])
    ws = wb.create_sheet('字段口径')
    rows = [
        ('创建时间(当地)', '工单创建的市场本地时间，精确到分钟；首次响应SLA从该时间起算'),
        ('系统初判语言', '系统主要按渠道/市场粗标注，仅作噪声事实字段；最终回复语言必须按OD-10依据工单正文主导语言复核。CB1113为故意保留的渠道误判噪声'),
        ('履约方式', '保税仓=目的国保税仓清关备货后本地派送；直邮=中国直邮，入境时清关'),
        ('税费条款', 'DDP=商家承担进口税费；DDU=客户作为进口人承担；保税仓订单税费已含入售价'),
        ('客户已缴税费', '客户向海关/承运商直接支付的关税、进口VAT或清关费；不是商家收入'),
        ('机翻中文', '仅供理解，不改变原文主导语言判定；数字、SKU、英文产品词不参与语种判定'),
    ]
    write_table(ws, '附件01字段口径', ['字段', '口径'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件01_跨境多语种工单导出.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '处理规则手册'
    rows = [(rid, r['name'], r['priority'], r['sla'], r['trigger'], r['exclusion'], r['action'], r['esc'])
            for rid, r in RULES.items()]
    write_table(ws, '棉朵BloomBaby · 附件02 跨境客服处理规则手册XR-01~XR-16（唯一规则依据）',
                ['规则编号', '规则名称', '优先级', '首次响应SLA(h)', '触发条件', '排除/边界', '标准动作', '升级条件'], rows,
                [10, 20, 8, 13, 62, 45, 62, 34])
    ws = wb.create_sheet('8类意图体系')
    write_table(ws, '8类意图体系（主意图必填，次意图可空）',
                ['意图编号', '意图名称', '覆盖范围'], INTENTS, [10, 22, 90])
    ws = wb.create_sheet('复合优先级与OD口径')
    rows = [(x[0], x[1], x[2]) for x in ODS]
    write_table(ws, '复合意图优先级与判定口径OD-01~OD-10',
                ['口径编号', '口径名称', '判定内容'], rows, [10, 22, 110])
    save_wb(wb, os.path.join(ATT, '附件02_跨境客服规则手册.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '售后窗口政策'
    rows = [
        ('BW-01', '保税仓无因退货', '保税仓', '签收日+14个日历日，含截止日', '未拆封；卫生品类拆封后不支持无因退', '本地仓RMA；退商品含税价；无单独关税/逆向清关'),
        ('DM-01', '直邮无因退货', '直邮', '签收日+7个日历日，含截止日', '未拆封且可逆向申报；客户承担退回运费', '退款=商品金额-出库运费补贴-逆向申报服务费；客户向海关缴纳税费不由商家退'),
        ('QW-01', '质量/保修故障', '全部', '按品类保修期，不受无因窗口限制', '非安全功能故障；安全隐患按XR-01', '维修/换新/部件补发；商家承担合理费用'),
        ('MF-01', '商家责任/准入不符', '全部', '不受无因窗口限制', '错发、破损、禁限售扣关、DDP重复征收等', '商家承担退款、补偿、退回或销毁成本'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件03 跨境售后窗口与责任政策',
                ['政策编号', '政策名', '履约方式', '窗口/期限', '适用条件', '费用与税费口径'], rows,
                [10, 20, 10, 34, 52, 72])
    ws = wb.create_sheet('品类保修参数')
    rows = [(k, ('无保修' if v == 0 else f'{v}个月'), '自签收日起算', '消耗品/食品/洗护不适用保修，但质量安全问题仍按责任规则处理' if v == 0 else '保修内功能故障按XR-10')
            for k, v in WARRANTY_MONTHS.items()]
    write_table(ws, '品类保修期参数', ['品类', '保修期', '起算', '说明'], rows, [22, 12, 18, 80])
    ws = wb.create_sheet('直邮退货费用参数')
    rows = [
        ('MY', '马来西亚', money('MYR', OUTBOUND_SUBSIDY['MY']), money('MYR', REVERSE_DECL_FEE['MY']), '个人原因直邮退货扣除；客户已缴DDU税费不退'),
        ('SG', '新加坡', money('SGD', OUTBOUND_SUBSIDY['SG']), money('SGD', REVERSE_DECL_FEE['SG']), '同上'),
        ('TH', '泰国', money('THB', OUTBOUND_SUBSIDY['TH']), money('THB', REVERSE_DECL_FEE['TH']), '同上'),
        ('UK', '英国', money('GBP', OUTBOUND_SUBSIDY['UK']), money('GBP', REVERSE_DECL_FEE['UK']), '同上'),
    ]
    write_table(ws, '直邮个人原因退货费用参数（唯一扣费依据）',
                ['市场', '市场名', '出库运费补贴', '逆向申报服务费', '适用说明'], rows, [8, 12, 16, 18, 76])
    ws = wb.create_sheet('善意券参数')
    rows = [
        ('MY', '马来西亚', money('MYR', GOODWILL_COUPON_CAP['MY']), '窗口外个人原因且无争议/平台介入时的一线善意上限'),
        ('SG', '新加坡', money('SGD', GOODWILL_COUPON_CAP['SG']), '同上'),
        ('TH', '泰国', money('THB', GOODWILL_COUPON_CAP['TH']), '同上'),
        ('UK', '英国', money('GBP', GOODWILL_COUPON_CAP['UK']), '同上'),
    ]
    write_table(ws, '窗口外善意券上限参数（可选挽留，不改变窗口判定）',
                ['市场', '市场名', '善意券上限', '适用说明'], rows, [8, 12, 14, 88])
    save_wb(wb, os.path.join(ATT, '附件03_跨境售后政策与保修参数.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '语言匹配口径'
    rows = [
        ('LR-01', '主导语言原则', '回复语言按工单正文主导语言判定，不按渠道、国家、币种或收件地址'),
        ('LR-02', '混合文本原则', '订单号、SKU、品牌名、产品型号、数字和单个英文产品词不参与主导语言判断'),
        ('LR-03', '支持语言', '本题跨境客服中心支持英语、泰语、马来语模板；不出现其他语言工单'),
        ('LR-04', '客户指定例外', '客户明确指定回复语言时从其指定；本批20单无指定例外'),
    ]
    write_table(ws, '附件04 回复语言匹配口径', ['口径编号', '口径名称', '内容'], rows, [10, 18, 110])
    ws = wb.create_sheet('时区矩阵')
    rows = [
        ('SG', '新加坡', 'Asia/Singapore', 'UTC+8', '与北京时间相同'),
        ('MY', '马来西亚', 'Asia/Kuala_Lumpur', 'UTC+8', '与北京时间相同'),
        ('TH', '泰国', 'Asia/Bangkok', 'UTC+7', '折算北京时间=当地时间+1小时'),
        ('UK', '英国', 'Europe/London', 'UTC+0（2025-11-03，冬令时）', '折算北京时间=当地时间+8小时'),
    ]
    write_table(ws, '市场时区矩阵（2025-11-03）', ['市场', '市场名', 'IANA时区', 'UTC偏移', '北京时间折算'], rows,
                [8, 12, 22, 28, 48])
    ws = wb.create_sheet('SLA矩阵')
    rows = [(rid, r['name'], r['priority'], r['sla'], '连续小时；不顺延；加急只排序')
            for rid, r in RULES.items()]
    write_table(ws, '规则首次响应SLA矩阵', ['规则编号', '规则名称', '优先级', 'SLA(h)', '计时口径'], rows,
                [10, 28, 8, 9, 60])
    ws = wb.create_sheet('升级路由矩阵')
    rows = [
        ('质量安全队列', '30分钟', 'XR-01强制', '停用提示、批次冻结、48h根因排查'),
        ('跨境合规队列', '30分钟', 'XR-02强制', '准入清单核对、停售、销毁/放弃授权'),
        ('关税小组', '2小时', '重复征收/金额争议', 'DDP/DDU责任复核与补偿审批'),
        ('清关代理', '2小时', '清关停滞>72h', '查验催办、预计放行日'),
        ('跨境退货队列', '4小时', '直邮窗口内退货', '逆向申报、退货地址、费用扣除复核'),
        ('末端承运商', '2小时', '签收争议', 'POD/照片/GPS核查'),
        ('技术支持队列', '8小时', '电器/高值保修故障', '远程排障、维修/换新方案'),
        ('承运商理赔', '4小时', '内件破损/高值损失', '理赔材料与补发/退款衔接'),
        ('干线物流组', '2小时', '预计送达逾期>5天', '干线查询、丢失判定'),
        ('客服主管', '1小时', 'XR-12强制', '投诉口径、补救授权、回访'),
        ('财务复核队列', '4小时', '重复扣款/多笔交易', '支付流水核验与冲正/退款'),
        ('清关文件组', '2小时', '官方资料请求', '发票、税号、授权文件模板'),
        ('二线客服复核', '4小时', 'XR-16强制', '关闭/转部门/礼貌引导'),
    ]
    write_table(ws, '升级路由矩阵', ['目标队列', '队列响应时限', '触发条件', '职责'], rows, [20, 14, 38, 70])
    save_wb(wb, os.path.join(ATT, '附件04_语言时效与升级路由矩阵.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '关税清关判例'
    rows = [
        ('C-01', 'DDP重复征收', 'DDP订单税费已在checkout收取，承运商派送时又收税', '凭承运商税单补偿重复金额给客户，升级关税小组'),
        ('C-02', 'DDU客户缴税', 'DDU订单客户作为进口人直接向海关/承运商缴税', '该税费不是商家收入，个人原因退货时不由商家退'),
        ('C-03', '准入不符扣关', '商品缺目的国强制准入/登记且不在准售清单', '商家责任，全额退商品+国际出程运费，停售并授权销毁/放弃'),
        ('C-04', '普通查验延误', '海关查验或扫描停滞但无禁限售通知', '按清关/干线延误处理，催办清关代理，不按XR-02'),
        ('C-05', '资料补件', '海关要求税号、身份证、发票或授权文件', '按清关资料规则补件，升级清关文件组'),
        ('C-06', '直邮个人原因退货', '窗口内未拆封且可逆向申报', '退款扣除出库运费补贴与逆向申报服务费；客户承担退回运费'),
        ('C-07', '保税仓本地退货', '目的国保税仓已完成进口清关并本地派送', '退本地仓，退商品含税价；无单独关税退还和逆向清关'),
        ('C-08', '质量/商家责任直邮退回', '质量故障、错发、破损或禁限售属于商家责任', '商家承担退回/销毁与税费损失，不适用个人原因扣费'),
        ('C-09', 'DDU拒付关税', '客户拒绝缴纳进口税费导致退运/销毁', '客户责任，已发生运费和税费不退'),
        ('C-10', '保税仓税后退款', '保税仓订单退货后客户要求单独退关税', '售价已含税，不拆分退关税；按商品含税价退款'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件05 关税清关与跨境退货判例C-01~C-10',
                ['判例编号', '判例名', '事实模式', '处理口径'], rows, [10, 20, 62, 78])
    ws = wb.create_sheet('边界判定矩阵')
    rows = [
        ('B-01', '安全隐患+退款/换新', 'XR-01', 'OD-01安全优先'),
        ('B-02', '禁限售扣关+退款/物流', 'XR-02', 'OD-02合规优先'),
        ('B-03', '差评/曝光威胁+商品瑕疵', 'XR-12', 'OD-03投诉优先（非P0）'),
        ('B-04', '未收到货+退款进度', 'XR-03', 'OD-04履约优先'),
        ('B-05', '无因窗口外+保修内功能故障', 'XR-10', 'OD-05保修优先'),
        ('B-06', '一般年龄/使用/适配咨询', 'XR-11', 'OD-06不触安全事件'),
        ('B-07', '申请日=窗口截止日', '窗口内', 'OD-07含截止日'),
        ('B-08', '渠道国家与正文语言不一致', '按正文主导语言', 'OD-10语言优先于渠道'),
        ('B-09', '招聘/合作/无关内容', 'XR-16', '禁止硬套售后规则'),
    ]
    write_table(ws, '边界判定矩阵', ['边界编号', '事实组合', '正确判定', '依据'], rows, [10, 52, 22, 60])
    ws = wb.create_sheet('输出要求')
    rows = [
        ('RB-01', '规则匹配明细', '20行；主/次意图、唯一规则、依据、动作、升级、语言齐全'),
        ('RB-02', '时效时区折算', '当地创建/UTC偏移/SLA/当地截止/北京时间/是否跨日'),
        ('RB-03', '售后窗口与保修判定', '保税仓/直邮窗口、截止日、内外、保修起止'),
        ('RB-04', '关税清关与退货判例', 'DDP/DDU、扣关/查验/资料请求、退款金额演算'),
        ('RB-05', '升级路由与队列', '升级对象、响应时限、不升级理由'),
        ('RB-06', '命中统计与意图分布', '规则、优先级、语言、履约、升级统计'),
        ('RB-07', '边界与异常说明', 'P0、窗口、保修、税费、语言、无法归类'),
        ('RB-08', '口径说明', '全部公式和唯一数据来源'),
    ]
    write_table(ws, '交付物输出要求', ['要求编号', '工作表', '必备内容'], rows, [10, 24, 96])
    save_wb(wb, os.path.join(ATT, '附件05_关税清关判例与输出口径.xlsx'))


def action_text(t):
    if t['id'] == 'CB1101':
        return f"本地仓RMA退货退款，退商品含税价{money(t['currency'], t['amount'])}；无逆向清关"
    if t['id'] == 'CB1102':
        return f"商家准入不符，全额退商品+运费{money(t['currency'], cb1102_refund())}；暂停泰国直邮销售并授权销毁/放弃"
    if t['id'] == 'CB1103':
        return '提示立即停用，封存推车与批次证据，冻结BB-1000相关批次，48h根因排查'
    if t['id'] == 'CB1104':
        return f"核对DDP缴税记录，凭承运商税单补偿{money(t['currency'], cb1104_compensation())}"
    if t['id'] == 'CB1105':
        return '催办清关查验，回传预计放行日；暂不承诺退款'
    if t['id'] == 'CB1106':
        return f"窗口内直邮退货：退款{money(t['currency'], cb1106_refund())}；客户缴税费{money(t['currency'], t['duty_paid'])}不由商家退，客户承担退回运费"
    if t['id'] == 'CB1107':
        return '核查POD、派送照片与GPS；确认异常后补发或理赔'
    if t['id'] == 'CB1108':
        return '保修内维修/换新；优先远程排障，必要时取件检测'
    if t['id'] == 'CB1109':
        return f"窗口外个人原因不予退货；可按上限{money(t['currency'], GOODWILL_COUPON_CAP[t['market']])}善意券挽留"
    if t['id'] == 'CB1110':
        return '凭破损照片补发或退款，商家承担费用并启动承运商理赔'
    if t['id'] == 'CB1111':
        return '商家承担正确颜色换发或退回成本；复核拣货记录'
    if t['id'] == 'CB1112':
        return '按包装/说明书月龄与冲调比例答复，提示首次添加观察过敏，不作医疗建议'
    if t['id'] == 'CB1113':
        return '先做干线丢失/延误核查；退款进度作为后续处理，不直接关闭'
    if t['id'] == 'CB1114':
        return '主管介入，核验污渍照片，给补救时限与回访节点，统一投诉口径'
    if t['id'] == 'CB1115':
        return '核对两笔支付流水，确认重复后冲正或退款一笔RM42.90'
    if t['id'] == 'CB1116':
        return '核验BLOOM10门槛、商品 exclusions 与下单时间，符合则补差价/补券'
    if t['id'] == 'CB1117':
        return '提供收件人税号填写指引、商业发票副本与承运商提交路径'
    if t['id'] == 'CB1118':
        return '二线复核后礼貌说明非客服范围，转招聘/HR入口或关闭'
    if t['id'] == 'CB1119':
        return '直邮窗口外个人原因不予退货'
    if t['id'] == 'CB1120':
        return '依据床垫/婴儿床尺寸公差和新生儿使用说明答复；不承诺无风险适配'
    return RULES[t['rule']]['action']


def match_basis(t):
    w = window_info(t)
    war = warranty_info(t)
    if t['id'] == 'CB1101':
        return f"保税仓签收{w['delivered']}+14天={w['end']}，申请{BASE_DATE}在窗口内；未拆封个人原因"
    if t['id'] == 'CB1102':
        return '缺泰国食品准入编号被扣关，OD-02优先于普通物流/退款'
    if t['id'] == 'CB1103':
        return '刹车两次意外释放且险些滑坡，OD-01安全优先覆盖退款/换新'
    if t['id'] == 'CB1104':
        return 'DDP税费已含，承运商重复收取£18.40，触发税费争议'
    if t['id'] == 'CB1105':
        return '直邮清关扫描停滞96h>72h，普通查验非禁限售'
    if t['id'] == 'CB1106':
        return f"直邮签收{w['delivered']}+7天={w['end']}，申请日恰在截止日，OD-07窗口内"
    if t['id'] == 'CB1107':
        return '承运商显示签收但客户否认，末端签收争议'
    if t['id'] == 'CB1108':
        return f"辅食机非安全故障；喂养电器保修12个月，签收09-15→保修至{war['end']}，OD-05保修优先"
    if t['id'] == 'CB1109':
        return f"保税仓签收{w['delivered']}+14天={w['end']}，申请{BASE_DATE}窗口外{w['overdue_days']}天"
    if t['id'] == 'CB1110':
        return '外箱压损且玻璃内件破裂，有照片证据'
    if t['id'] == 'CB1111':
        return '订购粉色收到蓝色，属颜色/SKU错发，未见批次异常'
    if t['id'] == 'CB1112':
        return '冲调与六月龄适用性一般咨询，无事故/伤害，OD-06不触XR-01'
    if t['id'] == 'CB1113':
        return '预计10-28送达，11-03逾期6天；退款进度诉求按OD-04从属履约'
    if t['id'] == 'CB1114':
        return '明确一星差评与TikTok曝光威胁，非P0，OD-03投诉优先'
    if t['id'] == 'CB1115':
        return '同一订单出现两笔RM42.90扣款，重复扣款'
    if t['id'] == 'CB1116':
        return '购物车超S$80但优惠码未生效，促销门槛争议'
    if t['id'] == 'CB1117':
        return '海关要求收件人税号与发票副本，属资料请求非禁限售扣关'
    if t['id'] == 'CB1118':
        return '招聘咨询与订单售后无关，OD边界禁止硬套售后规则'
    if t['id'] == 'CB1119':
        return f"直邮签收{w['delivered']}+7天={w['end']}，申请{BASE_DATE}窗口外{w['overdue_days']}天"
    if t['id'] == 'CB1120':
        return '床垫尺寸适配与新生儿使用咨询，无事故/故障'
    return ''


def build_deliverable():
    wb, ws = new_book()
    ws.title = '规则匹配明细'
    rows = []
    for e in EVAL:
        t, dl, esc = e['ticket'], e['deadline'], e['escalation']
        rows.append((t['id'], t['channel'], t['market'], t['mode'], t['language'], intent_label(t['primary']),
                     intent_label(t['secondary']), t['rule'], RULES[t['rule']]['name'], RULES[t['rule']]['priority'],
                     match_basis(t), fmt_dt(dl['local_end']), fmt_dt(dl['cn_end']),
                     esc[0] if esc else '不升级', action_text(t)))
    write_table(ws, '棉朵BloomBaby · 跨境工单规则匹配与处理方案 · Sheet1 规则匹配明细（20/20）',
                ['工单ID', '渠道', '市场', '履约', '回复语言', '主意图', '次意图', '规则', '规则名', '优先级',
                 '判定依据', '当地截止', '北京时间截止', '升级路由', '处置动作'], rows,
                [10, 15, 7, 8, 9, 20, 20, 9, 22, 8, 66, 16, 16, 18, 66])

    ws = wb.create_sheet('时效时区折算')
    rows = []
    for e in EVAL:
        t, dl = e['ticket'], e['deadline']
        rows.append((t['id'], t['market'], t['timezone'], dl['offset'], fmt_dt(dl['created']), dl['sla'],
                     fmt_dt(dl['local_end']), fmt_dt(dl['cn_end']), '跨日' if dl['cross_day'] else '当日'))
    write_table(ws, 'Sheet2 首次响应时限与时区折算（连续小时，加急不改SLA）',
                ['工单ID', '市场', 'IANA时区', 'UTC偏移', '创建时间(当地)', 'SLA(h)', '当地截止', '北京时间截止', '北京日期'], rows,
                [10, 8, 20, 10, 16, 8, 16, 16, 10])

    ws = wb.create_sheet('售后窗口与保修判定')
    rows = []
    for e in EVAL:
        t, w, war = e['ticket'], e['window'], e['warranty']
        if w:
            rows.append((t['id'], t['mode'], w['delivered'].isoformat(), w['days'], w['end'].isoformat(),
                         '窗口内' if w['in_window'] else f"窗口外{w['overdue_days']}天",
                         '无因退货窗口规则', match_basis(t)))
        elif war and t['rule'] == 'XR-10':
            rows.append((t['id'], t['mode'], t['delivered'], f"{war['months']}个月保修", war['end'].isoformat(),
                         '保修内' if war['in_warranty'] else '保修外', '质量/保修规则', match_basis(t)))
    write_table(ws, 'Sheet3 售后窗口与保修判定（保税仓14天/直邮7天，含截止日）',
                ['工单ID', '履约', '签收日', '窗口/保修期', '截止日', '判定', '口径', '说明'], rows,
                [10, 9, 12, 14, 12, 15, 18, 86])

    ws = wb.create_sheet('关税清关与退货判例')
    rows = [
        ('CB1102', '禁限售扣关', 'DDU但商家准入不符', f"全额退商品฿690+运费฿45={money('THB', cb1102_refund())}", 'C-03；XR-02；停售并授权销毁/放弃'),
        ('CB1104', 'DDP重复征收', 'DDP税费已含，承运商重复收£18.40', f"补偿{money('GBP', cb1104_compensation())}", 'C-01；XR-05；关税小组复核'),
        ('CB1105', '普通查验延误', '清关扫描停滞96h，无禁限售通知', '不退款；催办并回传预计放行日', 'C-04；XR-03；清关代理'),
        ('CB1106', 'DDU直邮个人原因退货', '商品RM129；出库补贴RM25；逆向申报RM12；客户海关缴税RM18', f"退款RM129-RM25-RM12={money('MYR', cb1106_refund())}；RM18不由商家退", 'C-02/C-06；XR-09'),
        ('CB1117', '清关资料请求', '海关要求税号与发票副本', '补件，不产生退款', 'C-05；XR-15；清关文件组'),
        ('CB1101', '保税仓本地退货', '税费含入售价，本地仓退回', f"退商品含税价{money('SGD', 39.9)}，不单独退关税", 'C-07/C-10；XR-08'),
    ]
    write_table(ws, 'Sheet4 关税清关与跨境退货判例',
                ['工单ID', '类型', '事实/参数', '金额或处置', '判例与规则'], rows, [10, 20, 60, 52, 42])

    ws = wb.create_sheet('升级路由与队列')
    rows = []
    for e in EVAL:
        t, esc = e['ticket'], e['escalation']
        if esc:
            rows.append((t['id'], t['rule'], esc[0], esc[1], esc[2]))
        else:
            rows.append((t['id'], t['rule'], '不升级', '—', NON_ESCALATION_REASON[t['id']]))
    write_table(ws, 'Sheet5 升级路由与队列（13升级/7不升级）',
                ['工单ID', '规则', '目标队列', '队列响应时限', '触发/不升级理由'], rows, [10, 9, 20, 14, 80])

    ws = wb.create_sheet('命中统计与意图分布')
    rule_counts = Counter(t['rule'] for t in TICKETS)
    pri_counts = Counter(RULES[t['rule']]['priority'] for t in TICKETS)
    lang_counts = Counter(t['language'] for t in TICKETS)
    mode_counts = Counter(t['mode'] for t in TICKETS)
    primary_counts = Counter(t['primary'] for t in TICKETS)
    secondary_counts = Counter(t['secondary'] or '无' for t in TICKETS)
    rows = []
    for rid in RULES:
        rows.append(('规则命中', rid, RULES[rid]['name'], rule_counts[rid], RULES[rid]['priority']))
    for code, name, _ in INTENTS:
        rows.append(('主意图', code, name, primary_counts[code], f'合计{sum(primary_counts.values())}'))
    for code, name, _ in INTENTS:
        rows.append(('次意图', code, name, secondary_counts[code], f'无次意图{secondary_counts["无"]}'))
    rows.append(('次意图', '无', '无次意图', secondary_counts['无'], ''))
    for k in ['P0', 'P1', 'P2', 'P3']:
        rows.append(('优先级', k, '', pri_counts[k], ''))
    for k, v in sorted(lang_counts.items()):
        rows.append(('回复语言', k, '', v, ''))
    for k, v in sorted(mode_counts.items()):
        rows.append(('履约方式', k, '', v, ''))
    rows.append(('升级', '升级/不升级', '', f"{len(ESCALATIONS)}/{len(TICKETS)-len(ESCALATIONS)}", ''))
    write_table(ws, 'Sheet6 命中统计与意图/语言/履约分布（合计20）',
                ['统计维度', '项', '名称', '数量', '补充'], rows, [14, 12, 28, 10, 12])

    ws = wb.create_sheet('边界与异常说明')
    rows = [
        ('B-01', 'CB1103安全覆盖退款', '刹车危险故障且险些滑坡，虽然客户要求退款/换新，仍按XR-01'),
        ('B-02', 'CB1102扣关合规覆盖物流', '缺准入编号不是普通清关延误，按XR-02并停售'),
        ('B-03', 'CB1114投诉覆盖瑕疵', '差评/TikTok曝光威胁非P0但优先于床品污渍，按XR-12'),
        ('B-04', 'CB1113履约覆盖退款进度', '逾期6天先查履约，退款诉求记为次意图'),
        ('B-05', 'CB1108保修覆盖无因窗口', '喂养电器12个月保修，超过无因退货窗口仍按XR-10'),
        ('B-06', 'CB1112/CB1120一般咨询边界', '年龄/冲调/尺寸适配咨询无事故，不触XR-01'),
        ('B-07', 'CB1106第7天边界', '申请日=直邮窗口截止日，按OD-07判窗口内'),
        ('B-08', 'CB1109/CB1119窗口外', '保税仓超2天、直邮超7天，个人原因不退'),
        ('B-09', 'DDP/DDU税费差异', 'CB1104 DDP重复征收补偿；CB1106 DDU客户缴税费不退'),
        ('B-10', 'CB1113语言边界', 'Shopee TH渠道但正文英语，按英语回复'),
        ('B-11', '加急不改SLA', 'CB1102/CB1103/CB1113/CB1114/CB1116加急只排序，规则时效不变'),
        ('B-12', 'CB1118无法归类', '招聘咨询禁止硬套售后规则，二线复核'),
    ]
    write_table(ws, 'Sheet7 边界与异常说明', ['编号', '判例', '说明'], rows, [9, 28, 110])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('规则优先级', '先XR-01/XR-02两条P0，再投诉、履约、税费、退换、保修、咨询、促销与其他；复合意图记录主/次意图'),
        ('售后窗口', '保税仓=签收日+14个日历日；直邮=签收日+7个日历日；申请当地日期≤截止日为窗口内'),
        ('保修', '按品类保修月数自签收日起算；质量/保修优先于无因退货窗口'),
        ('税费', 'DDP商家承担，重复征收凭票补偿；DDU客户承担，客户直接向海关缴纳部分不由商家退'),
        ('直邮退货退款', '个人原因窗口内退款=商品金额-出库运费补贴-逆向申报服务费；客户承担退回运费'),
        ('首次响应', '当地创建时间+规则连续SLA小时，再折算北京时间；不做工作日顺延；加急只排序'),
        ('回复语言', '按工单正文主导语言匹配英语/泰语/马来语，渠道/国家/币种/产品名不改变判定'),
        ('统计口径', '规则/优先级/语言/履约/升级均由20行逐单明细汇总，不手工填数'),
    ]
    write_table(ws, 'Sheet8 口径说明', ['口径项', '内容'], rows, [18, 125])
    save_wb(wb, os.path.join(DEL, '跨境工单规则匹配与处理方案.xlsx'))


def write_stats():
    rule_counts = Counter(t['rule'] for t in TICKETS)
    pri_counts = Counter(RULES[t['rule']]['priority'] for t in TICKETS)
    lang_counts = Counter(t['language'] for t in TICKETS)
    mode_counts = Counter(t['mode'] for t in TICKETS)
    primary_counts = Counter(t['primary'] for t in TICKETS)
    secondary_counts = Counter(t['secondary'] or '无' for t in TICKETS)
    dls = {e['ticket']['id']: e['deadline'] for e in EVAL}
    sorted_cn = sorted(dls.items(), key=lambda kv: kv[1]['cn_end'])
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby跨境多语种工单规则匹配：英/泰/马文、保税仓/直邮、DDP/DDU关税、清关扣留/查验/资料请求、跨时区首次响应与升级路由',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056404918734619 ability文本6个条目，去除后缀[6/6]后pick全选合成[6/6]',
            'ability_pick': [0, 1, 2, 3, 4, 5],
        },
        'coverage': {
            'tickets': len(TICKETS),
            'rules_hit': len(rule_counts),
            'rule_counts': dict(sorted(rule_counts.items())),
            'priority_counts': dict(sorted(pri_counts.items())),
            'language_counts': dict(sorted(lang_counts.items())),
            'mode_counts': dict(sorted(mode_counts.items())),
            'primary_intent_counts': dict(sorted(primary_counts.items())),
            'secondary_intent_counts': dict(sorted(secondary_counts.items())),
            'escalated': len(ESCALATIONS),
            'not_escalated': len(TICKETS) - len(ESCALATIONS),
        },
        'deadlines': {
            'same_beijing_date': sum(not e['deadline']['cross_day'] for e in EVAL),
            'cross_beijing_date': sum(e['deadline']['cross_day'] for e in EVAL),
            'earliest': {'ticket': sorted_cn[0][0], 'beijing': fmt_dt(sorted_cn[0][1]['cn_end'])},
            'latest': {'ticket': sorted_cn[-1][0], 'beijing': fmt_dt(sorted_cn[-1][1]['cn_end'])},
            'rows': {tid: {'sla': d['sla'], 'local_end': fmt_dt(d['local_end']), 'beijing_end': fmt_dt(d['cn_end']), 'utc_offset': d['offset']} for tid, d in sorted(dls.items())},
        },
        'windows': {e['ticket']['id']: {'mode': e['window']['mode'], 'days': e['window']['days'], 'delivered': e['window']['delivered'].isoformat(), 'end': e['window']['end'].isoformat(), 'in_window': e['window']['in_window'], 'overdue_days': e['window']['overdue_days']} for e in EVAL if e['window']},
        'warranty': {e['ticket']['id']: {'months': e['warranty']['months'], 'end': e['warranty']['end'].isoformat(), 'in_warranty': e['warranty']['in_warranty']} for e in EVAL if e['warranty']},
        'policy_parameters': {
            'window_days': WINDOW_DAYS,
            'warranty_months': WARRANTY_MONTHS,
            'outbound_subsidy': OUTBOUND_SUBSIDY,
            'reverse_declaration_fee': REVERSE_DECL_FEE,
            'goodwill_coupon_cap': GOODWILL_COUPON_CAP,
        },
        'customs_refunds': {
            'CB1102_full_refund_THB': cb1102_refund(),
            'CB1104_duplicate_duty_compensation_GBP': cb1104_compensation(),
            'CB1106_refund_MYR': cb1106_refund(),
            'CB1106_customer_paid_tax_not_refunded_MYR': 18.0,
            'CB1106_formula': '129-25-12=92',
        },
        'equations': {
            'rule_counts': 'XR-03/XR-08/XR-09/XR-11各2，其余12条各1，合计20',
            'priority': 'P0×2/P1×7/P2×7/P3×4=20',
            'language': '英语7/泰语7/马来语6=20',
            'mode': '保税仓10/直邮10=20',
            'deadline': '当地创建时间+连续SLA→北京时间；17单当日、3单跨日；最早CB1103 09:25，最晚CB1119 11-04 11:30',
            'windows': 'CB1101 10-22+14=11-05内；CB1109 10-18+14=11-01外2天；CB1106 10-27+7=11-03内；CB1119 10-20+7=10-27外7天',
        },
        'boundary_cases': [
            'CB1103安全覆盖退款', 'CB1102扣关合规覆盖普通物流', 'CB1114投诉覆盖瑕疵',
            'CB1113履约覆盖退款进度', 'CB1108保修覆盖无因窗口', 'CB1112/CB1120一般咨询不触安全',
            'CB1106第7天边界内', 'DDP/DDU税费责任差异', 'CB1113渠道泰国但正文英语', 'CB1118无法归类',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    assert len(TICKETS) == 20 and len({t['id'] for t in TICKETS}) == 20
    rule_counts = Counter(t['rule'] for t in TICKETS)
    assert len(rule_counts) == 16
    for rid in ('XR-03', 'XR-08', 'XR-09', 'XR-11'):
        assert rule_counts[rid] == 2, (rid, rule_counts[rid])
    for rid in set(RULES) - {'XR-03', 'XR-08', 'XR-09', 'XR-11'}:
        assert rule_counts[rid] == 1, (rid, rule_counts[rid])
    pri_counts = Counter(RULES[t['rule']]['priority'] for t in TICKETS)
    assert pri_counts == Counter({'P1': 7, 'P2': 7, 'P3': 4, 'P0': 2}), pri_counts
    lang_counts = Counter(t['language'] for t in TICKETS)
    assert lang_counts == Counter({'英语': 7, '泰语': 7, '马来语': 6}), lang_counts
    mode_counts = Counter(t['mode'] for t in TICKETS)
    assert mode_counts == Counter({'保税仓': 10, '直邮': 10}), mode_counts
    primary_counts = Counter(t['primary'] for t in TICKETS)
    assert primary_counts == Counter({'INT-01': 5, 'INT-02': 4, 'INT-05': 4, 'INT-03': 2,
                                      'INT-04': 2, 'INT-06': 1, 'INT-07': 1, 'INT-08': 1}), primary_counts
    secondary_counts = Counter(t['secondary'] or '无' for t in TICKETS)
    assert secondary_counts == Counter({'无': 9, 'INT-02': 5, 'INT-01': 3, 'INT-05': 2, 'INT-04': 1}), secondary_counts
    assert len(ESCALATIONS) == 13 and len(NON_ESCALATION_REASON) == 7
    dls = {e['ticket']['id']: e['deadline'] for e in EVAL}
    assert sum(not d['cross_day'] for d in dls.values()) == 17
    assert sum(d['cross_day'] for d in dls.values()) == 3
    assert {tid for tid, d in dls.items() if d['cross_day']} == {'CB1116', 'CB1119', 'CB1120'}
    assert fmt_dt(dls['CB1103']['cn_end']) == '2025-11-03 09:25'
    assert fmt_dt(dls['CB1102']['cn_end']) == '2025-11-03 10:05'
    assert fmt_dt(dls['CB1104']['cn_end']) == '2025-11-03 21:10'
    assert fmt_dt(dls['CB1119']['cn_end']) == '2025-11-04 11:30'
    w = {e['ticket']['id']: e['window'] for e in EVAL if e['window']}
    assert w['CB1101']['end'].isoformat() == '2025-11-05' and w['CB1101']['in_window']
    assert w['CB1109']['end'].isoformat() == '2025-11-01' and not w['CB1109']['in_window'] and w['CB1109']['overdue_days'] == 2
    assert w['CB1106']['end'].isoformat() == '2025-11-03' and w['CB1106']['in_window'] and w['CB1106']['overdue_days'] == 0
    assert w['CB1119']['end'].isoformat() == '2025-10-27' and not w['CB1119']['in_window'] and w['CB1119']['overdue_days'] == 7
    war = {e['ticket']['id']: e['warranty'] for e in EVAL if e['warranty']}
    assert war['CB1108']['end'].isoformat() == '2026-09-15' and war['CB1108']['in_warranty']
    assert cb1102_refund() == 735.0
    assert cb1104_compensation() == 18.4
    assert cb1106_refund() == 92.0
    assert GOODWILL_COUPON_CAP['MY'] == 15.0
    print('validate OK: 20单/16规则 P0×2/P1×7/P2×7/P3×4；语言7/7/6；13升级；'
          '17当日+3跨日；CB1106退款RM92')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()


if __name__ == '__main__':
    main()
