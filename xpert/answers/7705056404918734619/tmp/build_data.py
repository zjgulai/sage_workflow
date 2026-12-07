#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056404918734619 · 客户咨询处理工作流/匹配客服处理规则（B3）
场景：棉朵BloomBaby海外运营中心客服组，2025-11-03（双11首日后）待分派工单18张，
须按《客服工单处理规则手册》CS-R01~R14逐单匹配规则、判定升级与回复语言，
输出首次响应时限截止时间。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = '2025-11-03'

# ============ 附件02 客服处理规则手册 ============
# (编号, 名称, 触发条件, 处理动作, 时效h, 优先级, 升级条件, 备注)
RULES = [
 ('CS-R01','订单状态咨询',
  '客户询问订单是否付款/已发货/当前物流节点/预计送达时间，且无异常诉求',
  '查询订单系统，回复当前物流节点与预计送达时间；信息不足时请客户补充订单号',
  8,'P3','—','适用于一切"仅咨询进度"类工单'),
 ('CS-R02','未收到货/物流异常',
  '已过预计送达日仍未收到；物流轨迹停滞>72小时；签收后客户否认收到（含错误签收）',
  '核查物流轨迹→联系承运商→提供补发/退款/签收凭证核查方案',
  4,'P1','物流停滞>7天或签收争议→升级物流专员','同时含"未收到+退款"诉求时按OD-3先解决履约问题'),
 ('CS-R03','退款进度咨询',
  '客户已提交退款申请，询问退款状态或预计到账时间',
  '查询退款单状态，按渠道退款时效回复预计到账区间',
  8,'P3','—','以平台退款单记录为准，口头声称不作为依据'),
 ('CS-R04','退货退款申请（窗口内）',
  '签收后30天内（含第30天）申请退货退款，且非质量/安全问题',
  '引导客户走对应平台退货流程或提供退货地址，登记RMA退货单',
  12,'P2','—','窗口判定：签收日+30天为截止日，申请日≤截止日即窗口内'),
 ('CS-R05','退货窗口外申请',
  '签收后超过30天申请退货，且非质量/安全问题',
  '按售后政策判定：个人原因不予退货并说明政策；可提供一次性挽留优惠券（面额≤$10）',
  12,'P2','客户对拒绝结果有争议→升级客服主管','质量/安全问题不受窗口限制，转CS-R08/CS-R09'),
 ('CS-R06','运输破损/包装损坏',
  '客户收到商品存在运输破损（压坏/淋湿/摔坏/包装严重损毁）',
  '要求客户提供拍照凭证→登记破损→免费补发或全额退款（客户选择）',
  4,'P1','—','凭证齐全后48小时内给出处理方案'),
 ('CS-R07','发错货/与描述不符',
  '客户收到商品与订单SKU/规格/颜色不符',
  '核对订单明细→免费换货或退款，退货运费由商家承担',
  4,'P1','—','换货优先，客户坚持退款则全额退'),
 ('CS-R08','产品质量问题（保修期内）',
  '产品功能故障/质量缺陷，无安全风险，且在保修期内',
  '保修期内免费维修/换新/退款（客户选择）；保修期外转商品中心评估',
  12,'P2','保修期外或批量故障→升级商品中心','保修期自签收日起算，品类保修期见附件03'),
 ('CS-R09','产品安全问题',
  '客户报告已发生或疑似发生的安全事件（卡扣松动/材质安全/吞咽风险/结构断裂等）',
  '立即升级质量安全组：冻结相关SKU销售+48小时内回复客户+启动根因排查',
  1,'P0','强制升级质量安全组','一般性安全咨询（未报告事件）不触发本条，见OD-6'),
 ('CS-R10','使用咨询与安装指导',
  '使用方法/安装/清洗/尺码适配/一般性产品安全咨询（客户未报告安全事件）',
  '提供产品说明书/视频教程/人工指导回复',
  8,'P3','—','不含退换货诉求的纯咨询类'),
 ('CS-R11','账号与支付问题',
  '登录异常/支付失败/重复扣款/扣款金额异常',
  '查询支付与订单记录→说明处理时效，技术类问题转技术支持',
  8,'P3','扣款异常金额>订单金额或涉及多笔→财务复核','重复扣款须在1个工作日内核查'),
 ('CS-R12','促销与价格问题',
  '优惠券/促销价/满减未生效、价格误差、直播专属价咨询',
  '核查促销规则与订单实付→符合规则的补差价或补发优惠券',
  12,'P2','—','促销规则以活动页公示为准'),
 ('CS-R13','投诉与差评升级',
  '情绪激烈投诉/差评威胁/媒体曝光风险/要求经理接管',
  '客服主管接管，24小时内给出解决方案，全程留档',
  4,'P1','强制升级客服主管','安全事件除外（安全事件走CS-R09）'),
 ('CS-R14','无法归类/其他',
  '无法匹配CS-R01~CS-R13任何一条',
  '二线客服复核后重新归类，必要时转对应专业组',
  8,'P3','强制升级二线客服','禁止硬套规则，宁可走R-14'),
]
RULE_MAP = {r[0]: r for r in RULES}

# 判定口径（附件02第二张表 / 附件04）
ORDERS = [
 ('OD-1','安全问题最高优先','凡客户报告已发生或疑似发生的安全事件，一律匹配CS-R09，不受客户表述诉求（退款/退货/投诉）影响','CS-R09'),
 ('OD-2','投诉升级次之','工单含情绪激烈投诉/差评威胁/媒体曝光且非安全事件→匹配CS-R13','CS-R13'),
 ('OD-3','未收到货优先于退款进度','同一工单同时涉及"未收到货"与"退款/补偿"诉求时，先按CS-R02解决履约问题，退款诉求在履约处理后跟进','CS-R02'),
 ('OD-4','退货窗口判定','退货申请按签收日+30天判定窗口：申请日≤截止日→CS-R04；>截止日→CS-R05；质量问题（CS-R08）与安全问题（CS-R09）不受窗口限制','CS-R04/R-05/R-08/R-09'),
 ('OD-5','保修期起算','保修期自签收日起算，品类保修月数见附件03保修参数表','CS-R08'),
 ('OD-6','一般性安全咨询边界','客户仅咨询产品是否安全/适用月龄等、未报告具体安全事件→CS-R10，不触发CS-R09','CS-R10'),
 ('OD-7','多意图归类','工单含多个意图时，按"最需紧急处理的诉求"归类（P0>P1>P2>P3）；仍无法判定→CS-R14','全部'),
 ('OD-8','时效起算','首次响应时限自工单创建时间起算，不因夜间/节假日顺延；加急标记不改变规则归类，仅作处理排序参考','全部'),
 ('OD-9','回复语言','回复语言=客户工单语言：英语工单用英语、西语工单用西班牙语、德语工单用德语；内部处理记录用中文','全部'),
]

# ============ 附件03 售后政策与保修参数 ============
# (类目组, 品类保修期, 退货窗口适用, 备注)
WARRANTY = [
 ('消耗品（纸尿裤/湿巾/洗护/护肤）','无保修','签收30天内质量问题按退换处理','NB-DB01/NB-DB02/NB-Pull/FW-80/BS-300/CM-50'),
 ('喂养（奶瓶/辅食机/吸管杯/水具）','12个月','签收30天内可退换','BF-150/BF-250/FM-02/SC-250/PT-03'),
 ('家居（床品/床垫/隔尿垫/护栏/睡袋）','12个月','签收30天内可退换','BS-4P/CM-90/MP-60/NP-01/SW-01'),
 ('出行大件（婴儿车/安全座椅/提篮/背带）','24个月','签收30天内可退换；CS-200开封使用后不支持无理由退货','BB-1000/BB-1100/CS-200/MB-300/HT-01'),
 ('玩具（益智/感统）','12个月','签收30天内可退换','TK-100/SW-60/TK-Xmas'),
 ('服饰','6个月','签收30天内可退换','CM-Winter'),
 ('配件','6个月','签收30天内可退换','BB-Rain'),
 ('健康监测','12个月','签收30天内可退换','TP-02'),
]

# ============ 附件01 待分派工单（18张，全部2025-11-03创建） ============
# (工单号, 渠道, SKU, 商品, 下单日期, 订单金额, 币种, 签收日期, 物流状态, 创建时间, 加急, 诉求摘要, 匹配规则)
TICKETS = [
 ('GD2025110301','Amazon US','NB-DB01','纸尿裤日用NB','2025-11-01','44.55','USD','—（运输中）','运输中·末次扫描2025-11-02','2025-11-03 08:42','否',
  'My diaper order was supposed to be delivered by Nov 1 but tracking still says in transit. When will it arrive? I need it urgently for my baby.','CS-R02'),
 ('GD2025110302','Amazon DE','CS-200','提篮式安全座椅','2025-10-18','151.00','EUR','2025-10-25','已签收','2025-11-03 09:15','否',
  'Das Gurtsystem der Babyschale fühlt sich locker an. Ich habe Angst um die Sicherheit meines Babys. Ich möchte mein Geld zurück.','CS-R09'),
 ('GD2025110303','TikTok Shop US','BF-150','防胀气奶瓶150ml','2025-10-30','18.99','USD','—（待发货）','待发货','2025-11-03 09:30','否',
  'Hi! Just wondering if my order has shipped yet — can you send me the tracking number?','CS-R01'),
 ('GD2025110304','独立站','MP-60','隔尿床笠60×80','2025-10-20','16.89','USD','2025-10-28','已签收','2025-11-03 10:05','否',
  'My package arrived with a crushed box and the waterproof liner inside is torn. I would like a refund please.','CS-R06'),
 ('GD2025110305','Mercado Libre','TK-100','早教积木100pcs','2025-08-28','512.00','MXN','2025-09-02','已签收','2025-11-03 10:22','否',
  'Hola, recibí los bloques hace más de un mes y quiero devolverlos, no me convencieron.','CS-R05'),
 ('GD2025110306','Amazon US','BB-1000','轻便婴儿车','2025-10-12','219.00','USD','—（运输中）','运输中·末次扫描2025-10-19','2025-11-03 10:40','是',
  'I ordered the stroller on Oct 12 and tracking has not moved since Oct 19. It has been stuck for two weeks!','CS-R02'),
 ('GD2025110307','独立站','BS-300','二类婴儿洗发沐浴','2025-11-01','19.90','EUR','—（待发货）','待发货','2025-11-03 11:00','否',
  'Wie verwende ich das Shampoo? Ist es für Neugeborene Haut geeignet?','CS-R10'),
 ('GD2025110308','Amazon UK','FW-80','婴儿湿巾80抽','2025-10-26','16.50','GBP','2025-10-30','已签收','2025-11-03 11:18','否',
  'I was charged twice! Two payments of £16.50 on my credit card for the same order.','CS-R11'),
 ('GD2025110309','TikTok Shop UK','SC-250','吸管杯250ml','2025-10-30','14.99','GBP','2025-11-02','已签收','2025-11-03 11:35','否',
  'I ordered the pink sippy cup but received a blue one. Can I swap it?','CS-R07'),
 ('GD2025110310','Amazon US','FM-02','辅食料理机','2025-09-10','79.99','USD','2025-09-15','已签收','2025-11-03 11:52','否',
  'The food processor stopped working after three weeks. It is still under warranty right? I want a replacement.','CS-R08'),
 ('GD2025110311','Mercado Libre','NB-Pull','拉拉裤NB','2025-10-25','563.00','MXN','2025-10-27','已签收','2025-11-03 12:10','否',
  'Solicité un reembolso hace 4 días y aún no me depositan. ¿Cuándo me llega?','CS-R03'),
 ('GD2025110312','Amazon US','BS-4P','婴儿床品4件套','2025-10-15','44.99','USD','2025-10-22','已签收','2025-11-03 12:25','是',
  'The sheets arrived covered in dark stains! This is unacceptable. I want a FULL refund right now or I am leaving a 1-star review and posting about it on TikTok!','CS-R13'),
 ('GD2025110313','独立站','CM-90','护脊婴儿床垫90×190','2025-11-02','114.00','USD','—（待发货）','待发货','2025-11-03 12:40','否',
  'Do you have a size guide? Will the 90x190cm mattress fit a standard US crib?','CS-R10'),
 ('GD2025110314','TikTok Shop US','SW-60','婴儿感统球60cm','2025-10-25','21.99','USD','2025-10-31','已签收','2025-11-03 10:00','是',
  'I tried your promo code BLOOM10 at checkout but it did not work. Can you apply the 10% discount manually?','CS-R12'),
 ('GD2025110315','Amazon DE','MB-300','新生儿提篮','2025-10-08','134.00','EUR','—（签收争议）','签收争议·承运商显示10-20已签收，客户否认','2025-11-03 13:20','是',
  'Tracking says my bassinet was delivered on Oct 20 but I never received it. It was probably left at a neighbor\'s or taken. Please help!','CS-R02'),
 ('GD2025110316','Amazon US','TK-100','早教积木100pcs','2025-10-05','27.99','USD','2025-10-12','已签收','2025-11-03 13:45','否',
  'Hi, quick question — are the wooden blocks safe for a 6-month-old baby? Also do you ship to Canada?','CS-R10'),
 ('GD2025110317','Amazon US','NB-DB02','纸尿裤夜用NB+','2025-10-10','40.65','USD','2025-10-15','已签收','2025-11-03 09:30','否',
  'I would like to return these diapers — they were too small and my baby leaked everywhere. I received them on Oct 15 so I am still within the return window right?','CS-R04'),
 ('GD2025110318','TikTok Shop US','BS-300','二类婴儿洗发沐浴','2025-10-18','11.99','USD','2025-10-24','已签收','2025-11-03 14:50','否',
  'Hey! Quick unrelated question — is your company hiring right now? I love your brand!','CS-R14'),
]

# ============ 计算派生值 ============
def parse_dt(s): return datetime.strptime(s, '%Y-%m-%d %H:%M')
def parse_d(s): return datetime.strptime(s, '%Y-%m-%d')

# 保修月数映射（按SKU前缀/品类）
WARRANTY_MONTHS = {}
for grp, months, _, skus in WARRANTY:
    for code in skus.split('/'):
        WARRANTY_MONTHS[code] = 0 if months == '无保修' else int(months.replace('个月',''))

def window_end(sign_date):
    """签收日+30天为退货窗口截止日"""
    return parse_d(sign_date) + timedelta(days=30)

def in_window(sign_date, apply_date='2025-11-03'):
    return parse_d(apply_date) <= window_end(sign_date)

# 逐单升级判定（规则"升级条件"为条件式，须按工单事实判定）
# (工单号, 是否升级, 升级对象, 判定说明)
ESC_MAP = {
 'GD2025110301': ('否','—','过期未收到但末次扫描11-02，停滞<72h且非签收争议，不触发升级'),
 'GD2025110302': ('是','质量安全组','CS-R09强制升级'),
 'GD2025110303': ('否','—','状态咨询无升级条件'),
 'GD2025110304': ('否','—','破损无升级条件'),
 'GD2025110305': ('否','—','窗口外拒绝属规则内处置，客户尚未提出争议'),
 'GD2025110306': ('是','物流专员','末次扫描10-19→11-03停滞15天>7天，触发升级'),
 'GD2025110307': ('否','—','使用咨询无升级条件'),
 'GD2025110308': ('是','财务复核','重复扣款涉及两笔扣款记录，触发财务复核'),
 'GD2025110309': ('否','—','发错货无升级条件'),
 'GD2025110310': ('否','—','保修期内单台故障，不属于保修期外/批量故障'),
 'GD2025110311': ('否','—','退款进度咨询无升级条件'),
 'GD2025110312': ('是','客服主管','CS-R13强制升级'),
 'GD2025110313': ('否','—','使用咨询无升级条件'),
 'GD2025110314': ('否','—','促销问题无升级条件'),
 'GD2025110315': ('是','物流专员','签收争议，触发升级'),
 'GD2025110316': ('否','—','使用咨询无升级条件'),
 'GD2025110317': ('否','—','窗口内退货无升级条件'),
 'GD2025110318': ('是','二线客服','CS-R14强制升级'),
}

results = []
for t in TICKETS:
    (tid, ch, sku, name, od, amt, cur, sign, logi, ctime, urgent, text, rule) = t
    r = RULE_MAP[rule]
    created = parse_dt(ctime)
    deadline = created + timedelta(hours=r[4])
    # 辅助判定字段
    win = None; war = None
    if sign.startswith('2025'):
        win = in_window(sign)
        wm = WARRANTY_MONTHS.get(sku)
        if wm:
            war_end = parse_d(sign) + timedelta(days=30*wm)
            war = '保修内' if parse_d(BASE_DATE) <= war_end else '保修外'
        else:
            war = '消耗品无保修'
    esc_yes, esc_obj, esc_note = ESC_MAP[tid]
    results.append(dict(tid=tid, channel=ch, sku=sku, name=name, order_date=od, amount=amt,
                        currency=cur, sign=sign, logistics=logi, created=ctime, urgent=urgent,
                        text=text, rule=rule, rule_name=r[1], action=r[3], sla_h=r[4],
                        priority=r[5], escalate_cond=r[6], deadline=deadline.strftime('%Y-%m-%d %H:%M'),
                        window=win, warranty=war,
                        esc_yes=esc_yes, esc_obj=esc_obj, esc_note=esc_note))

# 统计
from collections import Counter
rule_cnt = Counter(r['rule'] for r in results)
esc_cnt = Counter(r['esc_obj'] for r in results if r['esc_yes']=='是')
print('规则命中:', dict(rule_cnt))
print('升级分布:', dict(esc_cnt))
for r in results:
    print(r['tid'], r['rule'], r['deadline'], 'win=%s war=%s esc=%s' % (r['window'], r['warranty'], r['esc_obj']))

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    rr = 1
    ws.cell(rr, 1, title).font = TITLE_FONT; rr += 1
    if notes:
        for n in notes:
            ws.cell(rr, 1, n).font = NOTE_FONT; rr += 1
        rr += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(rr, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    rr += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(rr, j, v); c.border = THIN; c.alignment = WRAP
        rr += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 待分派工单导出 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待分派工单'
hdr = ['工单号','渠道','SKU','商品名称','下单日期','订单金额','币种','签收日期','物流状态','工单创建时间','加急标记','客户诉求摘要（原文）']
data = [[t[0],t[1],t[2],t[3],t[4],t[5],t[6],t[7],t[8],t[9],t[10],t[11]] for t in TICKETS]
style_sheet(ws, hdr, data, [14,15,10,20,11,10,7,22,30,17,8,72],
 '棉朵BloomBaby · 附件01 待分派客服工单导出（2025-11-03创建，双11首日后）',
 notes=['口径说明：①本表为客服系统工单导出，客户诉求为原文（含德语/西班牙语工单）；②签收日期"—（运输中/待发货/签收争议）"表示订单尚未签收或签收状态异常；③订单金额为客户实付总额（含运费），币种随渠道；④加急标记为系统/客户标记，不改变规则归类（OD-8）。'])
wb.save(os.path.join(ATT, '附件01_待分派工单导出.xlsx'))

# ---------- 附件02 客服处理规则手册 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '处理规则明细'
hdr = ['规则编号','规则名称','触发条件','处理动作','首次响应时效(h)','优先级','升级条件','备注']
data = [[r[0],r[1],r[2],r[3],'%.0f'%r[4],r[5],r[6],r[7]] for r in RULES]
style_sheet(ws, hdr, data, [10,20,52,52,12,8,34,40],
 '棉朵BloomBaby · 附件02 客服工单处理规则手册（CS-R01~R14，2025-11-03版）',
 notes=['口径说明：①首次响应时限自工单创建时间起算（OD-8），时效单位为小时；②优先级P0紧急>P1高>P2中>P3常规，用于多意图工单归类（OD-7）；③规则编号在判定口径表中被OD-1~OD-9引用。'])
ws2 = wb.create_sheet('判定优先级与边界口径')
hdr2 = ['口径编号','口径名称','判定规则','适用规则']
data2 = [[o[0],o[1],o[2],o[3]] for o in ORDERS]
style_sheet(ws2, hdr2, data2, [10,20,80,20],
 '棉朵BloomBaby · 附件02 客服工单规则判定口径（OD-01~09）',
 notes=['口径说明：①OD-1~OD-3为强制优先级，先于其他判定执行；②OD-4窗口判定以附件01签收日期为准；③OD-9要求按客户工单语言回复。'])
ws3 = wb.create_sheet('渠道处理要求')
hdr3 = ['渠道','处理要求','备注']
data3 = [
 ['Amazon US/DE/UK','须在Seller Central买家消息系统内回复，禁止站外联系买家','平台规则红线'],
 ['TikTok Shop US/UK','通过TikTok Shop客服后台回复','—'],
 ['独立站（Shopify）','通过官网在线客服/邮件回复','—'],
 ['Mercado Libre','通过平台客服系统回复，回复语言为西班牙语（OD-9）','—'],
 ['全渠道','工单处理全程留档，升级工单须记录升级对象与时间','—'],
]
style_sheet(ws3, hdr3, data3, [22,72,20],
 '棉朵BloomBaby · 附件02 渠道工单处理要求',
 notes=['口径说明：渠道处理要求与规则编号独立，匹配规则时不改变CS-R编号归类。'])
wb.save(os.path.join(ATT, '附件02_客服处理规则手册.xlsx'))

# ---------- 附件03 售后政策与保修参数 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '品类保修与退货政策'
hdr = ['品类组','包含SKU','保修期','退货政策','备注']
data = []
for grp, months, win, skus in WARRANTY:
    data.append([grp, skus, months, win,
                 'CS-200安全座椅开封使用后不支持无理由退货' if 'CS-200' in skus else '—'])
style_sheet(ws, hdr, data, [30,56,10,34,42],
 '棉朵BloomBaby · 附件03 品类保修期与退货政策（2025-11-03版）',
 notes=['口径说明：①保修期自签收日起算（OD-5），消耗品无保修但签收30天内质量问题按退换处理；②退货窗口=签收日+30天，申请日在截止日及之前为窗口内；③安全座椅CS-200开封使用后仅质量/安全问题可退换。'])
ws2 = wb.create_sheet('退货窗口计算示例')
hdr2 = ['签收日期','窗口截止日（签收+30天）','2025-11-03申请判定','说明']
data2 = [
 ['2025-10-15','2025-11-14','窗口内','10-15+30天=11-14，11-03≤11-14'],
 ['2025-10-25','2025-11-24','窗口内','10-25+30天=11-24'],
 ['2025-09-02','2025-10-02','窗口外','09-02+30天=10-02，11-03>10-02'],
 ['2025-09-15','2025-10-15','窗口外','09-15+30天=10-15'],
]
style_sheet(ws2, hdr2, data2, [14,20,14,50],
 '棉朵BloomBaby · 附件03 退货窗口计算示例',
 notes=['口径说明：窗口截止日=签收日期+30个自然日；申请日在截止日及之前为窗口内（CS-R04），之后为窗口外（CS-R05）。'])
wb.save(os.path.join(ATT, '附件03_售后政策与保修参数.xlsx'))

# ---------- 附件04 规则匹配判定口径与输出要求 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配判定口径'
hdr = ['项目','内容']
data = [
 ['任务范围','对附件01全部18张工单逐单匹配唯一处理规则（CS-R01~R14），不得遗漏、不得重复归类'],
 ['判定顺序','先执行OD-1~OD-3强制优先级→再按OD-4~OD-7边界口径→最后按触发条件唯一匹配；多意图按OD-7取最紧急诉求'],
 ['无法归类','任何工单若无法匹配CS-R01~R13，必须匹配CS-R14并注明原因，禁止强行归类'],
 ['时效计算','首次响应截止时间=工单创建时间+对应规则时效（小时），须精确到分钟，跨天不顺延（OD-8）'],
 ['升级判定','按规则"升级条件"列判定：强制升级项必须标注升级对象；条件触发项按工单事实判定是否升级'],
 ['回复语言','按OD-9：德语工单→德语回复、西语工单→西语回复、英语工单→英语回复'],
 ['加急标记','加急=是仅作处理排序参考，不改变规则编号与时效计算（OD-8）'],
 ['输出要求','输出《工单规则匹配与处理方案》：匹配明细（18行）、规则命中统计、边界与异常工单说明、时效与升级检查四部分'],
]
style_sheet(ws, hdr, data, [16,110],
 '棉朵BloomBaby · 附件04 规则匹配判定口径与输出要求（2025-11-03版）',
 notes=['口径说明：本表为任务级判定口径，与附件02规则手册配合使用；所有判定须可由附件01~03数据独立复算。'])
wb.save(os.path.join(ATT, '附件04_规则匹配判定口径与输出要求.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '规则匹配明细'
hdr = ['工单号','渠道','SKU','商品','客户诉求摘要','匹配规则','规则名称','判定依据','处理动作','首次响应时限(h)','响应截止时间','优先级','是否升级','升级对象','回复语言']
lang_map = {'Amazon DE':'德语','Mercado Libre':'西班牙语'}
data = []
for r in results:
    lang = '英语'
    if 'DE' in r['channel'] or r['channel']=='独立站' and r['currency']=='EUR': lang='德语'
    if r['channel']=='Mercado Libre': lang='西班牙语'
    # 细化：独立站EUR工单为德语站点
    if r['channel']=='独立站' and r['currency']=='EUR': lang='德语'
    basis = {
     'CS-R01':'正常订单状态咨询，无异常诉求',
     'CS-R02':'已过预计送达日未收到/物流停滞>72h/签收争议',
     'CS-R03':'已提交退款申请询问进度',
     'CS-R04':'签收10-15→窗口截止11-14，申请11-03窗口内，非质量问题',
     'CS-R05':'签收09-02→窗口截止10-02，申请11-03窗口外，个人原因',
     'CS-R06':'运输破损（压坏+内件撕裂）',
     'CS-R07':'收到商品与订单规格不符（粉/蓝）',
     'CS-R08':'功能故障+保修期内（喂养类12个月，签收09-15→保修至2026-09-15）',
     'CS-R09':'OD-1安全优先：客户报告卡扣安全隐患（已发生/疑似安全事件）',
     'CS-R10':'纯使用/安装/一般性安全咨询，未报告安全事件（OD-6）',
     'CS-R11':'重复扣款，支付异常',
     'CS-R12':'促销码未生效，价格问题',
     'CS-R13':'OD-2：情绪激烈+差评/社媒威胁',
     'CS-R14':'无法匹配CS-R01~R13，与订单/售后无关的咨询',
    }[r['rule']]
    esc = r['esc_yes']
    esc_obj = r['esc_obj'] if r['esc_yes']=='是' else '—'
    data.append([r['tid'],r['channel'],r['sku'],r['name'],r['text'][:40],r['rule'],r['rule_name'],
                 basis,r['action'],'%.0f'%r['sla_h'],r['deadline'],r['priority'],esc,esc_obj,lang])
style_sheet(ws, hdr, data, [14,15,10,18,42,9,18,52,50,12,17,8,8,16,10],
 '棉朵BloomBaby · 工单规则匹配与处理方案（基准日2025-11-03）· 规则匹配明细',
 notes=['口径说明：①匹配规则按附件02 CS-R01~R14+OD-01~09判定；②响应截止时间=工单创建时间+规则时效（OD-8不顺延）；③升级对象取自规则"升级条件"列，强制升级项已标注；④回复语言按OD-9。'])

ws2 = wb.create_sheet('规则命中统计')
hdr2 = ['匹配规则','规则名称','命中工单数','占比(÷18)','优先级','涉及工单号']
data2 = []
for code in [r[0] for r in RULES]:
    ids = [r['tid'] for r in results if r['rule']==code]
    if not ids: continue
    data2.append([code, RULE_MAP[code][1], len(ids), '%.1f%%'%(len(ids)/18*100), RULE_MAP[code][5], '、'.join(i[-4:] for i in ids)])
data2.append(['合计','—','18','100.0%','—','—'])
style_sheet(ws2, hdr2, data2, [10,20,10,10,8,40],
 '棉朵BloomBaby · 规则命中统计（18张工单）',
 notes=['口径说明：占比=命中工单数÷18张总工单；CS-R02命中3张（T01过期/T06停滞/T15签收争议），CS-R10命中3张。'])

ws3 = wb.create_sheet('边界与异常工单说明')
hdr3 = ['工单号','规则','边界/异常点','判定说明']
data3 = [
 ['GD2025110302','CS-R09','安全优先覆盖退款诉求','客户同时要求退款，但按OD-1安全事件优先→匹配CS-R09；时效1h为全表最紧；强制升级质量安全组+冻结SKU'],
 ['GD2025110305','CS-R05','退货窗口外','签收09-02+30天=截止10-02，申请11-03已超窗口41天；客户理由"不喜欢"属个人原因→不予退货，可给≤$10挽留券'],
 ['GD2025110306','CS-R02','物流停滞>7天触发升级','末次扫描10-19→11-03已停滞15天>7天→除4h响应外须升级物流专员'],
 ['GD2025110310','CS-R08','窗口外但保修期内','签收09-15已超30天退货窗口，但诉求为保修换新非退货；喂养类保修12个月→保修内→CS-R08'],
 ['GD2025110315','CS-R02','签收争议','承运商显示10-20签收但客户否认收到→按CS-R02签收争议处理→升级物流专员核查签收凭证'],
 ['GD2025110316','CS-R10','一般性安全咨询不触发R-09','客户问"积木对6月龄是否安全"属一般咨询未报告事件→OD-6→CS-R10'],
 ['GD2025110317','CS-R04','窗口内退货','签收10-15+30天=截止11-14，申请11-03窗口内；客户理由为尺码不满意非质量问题→CS-R04'],
 ['GD2025110318','CS-R14','无法归类','招聘咨询与订单/售后无关→CS-R14→二线客服复核后可礼貌回复并关闭'],
 ['GD2025110308','CS-R11','扣款异常财务复核','重复扣款£16.50→按规则升级条件"扣款异常"→财务复核（金额未超订单金额，不强制）'],
]
style_sheet(ws3, hdr3, data3, [14,9,40,80],
 '棉朵BloomBaby · 边界与异常工单说明',
 notes=['口径说明：本表覆盖OD-1/OD-4/OD-5/OD-6/OD-7边界判定与升级触发项，供复核。'])

ws4 = wb.create_sheet('时效与升级检查')
hdr4 = ['工单号','匹配规则','时效(h)','创建时间','响应截止','是否当日内','是否升级','升级对象','升级判定说明']
data4 = []
for r in results:
    dl = r['deadline']
    same_day = dl.startswith('2025-11-03')
    data4.append([r['tid'],r['rule'],'%.0f'%r['sla_h'],r['created'],dl,'是' if same_day else '否',
                  r['esc_yes'], r['esc_obj'] if r['esc_yes']=='是' else '—', r['esc_note']])
data4.append(['合计','—','—','—','—','18/18当日内','6张需升级','质量安全组1/物流专员2/客服主管1/二线客服1/财务复核1','—'])
style_sheet(ws4, hdr4, data4, [14,9,9,17,17,10,8,20],
 '棉朵BloomBaby · 时效与升级检查（基准日2025-11-03）',
 notes=['口径说明：①全部18张工单首次响应截止时间均在2025-11-03当日内（最晚23:52）；②升级工单6张：GD0302质量安全组、GD0306/GD0315物流专员、GD0312客服主管、GD0318二线客服、GD0308财务复核。'])
wb.save(os.path.join(DEL, '工单规则匹配与处理方案.xlsx'))

# ---------- derived.json ----------
json.dump(dict(base_date=BASE_DATE, n_tickets=len(results),
               results=[{k:v for k,v in r.items() if k not in ('text',)} for r in results],
               texts={r['tid']: r['text'] for r in results},
               rule_counts=dict(rule_cnt), escalate=dict(esc_cnt),
               warranty=WARRANTY, orders=ORDERS, rules=[list(r) for r in RULES]),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
