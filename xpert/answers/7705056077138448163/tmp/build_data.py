#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056077138448163 · 客户投诉处理工作流/制定投诉解决方案
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
方案/金额/审批/SLA全部由 solve() 按规则计算，保证可复算。
"""
import os, sys, json, re
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave56_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

NOW = datetime(2025, 11, 1, 9, 0)          # 方案制定基准时间（附件01声明）
ASOF = '2025-11-01'

# ============ 1. 投诉工单数据（附件02） ============
# (id, ch, tier, order_no, order_date, amt, ccy, items, ship, ctype, sev, verdict,
#  desc, 涉事件, expect, received, refund_initiated, agent)
# items=订单商品 'SKU×qty+SKU×qty'；涉事件=争议商品（补发成本口径）；refund_initiated仅退款未到账用
C = [
 ('CP-1001','AMZ-US','普通','AMZ-88421033','2025-10-18',59.80,'USD','NB-DB01×2+FW-80×1','运输中-超时','物流延误','P1','属实','订单10-18下单承诺10-24送达，今日仍显示运输中','', '退款','2025-10-30 10:15','', '陈晨'),
 ('CP-1002','AMZ-US','VIP','AMZ-90117742','2025-10-22',199.00,'USD','BB-1000×1','派送中-正常','未收到货','P0','属实','高价婴儿车派送延误，客户多次来电催问','BB-1000×1','补发','2025-11-01 07:30','', '陈晨'),
 ('CP-1003','AMZ-DE','普通','DE-55201','2025-10-15',34.90,'EUR','FW-80×3','已签收-按时','包裹破损','P2','部分属实','反馈外箱压瘪，抽查3包内件2包完好1包边角折损','FW-80×1','退款','2025-10-31 14:00','', '李楠'),
 ('CP-1004','AMZ-DE','VIP','DE-51002','2025-10-10',89.00,'EUR','CM-90×1','已签收-按时','质量问题','P0','属实','床垫异味刺鼻且硬度不均，婴儿拒睡','CM-90×1','退款+补偿','2025-10-29 09:00','', '王倩'),
 ('CP-1005','AMZ-UK','普通','UK-77310','2025-10-25',49.80,'GBP','SC-250×2','已签收-按时','描述不符','P1','属实','商品页标注可360度旋转，实物吸管固定不可旋转','SC-250×1','退差价','2025-10-31 20:00','', '赵一帆'),
 ('CP-1006','TT-US','普通','TT-3301','2025-10-28',39.99,'USD','TK-100×1+SW-60×1','已签收-按时','质量问题','P1','属实','积木掉漆且感统球接缝开胶','TK-100×1+SW-60×1','退货','2025-11-01 08:00','', '孙悦'),
 ('CP-1007','TT-UK','VIP','TT-UK-881','2025-10-12',28.00,'GBP','NB-Pull×2','已签收-按时','发错漏发','P1','部分属实','反馈少发1包拉拉裤，仓库记录实发2包其中1包运输中丢失','NB-Pull×1','补发','2025-10-30 16:30','', '周凯'),
 ('CP-1008','ML-MX','普通','MX-99201','2025-10-08',599.00,'MXN','NB-DB01×1+FW-80×2','已签收-按时','退款未到账','P2','属实','10-20申请退款平台已同意，至今未到账','', '催办','2025-10-30 11:00','2025-10-20', '吴桐'),
 ('CP-1009','SF-US','普通','SF-5521','2025-10-26',45.00,'USD','BF-150×1+SC-250×1','已签收-按时','物流延误','P2','不属实','称未收到货但物流显示已签收，客户称未授权','', '退款','2025-10-31 09:30','', '郑好'),
 ('CP-1010','SF-EU','VIP','SF-EU-118','2025-09-28',119.00,'EUR','TK-100×3+SW-60×1','退回-拒收','包裹破损','P1','属实','外箱严重破损内件积木散落，感统球缺失','TK-100×1+SW-60×1','退款','2025-10-27 15:00','', '冯雪'),
 ('CP-1011','AMZ-US','普通','AMZ-77412','2025-10-20',22.50,'USD','CM-50×1','已签收-按时','质量问题','P2','部分属实','护臀膏质地偏稀但未过期，轻微不适','CM-50×1','部分退款','2025-10-30 13:00','', '蒋丽'),
 ('CP-1012','AMZ-US','普通','AMZ-66021','2025-10-05',18.90,'USD','NB-DB02×1','已签收-超时','物流延误','P1','属实','承诺10-12送达实际10-19签收，超时7天','NB-DB02×1','退款','2025-10-29 10:00','', '陈晨'),
 ('CP-1013','AMZ-DE','普通','DE-60088','2025-10-24',56.00,'EUR','BF-250×1+FM-02×1','已签收-按时','发错漏发','P1','属实','实收为BF-150而非下单BF-250，型号发错','BF-250×1','换货','2025-10-31 17:00','', '李楠'),
 ('CP-1014','AMZ-UK','普通','UK-78102','2025-10-14',32.00,'GBP','FW-80×4','已签收-按时','包裹破损','P2','不属实','称4包全部受潮，但仓储质检与快递签收照均正常','', '退款','2025-10-30 08:00','', '赵一帆'),
 ('CP-1015','TT-US','普通','TT-3355','2025-10-30',19.99,'USD','SW-60×1','已签收-按时','描述不符','P2','待核实','称页面标注可充气但实物为实心款，客服已向设计组核实页面参数','SW-60×1','退货','2025-11-01 07:00','', '孙悦'),
 ('CP-1016','ML-MX','普通','MX-10442','2025-10-19',450.00,'MXN','NB-Pull×1','退回-拒收','未收到货','P1','属实','包裹派送三次无人签收后退回，客户称当时在家','NB-Pull×1','重发','2025-10-30 12:00','', '吴桐'),
 ('CP-1017','AMZ-US','VIP','AMZ-99301','2025-10-27',89.00,'USD','TK-Xmas×1+TK-100×1','已签收-按时','质量问题','P0','部分属实','圣诞积木掉漆属实，另称感统球有异味未证实','TK-Xmas×1','退款','2025-11-01 06:00','', '陈晨'),
 ('CP-1018','AMZ-DE','普通','DE-62017','2025-10-21',42.00,'EUR','SW-01×1','已签收-按时','发错漏发','P2','不属实','称漏发说明书，仓储扫码记录已附说明书','', '补发','2025-10-31 10:30','', '李楠'),
 ('CP-1019','TT-UK','普通','TT-UK-902','2025-10-15',36.00,'GBP','BS-4P×1+CM-50×1','已签收-按时','包裹破损','P1','属实','床品四件套一角开线，用户要求退货退款','BS-4P×1','退货退款','2025-10-29 14:00','', '周凯'),
 ('CP-1020','AMZ-US','普通','AMZ-10293','2025-10-02',15.90,'USD','FW-80×3','已签收-超时','物流延误','P2','部分属实','物流超时属实但客户未及时查看物流，延误3天','FW-80×1','退款','2025-10-28 16:00','', '陈晨'),
 ('CP-1021','SF-US','VIP','SF-6102','2025-10-30',59.00,'USD','NP-01×1+MP-60×1','派送中','未收到货','P1','待核实','物流显示派送中，客户称未收到任何通知，客服已联系承运商核实','', '催办','2025-11-01 05:30','', '郑好'),
 ('CP-1022','AMZ-UK','普通','UK-79033','2025-10-23',27.50,'GBP','NB-DB01×1','已签收-按时','质量问题','P1','属实','尿不湿内层SAP结块，吸收性差','NB-DB01×1','部分退款','2025-10-30 09:30','', '赵一帆'),
 ('CP-1023','TT-US','普通','TT-3402','2025-10-29',24.99,'USD','TK-100×2','已签收-按时','发错漏发','P2','属实','应发2盒实发1盒，少发1盒积木','TK-100×1','补发','2025-11-01 04:00','', '孙悦'),
 ('CP-1024','AMZ-US','普通','AMZ-11203','2025-10-16',199.00,'USD','BB-1000×1','派送中-超时','物流延误','P0','属实','高价婴儿车物流异常，客户多次来电','BB-1000×1','退款','2025-10-30 07:00','', '陈晨'),
 ('CP-1025','AMZ-DE','普通','DE-63310','2025-10-26',38.00,'EUR','BS-300×2','已签收-按时','质量问题','P2','不属实','称沐浴露有颗粒物，实验室检测报告显示正常','', '退款','2025-10-31 12:00','', '李楠'),
 ('CP-1026','ML-MX','VIP','MX-11088','2025-10-25',799.00,'MXN','TK-100×2+SW-60×1','已签收-按时','描述不符','P1','属实','详情页标注积木为食品级木材，实物为普通松木未标注等级','TK-100×1','部分退款','2025-10-31 18:00','', '吴桐'),
 ('CP-1027','AMZ-US','普通','AMZ-12077','2025-10-30',27.90,'USD','SC-250×1','派送中','未收到货','P2','待核实','派送照片显示放门口，客户称未发现包裹','SC-250×1','核实','2025-11-01 08:30','', '陈晨'),
 ('CP-1028','SF-EU','普通','SF-EU-140','2025-10-17',64.00,'EUR','CM-Winter×1+BS-300×1','已签收-按时','包裹破损','P1','属实','连体睡衣一处破洞，洗护液瓶盖裂开','CM-Winter×1+BS-300×1','补发','2025-10-30 15:00','', '冯雪'),
 ('CP-1029','AMZ-UK','普通','UK-80119','2025-10-11',41.00,'GBP','BF-150×2','已签收-按时','发错漏发','P1','部分属实','实收1只瓶子属实，另称吸管缺失未证实','BF-150×1','换货','2025-10-29 11:00','', '赵一帆'),
 ('CP-1030','TT-US','VIP','TT-3501','2025-10-20',45.00,'USD','MP-60×1+NP-01×1','已签收-按时','描述不符','P1','属实','页面标注防水等级IPX6，实测仅防泼水','MP-60×1','退货退款','2025-10-30 10:00','', '孙悦'),
 ('CP-1031','AMZ-US','普通','AMZ-13002','2025-10-24',33.00,'USD','NP-01×1','派送中-超时','物流延误','P1','属实','婴儿床围栏派送延误，承诺10-30仍未到','NP-01×1','退款','2025-10-31 08:00','', '陈晨'),
 ('CP-1032','AMZ-DE','VIP','DE-64055','2025-10-13',75.00,'EUR','TK-100×2+TK-Xmas×1','已签收-按时','质量问题','P1','属实','积木木刺扎手且圣诞款掉漆严重','TK-100×2+TK-Xmas×1','换货','2025-10-29 16:30','', '李楠'),
 ('CP-1033','TT-UK','普通','TT-UK-945','2025-10-27',22.00,'GBP','FW-80×2','派送中','未收到货','P2','不属实','物流显示已派送至驿站，客户未取件','', '催办','2025-11-01 09:00','', '周凯'),
 ('CP-1034','AMZ-US','普通','AMZ-14088','2025-10-21',48.00,'USD','BS-4P×1','已签收-按时','描述不符','P2','部分属实','四件套实为三件套+枕套，页面4件套表述有歧义','BS-4P×1','部分退款','2025-10-30 14:30','', '陈晨'),
 ('CP-1035','ML-MX','普通','MX-12001','2025-10-30',350.00,'MXN','FW-80×1+CM-50×1','已签收-按时','包裹破损','P2','待核实','客户上传照片模糊，仓储待调取打包视频','FW-80×1+CM-50×1','核实','2025-11-01 07:30','', '吴桐'),
 ('CP-1036','AMZ-US','VIP','AMZ-15019','2025-10-25',156.00,'USD','CS-200×1+TP-02×1','已签收-按时','质量问题','P0','属实','安全座椅卡扣失灵存在安全隐患，体温计测温偏差','CS-200×1+TP-02×1','全额退款+补偿','2025-11-01 03:00','', '陈晨'),
 ('CP-1037','AMZ-DE','普通','DE-65071','2025-10-22',16.50,'EUR','CM-50×2','已签收-按时','质量问题','P2','属实','护臀膏两支均有油水分离现象，质地异常','CM-50×1','部分退款','2025-10-31 16:00','', '李楠'),
]

# ============ 2. 规则常量（附件01镜像，供求解器使用） ============
VERDICTS = ['属实', '部分属实', '不属实', '待核实']
SLA_FIRST = {'P0': 4, 'P1': 12, 'P2': 24}          # 首响时限（小时）
SLA_RESOLVE = {'P0': 24, 'P1': 48, 'P2': 72}      # 解决方案时限（小时）
SLA_VERIFY = 24                                   # 待核实工单补充证据时限
# 善意补偿费率（订单金额USD）与上限
COMP_RATE = {('属实','P0'):0.05, ('属实','P1'):0.02, ('属实','P2'):0.01,
             ('部分属实','P0'):0.03, ('部分属实','P1'):0.015, ('部分属实','P2'):0.005}
COMP_CAP = {'P0':20.0, 'P1':10.0, 'P2':5.0}        # 普通客户上限USD；VIP×1.5
# 部分退款比例（订单金额USD）
PARTIAL = {('物流延误','部分属实'):0.50, ('未收到货','部分属实'):0.50,
           ('包裹破损','部分属实'):0.30, ('发错漏发','部分属实'):0.30,
           ('质量问题','部分属实','P0'):0.50, ('质量问题','部分属实','P1'):0.25, ('质量问题','部分属实','P2'):0.10,
           ('描述不符','属实'):0.30, ('描述不符','部分属实'):0.15,
           ('质量问题','属实','P1'):0.50, ('质量问题','属实','P2'):0.20}
ROOT_CAUSE = {'物流延误':'承运商配送','未收到货':'承运商配送','包裹破损':'包装运输',
              '发错漏发':'仓储拣货','退款未到账':'支付渠道','质量问题':'产品质量','描述不符':'页面描述'}
PREVENT = {'承运商配送':'与承运商重谈时效SLA并启用物流异常预警；超时单自动触发客诉前置','包装运输':'加固外箱与内衬，破损件拍照留证纳入承运商索赔',
           '仓储拣货':'拣货复核率提升至双扫，发货视频留存30天','支付渠道':'退款时效SLA监控，超5工作日自动催办',
           '产品质量':'批次抽检+来料检验升级，安全敏感类目100%全检','页面描述':'详情页参数与实物对版审核，变更双人确认',
           '待判定':'核实完成后按根因归类并回填预防措施','客户误解':'强化签收凭证与物流节点短信通知'}
RESEND_WORDS = ('补发', '重发', '换货')
TT_CH = {'TT-US', 'TT-UK'}
TT_RETURN_TYPES = {'包裹破损', '发错漏发', '质量问题', '描述不符'}

# SKU成本与库存（附件03）
STOCK = {s: '现货' for s in W.SKU_ECON}
STOCK['TK-Xmas'] = '缺货-补货中'; STOCK['BB-1100'] = '缺货-补货中'

def parse_items(s):
    out = []
    if not s: return out
    for part in s.split('+'):
        m = re.match(r'([A-Za-z0-9\-]+)×(\d+)', part.strip())
        if m: out.append((m.group(1), int(m.group(2))))
    return out

def resend_cost(s):
    # Decimal 乘加后 HALF_UP 取分，避免 float 乘法伪影（如 63.25*0.3=18.97499…）
    return float(sum(Decimal(str(W.SKU_ECON[sku]['cost'])) * q for sku, q in parse_items(s))
                 .quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def all_in_stock(s):
    return all(STOCK.get(sku, '现货') == '现货' for sku, _ in parse_items(s))

def r2(x): return W.r2(x)

def rmul(a, b):
    # 先 Decimal 精确乘再 HALF_UP 取分：R-04「四舍五入至分」按十进制精确值口径
    return float((Decimal(str(a)) * Decimal(str(b))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def rsum2(xs):
    return float(sum(Decimal(str(x)) for x in xs).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def solve(c):
    (cid, ch, tier, ono, odate, amt, ccy, items, ship, ctype, sev, verdict,
     desc, dispute, expect, received_s, refund_init, agent) = c
    order_usd = r2(W.to_usd(amt, ccy))
    recv = datetime.strptime(received_s, '%Y-%m-%d %H:%M')
    first_h = SLA_FIRST[sev]; res_h = SLA_VERIFY if verdict == '待核实' else SLA_RESOLVE[sev]
    first_dl = recv + timedelta(hours=first_h); res_dl = recv + timedelta(hours=res_h)
    first_over = NOW > first_dl; res_over = NOW > res_dl
    refund = comp = rcost = 0.0; remedy = ''; note = ''
    # TT退货窗口15天：签收日=下单日+渠道标准妥投时效（附件03声明估算口径）
    signed_d = None
    if ship.startswith('已签收'):
        sd = (datetime.strptime(odate, '%Y-%m-%d') + timedelta(days=TRANSIT[ch])).date()
        signed_d = (recv.date() - sd).days
    tt_return = (ch in TT_CH and verdict in ('属实', '部分属实') and ctype in TT_RETURN_TYPES
                 and '退货' in expect and ship.startswith('已签收') and signed_d is not None and signed_d <= 15)

    if verdict == '待核实':
        remedy = '先核实后处理'; note = '24h内补充物流/仓储证据后再定方案'
    elif verdict == '不属实':
        remedy = '升级人工挽留' if sev == 'P0' else '证据说明拒绝'
        note = '附签收凭证/质检报告/仓储记录反驳'
    elif tt_return:
        remedy = '退货退款'; refund = order_usd
        note = f'TikTok Shop {signed_d}天≤15天无理由窗口内优先退货退款'
    elif ctype == '退款未到账':
        remedy = '退款时效确认'; note = '确认平台退款时效并跟进'
    elif ctype in ('物流延误', '未收到货'):
        # 物流延误须超时/退回才成立；未收到货属实即成立（派送中亦可）
        late = (ctype == '未收到货') or ('超时' in ship or '退回' in ship or ship == '运输中')
        if not late:
            remedy = '证据说明跟进'; note = '物流未超承诺时效，先安抚并给物流节点'
        elif any(w in expect for w in RESEND_WORDS) and dispute and all_in_stock(dispute):
            remedy = '补发替代'; rcost = resend_cost(dispute); note = '客户选择实物补发且SKU现货'
        elif any(w in expect for w in RESEND_WORDS) and dispute and not all_in_stock(dispute):
            remedy = '全额退款'; refund = order_usd; note = '客户要补发但SKU缺货，转全额退款'
        else:
            remedy = '全额退款' if verdict == '属实' else f"部分退款{int(PARTIAL[(ctype,'部分属实')]*100)}%"
            refund = order_usd if verdict == '属实' else rmul(order_usd, PARTIAL[(ctype, '部分属实')])
            note = '按方案矩阵执行'
    elif ctype == '包裹破损':
        if verdict == '属实':
            if '退款' in expect:
                remedy = '全额退款'; refund = order_usd
            elif dispute and all_in_stock(dispute):
                remedy = '补发破损件'; rcost = resend_cost(dispute)
            else:
                remedy = '全额退款'; refund = order_usd; note = '涉事件缺货转全额退款'
        else:
            remedy = '部分退款30%'; refund = rmul(order_usd, 0.30)
    elif ctype == '发错漏发':
        if verdict == '属实':
            if dispute and all_in_stock(dispute):
                remedy = '补发缺失件' if '漏发' in desc or '少发' in desc else '退回换货'
                remedy = '补发缺失件' if ('少发' in desc or '漏发' in desc) else '退回换货'
                rcost = resend_cost(dispute)
            else:
                remedy = '全额退款'; refund = order_usd; note = '涉事件缺货转全额退款'
        else:
            # 部分属实：漏发/发错属实部分→补发缺失件；无涉事件→部分退款30%
            if dispute and all_in_stock(dispute):
                remedy = '补发缺失件'; rcost = resend_cost(dispute)
            elif dispute and not all_in_stock(dispute):
                remedy = '部分退款30%'; refund = rmul(order_usd, 0.30); note = '涉事件缺货改部分退款'
            else:
                remedy = '部分退款30%'; refund = rmul(order_usd, 0.30)
    elif ctype == '质量问题':
        if verdict == '属实':
            if sev == 'P0':
                remedy = '全额退款'; refund = order_usd
            elif sev == 'P1':
                if any(w in expect for w in RESEND_WORDS) and dispute and all_in_stock(dispute):
                    remedy = '补发替代'; rcost = resend_cost(dispute)
                elif any(w in expect for w in RESEND_WORDS) and dispute and not all_in_stock(dispute):
                    remedy = '全额退款'; refund = order_usd; note = '补发件缺货转全额退款'
                else:
                    remedy = '部分退款50%'; refund = rmul(order_usd, 0.50)
            else:
                remedy = '部分退款20%'; refund = rmul(order_usd, 0.20)
        else:
            key = ('质量问题', '部分属实', sev)
            pct = PARTIAL.get(key, 0.10)
            remedy = f'部分退款{int(pct*100)}%'; refund = rmul(order_usd, pct)
    elif ctype == '描述不符':
        pct = 0.30 if verdict == '属实' else 0.15
        remedy = f'部分退款{int(pct*100)}%'; refund = rmul(order_usd, pct)
    # 善意补偿：仅属实/部分属实且方案含实际经济成本（退款或补发）时计提；退款未到账/核实/拒绝类不补
    if verdict in ('属实', '部分属实') and ctype != '退款未到账' and (refund > 0 or rcost > 0):
        rate = COMP_RATE.get((verdict, sev), 0)
        cap = COMP_CAP[sev] * (1.5 if tier == 'VIP' else 1.0)
        comp = min(rmul(order_usd, rate), cap)
    total_cost = rsum2([refund, comp, rcost])
    cash = rsum2([refund, comp])
    # 审批级别（R-06字面口径：总成本>200→总监；总成本>100或P0→经理；否则无需）
    if total_cost > 200:
        appr = '总监审批'
    elif total_cost > 100 or sev == 'P0':
        appr = '经理审批'
    else:
        appr = '无需审批'
    # 升级标记
    refund_days = ''
    if ctype == '退款未到账' and refund_init:
        refund_days = (recv.date() - datetime.strptime(refund_init, '%Y-%m-%d').date()).days
    safety = any(W.SKU_SAFETY.get(s, False) or s in W.MED_DEVICE for s, _ in parse_items(items))
    escalate = sev == 'P0' or (ctype == '质量问题' and safety) or (ctype == '退款未到账' and verdict == '属实' and refund_days != '' and refund_days > 5) or total_cost > 200
    root = ROOT_CAUSE.get(ctype, '待判定') if verdict != '待核实' else '待判定'
    if verdict == '不属实': root = '客户误解'
    return dict(cid=cid, ch=ch, tier=tier, ono=ono, odate=odate, amt=amt, ccy=ccy,
                order_usd=order_usd, items=items, ship=ship, ctype=ctype, sev=sev, verdict=verdict,
                desc=desc, dispute=dispute, expect=expect, agent=agent,
                received=received_s, refund_init=refund_init,
                first_h=first_h, res_h=res_h, first_dl=first_dl.strftime('%Y-%m-%d %H:%M'),
                res_dl=res_dl.strftime('%Y-%m-%d %H:%M'), first_over=first_over, res_over=res_over,
                remedy=remedy, refund=refund, comp=comp, rcost=rcost, total_cost=total_cost, cash=cash,
                appr=appr, escalate=escalate, root=root, prevent=PREVENT[root], note=note,
                refund_days=refund_days)

RECS = []
TRANSIT = {'AMZ-US': 4, 'AMZ-DE': 5, 'AMZ-UK': 4, 'TT-US': 3, 'TT-UK': 3, 'ML-MX': 6, 'SF-US': 5, 'SF-EU': 6}
for c in C:
    r = solve(c)
    # 签收日期：已签收单=下单日+渠道标准妥投时效（估算值，规则附件声明±2天误差）；未签收/退回=—
    if c[8].startswith('已签收'):
        r['signed_date'] = (datetime.strptime(c[4], '%Y-%m-%d') + timedelta(days=TRANSIT[c[1]])).strftime('%Y-%m-%d')
    else:
        r['signed_date'] = '—'
    RECS.append(r)

# ============ 3. 汇总 ============
def agg(rs, key):
    out = {}
    for r in rs:
        k = r[key] if not callable(key) else key(r)
        out.setdefault(k, []).append(r)
    return out

remedy_agg = {}
for k, rs in agg(RECS, 'remedy').items():
    remedy_agg[k] = dict(n=len(rs), refund=rsum2(r['refund'] for r in rs),
                         comp=rsum2(r['comp'] for r in rs),
                         rcost=rsum2(r['rcost'] for r in rs),
                         total=rsum2(r['total_cost'] for r in rs))
type_agg = {}
for k, rs in agg(RECS, 'ctype').items():
    type_agg[k] = dict(n=len(rs), refund=rsum2(r['refund'] for r in rs),
                       comp=rsum2(r['comp'] for r in rs),
                       total=rsum2(r['total_cost'] for r in rs))
verdict_agg = {k: len(v) for k, v in agg(RECS, 'verdict').items()}
sev_agg = {k: len(v) for k, v in agg(RECS, 'sev').items()}
ch_agg = {k: dict(n=len(v), total=rsum2(r['total_cost'] for r in v)) for k, v in agg(RECS, 'ch').items()}
summary = dict(
    n=len(RECS), verdict_agg=verdict_agg, sev_agg=sev_agg, ch_agg=ch_agg,
    remedy_agg=remedy_agg, type_agg=type_agg,
    total_refund=rsum2(r['refund'] for r in RECS),
    total_comp=rsum2(r['comp'] for r in RECS),
    total_rcost=rsum2(r['rcost'] for r in RECS),
    total_cost=rsum2(r['total_cost'] for r in RECS),
    total_cash=rsum2(r['cash'] for r in RECS),
    appr_mgr=sum(1 for r in RECS if r['appr'] == '经理审批'),
    appr_dir=sum(1 for r in RECS if r['appr'] == '总监审批'),
    appr_none=sum(1 for r in RECS if r['appr'] == '无需审批'),
    first_over=sum(1 for r in RECS if r['first_over']),
    res_over=sum(1 for r in RECS if r['res_over']),
    escalate=sum(1 for r in RECS if r['escalate']),
    root_agg={k: len(v) for k, v in agg(RECS, 'root').items()},
    vip_n=sum(1 for r in RECS if r['tier'] == 'VIP'),
)
json.dump(dict(recs=RECS, remedy_agg=remedy_agg, type_agg=type_agg, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print(json.dumps({k: summary[k] for k in ['n','verdict_agg','sev_agg','total_refund','total_comp','total_rcost','total_cost','appr_mgr','appr_dir','first_over','res_over','escalate','vip_n']}, ensure_ascii=False, indent=1, default=str))
print('remedies:', {k: v['n'] for k, v in remedy_agg.items()})

# ============ 4. xlsx 写入工具 ============
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color='1F4E78')
NOTE_FONT = Font(size=9, color='808080', italic=True)
SECT_FONT = Font(bold=True, size=11, color='1F4E78')
THIN = Border(left=Side(style='thin', color='D0D0D0'), right=Side(style='thin', color='D0D0D0'),
              top=Side(style='thin', color='D0D0D0'), bottom=Side(style='thin', color='D0D0D0'))
WRAP = Alignment(wrap_text=True, vertical='top')

def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = Alignment(wrap_text=True, vertical='center')
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN; c.alignment = WRAP
            if fmts and j in fmts: c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)

def note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text); c.font = NOTE_FONT; c.alignment = WRAP
    return row + 1

def title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text); c.font = TITLE_FONT
    return row + 1

# ============ 5. 附件01 投诉处理规则与SLA ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件01 · 客户投诉处理规则与SLA（方案制定唯一依据）')
r = note(ws, r + 1, '方案制定基准时间：2025-11-01 09:00（CST）。所有金额统一折算USD（汇率见附件04）。')
r = note(ws, r, '本附件为投诉解决方案的唯一判定依据：SLA时限、方案矩阵、金额公式、审批阈值、渠道政策、根因与预防措施映射均以本附件为准。')
ws2 = wb.create_sheet('规则明细')
RULES = [
 ('R-01','受理范围','处理2025-10-25至2025-11-01期间全渠道积压投诉工单37张；投诉类型∈{物流延误,未收到货,包裹破损,发错漏发,退款未到账,质量问题,描述不符}，严重度∈{P0,P1,P2}，核实结论∈{属实,部分属实,不属实,待核实}。','全部工单'),
 ('R-02','SLA时限','首响时限：P0=4h、P1=12h、P2=24h（自收到时间起算）；解决方案时限：P0=24h、P1=48h、P2=72h；待核实工单补充证据时限=24h。逾期判定=基准时间>对应截止时间。','全部工单'),
 ('R-03','方案矩阵','按（核实结论×投诉类型×严重度×客户诉求）执行：①待核实→先核实后处理（0成本，24h内补证据）；②不属实→证据说明拒绝（P0→升级人工挽留，仍0成本）；③退款未到账属实→退款时效确认（0成本，超平台时效升级财务）；④属实/部分属实的物流延误·未收到货→客户诉求含补发/重发/换货且涉事件SKU现货→补发替代，否则全额退款（部分属实→订单金额×50%）；⑤属实包裹破损→诉求含退款→全额退款，否则涉事件现货→补发破损件；部分属实→部分退款30%；⑥属实发错漏发→补发缺失件/退回换货（涉事件SKU成本），部分属实同；⑦属实质量问题→P0全额退款、P1诉求实物→补发替代否则部分退款50%、P2部分退款20%；部分属实→P0 50%/P1 25%/P2 10%；⑧属实描述不符→部分退款30%，部分属实→15%。','属实/部分属实工单'),
 ('R-04','金额公式','全额退款=订单金额USD（含运费口径）；部分退款=订单金额USD×规则比例（四舍五入至分）；补发成本=Σ（涉事件SKU供货成本USD×数量），SKU成本见附件03；补发方案要求涉事件全部SKU现货，否则转全额退款；TikTok Shop属实/部分属实且诉求含退货且签收≤15天→退货退款（全额）。','金额计算'),
 ('R-05','善意补偿','属实/部分属实且方案含实际经济成本（退款>0或补发成本>0）时计提：属实P0=5%、P1=2%、P2=1%；部分属实P0=3%、P1=1.5%、P2=0.5%；上限P0=$20/P1=$10/P2=$5，VIP客户上限×1.5。退款未到账/核实/拒绝类不补。','补偿计算'),
 ('R-06','审批与升级','方案总成本=退款+补偿+补发成本；预计现金支出=退款+补偿。审批：总成本>200→总监审批；总成本>100或P0→经理审批；否则无需审批。升级=是：P0投诉、质量问题涉安全敏感类目（出行/健康）或二类医疗器械、退款未到账属实且退款发起>5天、总成本>200。','审批/升级'),
 ('R-07','渠道政策','Amazon：退款原路退回，A-to-Z介入48h内响应；TikTok Shop：签收15天无理由退货窗口，窗口内优先退货退款；Mercado Libre MX：平台介入期72h，物流异常先走平台纠纷；Shopify独立站：自建14天退货政策，退款3-5工作日到账。','渠道差异'),
 ('R-08','根因与预防','根因映射：物流延误/未收到货→承运商配送；包裹破损→包装运输；发错漏发→仓储拣货；退款未到账→支付渠道；质量问题→产品质量；描述不符→页面描述；不属实→客户误解；待核实→待判定。预防措施按根因固定映射见附件05。','根因归类'),
]
put_table(ws2, 1, ['规则编号','规则名称','规则内容','适用范围'], RULES, widths=[9,14,100,16])
ws3 = wb.create_sheet('SLA与时限参数')
SLA_ROWS = [['P0','4小时','24小时','重大客诉/安全/高值订单'],
            ['P1','12小时','48小时','常规质量/物流投诉'],
            ['P2','24小时','72小时','描述不符/轻微问题'],
            ['待核实','24小时（首响）','24小时（补充证据）','证据链未闭合工单']]
put_table(ws3, 1, ['严重度','首响时限','解决方案时限','说明'], SLA_ROWS, widths=[10,18,22,40])
wb.save(os.path.join(ATT, '附件01_投诉处理规则与SLA.xlsx'))

# ============ 6. 附件02 投诉工单明细 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件02 · 客户投诉工单明细（2025-10-25~11-01积压37张）')
r = note(ws, r + 1, '字段说明：订单金额为下单时原币金额（币种见币种列）；涉事件=客户争议涉及的商品（SKU×数量），用于补发成本核算；核实结论来自前期核实环节（属实/部分属实/不属实/待核实）。')
r = note(ws, r, '签收日期按渠道标准妥投时效估算（下单日+时效，误差±2天），未签收/退回件为"—"；退款发起日仅退款未到账工单填写。')
ws2 = wb.create_sheet('投诉工单')
WROWS = []
for x in RECS:
    WROWS.append([x['cid'], W.CH_NAME[x['ch']], x['ch'], x['tier'], x['ono'], x['odate'],
                  x['amt'], x['ccy'], x['order_usd'], x['items'], x['ship'], x['ctype'], x['sev'],
                  x['verdict'], x['desc'], x['dispute'], x['expect'], x['signed_date'],
                  x['refund_init'], x['received'], x['agent']])
put_table(ws2, 1, ['工单ID','渠道','渠道代码','客户等级','订单号','下单日期','订单金额','币种','订单金额USD','订单商品','物流状态','投诉类型','严重度','核实结论','投诉描述','涉事件商品','客户诉求','签收日期','退款发起日','收到时间','处理人'],
          WROWS, fmts={7:'#,##0.00',9:'#,##0.00'}, widths=[9,14,9,8,13,11,10,6,11,26,11,10,7,9,44,18,10,11,11,15,8])
wb.save(os.path.join(ATT, '附件02_投诉工单明细.xlsx'))

# ============ 7. 附件03 SKU成本与库存 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件03 · SKU供货成本与库存状态（补发成本核算依据）')
r = note(ws, r + 1, '供货成本=杭州仓出库成本USD/件；库存状态=2025-11-01快照；补发方案要求涉事件SKU全部现货，缺货件转全额退款。')
ws2 = wb.create_sheet('SKU成本与库存')
SKUS_USED = sorted({s for x in RECS for s, _ in parse_items(x['items'] + '|' + x['dispute']) if s})
# 修正：分别解析items与dispute
SKUS_USED = sorted({s for x in RECS for s, _ in (parse_items(x['items']) + parse_items(x['dispute']))})
SROWS = [[s, W.SKU_NAME.get(s, W.SKU_ECON.get(s, {}).get('name', s)), W.SKU_ECON[s]['cost'],
          W.SKU_ECON[s]['price'], W.SKU_CAT1.get(s, ''), STOCK.get(s, '现货')] for s in SKUS_USED]
put_table(ws2, 1, ['SKU','SKU名称','供货成本USD','售价USD','一级类目','库存状态'], SROWS, fmts={3:'#,##0.00',4:'#,##0.00'}, widths=[10,28,12,10,10,14])
# 补货时效说明
ws3 = wb.create_sheet('补货说明')
put_table(ws3, 1, ['SKU','库存状态','预计补货'], [['TK-Xmas','缺货-补货中','2025-11-15'],['BB-1100','缺货-补货中','2025-11-20']], widths=[10,16,14])
wb.save(os.path.join(ATT, '附件03_SKU成本与库存.xlsx'))

# ============ 8. 附件04 渠道政策与汇率 ============
wb = Workbook(); ws = wb.active; ws.title = '渠道政策'
r = title(ws, 1, '附件04 · 渠道政策与汇率（2025-11-01）')
CH_ROWS = [
 ['Amazon US','AMZ-US','USD','退款原路退回；A-to-Z介入48h内响应；物流延误超承诺时效可申请赔付'],
 ['Amazon DE','AMZ-DE','EUR','同Amazon US；欧元区物流时效较长，延误判定按站点承诺时效'],
 ['Amazon UK','AMZ-UK','GBP','同Amazon US；脱欧后清关延误属常见物流延误原因'],
 ['TikTok Shop US','TT-US','USD','签收15天无理由退货窗口；窗口内优先退货退款；达人带货订单售后责任在商家'],
 ['TikTok Shop UK','TT-UK','GBP','同TikTok Shop US；英国站退货物流由平台承运'],
 ['Mercado Libre MX','ML-MX','MXN','平台介入期72h；物流异常先走平台纠纷；墨西哥站退款周期较长'],
 ['Shopify US','SF-US','USD','自建14天退货政策；退款3-5工作日到账'],
 ['Shopify EU','SF-EU','EUR','同Shopify US；欧盟14天法定撤销权'],
]
put_table(ws, 3, ['渠道','渠道代码','币种','政策要点'], CH_ROWS, widths=[14,9,6,80])
ws2 = wb.create_sheet('汇率')
FX_ROWS = [['USD',1.0,'美元'],['EUR',0.91,'欧元→USD=EUR金额÷0.91'],['GBP',0.7874,'英镑→USD=GBP金额÷0.7874（即×1.27）'],['MXN',17.32,'墨西哥比索→USD=MXN金额÷17.32'],['CNY',7.1,'人民币→USD=CNY金额÷7.1']]
r_ = title(ws2, 1, '汇率表（USD折算，2025-11-01）')
put_table(ws2, 3, ['币种','折算率','说明'], FX_ROWS, widths=[8,10,40])
wb.save(os.path.join(ATT, '附件04_渠道政策与汇率.xlsx'))

# ============ 9. 附件05 任务单与验收标准 ============
wb = Workbook(); ws = wb.active; ws.title = '任务单'
r = title(ws, 1, '附件05 · 投诉解决方案任务单与验收标准')
TASK = [
 ('任务背景','棉朵BloomBaby双11（11-08开售）前客服积压37张投诉工单（2025-10-25~11-01），核实环节已完成（附件02核实结论列）。需在基准时间2025-11-01 09:00前为每张工单制定可执行解决方案并量化成本。'),
 ('方案目标','①按R-03方案矩阵为37张工单逐单定方案（退款/补发/退货/核实/拒绝）；②按R-04~05计算退款、补偿、补发成本与审批级别；③按R-02判定SLA首响/解决逾期并标记升级；④按R-08归类根因并给出预防措施；⑤输出6表交付物，全部数字可由附件独立复算。'),
 ('输入附件','附件01投诉处理规则与SLA；附件02投诉工单明细；附件03 SKU成本与库存；附件04渠道政策与汇率；附件05本任务单。'),
 ('交付物','投诉解决方案表.xlsx，含：方案明细/方案类型汇总/金额与审批汇总/SLA与升级清单/根因与预防汇总/汇总指标6个sheet。'),
 ('质量要求','金额统一USD（附件04汇率）；补发成本=Σ涉事件SKU供货成本×数量（附件03）；审批按R-06阈值；SLA按R-02自收到时间起算；百分比须标明分母。'),
]
rr = 3
for k, v in TASK:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions['A'].width = 14
for col in 'BCDEF': ws.column_dimensions[col].width = 26
ws2 = wb.create_sheet('验收标准')
ACC = [
 ['AC-01','方案完整性','37张工单全部有方案类型；待核实→先核实后处理、不属实→证据说明拒绝（P0升级人工挽留），0成本'],
 ['AC-02','金额正确','退款/补偿/补发成本按R-04~05公式计算；币种折算USD；补发涉事件SKU成本与附件03一致'],
 ['AC-03','矩阵判定','属实/部分属实按R-03矩阵执行；TikTok退货窗口（签收≤15天）判定正确；缺货补发转全额退款'],
 ['AC-04','审批升级','审批级别按R-06阈值；升级标记覆盖P0/安全敏感/退款超时/高额方案'],
 ['AC-05','SLA判定','首响/解决逾期按R-02时限自收到时间起算；待核实24h证据时限单列'],
 ['AC-06','根因预防','根因按R-08映射；不属实→客户误解、待核实→待判定；预防措施与根因对应'],
 ['AC-07','汇总一致','各汇总表与方案明细加总一致；金额单位USD；百分比标明分母'],
]
put_table(ws2, 1, ['编号','验收项','验收标准'], ACC, widths=[8,18,90])
# 根因→预防措施固定映射（R-08引用「见附件05」，此处为唯一权威映射表）
ws3 = wb.create_sheet('根因预防映射')
r3 = title(ws3, 1, '根因预防措施固定映射（R-08）')
r3 = note(ws3, r3 + 1, '预防措施按根因类别固定取下表对应文案，不属实→客户误解、待核实→待判定的根因归类仍以附件01 R-08为准。')
PREV_ROWS = [[k, PREVENT[k]] for k in ['产品质量','承运商配送','包装运输','仓储拣货','页面描述','客户误解','支付渠道','待判定']]
put_table(ws3, r3 + 1, ['根因类别','预防措施'], PREV_ROWS, widths=[14, 100])
wb.save(os.path.join(ATT, '附件05_任务单与验收标准.xlsx'))
print('attachments written:', sorted(os.listdir(ATT)))

# ============ 10. 交付物 投诉解决方案表 ============
S = summary
wb = Workbook()
# Sheet1 方案明细
ws = wb.active; ws.title = '方案明细'
r_ = title(ws, 1, f"投诉解决方案明细（{S['n']}张工单，基准2025-11-01 09:00）")
r_ = note(ws, r_ + 1, '金额单位USD；方案总成本=退款+补偿+补发成本；预计现金支出=退款+补偿；SLA自收到时间起算。')
HDR = ['工单ID','渠道','客户等级','投诉类型','严重度','核实结论','订单金额USD','方案类型','退款金额','补偿金额','补发成本','方案总成本','预计现金支出','审批级别','首响时限h','解决时限h','首响逾期','解决逾期','升级','根因','预防措施','处理说明']
data = [[x['cid'], W.CH_NAME[x['ch']], x['tier'], x['ctype'], x['sev'], x['verdict'], x['order_usd'],
         x['remedy'], x['refund'], x['comp'], x['rcost'], x['total_cost'], x['cash'], x['appr'],
         x['first_h'], x['res_h'], '是' if x['first_over'] else '否', '是' if x['res_over'] else '否',
         '是' if x['escalate'] else '否', x['root'], x['prevent'], x['note'] or f"按R-03/R-04执行{x['remedy']}"] for x in RECS]
put_table(ws, 3, HDR, data, fmts={7:'#,##0.00',9:'#,##0.00',10:'#,##0.00',11:'#,##0.00',12:'#,##0.00',13:'#,##0.00'},
          widths=[9,14,8,10,7,9,11,12,10,9,10,11,11,10,9,9,9,9,7,10,50,30])
# Sheet2 方案类型汇总
ws = wb.create_sheet('方案类型汇总')
r_ = title(ws, 1, '方案类型汇总')
HDR2 = ['方案类型','工单数','退款合计USD','补偿合计USD','补发成本合计USD','方案总成本USD','占工单比']
data2 = [[k, v['n'], v['refund'], v['comp'], v['rcost'], v['total'], f"{v['n']/S['n']*100:.1f}%（分母={S['n']}）"]
         for k, v in sorted(S['remedy_agg'].items(), key=lambda kv: -kv[1]['n'])]
data2.append(['合计', S['n'], S['total_refund'], S['total_comp'], S['total_rcost'], S['total_cost'], '100%'])
put_table(ws, 3, HDR2, data2, fmts={3:'#,##0.00',4:'#,##0.00',5:'#,##0.00',6:'#,##0.00'}, widths=[16,8,14,14,16,14,18])
# Sheet3 金额与审批汇总
ws = wb.create_sheet('金额与审批汇总')
r_ = title(ws, 1, '金额与审批汇总')
HDR3 = ['投诉类型','工单数','退款USD','补偿USD','补发成本USD','总成本USD']
# 金额按投诉类型汇总
data3b = []
for k, rs in agg(RECS, 'ctype').items():
    data3b.append([k, len(rs), rsum2(r['refund'] for r in rs), rsum2(r['comp'] for r in rs),
                   rsum2(r['rcost'] for r in rs), rsum2(r['total_cost'] for r in rs)])
put_table(ws, 3, ['投诉类型','工单数','退款USD','补偿USD','补发成本USD','总成本USD'], data3b,
          fmts={3:'#,##0.00',4:'#,##0.00',5:'#,##0.00',6:'#,##0.00'}, widths=[12,8,12,12,14,12])
rr = 3 + len(data3b) + 2
ws.cell(row=rr, column=1, value='审批分布').font = SECT_FONT
put_table(ws, rr+1, ['审批级别','工单数'], [['总监审批', S['appr_dir']], ['经理审批', S['appr_mgr']], ['无需审批', S['appr_none']]], widths=[14,8])
# Sheet4 SLA与升级清单
ws = wb.create_sheet('SLA与升级清单')
r_ = title(ws, 1, f"SLA与升级清单（首响逾期{S['first_over']}张/解决逾期{S['res_over']}张/需升级{S['escalate']}张）")
HDR4 = ['工单ID','渠道','投诉类型','严重度','核实结论','收到时间','首响截止','解决截止','首响逾期','解决逾期','升级','升级原因']
data4 = []
for x in RECS:
    reason = []
    if x['sev'] == 'P0': reason.append('P0')
    if x['ctype'] == '质量问题' and x['root'] == '产品质量' and any(W.SKU_SAFETY.get(s, False) or s in W.MED_DEVICE for s, _ in parse_items(x['items'])): reason.append('安全敏感')
    if x['ctype'] == '退款未到账' and x['refund_days'] != '' and x['refund_days'] > 5: reason.append('退款超5天')
    if x['total_cost'] > 200: reason.append('总成本>200')
    data4.append([x['cid'], W.CH_NAME[x['ch']], x['ctype'], x['sev'], x['verdict'], x['received'],
                  x['first_dl'], x['res_dl'], '是' if x['first_over'] else '否', '是' if x['res_over'] else '否',
                  '是' if x['escalate'] else '否', '+'.join(reason) if reason else '—'])
put_table(ws, 3, HDR4, data4, widths=[9,14,10,7,9,15,15,15,9,9,7,26])
# Sheet5 根因与预防汇总
ws = wb.create_sheet('根因与预防汇总')
r_ = title(ws, 1, '根因与预防措施汇总')
HDR5 = ['根因','工单数','占比','涉及投诉类型','预防措施']
data5 = []
for k, v in sorted(S['root_agg'].items(), key=lambda kv: -kv[1]):
    types = '、'.join(sorted({x['ctype'] for x in RECS if x['root'] == k}))
    data5.append([k, v, f"{v/S['n']*100:.1f}%（分母={S['n']}）", types, PREVENT[k]])
put_table(ws, 3, HDR5, data5, widths=[10,8,20,30,60])
# Sheet6 汇总指标
ws = wb.create_sheet('汇总指标')
r_ = title(ws, 1, '投诉解决方案汇总指标')
SUM = [
 ['工单总数', S['n'], '张'],
 ['核实结论分布', '、'.join(f"{k}{v}" for k, v in sorted(S['verdict_agg'].items())), '属实/部分属实/不属实/待核实'],
 ['严重度分布', '、'.join(f"{k}{v}" for k, v in sorted(S['sev_agg'].items())), 'P0/P1/P2'],
 ['退款合计', f"${S['total_refund']:,.2f}", 'USD=Σ退款金额'],
 ['善意补偿合计', f"${S['total_comp']:,.2f}", 'USD=Σ补偿金额'],
 ['补发成本合计', f"${S['total_rcost']:,.2f}", 'USD=Σ补发成本（采购口径）'],
 ['方案总成本合计', f"${S['total_cost']:,.2f}", 'USD=退款+补偿+补发成本'],
 ['预计现金支出合计', f"${S['total_cash']:,.2f}", 'USD=退款+补偿'],
 ['审批分布', f"总监{S['appr_dir']}/经理{S['appr_mgr']}/无需{S['appr_none']}", '张'],
 ['SLA逾期', f"首响{S['first_over']}/解决{S['res_over']}", '张（基准2025-11-01 09:00）'],
 ['需升级工单', S['escalate'], '张'],
 ['VIP工单', S['vip_n'], '张'],
]
put_table(ws, 3, ['指标','数值','口径/分母'], SUM, widths=[22,44,44])
wb.save(os.path.join(DEL, '投诉解决方案表.xlsx'))
print('deliverable written:', os.listdir(DEL))
