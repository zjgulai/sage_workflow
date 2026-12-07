#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037436701642550 客户投诉处理工作流 > 制定投诉解决方案（P1，meta_hit=true）
场景：棉朵BloomBaby 国内客服中心，2025年「618」大促收尾期国内全渠道积压投诉工单批量方案制定。
  与同 s3 参考题差异：
  - 7705056077138448163：海外客服中心37张跨渠道工单（双11前，USD/EUR/GBP/MXN多币种、
    TikTok 15天退货窗、8个海外渠道、基准2025-11-01）；
  - T2姊妹题（跨境投诉方案）：多币种折算+时区/保税直邮+跨境退货政策；
  - 本题：国内常规口径——天猫/京东/抖音/快手/拼多多/官网/线下门店7个国内渠道、
    全部人民币CNY、国内无理由退货窗口（7天/拼多多15天/门店凭小票7天）、
    国内SLA与审批阈值（¥口径）、基准2025-07-01 09:00、35张工单。
输入：附件01投诉处理规则与SLA(R-01~08)、附件02投诉工单明细(35张)、
  附件03 SKU成本与库存(CNY)、附件04渠道政策与退货规则、附件05任务单与验收标准。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys, re
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037436701642550")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

NOW = datetime(2025, 7, 1, 9, 0)          # 方案制定基准时间（附件01声明）
ASOF = '2025-07-01'

# ============ 渠道与规则常量 ============
# (ch_code, 渠道名, 标准妥投时效天数[估算签收日=下单日+时效], 无理由退货窗口天数)
CH = {
    'TM':    ('天猫旗舰店', 3, 7),
    'JD':    ('京东自营旗舰店', 2, 7),
    'DY':    ('抖音小店', 3, 7),
    'KS':    ('快手小店', 4, 7),
    'PDD':   ('拼多多百亿补贴', 4, 15),
    'WEB':   ('官网自营商城', 3, 7),
    'STORE': ('线下母婴门店', 0, 7),   # 门店自提/到店购买，窗口=购买日起7天凭小票
}
CH_NAME = {k: v[0] for k, v in CH.items()}
TRANSIT = {k: v[1] for k, v in CH.items()}
RET_WIN = {k: v[2] for k, v in CH.items()}

# ============ SKU 成本与库存（CNY，附件03） ============
# sku -> (名称, 供货成本CNY, 售价CNY, 一级类目, 安全敏感)
SKU = {
 'BB-1000':  ('轻便婴儿车', 398.0, 899.0, '出行', True),
 'BB-1100':  ('双人折叠婴儿车', 612.0, 1299.0, '出行', True),
 'CS-200':   ('提篮式安全座椅', 268.0, 599.0, '出行', True),
 'MB-300':   ('新生儿提篮', 198.0, 449.0, '出行', True),
 'HT-01':    ('婴儿背带', 45.0, 99.0, '出行', True),
 'NP-01':    ('婴儿床围护栏', 58.0, 129.0, '家居', True),
 'NB-DB01':  ('纸尿裤日用NB', 28.0, 69.0, '消耗品', False),
 'NB-DB02':  ('纸尿裤夜用NB+', 33.0, 79.0, '消耗品', False),
 'NB-Pull':  ('拉拉裤NB', 36.0, 89.0, '消耗品', False),
 'NP-F1':    ('进口婴儿配方奶粉1段900g', 215.0, 329.0, '食品', True),
 'FP-02':    ('婴儿米粉原味250g', 18.0, 39.9, '食品', True),
 'FW-80':    ('婴儿湿巾80抽', 5.0, 14.9, '消耗品', False),
 'BF-150':   ('防胀气奶瓶150ml', 11.0, 29.9, '喂养', False),
 'BF-250':   ('防胀气奶瓶250ml', 13.0, 33.9, '喂养', False),
 'FM-02':    ('辅食料理机', 108.0, 269.0, '喂养', False),
 'SC-250':   ('吸管杯250ml', 15.0, 39.9, '喂养', False),
 'PT-03':    ('恒温水壶1.5L', 38.0, 89.0, '喂养', False),
 'BS-4P':    ('婴儿床品4件套', 52.0, 129.0, '家居', False),
 'CM-90':    ('护脊婴儿床垫90×190', 168.0, 399.0, '家居', False),
 'MP-60':    ('隔尿床笠60×80', 12.0, 39.0, '家居', False),
 'SW-01':    ('防惊跳睡袋', 38.0, 89.0, '家居', False),
 'BS-300':   ('二类婴儿洗发沐浴', 10.0, 29.9, '洗护', False),
 'CM-50':    ('护臀膏50ml', 7.5, 22.9, '洗护', False),
 'CM-Winter':('加厚连体睡衣NB', 24.0, 59.0, '服饰', False),
 'TK-100':   ('早教积木100pcs', 29.0, 69.9, '玩具', False),
 'SW-60':    ('婴儿感统球60cm', 22.0, 49.9, '玩具', False),
 'TK-Xmas':  ('圣诞主题积木', 41.0, 99.0, '玩具', False),
 'TP-02':    ('婴儿体温计额温枪', 33.0, 79.0, '健康', True),
 'BB-Rain':  ('婴儿车雨罩', 16.0, 39.9, '配件', False),
}
SKU_COST = {k: v[1] for k, v in SKU.items()}
SKU_PRICE = {k: v[2] for k, v in SKU.items()}
SKU_NAME = {k: v[0] for k, v in SKU.items()}
SKU_CAT1 = {k: v[3] for k, v in SKU.items()}
SKU_SAFE = {k: v[4] for k, v in SKU.items()}
MED_DEVICE = {'TP-02'}                       # 二类医疗器械备案产品
STOCK = {s: '现货' for s in SKU}
STOCK['BB-1100'] = '缺货-工厂排产中'
STOCK['TK-Xmas'] = '缺货-季节性下架'

# ============ 规则常量（附件01 R-02~R-08 镜像） ============
SLA_FIRST = {'P0': 2, 'P1': 6, 'P2': 12}        # 首响时限（小时）
SLA_RESOLVE = {'P0': 12, 'P1': 24, 'P2': 48}    # 解决方案时限（小时）
SLA_VERIFY = 24                                  # 待核实工单补充证据时限
# 善意补偿费率（订单金额CNY）与上限
COMP_RATE = {('属实', 'P0'): 0.05, ('属实', 'P1'): 0.02, ('属实', 'P2'): 0.01,
             ('部分属实', 'P0'): 0.03, ('部分属实', 'P1'): 0.015, ('部分属实', 'P2'): 0.005}
COMP_CAP = {'P0': 100.0, 'P1': 50.0, 'P2': 20.0}  # 普通客户上限CNY；VIP×1.5
APPR_DIR = 1000.0    # 总成本>¥1000→总监审批
APPR_MGR = 500.0     # 总成本>¥500或P0→经理审批
PARTIAL = {('物流延误', '部分属实'): 0.50, ('未收到货', '部分属实'): 0.50,
           ('包裹破损', '部分属实'): 0.30, ('发错漏发', '部分属实'): 0.30,
           ('质量问题', '部分属实', 'P0'): 0.50, ('质量问题', '部分属实', 'P1'): 0.25,
           ('质量问题', '部分属实', 'P2'): 0.10,
           ('描述不符', '属实'): 0.30, ('描述不符', '部分属实'): 0.15,
           ('质量问题', '属实', 'P1'): 0.50, ('质量问题', '属实', 'P2'): 0.20}
ROOT_CAUSE = {'物流延误': '承运商配送', '未收到货': '承运商配送', '包裹破损': '包装运输',
              '发错漏发': '仓储拣货', '退款未到账': '支付渠道', '质量问题': '产品质量',
              '描述不符': '页面描述'}
PREVENT = {'承运商配送': '与快递公司重谈时效SLA并启用物流异常预警；超时单自动触发客诉前置赔付',
           '包装运输': '加固外箱与内衬，破损件48h内拍照留证纳入快递索赔',
           '仓储拣货': '拣货复核率提升至双扫，发货视频留存30天',
           '支付渠道': '退款时效SLA监控，超5工作日自动催办，原路退回',
           '产品质量': '批次抽检+来料检验升级，安全敏感类目（出行/健康/食品接触）100%全检，问题批次召回',
           '页面描述': '详情页参数与实物对版审核，变更双人确认',
           '待判定': '核实完成后按根因归类并回填预防措施',
           '客户误解': '强化签收凭证与物流节点短信通知，签收即推送取件提醒'}
RESEND_WORDS = ('补发', '重发', '换货')
RETURN_TYPES = {'包裹破损', '发错漏发', '质量问题', '描述不符'}
HOT_WORDS = ('差评', '12315', '黑猫投诉', '媒体', '曝光')   # 舆情升级关键词

# ============ 1. 投诉工单数据（附件02，35张） ============
# (id, ch, tier, order_no, order_date, amt_CNY, items, ship, ctype, sev, verdict,
#  desc, 涉事件, expect, received, refund_initiated, agent)
C = [
 ('CP-2001','TM','VIP','TM-55231','2025-06-18',899.00,'BB-1000×1','运输中-超时','物流延误','P1','属实',
  '天猫订单承诺06-22送达，今日仍显示运输中','','退款','2025-06-29 10:20','', '王倩'),
 ('CP-2002','JD','VIP','JD-88017','2025-06-20',1299.00,'BB-1100×1','退回-拒收','未收到货','P0','属实',
  '双人婴儿车派送三次无人签收退回，客户称当时在家','BB-1100×1','重发','2025-06-30 08:10','', '李楠'),
 ('CP-2003','DY','普通','DY-33098','2025-06-15',69.90,'TK-100×1+SW-60×1','已签收-按时','包裹破损','P2','部分属实',
  '反馈外箱压瘪，抽查积木1盒边角折损感统球完好','SW-60×1','退货退款','2025-06-29 14:00','', '孙悦'),
 ('CP-2004','TM','VIP','TM-60012','2025-06-12',399.00,'CM-90×1','已签收-按时','质量问题','P0','属实',
  '床垫异味刺鼻且护脊支撑塌陷，婴儿拒睡','CM-90×1','退款+补偿','2025-06-28 09:00','', '王倩'),
 ('CP-2005','JD','普通','JD-77120','2025-06-25',33.90,'BF-250×1','已签收-按时','描述不符','P1','属实',
  '页面标注防胀气十字孔，实物吸管固定不可旋转','BF-250×1','退差价','2025-07-01 08:00','', '赵一帆'),
 ('CP-2006','PDD','普通','PDD-44107','2025-06-22',69.90,'TK-100×1+SW-60×1','已签收-按时','质量问题','P1','属实',
  '积木掉漆且感统球接缝开胶','TK-100×1+SW-60×1','退货','2025-06-30 08:00','', '周凯'),
 ('CP-2007','KS','VIP','KS-20918','2025-06-10',89.00,'NB-Pull×2','已签收-按时','发错漏发','P1','部分属实',
  '反馈少发1包拉拉裤，仓库记录实发2包其中1包运输中丢失','NB-Pull×1','补发','2025-06-28 16:30','', '吴桐'),
 ('CP-2008','WEB','普通','WEB-1188','2025-06-05',599.00,'FM-02×1+FW-80×2','已签收-按时','退款未到账','P2','属实',
  '06-15申请退款平台已同意，至今未到账','','催办','2025-06-29 11:00','2025-06-15', '郑好'),
 ('CP-2009','TM','普通','TM-58011','2025-06-27',599.00,'CS-200×1','已签收-按时','物流延误','P0','不属实',
  '称未收到货但物流显示已签收且有签收照，客户否认授权','','退款','2025-06-30 09:30','', '陈晨'),
 ('CP-2010','DY','VIP','DY-55120','2025-06-08',329.00,'NP-F1×1','退回-拒收','包裹破损','P1','属实',
  '外箱严重破损奶粉罐体凹陷，客户拍照为证','NP-F1×1','退款','2025-06-27 15:00','', '冯雪'),
 ('CP-2011','JD','普通','JD-79034','2025-06-28',59.00,'MP-60×1+SC-250×1','已签收-按时','质量问题','P2','部分属实',
  '隔尿床笠有线头脱线但未破损，吸管杯正常','MP-60×1','部分退款','2025-06-30 13:00','', '蒋丽'),
 ('CP-2012','TM','普通','TM-62088','2025-06-12',89.00,'NB-DB02×1','已签收-超时','物流延误','P1','属实',
  '承诺06-19送达实际06-25签收，超时6天','NB-DB02×1','退款','2025-06-29 10:00','', '陈晨'),
 ('CP-2013','DY','普通','DY-61105','2025-06-24',399.00,'BF-250×1+FM-02×1','已签收-按时','发错漏发','P1','属实',
  '实收为BF-150而非下单BF-250，型号发错','BF-250×1','换货','2025-06-30 17:00','', '李楠'),
 ('CP-2014','KS','普通','KS-22541','2025-06-16',128.00,'FW-80×4','已签收-按时','包裹破损','P2','不属实',
  '称4包全部受潮，但仓储质检与快递签收照均正常','','退款','2025-06-29 08:00','', '赵一帆'),
 ('CP-2015','WEB','普通','WEB-1290','2025-06-29',19.90,'SW-60×1','已签收-按时','描述不符','P2','待核实',
  '称页面标注可充气但实物为实心款，客服已向设计组核实页面参数','SW-60×1','退货','2025-06-30 07:00','', '孙悦'),
 ('CP-2016','PDD','普通','PDD-45880','2025-06-19',449.00,'MB-300×1','退回-拒收','未收到货','P1','属实',
  '包裹派送三次无人签收后退回，客户称当时在家','MB-300×1','重发','2025-06-28 12:00','', '吴桐'),
 ('CP-2017','TM','VIP','TM-63301','2025-06-27',99.00,'TK-100×1+TK-Xmas×1','已签收-按时','质量问题','P0','部分属实',
  '圣诞积木掉漆属实，另称感统球有异味未证实','TK-Xmas×1','退款','2025-06-30 06:00','', '陈晨'),
 ('CP-2018','JD','普通','JD-80217','2025-06-23',69.90,'SW-01×1','已签收-按时','发错漏发','P2','不属实',
  '称漏发说明书，仓储扫码记录已附说明书','','补发','2025-06-30 10:30','', '李楠'),
 ('CP-2019','DY','普通','DY-62202','2025-06-21',129.00,'BS-4P×1+CM-50×1','已签收-按时','包裹破损','P1','属实',
  '床品四件套一角开线，用户要求退货退款并称将给差评','BS-4P×1','退货退款','2025-06-28 14:00','', '周凯'),
 ('CP-2020','KS','VIP','KS-23890','2025-06-02',59.00,'FW-80×3','已签收-超时','物流延误','P2','部分属实',
  '物流超时属实但客户未及时查看物流，延误3天','FW-80×1','退款','2025-06-28 16:00','', '陈晨'),
 ('CP-2021','WEB','VIP','WEB-1302','2025-06-30',59.00,'NP-01×1+MP-60×1','派送中','未收到货','P1','待核实',
  '物流显示派送中，客户称未收到任何通知，客服已联系承运商核实','','催办','2025-06-30 05:30','', '郑好'),
 ('CP-2022','PDD','普通','PDD-47012','2025-06-25',69.90,'NB-DB01×1','已签收-按时','质量问题','P1','属实',
  '尿不湿内层SAP结块，吸收性差','NB-DB01×1','部分退款','2025-06-30 09:30','', '赵一帆'),
 ('CP-2023','DY','普通','DY-63550','2025-06-26',69.90,'TK-100×2','已签收-按时','发错漏发','P2','属实',
  '应发2盒实发1盒，少发1盒积木','TK-100×1','补发','2025-06-30 04:00','', '孙悦'),
 ('CP-2024','TM','普通','TM-64502','2025-06-20',899.00,'BB-1000×1','派送中-超时','物流延误','P0','属实',
  '高价婴儿车物流异常，客户多次来电','BB-1000×1','退款','2025-06-30 07:00','', '陈晨'),
 ('CP-2025','JD','普通','JD-81560','2025-06-27',89.00,'BS-300×2','已签收-按时','质量问题','P2','不属实',
  '称沐浴露有颗粒物，实验室检测报告显示正常','','退款','2025-06-30 12:00','', '李楠'),
 ('CP-2026','WEB','VIP','WEB-1315','2025-06-26',329.00,'NP-F1×2','已签收-按时','描述不符','P1','属实',
  '详情页标注奶粉为有机认证，实物为普通配方未标注','NP-F1×1','部分退款','2025-06-30 18:00','', '吴桐'),
 ('CP-2027','TM','普通','TM-65071','2025-06-30',39.90,'SC-250×1','派送中','未收到货','P2','待核实',
  '派送照片显示放门口，客户称未发现包裹','SC-250×1','核实','2025-06-30 08:30','', '陈晨'),
 ('CP-2028','DY','普通','DY-64019','2025-06-17',64.00,'CM-Winter×1+BS-300×1','已签收-按时','包裹破损','P1','属实',
  '连体睡衣一处破洞，洗护液瓶盖裂开','CM-Winter×1+BS-300×1','补发','2025-06-29 15:00','', '冯雪'),
 ('CP-2029','KS','普通','KS-25102','2025-06-11',59.00,'BF-150×2','已签收-按时','发错漏发','P1','部分属实',
  '实收1只瓶子属实，另称吸管缺失未证实','BF-150×1','换货','2025-06-29 11:00','', '赵一帆'),
 ('CP-2030','WEB','VIP','WEB-1328','2025-06-24',189.00,'HT-01×1+BB-Rain×1','已签收-按时','描述不符','P1','属实',
  '页面标注背带可承重20kg，实物标注15kg；雨罩尺寸与图不符','HT-01×1','退货退款','2025-06-30 10:00','', '孙悦'),
 ('CP-2031','PDD','普通','PDD-48220','2025-06-28',39.90,'PT-03×1','派送中-超时','物流延误','P1','属实',
  '恒温水壶派送延误，承诺06-30仍未到','PT-03×1','退款','2025-06-30 08:00','', '陈晨'),
 ('CP-2032','TM','VIP','TM-66018','2025-06-25',669.00,'BB-1000×1+BB-Rain×1','已签收-按时','质量问题','P1','属实',
  '婴儿车前轮卡顿且雨罩拉链断裂，客户要求换货','BB-1000×1','换货','2025-06-30 14:30','', '李楠'),
 ('CP-2033','JD','普通','JD-83041','2025-06-26',79.00,'TP-02×1','已签收-按时','质量问题','P1','属实',
  '体温计测温偏差±0.5℃超标，二类医疗器械备案产品','TP-02×1','退款','2025-06-30 16:00','', '吴桐'),
 ('CP-2034','STORE','VIP','STORE-0912','2025-06-27',129.00,'BS-4P×1','门店已交付','描述不符','P1','部分属实',
  '床品四件套实为三件套+枕套，页面4件套表述有歧义','BS-4P×1','退货','2025-07-01 07:30','', '冯雪'),
 ('CP-2035','STORE','普通','STORE-0945','2025-06-28',82.70,'BS-300×2+CM-50×1','门店已交付','质量问题','P2','属实',
  '二类洗发沐浴开封后有异味，护臀膏正常','BS-300×2','退款','2025-06-30 15:00','', '蒋丽'),
]

# ============ 工具函数 ============
def parse_items(s):
    out = []
    if not s: return out
    for part in s.split('+'):
        m = re.match(r'([A-Za-z0-9\-]+)×(\d+)', part.strip())
        if m: out.append((m.group(1), int(m.group(2))))
    return out

def rmul(a, b):
    return float((Decimal(str(a)) * Decimal(str(b))).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def rsum2(xs):
    return float(sum(Decimal(str(x)) for x in xs).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def resend_cost(s):
    return rsum2([SKU_COST[sku] * q for sku, q in parse_items(s)])

def all_in_stock(s):
    return all(STOCK.get(sku, '现货') == '现货' for sku, _ in parse_items(s))

def solve(c):
    (cid, ch, tier, ono, odate, amt, items, ship, ctype, sev, verdict,
     desc, dispute, expect, received_s, refund_init, agent) = c
    order_cny = amt
    recv = datetime.strptime(received_s, '%Y-%m-%d %H:%M')
    first_h = SLA_FIRST[sev]; res_h = SLA_VERIFY if verdict == '待核实' else SLA_RESOLVE[sev]
    first_dl = recv + timedelta(hours=first_h); res_dl = recv + timedelta(hours=res_h)
    first_over = NOW > first_dl; res_over = NOW > res_dl
    refund = comp = rcost = 0.0; remedy = ''; note = ''
    # 无理由退货窗口：已签收件=签收估算日(下单日+渠道时效)起算；门店=购买日起算；未签收/退回=None
    signed_d = None
    if ch == 'STORE' and ship == '门店已交付':
        signed_d = (recv.date() - datetime.strptime(odate, '%Y-%m-%d').date()).days
    elif ship.startswith('已签收'):
        sd = (datetime.strptime(odate, '%Y-%m-%d') + timedelta(days=TRANSIT[ch])).date()
        signed_d = (recv.date() - sd).days
    ret_win = (verdict in ('属实', '部分属实') and ctype in RETURN_TYPES
               and '退货' in expect and signed_d is not None and signed_d <= RET_WIN[ch])

    if verdict == '待核实':
        remedy = '先核实后处理'; note = '24h内补充物流/仓储证据后再定方案'
    elif verdict == '不属实':
        remedy = '升级人工挽留' if sev == 'P0' else '证据说明拒绝'
        note = '附签收凭证/质检报告/仓储记录反驳'
    elif ret_win:
        remedy = '退货退款'; refund = order_cny
        note = f'{CH_NAME[ch]}{RET_WIN[ch]}天无理由窗口内（签收/购买后{signed_d}天≤{RET_WIN[ch]}天）优先退货退款'
    elif ctype == '退款未到账':
        remedy = '退款时效确认'; note = '确认平台退款时效并跟进'
    elif ctype in ('物流延误', '未收到货'):
        late = (ctype == '未收到货') or ('超时' in ship or '退回' in ship or ship == '运输中')
        if not late:
            remedy = '证据说明跟进'; note = '物流未超承诺时效，先安抚并给物流节点'
        elif any(w in expect for w in RESEND_WORDS) and dispute and all_in_stock(dispute):
            remedy = '补发替代'; rcost = resend_cost(dispute); note = '客户选择实物补发且SKU现货'
        elif any(w in expect for w in RESEND_WORDS) and dispute and not all_in_stock(dispute):
            remedy = '全额退款'; refund = order_cny; note = '客户要补发但SKU缺货，转全额退款'
        else:
            remedy = '全额退款' if verdict == '属实' else '部分退款50%'
            refund = order_cny if verdict == '属实' else rmul(order_cny, 0.50)
            note = '按方案矩阵执行'
    elif ctype == '包裹破损':
        if verdict == '属实':
            if '退款' in expect:
                remedy = '全额退款'; refund = order_cny
            elif dispute and all_in_stock(dispute):
                remedy = '补发破损件'; rcost = resend_cost(dispute)
            else:
                remedy = '全额退款'; refund = order_cny; note = '涉事件缺货转全额退款'
        else:
            remedy = '部分退款30%'; refund = rmul(order_cny, 0.30)
    elif ctype == '发错漏发':
        if verdict == '属实':
            if dispute and all_in_stock(dispute):
                remedy = '补发缺失件' if ('少发' in desc or '漏发' in desc) else '退回换货'
                rcost = resend_cost(dispute)
            else:
                remedy = '全额退款'; refund = order_cny; note = '涉事件缺货转全额退款'
        else:
            if dispute and all_in_stock(dispute):
                remedy = '补发缺失件'; rcost = resend_cost(dispute)
            elif dispute and not all_in_stock(dispute):
                remedy = '部分退款30%'; refund = rmul(order_cny, 0.30); note = '涉事件缺货改部分退款'
            else:
                remedy = '部分退款30%'; refund = rmul(order_cny, 0.30)
    elif ctype == '质量问题':
        if verdict == '属实':
            if sev == 'P0':
                remedy = '全额退款'; refund = order_cny
            elif sev == 'P1':
                if any(w in expect for w in RESEND_WORDS) and dispute and all_in_stock(dispute):
                    remedy = '补发替代'; rcost = resend_cost(dispute)
                elif any(w in expect for w in RESEND_WORDS) and dispute and not all_in_stock(dispute):
                    remedy = '全额退款'; refund = order_cny; note = '补发件缺货转全额退款'
                else:
                    remedy = '部分退款50%'; refund = rmul(order_cny, 0.50)
            else:
                remedy = '部分退款20%'; refund = rmul(order_cny, 0.20)
        else:
            key = ('质量问题', '部分属实', sev)
            pct = PARTIAL.get(key, 0.10)
            remedy = '部分退款{}%'.format(int(pct * 100)); refund = rmul(order_cny, pct)
    elif ctype == '描述不符':
        pct = 0.30 if verdict == '属实' else 0.15
        remedy = '部分退款{}%'.format(int(pct * 100)); refund = rmul(order_cny, pct)
    # 善意补偿：仅属实/部分属实且方案含实际经济成本（退款或补发）时计提
    if verdict in ('属实', '部分属实') and ctype != '退款未到账' and (refund > 0 or rcost > 0):
        rate = COMP_RATE.get((verdict, sev), 0)
        cap = COMP_CAP[sev] * (1.5 if tier == 'VIP' else 1.0)
        comp = min(rmul(order_cny, rate), cap)
    total_cost = rsum2([refund, comp, rcost])
    cash = rsum2([refund, comp])
    # 审批级别（R-06：总成本>¥1000→总监；>¥500或P0→经理；否则无需）
    if total_cost > APPR_DIR:
        appr = '总监审批'
    elif total_cost > APPR_MGR or sev == 'P0':
        appr = '经理审批'
    else:
        appr = '无需审批'
    # 升级标记
    refund_days = ''
    if ctype == '退款未到账' and refund_init:
        refund_days = (recv.date() - datetime.strptime(refund_init, '%Y-%m-%d').date()).days
    safety = any(SKU_SAFE.get(s, False) or s in MED_DEVICE for s, _ in parse_items(items))
    hot = any(w in (desc + expect) for w in HOT_WORDS)
    escalate = (sev == 'P0'
                or (ctype == '质量问题' and safety)
                or (ctype == '退款未到账' and verdict == '属实' and refund_days != '' and refund_days > 5)
                or total_cost > APPR_DIR
                or hot)
    root = ROOT_CAUSE.get(ctype, '待判定') if verdict != '待核实' else '待判定'
    if verdict == '不属实': root = '客户误解'
    esc_reason = []
    if sev == 'P0': esc_reason.append('P0')
    if ctype == '质量问题' and safety: esc_reason.append('安全敏感')
    if ctype == '退款未到账' and refund_days != '' and refund_days > 5: esc_reason.append('退款超5天')
    if total_cost > APPR_DIR: esc_reason.append('总成本>1000')
    if hot: esc_reason.append('舆情关键词')
    return dict(cid=cid, ch=ch, tier=tier, ono=ono, odate=odate, amt=amt, items=items, ship=ship,
                ctype=ctype, sev=sev, verdict=verdict, desc=desc, dispute=dispute, expect=expect,
                agent=agent, received=received_s, refund_init=refund_init,
                signed_d=signed_d, ret_win=ret_win,
                first_h=first_h, res_h=res_h, first_dl=first_dl.strftime('%Y-%m-%d %H:%M'),
                res_dl=res_dl.strftime('%Y-%m-%d %H:%M'), first_over=first_over, res_over=res_over,
                remedy=remedy, refund=refund, comp=comp, rcost=rcost, total_cost=total_cost,
                cash=cash, appr=appr, escalate=escalate, esc_reason='+'.join(esc_reason) if esc_reason else '—',
                root=root, prevent=PREVENT[root], note=note, refund_days=refund_days)

RECS = []
for c in C:
    r = solve(c)
    # 签收日期：已签收=下单日+渠道时效(估算±2天)；门店=购买日；未签收/退回/派送中=—
    if c[1] == 'STORE' and c[7] == '门店已交付':
        r['signed_date'] = c[4]
    elif c[7].startswith('已签收'):
        r['signed_date'] = (datetime.strptime(c[4], '%Y-%m-%d') + timedelta(days=TRANSIT[c[1]])).strftime('%Y-%m-%d')
    else:
        r['signed_date'] = '—'
    RECS.append(r)

# ============ 2. 汇总 ============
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
    ret_win_n=sum(1 for r in RECS if r['ret_win']),
)
print(json.dumps({k: summary[k] for k in ['n', 'verdict_agg', 'sev_agg', 'total_refund', 'total_comp',
      'total_rcost', 'total_cost', 'total_cash', 'appr_mgr', 'appr_dir', 'appr_none',
      'first_over', 'res_over', 'escalate', 'vip_n', 'ret_win_n']}, ensure_ascii=False, indent=1, default=str))
print('remedies:', {k: v['n'] for k, v in sorted(remedy_agg.items(), key=lambda kv: -kv[1]['n'])})
print('roots:', summary['root_agg'])
print('channels:', {k: v['n'] for k, v in ch_agg.items()})

# ============ 3. xlsx 写入工具 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color='1F4E78')
NOTE_FONT = Font(size=9, color='808080', italic=True)
SECT_FONT = Font(bold=True, size=11, color='1F4E78')
THIN = Border(*[Side(style='thin', color='D0D0D0')] * 4)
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

# ============ 4. 附件01 投诉处理规则与SLA ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件01 · 客户投诉处理规则与SLA（方案制定唯一依据）')
r = note(ws, r + 1, '方案制定基准时间：2025-07-01 09:00（CST）。所有金额统一人民币CNY。')
r = note(ws, r, '本附件为投诉解决方案的唯一判定依据：SLA时限、方案矩阵、金额公式、审批阈值、渠道政策、根因与预防措施映射均以本附件为准。')
ws2 = wb.create_sheet('规则明细')
RULES = [
 ('R-01', '受理范围',
  '处理2025-06-26至2025-07-01期间国内全渠道（天猫/京东/抖音/快手/拼多多/官网/线下门店）积压投诉工单35张；投诉类型∈{物流延误,未收到货,包裹破损,发错漏发,退款未到账,质量问题,描述不符}，严重度∈{P0,P1,P2}，核实结论∈{属实,部分属实,不属实,待核实}。',
  '全部工单'),
 ('R-02', 'SLA时限',
  '首响时限：P0=2h、P1=6h、P2=12h（自收到时间起算）；解决方案时限：P0=12h、P1=24h、P2=48h；待核实工单补充证据时限=24h。逾期判定=基准时间>对应截止时间。',
  '全部工单'),
 ('R-03', '方案矩阵',
  '按（核实结论×投诉类型×严重度×客户诉求）执行：①待核实→先核实后处理（0成本，24h内补证据）；②不属实→证据说明拒绝（P0→升级人工挽留，仍0成本）；③退款未到账属实→退款时效确认（0成本，超平台时效升级财务）；④属实/部分属实的物流延误·未收到货→客户诉求含补发/重发/换货且涉事件SKU现货→补发替代，否则全额退款（部分属实→订单金额×50%）；⑤属实包裹破损→诉求含退款→全额退款，否则涉事件现货→补发破损件；部分属实→部分退款30%；⑥属实发错漏发→补发缺失件/退回换货（涉事件SKU成本），部分属实同；⑦属实质量问题→P0全额退款、P1诉求实物→补发替代否则部分退款50%、P2部分退款20%；部分属实→P0 50%/P1 25%/P2 10%；⑧属实描述不符→部分退款30%，部分属实→15%。无理由退货窗口优先：属实/部分属实且诉求含退货且投诉类型∈{包裹破损,发错漏发,质量问题,描述不符}，签收后天数≤渠道窗口（天猫/京东/抖音/快手/官网=7天、拼多多=15天、线下门店=购买后7天凭小票）→退货退款（全额），覆盖矩阵部分退款口径。',
  '属实/部分属实工单'),
 ('R-04', '金额公式',
  '全额退款=订单金额CNY（含运费口径）；部分退款=订单金额CNY×规则比例（四舍五入至分）；补发成本=Σ（涉事件SKU供货成本CNY×数量），SKU成本见附件03；补发方案要求涉事件全部SKU现货，否则转全额退款。',
  '金额计算'),
 ('R-05', '善意补偿',
  '属实/部分属实且方案含实际经济成本（退款>0或补发成本>0）时计提：属实P0=5%、P1=2%、P2=1%；部分属实P0=3%、P1=1.5%、P2=0.5%；上限P0=¥100/P1=¥50/P2=¥20，VIP客户上限×1.5。退款未到账/核实/拒绝类不补。',
  '补偿计算'),
 ('R-06', '审批与升级',
  '方案总成本=退款+补偿+补发成本；预计现金支出=退款+补偿。审批：总成本>¥1000→总监审批；总成本>¥500或P0→经理审批；否则无需审批。升级=是：P0投诉、质量问题涉安全敏感类目（出行/健康/食品接触）或二类医疗器械、退款未到账属实且退款发起>5天、总成本>¥1000、投诉描述或诉求含舆情关键词（差评/12315/黑猫投诉/媒体曝光）。',
  '审批/升级'),
 ('R-07', '渠道政策',
  '天猫：签收7天无理由退货，平台介入72h，运费险订单退货运费平台承担；京东：签收7天无理由，211限时达延误自动赔付，售后申请48h响应；抖音小店：签收7天无理由，平台介入48h，破损错发须签收48h内拍照举证；快手小店：签收7天无理由，极速退款，介入72h；拼多多：签收15天无理由退货（百亿补贴假一赔十），仅退款通道；官网自营：自建签收7天无理由，退款3-5工作日到账；线下门店：购买7天内凭小票退换，质量问题包退包换，门店补发由门店执行。',
  '渠道差异'),
 ('R-08', '根因与预防',
  '根因映射：物流延误/未收到货→承运商配送；包裹破损→包装运输；发错漏发→仓储拣货；退款未到账→支付渠道；质量问题→产品质量；描述不符→页面描述；不属实→客户误解；待核实→待判定。预防措施按根因固定映射见附件05。',
  '根因归类'),
]
put_table(ws2, 1, ['规则编号', '规则名称', '规则内容', '适用范围'], RULES, widths=[9, 14, 110, 16])
ws3 = wb.create_sheet('SLA与时限参数')
SLA_ROWS = [['P0', '2小时', '12小时', '重大客诉/安全/高值订单'],
            ['P1', '6小时', '24小时', '常规质量/物流投诉'],
            ['P2', '12小时', '48小时', '描述不符/轻微问题'],
            ['待核实', '12小时（首响）', '24小时（补充证据）', '证据链未闭合工单']]
put_table(ws3, 1, ['严重度', '首响时限', '解决方案时限', '说明'], SLA_ROWS, widths=[10, 18, 22, 40])
wb.save(os.path.join(ATT, '附件01_投诉处理规则与SLA.xlsx'))

# ============ 5. 附件02 投诉工单明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件02 · 客户投诉工单明细（2025-06-26~07-01积压35张）')
r = note(ws, r + 1, '字段说明：订单金额为下单时人民币CNY金额；涉事件=客户争议涉及的商品（SKU×数量），用于补发成本核算；核实结论来自前期核实环节（属实/部分属实/不属实/待核实）。')
r = note(ws, r, '签收日期按渠道标准妥投时效估算（下单日+时效，误差±2天），未签收/退回件为"—"；线下门店为购买日；退款发起日仅退款未到账工单填写。')
ws2 = wb.create_sheet('投诉工单')
WROWS = []
for x in RECS:
    WROWS.append([x['cid'], CH_NAME[x['ch']], x['ch'], x['tier'], x['ono'], x['odate'],
                  x['amt'], x['items'], x['ship'], x['ctype'], x['sev'],
                  x['verdict'], x['desc'], x['dispute'], x['expect'], x['signed_date'],
                  x['refund_init'], x['received'], x['agent']])
put_table(ws2, 1, ['工单ID', '渠道', '渠道代码', '客户等级', '订单号', '下单日期', '订单金额CNY', '订单商品',
                   '物流状态', '投诉类型', '严重度', '核实结论', '投诉描述', '涉事件商品', '客户诉求',
                   '签收日期', '退款发起日', '收到时间', '处理人'],
          WROWS, fmts={7: '#,##0.00'}, widths=[9, 14, 9, 8, 13, 11, 11, 26, 11, 10, 7, 9, 44, 18, 10, 11, 11, 15, 8])
wb.save(os.path.join(ATT, '附件02_投诉工单明细.xlsx'))

# ============ 6. 附件03 SKU成本与库存 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件03 · SKU供货成本与库存状态（补发成本核算依据）')
r = note(ws, r + 1, '供货成本=杭州仓出库成本CNY/件；库存状态=2025-07-01快照；补发方案要求涉事件SKU全部现货，缺货件转全额退款。')
ws2 = wb.create_sheet('SKU成本与库存')
SKUS_USED = sorted({s for x in RECS for s, _ in (parse_items(x['items']) + parse_items(x['dispute']))})
SROWS = [[s, SKU_NAME[s], SKU_COST[s], SKU_PRICE[s], SKU_CAT1[s],
          '安全敏感' if SKU_SAFE[s] or s in MED_DEVICE else '常规', STOCK.get(s, '现货')] for s in SKUS_USED]
put_table(ws2, 1, ['SKU', 'SKU名称', '供货成本CNY', '售价CNY', '一级类目', '敏感度', '库存状态'],
          SROWS, fmts={3: '#,##0.00', 4: '#,##0.00'}, widths=[10, 28, 12, 10, 10, 10, 16])
ws3 = wb.create_sheet('补货说明')
put_table(ws3, 1, ['SKU', '库存状态', '预计补货'],
          [['BB-1100', '缺货-工厂排产中', '2025-07-10'],
           ['TK-Xmas', '缺货-季节性下架', '2025-11-01']], widths=[10, 18, 14])
wb.save(os.path.join(ATT, '附件03_SKU成本与库存.xlsx'))

# ============ 7. 附件04 渠道政策与退货规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道政策'
r = title(ws, 1, '附件04 · 渠道政策与退货规则（2025-07-01，国内渠道）')
CH_ROWS = [
 ['天猫旗舰店', 'TM', '签收7天无理由退货；平台介入72h；运费险订单退货运费平台承担；大促期间物流延误可申请平台赔付'],
 ['京东自营旗舰店', 'JD', '签收7天无理由；211限时达延误自动赔付；售后申请48h响应；自营物流破损以签收影像为准'],
 ['抖音小店', 'DY', '签收7天无理由；平台介入48h；破损错发须签收48h内拍照举证，超期举证不成立'],
 ['快手小店', 'KS', '签收7天无理由；极速退款；介入72h；同城订单优先门店/骑手配送'],
 ['拼多多百亿补贴', 'PDD', '签收15天无理由退货；百亿补贴商品假一赔十；仅退款通道优先处理未发货/虚假发货'],
 ['官网自营商城', 'WEB', '自建签收7天无理由；退款3-5工作日到账；无平台介入，售后由自营客服闭环'],
 ['线下母婴门店', 'STORE', '购买7天内凭小票退换；质量问题包退包换；补发由门店执行，退货运费客户自理（质量问题除外）'],
]
put_table(ws, 3, ['渠道', '渠道代码', '政策要点'], CH_ROWS, widths=[18, 9, 96])
ws2 = wb.create_sheet('退货窗口与举证')
r_ = title(ws2, 1, '无理由退货窗口与举证规则（R-03/R-07引用）')
put_table(ws2, 3, ['渠道代码', '无理由退货窗口', '窗口起算', '举证要求'],
          [['TM', '签收后7天', '签收日次日0点起算', '退货需平台审核'],
           ['JD', '签收后7天', '签收日次日0点起算', '破损以签收影像为准'],
           ['DY', '签收后7天', '签收日次日0点起算', '破损错发签收48h内拍照举证'],
           ['KS', '签收后7天', '签收日次日0点起算', '极速退款先行垫付'],
           ['PDD', '签收后15天', '签收日次日0点起算', '百亿补贴假一赔十'],
           ['WEB', '签收后7天', '签收日次日0点起算', '自营审核，退款3-5工作日'],
           ['STORE', '购买后7天', '购买日0点起算', '凭小票/订单，质量问题包退包换']],
          widths=[10, 14, 22, 46])
wb.save(os.path.join(ATT, '附件04_渠道政策与退货规则.xlsx'))

# ============ 8. 附件05 任务单与验收标准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '任务单'
r = title(ws, 1, '附件05 · 投诉解决方案任务单与验收标准')
TASK = [
 ('任务背景', '棉朵BloomBaby国内客服中心2025年「618」大促（6月）收尾期积压35张投诉工单（2025-06-26~07-01），核实环节已完成（附件02核实结论列）。需在基准时间2025-07-01 09:00前为每张工单制定可执行解决方案并量化成本（人民币CNY）。'),
 ('方案目标', '①按R-03方案矩阵为35张工单逐单定方案（退款/补发/退货/核实/拒绝）；②按R-04~05计算退款、补偿、补发成本与审批级别；③按R-02判定SLA首响/解决逾期并标记升级；④按R-08归类根因并给出预防措施；⑤输出6表交付物，全部数字可由附件独立复算。'),
 ('输入附件', '附件01投诉处理规则与SLA；附件02投诉工单明细；附件03 SKU成本与库存；附件04渠道政策与退货规则；附件05本任务单。'),
 ('交付物', '投诉解决方案表.xlsx，含：方案明细/方案类型汇总/金额与审批汇总/SLA与升级清单/根因与预防汇总/汇总指标6个sheet。'),
 ('质量要求', '金额统一CNY；补发成本=Σ涉事件SKU供货成本×数量（附件03）；审批按R-06阈值；SLA按R-02自收到时间起算；无理由退货窗口按渠道（附件04）；百分比须标明分母。'),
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
 ['AC-01', '方案完整性', '35张工单全部有方案类型；待核实→先核实后处理、不属实→证据说明拒绝（P0升级人工挽留），0成本'],
 ['AC-02', '金额正确', '退款/补偿/补发成本按R-04~05公式计算；币种CNY；补发涉事件SKU成本与附件03一致'],
 ['AC-03', '矩阵判定', '属实/部分属实按R-03矩阵执行；无理由退货窗口（签收/购买天数≤渠道窗口）判定正确；缺货补发转全额退款'],
 ['AC-04', '审批升级', '审批级别按R-06阈值（¥1000/¥500/P0）；升级标记覆盖P0/安全敏感/退款超时/高额/舆情关键词'],
 ['AC-05', 'SLA判定', '首响/解决逾期按R-02时限自收到时间起算；待核实24h证据时限单列'],
 ['AC-06', '根因预防', '根因按R-08映射；不属实→客户误解、待核实→待判定；预防措施与根因对应'],
 ['AC-07', '汇总一致', '各汇总表与方案明细加总一致；金额单位CNY；百分比标明分母'],
]
put_table(ws2, 1, ['编号', '验收项', '验收标准'], ACC, widths=[8, 18, 90])
ws3 = wb.create_sheet('根因预防映射')
r3 = title(ws3, 1, '根因预防措施固定映射（R-08）')
r3 = note(ws3, r3 + 1, '预防措施按根因类别固定取下表对应文案，不属实→客户误解、待核实→待判定的根因归类仍以附件01 R-08为准。')
PREV_ROWS = [[k, PREVENT[k]] for k in ['产品质量', '承运商配送', '包装运输', '仓储拣货', '页面描述', '客户误解', '支付渠道', '待判定']]
put_table(ws3, r3 + 1, ['根因类别', '预防措施'], PREV_ROWS, widths=[14, 100])
wb.save(os.path.join(ATT, '附件05_任务单与验收标准.xlsx'))
print('attachments written:', sorted(os.listdir(ATT)))

# ============ 9. 交付物 投诉解决方案表 ============
S = summary
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '方案明细'
r_ = title(ws, 1, f"投诉解决方案明细（{S['n']}张工单，基准2025-07-01 09:00，金额CNY）")
r_ = note(ws, r_ + 1, '金额单位CNY；方案总成本=退款+补偿+补发成本；预计现金支出=退款+补偿；SLA自收到时间起算。')
HDR = ['工单ID', '渠道', '客户等级', '投诉类型', '严重度', '核实结论', '订单金额CNY', '方案类型', '退款金额',
       '补偿金额', '补发成本', '方案总成本', '预计现金支出', '审批级别', '首响时限h', '解决时限h',
       '首响逾期', '解决逾期', '升级', '根因', '预防措施', '处理说明']
data = [[x['cid'], CH_NAME[x['ch']], x['tier'], x['ctype'], x['sev'], x['verdict'], x['amt'],
         x['remedy'], x['refund'], x['comp'], x['rcost'], x['total_cost'], x['cash'], x['appr'],
         x['first_h'], x['res_h'], '是' if x['first_over'] else '否', '是' if x['res_over'] else '否',
         '是' if x['escalate'] else '否', x['root'], x['prevent'],
         (x['note'] or f"按R-03/R-04执行{x['remedy']}") + (f"（升级:{x['esc_reason']}）" if x['escalate'] else '')]
        for x in RECS]
put_table(ws, 3, HDR, data, fmts={7: '#,##0.00', 9: '#,##0.00', 10: '#,##0.00', 11: '#,##0.00',
                                  12: '#,##0.00', 13: '#,##0.00'},
          widths=[9, 14, 8, 10, 7, 9, 12, 12, 10, 9, 10, 11, 11, 10, 9, 9, 9, 9, 7, 10, 50, 40])
# Sheet2 方案类型汇总
ws = wb.create_sheet('方案类型汇总')
r_ = title(ws, 1, '方案类型汇总')
HDR2 = ['方案类型', '工单数', '退款合计CNY', '补偿合计CNY', '补发成本合计CNY', '方案总成本CNY', '占工单比']
data2 = [[k, v['n'], v['refund'], v['comp'], v['rcost'], v['total'], f"{v['n']/S['n']*100:.1f}%（分母={S['n']}）"]
         for k, v in sorted(S['remedy_agg'].items(), key=lambda kv: -kv[1]['n'])]
data2.append(['合计', S['n'], S['total_refund'], S['total_comp'], S['total_rcost'], S['total_cost'], '100%'])
put_table(ws, 3, HDR2, data2, fmts={3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00'},
          widths=[16, 8, 14, 14, 16, 14, 18])
# Sheet3 金额与审批汇总
ws = wb.create_sheet('金额与审批汇总')
r_ = title(ws, 1, '金额与审批汇总')
data3b = []
for k, rs in agg(RECS, 'ctype').items():
    data3b.append([k, len(rs), rsum2(r['refund'] for r in rs), rsum2(r['comp'] for r in rs),
                   rsum2(r['rcost'] for r in rs), rsum2(r['total_cost'] for r in rs)])
put_table(ws, 3, ['投诉类型', '工单数', '退款CNY', '补偿CNY', '补发成本CNY', '总成本CNY'], data3b,
          fmts={3: '#,##0.00', 4: '#,##0.00', 5: '#,##0.00', 6: '#,##0.00'}, widths=[12, 8, 12, 12, 14, 12])
rr = 3 + len(data3b) + 2
ws.cell(row=rr, column=1, value='审批分布').font = SECT_FONT
put_table(ws, rr + 1, ['审批级别', '工单数'],
          [['总监审批', S['appr_dir']], ['经理审批', S['appr_mgr']], ['无需审批', S['appr_none']]],
          widths=[14, 8])
# Sheet4 SLA与升级清单
ws = wb.create_sheet('SLA与升级清单')
r_ = title(ws, 1, f"SLA与升级清单（首响逾期{S['first_over']}张/解决逾期{S['res_over']}张/需升级{S['escalate']}张）")
HDR4 = ['工单ID', '渠道', '投诉类型', '严重度', '核实结论', '收到时间', '首响截止', '解决截止',
        '首响逾期', '解决逾期', '升级', '升级原因']
data4 = [[x['cid'], CH_NAME[x['ch']], x['ctype'], x['sev'], x['verdict'], x['received'],
          x['first_dl'], x['res_dl'], '是' if x['first_over'] else '否', '是' if x['res_over'] else '否',
          '是' if x['escalate'] else '否', x['esc_reason']] for x in RECS]
put_table(ws, 3, HDR4, data4, widths=[9, 14, 10, 7, 9, 15, 15, 15, 9, 9, 7, 30])
# Sheet5 根因与预防汇总
ws = wb.create_sheet('根因与预防汇总')
r_ = title(ws, 1, '根因与预防措施汇总')
HDR5 = ['根因', '工单数', '占比', '涉及投诉类型', '预防措施']
data5 = []
for k, v in sorted(S['root_agg'].items(), key=lambda kv: -kv[1]):
    types = '、'.join(sorted({x['ctype'] for x in RECS if x['root'] == k}))
    data5.append([k, v, f"{v/S['n']*100:.1f}%（分母={S['n']}）", types, PREVENT[k]])
put_table(ws, 3, HDR5, data5, widths=[10, 8, 20, 30, 60])
# Sheet6 汇总指标
ws = wb.create_sheet('汇总指标')
r_ = title(ws, 1, '投诉解决方案汇总指标')
SUM = [
 ['工单总数', S['n'], '张'],
 ['核实结论分布', '、'.join(f"{k}{v}" for k, v in sorted(S['verdict_agg'].items())), '属实/部分属实/不属实/待核实'],
 ['严重度分布', '、'.join(f"{k}{v}" for k, v in sorted(S['sev_agg'].items())), 'P0/P1/P2'],
 ['退款合计', f"¥{S['total_refund']:,.2f}", 'CNY=Σ退款金额'],
 ['善意补偿合计', f"¥{S['total_comp']:,.2f}", 'CNY=Σ补偿金额'],
 ['补发成本合计', f"¥{S['total_rcost']:,.2f}", 'CNY=Σ补发成本（采购口径）'],
 ['方案总成本合计', f"¥{S['total_cost']:,.2f}", 'CNY=退款+补偿+补发成本'],
 ['预计现金支出合计', f"¥{S['total_cash']:,.2f}", 'CNY=退款+补偿'],
 ['审批分布', f"总监{S['appr_dir']}/经理{S['appr_mgr']}/无需{S['appr_none']}", '张'],
 ['SLA逾期', f"首响{S['first_over']}/解决{S['res_over']}", '张（基准2025-07-01 09:00）'],
 ['需升级工单', S['escalate'], '张'],
 ['VIP工单', S['vip_n'], '张'],
 ['退货退款（窗口内）', S['ret_win_n'], '张'],
]
put_table(ws, 3, ['指标', '数值', '口径/分母'], SUM, widths=[22, 44, 44])
wb.save(os.path.join(DEL, '投诉解决方案表.xlsx'))
print('deliverable written:', os.listdir(DEL))

# ============ 10. stats.json ============
stats = dict(
    scenario=dict(brand='棉朵BloomBaby', center='国内客服中心', context='618大促收尾期积压清理',
                  window='2025-06-26~07-01', base='2025-07-01 09:00', currency='CNY', n=S['n']),
    channels={k: dict(name=CH_NAME[k], transit=TRANSIT[k], ret_win=RET_WIN[k], count=v['n'],
                      total_cost=v['total']) for k, v in ch_agg.items()},
    verdict_agg=verdict_agg, sev_agg=sev_agg,
    remedy_agg={k: dict(n=v['n'], refund=v['refund'], comp=v['comp'], rcost=v['rcost'], total=v['total'])
                for k, v in remedy_agg.items()},
    remedy_count={k: v['n'] for k, v in remedy_agg.items()},
    type_agg={k: dict(n=v['n'], refund=v['refund'], comp=v['comp'], total=v['total'])
              for k, v in type_agg.items()},
    totals=dict(refund=S['total_refund'], comp=S['total_comp'], rcost=S['total_rcost'],
                cost=S['total_cost'], cash=S['total_cash']),
    approval=dict(dir=S['appr_dir'], mgr=S['appr_mgr'], none=S['appr_none']),
    sla=dict(first_over=S['first_over'], res_over=S['res_over'],
             first_h=SLA_FIRST, res_h=SLA_RESOLVE, verify_h=SLA_VERIFY),
    escalate=dict(n=S['escalate'],
                  ids=[x['cid'] for x in RECS if x['escalate']],
                  reasons={x['cid']: x['esc_reason'] for x in RECS if x['escalate']}),
    root_agg=S['root_agg'],
    ret_win=dict(n=S['ret_win_n'], ids=[x['cid'] for x in RECS if x['ret_win']]),
    oos=dict(BB_1100='缺货-工厂排产中', TK_Xmas='缺货-季节性下架'),
    vip_n=S['vip_n'],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats:', os.path.join(TMP, 'stats.json'))
print('KEY totals:', S['total_refund'], S['total_comp'], S['total_rcost'], S['total_cost'],
      '| appr', S['appr_dir'], S['appr_mgr'], S['appr_none'],
      '| over', S['first_over'], S['res_over'], '| esc', S['escalate'], '| retwin', S['ret_win_n'])
