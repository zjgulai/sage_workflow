#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037531724091190 客户投诉处理工作流 > 核验客户投诉事实（P1，meta_hit=true）
场景：棉朵BloomBaby 跨境电商（Amazon美/日/德站、TikTok Shop美区、独立站美区）双11跨境
  高峰后争议/复杂工单集中核验——跨境物流签收链（国际小包/专线直邮/保税仓三种履约
  模式）+保税履约异常证据（温控断链/临期发货/私自转仓/拆零拼箱）+平台判责证据链
  （申诉中/仲裁中纠纷单的证据要素核对）+争议工单与证据不足判例集中处理。
  与同 s3 姊妹题差异：T3 为国内常规批量核验（30工单/52诉求点、七类常规诉求、
  国内仓储履约）；本题为跨境争议批次（18工单/36诉求点、跨境签收链三模式、
  保税履约专项记录、平台仲裁证据要素、争议判例占比高）。
输入：附件01核验规则与跨境判责标准（V-01~09）、附件02跨境投诉工单与诉求点明细
  （18工单/36诉求点）、附件03跨境物流签收链数据、附件04保税履约与平台判责记录、
  附件05客户证据与补充材料。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden/stats 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys, re
from datetime import datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all
from openpyxl.styles import Font

BASE = os.path.join(ROOT, "answers", "7709037531724091190")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

SNAP = datetime(2025, 11, 20, 10, 0)   # 核验基准 2025-11-20 10:00 UTC+8
REFUND_WINDOW_DAYS = 10               # 跨境退款时效（自然日，规则附件声明）
TRANSIT_OVERDUE_DAYS = 15             # 在途未签收部分属实阈值（基准日-承诺日）
CUSTOMS_HOLD_DAYS = 10                # 清关扣留属实阈值
TRACK_GAP_HOURS = 72                  # 轨迹断点证据不足阈值
DELAY_TOLERANCE_DAYS = 3              # 已签收延误容差

CH_NAME = {'AMZ-US': '亚马逊美国', 'AMZ-JP': '亚马逊日本', 'AMZ-DE': '亚马逊德国',
           'TT-US': 'TikTok Shop美国', 'IND-US': '独立站美国'}
CCY = {'AMZ-US': 'USD', 'TT-US': 'USD', 'IND-US': 'USD', 'AMZ-JP': 'JPY', 'AMZ-DE': 'EUR'}
MODE_NAME = {'INTL': '国际小包', 'EXP': '专线直邮', 'BND': '保税仓履约'}
MODE_CARRIER = {'INTL': '国际小包承运', 'EXP': '商业专线', 'BND': '保税仓+尾程承运'}

# SKU 主数据：code -> (品名, 类目, 是否冷链适用)
SKU = {
    'NB-DB01': ('日用纸尿裤M码68片', '纸尿裤', '否'),
    'NB-LL01': ('夜用纸尿裤L码54片', '纸尿裤', '否'),
    'NB-Pull': ('拉拉裤XL码46片', '纸尿裤', '否'),
    'FW-80': ('婴儿手口湿巾80抽×6包', '洗护用品', '否'),
    'SF-10': ('婴幼儿营养米粉225g', '婴幼儿辅食', '否'),
    'SF-FRESH': ('鲜制香蕉辅食泥120g×4袋（冷藏）', '婴幼儿辅食', '是'),
    'MF-01': ('婴幼儿配方奶粉1段800g', '婴幼儿奶粉', '否'),
    'MF-02': ('婴幼儿配方奶粉2段800g', '婴幼儿奶粉', '否'),
    'SF-20': ('婴幼儿果泥90g×5袋', '婴幼儿辅食', '否'),
    'BS-300': ('婴儿洗发沐浴二合一300ml', '洗护用品', '否'),
    'CM-50': ('护臀膏50g', '洗护用品', '否'),
    'CM-90': ('护脊婴儿床垫', '婴童家纺', '否'),
    'BS-4': ('婴儿床品四件套', '婴童家纺', '否'),
    'TK-100': ('早教积木100粒', '玩具', '否'),
    'SW-60': ('感知抓握球套装', '玩具', '否'),
    'NP-01': ('婴儿纯棉连体睡衣', '儿童服饰', '否'),
    'BB-1000': ('轻便折叠婴儿车', '出行装备', '否'),
}

def sku_name(code):
    return SKU[code][0] if code in SKU else code

def first_sku(items):
    return items.split('+')[0].split('×')[0] if items else ''

# ============ 工单数据（18张，全部为争议/复杂工单） ============
# 字段:
# cid,ch,tier,ono,odate,pd(承诺时效天),signed,ship,signer,carrier,mode,
# items_ord,items_ship(履约实发, None=记录未同步),amt,
# cust_ev(客户材料),pack_ev(运输包装记录),bonded(保税专项dict|None),
# refund,specs,claims[(type,text,aux)],dispute,cust_note,
# customs_hold_days,track_gap_h,nodes(签收链节点摘要),extra_proofs
# ship ∈ {已签收,派送中,运输中,清关扣留,退运中,丢件确认,异常滞留}
# signer ∈ {电子签收,签收照片,驿站记录,放门口无凭证,代收点记录,邻居代收,—}
# cust_ev ∈ {无材料,照片模糊,照片清晰-破损,照片清晰-问题,照片清晰-完好,照片清晰-实物,平台截图}
# pack_ev ∈ {完好,外箱受损,内件破损,无记录}
# bonded = {'cold':..,'shelf':..,'trans':..,'repack':..} 取值 各列说明见 judge_bonded
C = [
 dict(cid='XB-001', ch='AMZ-US', tier='VIP', ono='AMZ-US-77341', odate='2025-10-30', pd=10,
      signed='2025-11-10', ship='已签收', signer='电子签收', carrier='递四方保税+UPS尾程', mode='BND',
      items_ord='NB-DB01×2+FW-80×1', items_ship='NB-DB01×1+FW-80×1', amt=89.99,
      cust_ev='照片清晰-破损', pack_ev='内件破损',
      bonded={'cold': '不适用', 'shelf': '剩余240天', 'trans': '无', 'repack': '无'},
      refund=None, specs=[],
      claims=[('少发错发', '实收纸尿裤只有1包，应为2包', None),
              ('包裹破损', '湿巾袋封口破损内裤被水渍浸湿', None)],
      dispute=None, cust_note='客户提供开箱照片3张与实收清单照片',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-02保税仓拣货→11-03尾程提取→11-05干线到港→11-08清关→11-10末端签收',
      extra_proofs=[]),
 dict(cid='XB-002', ch='AMZ-JP', tier='普通', ono='AMZ-JP-55208', odate='2025-10-22', pd=12,
      signed=None, ship='清关扣留', signer='—', carrier='顺丰国际专线', mode='EXP',
      items_ord='SF-10×2', items_ship='SF-10×2', amt=4980.00,
      cust_ev='平台截图', pack_ev='完好', bonded=None,
      refund=None, specs=[],
      claims=[('未收到货', '米粉至今未收到，物流停在日本海关清关', None),
              ('物流延误', '承诺11-03送达至今未更新物流', None)],
      dispute=None, cust_note='客户提供国际段物流截图显示清关扣留',
      customs_hold_days=9, track_gap_h=None,
      nodes='10-25出口清关→10-30干线到港东京→11-04进入日本清关→11-20仍扣留（第9天）',
      extra_proofs=[('海关扣留通知', 'XB-002/AMZ-JP-55208', '日本海关扣留通知书：随附文件缺失补交中', '顺丰国际专线', '2025-11-12')]),
 dict(cid='XB-003', ch='AMZ-DE', tier='普通', ono='AMZ-DE-31077', odate='2025-10-25', pd=14,
      signed='2025-11-11', ship='已签收', signer='签收照片', carrier='ePacket/DHL', mode='INTL',
      items_ord='BS-300×1', items_ship='BS-300×1', amt=22.90,
      cust_ev='平台截图', pack_ev='完好', bonded=None,
      refund=None, specs=[],
      claims=[('未收到货', '称快递员未按约定送达本人不在家', None),
              ('物流延误', '承诺11-08送达实际11-11签收', None)],
      dispute=None, cust_note='承运商提供签收照片，客户否认知情',
      customs_hold_days=None, track_gap_h=None,
      nodes='10-28出口清关→11-03干线到港法兰克福→11-06清关放行→11-11末端签收（签收照片）',
      extra_proofs=[]),
 dict(cid='XB-004', ch='TT-US', tier='VIP', ono='TT-US-1188', odate='2025-10-28', pd=8,
      signed='2025-11-06', ship='已签收', signer='电子签收', carrier='云途保税+USPS', mode='BND',
      items_ord='MF-02×1+SF-20×1', items_ship='MF-02×1+SF-20×1', amt=68.00,
      cust_ev='照片清晰-问题', pack_ev='完好',
      bonded={'cold': '不适用', 'shelf': '剩余87天', 'trans': '无', 'repack': '无'},
      refund=None, specs=[],
      claims=[('保税履约异常', '奶粉生产日期距保质期仅剩3个月属临期发货', '临期发货'),
              ('少发错发', '辅食泥实收只有4袋应为5袋', None)],
      dispute={'platform': 'TikTok Shop', 'ptype': '纠纷单', 'status': '仲裁中',
               'required': '签收凭证+履约发货记录+保税专项记录+客户材料',
               'submitted': '签收凭证+履约记录已提交，保税专项记录待补',
               'deadline': '2025-11-28'},
      cust_note='客户提供保质期标签照片与实收袋数照片',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-02保税仓拣货→11-03尾程提取→11-05派送→11-06末端电子签收',
      extra_proofs=[]),
 dict(cid='XB-005', ch='TT-US', tier='普通', ono='TT-US-1240', odate='2025-11-02', pd=12,
      signed='2025-11-16', ship='已签收', signer='签收照片', carrier='燕文专线+USPS', mode='EXP',
      items_ord='TK-100×1', items_ship=None, amt=24.99,
      cust_ev='照片模糊', pack_ev='完好', bonded=None,
      refund=None, specs=[],
      claims=[('包裹破损', '积木边角有明显破损掉漆', None),
              ('少发错发', '怀疑仓库少发1盒配件', None)],
      dispute={'platform': 'TikTok Shop', 'ptype': '纠纷单', 'status': '申诉中',
               'required': '签收凭证+履约发货记录+客户材料',
               'submitted': '仅客户材料，履约记录未同步无法提交',
               'deadline': '2025-11-25'},
      cust_note='客户照片模糊无法辨认破损细节；仓储拣货记录未回传',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-05出口清关→11-10干线到港洛杉矶→11-13清关放行→11-16末端签收（签收照片）',
      extra_proofs=[]),
 dict(cid='XB-006', ch='AMZ-JP', tier='普通', ono='AMZ-JP-44901', odate='2025-10-15', pd=15,
      signed=None, ship='退运中', signer='—', carrier='ePacket', mode='INTL',
      items_ord='NB-Pull×1', items_ship='NB-Pull×1', amt=3280.00,
      cust_ev='平台截图', pack_ev='完好', bonded=None,
      refund=('处理中', 3280.00, '2025-10-28'), specs=[],
      claims=[('未收到货', '包裹被退回发货地未收到货', None),
              ('退款赔付未到账', '10-28申请退款至今未到账', None)],
      dispute=None, cust_note='客户提供退回物流单号截图',
      customs_hold_days=None, track_gap_h=None,
      nodes='10-20出口清关→10-28干线到港大阪→11-02尾程派送失败→11-08退运启动→11-15退回发货仓',
      extra_proofs=[('退运证明', 'XB-006/AMZ-JP-44901', '承运商退运确认：收件地址无法投递退回', 'ePacket承运商', '2025-11-15')]),
 dict(cid='XB-007', ch='AMZ-DE', tier='VIP', ono='AMZ-DE-29880', odate='2025-10-26', pd=9,
      signed='2025-11-05', ship='已签收', signer='电子签收', carrier='递四方保税+DHL', mode='BND',
      items_ord='SF-FRESH×2+MF-01×1', items_ship='SF-FRESH×2+MF-01×1', amt=58.90,
      cust_ev='照片清晰-问题', pack_ev='完好',
      bonded={'cold': '断链5.5h', 'shelf': '剩余300天', 'trans': '无', 'repack': '无'},
      refund=('已到账', 58.90, '2025-11-12'), specs=[],
      claims=[('保税履约异常', '冷藏辅食运输温控断链担心变质', '温控断链'),
              ('退款赔付未到账', '客户称平台退款一直未到账', None)],
      dispute=None, cust_note='客户提供冷链温度记录异常截图',
      customs_hold_days=None, track_gap_h=None,
      nodes='10-30保税仓拣货→11-01冷链提取→11-03干线到港→11-04清关→11-05末端签收',
      extra_proofs=[]),
 dict(cid='XB-008', ch='AMZ-US', tier='普通', ono='AMZ-US-66012', odate='2025-10-20', pd=12,
      signed='2025-11-07', ship='已签收', signer='签收照片', carrier='云途专线+FedEx', mode='EXP',
      items_ord='TK-100×2', items_ship='TK-100×2', amt=49.98,
      cust_ev='照片清晰-完好', pack_ev='完好', bonded=None,
      refund=None,
      specs=[('积木材质认证', 'FSC认证原木', '普通松木未标注')],
      claims=[('物流延误', '承诺11-01送达实际11-07签收延误6天', None),
              ('描述不符', '页面标注FSC认证原木实物无认证标识', None)],
      dispute=None, cust_note='客户提供木材标签与认证缺失照片',
      customs_hold_days=None, track_gap_h=None,
      nodes='10-23出口清关→10-28干线到港洛杉矶→11-02清关放行→11-07末端签收',
      extra_proofs=[]),
 dict(cid='XB-009', ch='IND-US', tier='普通', ono='IND-US-3340', odate='2025-10-30', pd=10,
      signed='2025-11-18', ship='已签收', signer='放门口无凭证', carrier='USPS', mode='INTL',
      items_ord='CM-90×1', items_ship='CM-90×1', amt=129.00,
      cust_ev='无材料', pack_ev='完好', bonded=None,
      refund=None, specs=[],
      claims=[('未收到货', '快递放门口但客户称未发现包裹', None),
              ('包裹破损', '床垫外包装有压痕怀疑内件受损', None)],
      dispute=None, cust_note='承运商提供放门口派送照片，客户否认知情；客户未提供内件照片',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-02出口清关→11-08干线到港→11-12清关放行→11-18末端放门口派送（无凭证）',
      extra_proofs=[]),
 dict(cid='XB-010', ch='AMZ-US', tier='普通', ono='AMZ-US-78119', odate='2025-11-05', pd=7,
      signed='2025-11-14', ship='已签收', signer='电子签收', carrier='递四方保税+UPS', mode='BND',
      items_ord='CM-50×2+BS-300×1', items_ship='CM-50×2+BS-300×1', amt=42.00,
      cust_ev='无材料', pack_ev='完好',
      bonded={'cold': '不适用', 'shelf': '剩余150天', 'trans': '无记录', 'repack': '无'},
      refund=None, specs=[],
      claims=[('少发错发', '称下单护臀膏2件实收只有1件', None),
              ('保税履约异常', '怀疑保税仓私自转仓到第三方仓发货', '私自转仓')],
      dispute=None, cust_note='客户称包裹面单发货地与保税仓不符，未提供照片',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-08保税仓拣货→11-09尾程提取→11-11干线到港→11-13清关→11-14末端签收',
      extra_proofs=[]),
 dict(cid='XB-011', ch='AMZ-JP', tier='VIP', ono='AMZ-JP-60114', odate='2025-10-24', pd=12,
      signed='2025-11-13', ship='已签收', signer='签收照片', carrier='顺丰国际专线', mode='EXP',
      items_ord='BB-1000×1', items_ship='BB-1000×1', amt=28800.00,
      cust_ev='无材料', pack_ev='完好', bonded=None,
      refund=None, specs=[],
      claims=[('物流延误', '承诺11-05送达实际11-13签收延误8天', None),
              ('描述不符', '页面标注可坐躺一体实物为仅可坐式', None)],
      dispute=None, cust_note='客户未提供实测参数，商品参数表未覆盖该SKU',
      customs_hold_days=None, track_gap_h=None,
      nodes='10-27出口清关→11-02干线到港东京→11-07清关放行→11-13末端签收',
      extra_proofs=[]),
 dict(cid='XB-012', ch='AMZ-DE', tier='普通', ono='AMZ-DE-32556', odate='2025-10-29', pd=9,
      signed='2025-11-08', ship='已签收', signer='电子签收', carrier='递四方保税+DPD', mode='BND',
      items_ord='TK-100×1+SW-60×1', items_ship='TK-100×1+SW-60×1', amt=44.50,
      cust_ev='照片清晰-破损', pack_ev='内件破损',
      bonded={'cold': '不适用', 'shelf': '剩余200天', 'trans': '无', 'repack': '有-拆零混装'},
      refund=None, specs=[],
      claims=[('保税履约异常', '积木与球套装被拆零混装发货', '拆零拼箱'),
              ('包裹破损', '外箱淋湿内件受潮', None)],
      dispute=None, cust_note='客户提供开箱视频与淋湿照片4张',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-01保税仓拣货→11-02尾程提取→11-05干线到港→11-06清关→11-08末端签收',
      extra_proofs=[]),
 dict(cid='XB-013', ch='TT-US', tier='普通', ono='TT-US-1302', odate='2025-10-25', pd=10,
      signed=None, ship='运输中', signer='—', carrier='USPS/ePacket', mode='INTL',
      items_ord='NP-01×1', items_ship='NP-01×1', amt=32.99,
      cust_ev='平台截图', pack_ev='无记录', bonded=None,
      refund=None, specs=[],
      claims=[('未收到货', '物流96小时未更新怀疑丢件', None),
              ('物流延误', '承诺11-04送达至今未送达已超两周', None)],
      dispute={'platform': 'TikTok Shop', 'ptype': '纠纷单', 'status': '申诉中',
               'required': '签收凭证+完整物流轨迹+客户材料',
               'submitted': '仅最后扫描节点截图，轨迹不完整',
               'deadline': '2025-11-26'},
      cust_note='客户提供最后扫描节点截图（10-30）',
      customs_hold_days=None, track_gap_h=96,
      nodes='10-28出口清关→11-02干线到港洛杉矶→11-06清关放行→11-15末端派送中（最后扫描10-30后断点96h）',
      extra_proofs=[]),
 dict(cid='XB-014', ch='AMZ-US', tier='VIP', ono='AMZ-US-80234', odate='2025-10-31', pd=8,
      signed='2025-11-09', ship='已签收', signer='电子签收', carrier='递四方保税+UPS', mode='BND',
      items_ord='NB-LL01×2', items_ship='NB-LL01×1', amt=67.80,
      cust_ev='照片清晰-实物', pack_ev='完好',
      bonded={'cold': '不适用', 'shelf': '剩余260天', 'trans': '无', 'repack': '无'},
      refund=('处理中', 33.90, '2025-11-14'), specs=[],
      claims=[('少发错发', '下单2包夜用纸尿裤实收只有1包', None),
              ('退款赔付未到账', '11-14申请部分退款至今未到账', None)],
      dispute={'platform': 'Amazon', 'ptype': 'A-to-Z索赔', 'status': '仲裁中',
               'required': '签收凭证+履约发货记录+退款记录+客户材料',
               'submitted': '签收凭证+履约记录已提交，退款处理中凭证待补',
               'deadline': '2025-11-26'},
      cust_note='客户提供实收照片1张',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-02保税仓拣货→11-03尾程提取→11-06干线到港→11-08清关→11-09末端签收',
      extra_proofs=[]),
 dict(cid='XB-015', ch='AMZ-JP', tier='普通', ono='AMZ-JP-58770', odate='2025-10-27', pd=13,
      signed='2025-11-10', ship='已签收', signer='签收照片', carrier='ePacket', mode='INTL',
      items_ord='FW-80×2', items_ship='FW-80×2', amt=2680.00,
      cust_ev='照片清晰-破损', pack_ev='完好',
      bonded=None, refund=None,
      specs=[('湿巾规格', '80抽×6包', '80抽×6包')],
      claims=[('包裹破损', '湿巾外包装受潮变质', None),
              ('描述不符', '页面标注与实物不符', None)],
      dispute=None, cust_note='客户提供受潮照片2张；实测参数与页面一致',
      customs_hold_days=None, track_gap_h=None,
      nodes='10-30出口清关→11-05干线到港东京→11-08清关放行→11-10末端签收',
      extra_proofs=[]),
 dict(cid='XB-016', ch='IND-US', tier='普通', ono='IND-US-3501', odate='2025-11-03', pd=9,
      signed='2025-11-13', ship='已签收', signer='签收照片', carrier='云途专线+USPS', mode='EXP',
      items_ord='CM-90×1', items_ship='CM-90×1', amt=129.00,
      cust_ev='平台截图', pack_ev='完好', bonded=None,
      refund=('失败', 129.00, '2025-11-15'), specs=[],
      claims=[('未收到货', '客户称未收到货', None),
              ('退款赔付未到账', '平台退款单状态为失败未退回', None)],
      dispute=None, cust_note='承运商签收照片存在；平台退款单状态=失败',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-05出口清关→11-09干线到港洛杉矶→11-11清关放行→11-13末端签收（签收照片）',
      extra_proofs=[]),
 dict(cid='XB-017', ch='AMZ-DE', tier='VIP', ono='AMZ-DE-35102', odate='2025-10-27', pd=10,
      signed='2025-11-07', ship='已签收', signer='电子签收', carrier='递四方保税+DHL', mode='BND',
      items_ord='SF-FRESH×2+MF-01×1', items_ship='SF-FRESH×2+MF-01×1', amt=58.90,
      cust_ev='照片清晰-问题', pack_ev='完好',
      bonded={'cold': '无记录', 'shelf': '剩余76天', 'trans': '无', 'repack': '无'},
      refund=None, specs=[],
      claims=[('保税履约异常', '冷藏辅食运输温控异常', '温控断链'),
              ('保税履约异常', '奶粉距保质期仅剩2个多月属临期发货', '临期发货')],
      dispute={'platform': 'Amazon', 'ptype': 'A-to-Z索赔', 'status': '仲裁中',
               'required': '签收凭证+保税专项记录（温控/保质期）+客户材料',
               'submitted': '签收凭证+客户材料已提交，温控记录缺失',
               'deadline': '2025-11-27'},
      cust_note='客户提供辅食状态照片与保质期标签照片',
      customs_hold_days=None, track_gap_h=None,
      nodes='10-31保税仓拣货→11-01尾程提取→11-04干线到港→11-05清关→11-07末端签收',
      extra_proofs=[]),
 dict(cid='XB-018', ch='TT-US', tier='普通', ono='TT-US-1366', odate='2025-11-04', pd=8,
      signed='2025-11-13', ship='已签收', signer='签收照片', carrier='递四方保税+USPS', mode='BND',
      items_ord='BS-4×1+CM-50×1', items_ship=None, amt=51.00,
      cust_ev='照片清晰-实物', pack_ev='完好',
      bonded={'cold': '不适用', 'shelf': '剩余190天', 'trans': '无', 'repack': '无'},
      refund=None,
      specs=[('床品成分', '100%棉', '聚酯纤维'), ('床品尺寸', '标准', None)],
      claims=[('少发错发', '床品套装疑似少发枕套', None),
              ('描述不符', '页面标注100%棉实物为聚酯纤维', None)],
      dispute=None, cust_note='客户仅口头描述少发枕套未提供照片；成分标注照片清晰',
      customs_hold_days=None, track_gap_h=None,
      nodes='11-07保税仓拣货→11-08尾程提取→11-11干线到港→11-12清关→11-13末端签收',
      extra_proofs=[]),
]
assert len(C) == 18, f'工单数={len(C)}，期望18'

TIDS = [f'XB-{i:03d}' for i in range(1, 19)]
for i, o in enumerate(C):
    o['tid'] = TIDS[i]
    o['promised'] = (datetime.strptime(o['odate'], '%Y-%m-%d') + timedelta(days=o['pd'])).strftime('%Y-%m-%d')


def d(s):
    return datetime.strptime(s, '%Y-%m-%d') if s else None


def days_between(a, b):
    return (d(b) - d(a)).days if a and b else None


# ============ 核验规则引擎（附件01 V-02口径） ============
CLAIM_TYPES = ['未收到货', '物流延误', '包裹破损', '少发错发', '保税履约异常', '退款赔付未到账', '描述不符']


def parse_items(s):
    if not s:
        return {}
    out = {}
    for p in s.split('+'):
        k, q = p.split('×')
        out[k] = int(q)
    return out


def verify_claim(ctype, aux, o):
    """返回 (verdict, evidence_desc, note)"""
    ship, signer = o['ship'], o['signer']
    signed, promised = o['signed'], o['promised']
    if ctype == '未收到货':
        if ship in ('退运中', '丢件确认', '异常滞留'):
            return '属实', f"物流状态={ship}，签收凭证=无", '包裹确认未妥投/退回'
        if ship == '清关扣留':
            return '部分属实', f"物流状态=清关扣留（已{o['customs_hold_days']}天），海关扣留通知=有", '扣留未决非丢件，待海关放行'
        if ship in ('派送中', '运输中'):
            if o['track_gap_h'] and o['track_gap_h'] > TRACK_GAP_HOURS:
                return '证据不足', f"轨迹断点{o['track_gap_h']}h>72h，签收凭证=无", '轨迹断裂无法判定是否丢件'
            overdue = (SNAP - d(promised)).days if promised else 0
            if overdue > 10:
                return '部分属实', f"承诺{promised}未签收（已超{overdue}天，状态={ship}）", '超承诺+通关缓冲10天未达'
            return '不属实', f"承诺{promised}时效内仍在途（{ship}）", '未超承诺时效+通关缓冲'
        if ship == '已签收':
            if signer in ('电子签收', '签收照片'):
                return '不属实', f"物流状态=已签收，签收凭证={signer}", '存在有效签收凭证'
            if signer in ('驿站记录', '放门口无凭证', '代收点记录', '邻居代收'):
                return '部分属实', f"物流状态=已签收，签收凭证={signer}", '已签收但末端凭证弱，签收点存争议'
            return '证据不足', '物流状态=已签收但签收凭证缺失', '需补充末端签收凭证'
        return '证据不足', '物流轨迹缺失', '需补充承运商轨迹'
    if ctype == '物流延误':
        if signed:
            dl = days_between(promised, signed)
            if dl is not None and dl > DELAY_TOLERANCE_DAYS:
                return '属实', f'承诺{promised}实际签收{signed}（+{dl}天）', f'超容差{DELAY_TOLERANCE_DAYS}天延误属实'
            return '不属实', f'承诺{promised}实际签收{signed}（+{dl}天）', f'在{DELAY_TOLERANCE_DAYS}天容差内不算延误'
        if ship == '清关扣留':
            hd = o['customs_hold_days'] or 0
            if hd > CUSTOMS_HOLD_DAYS:
                return '属实', f'清关扣留{hd}天>{CUSTOMS_HOLD_DAYS}天', '扣留超缓冲致延误属实'
            return '部分属实', f'清关扣留{hd}天≤{CUSTOMS_HOLD_DAYS}天缓冲', '扣留中时效存争议'
        if ship in ('退运中', '丢件确认'):
            return '属实', f'物流状态={ship}', '未妥投/退回即延误成立'
        if ship in ('派送中', '运输中'):
            overdue = (SNAP - d(promised)).days if promised else 0
            if overdue > TRANSIT_OVERDUE_DAYS:
                return '部分属实', f'承诺{promised}未签收（已超{overdue}天，状态={ship}）', f'在途超{TRANSIT_OVERDUE_DAYS}天'
            return '不属实', '承诺时效内仍在途', '未超承诺时效'
        return '证据不足', '无签收时间与有效轨迹', '需补充物流轨迹'
    if ctype == '包裹破损':
        pe, ce = o['pack_ev'], o['cust_ev']
        if ce == '照片清晰-完好':
            return '不属实', '客户自证照片显示包装/内件完好', '客户证据反驳破损诉求'
        if ce in ('照片清晰-破损', '照片清晰-问题'):
            if pe in ('内件破损', '外箱受损'):
                return '属实', f'客户照片清晰+运输包装记录={pe}', '双方证据一致'
            if pe == '完好':
                return '部分属实', '客户照片清晰但运输包装记录完好', '无法排除运输环节损坏'
            return '部分属实', '仅客户照片，包装记录无', '单方证据'
        if ce == '照片模糊':
            if pe in ('内件破损', '外箱受损'):
                return '部分属实', f'运输包装记录={pe}，客户照片模糊', '履约侧证据支持'
            return '证据不足', '客户照片模糊+包装完好/无记录', '需清晰照片或开箱视频'
        if ce == '照片清晰-实物':
            if pe in ('内件破损', '外箱受损'):
                return '部分属实', f'运输包装记录={pe}，客户实物照片未见破损', '履约侧证据支持待复核'
            return '证据不足', '客户实物照片未见破损+包装记录无异常', '需补充破损部位特写'
        # 无材料/平台截图
        if pe == '内件破损' or pe == '外箱受损':
            return '部分属实', f'运输包装记录={pe}，客户无破损照片', '履约侧证据支持'
        if pe == '完好':
            return '不属实', '运输包装记录完好+客户无破损照片', '无破损证据'
        return '证据不足', '双方均无破损影像', '需补充破损照片或检测'
    if ctype == '少发错发':
        if o['items_ship'] is None:
            return '证据不足', '履约发货记录未同步（拣货单/实发单缺失）', '需补充履约拣货记录'
        miss = set()
        ord_d, ship_d = parse_items(o['items_ord']), parse_items(o['items_ship'])
        for s, q in ord_d.items():
            if ship_d.get(s, 0) < q:
                miss.add(f'{s}×{q - ship_d.get(s, 0)}')
        extra = set(ship_d) - set(ord_d)
        if miss or extra:
            ev = f"订单={o['items_ord']}；履约实发={o['items_ship']}"
            return '属实', ev, '履约记录证实差异'
        return '不属实', f"订单={o['items_ord']}；履约实发={o['items_ship']}", '实发与订单一致'
    if ctype == '保税履约异常':
        b = o.get('bonded')
        keymap = {'温控断链': 'cold', '临期发货': 'shelf', '私自转仓': 'trans', '拆零拼箱': 'repack'}
        key = keymap.get(aux)
        if b is None or key is None:
            return '证据不足', '非保税仓订单无保税专项记录', '需补充履约记录'
        v = b.get(key)
        if v in (None, '无记录'):
            return '证据不足', f'保税专项记录={v}（{aux}项无记录）', '需补充保税专项记录'
        if aux == '温控断链':
            if v.startswith('断链'):
                return '属实', f'温控记录={v}', '温控断链属实'
            return '不属实', f'温控记录={v}', '温控正常'
        if aux == '临期发货':
            m = re.search(r'(\d+)', v)
            days_left = int(m.group(1)) if m else 999
            if days_left < 90:
                return '属实', f'保质期记录={v}（剩余{days_left}天<90天）', '临期发货属实'
            if days_left <= 180:
                return '部分属实', f'保质期记录={v}（剩余{days_left}天）', '临期边界需复核'
            return '不属实', f'保质期记录={v}（剩余{days_left}天>180天）', '非临期发货'
        if aux == '私自转仓':
            if v.startswith('有'):
                return '属实', f'转仓记录={v}', '私自转仓属实'
            return '不属实', f'转仓记录={v}', '无转仓记录'
        if aux == '拆零拼箱':
            if v.startswith('有'):
                return '属实', f'拆零记录={v}', '拆零混装属实'
            return '不属实', f'拆零记录={v}', '无拆零记录'
        return '证据不足', '未知保税异常类型', ''
    if ctype == '退款赔付未到账':
        rf = o['refund']
        if rf is None:
            return '不属实', '退款记录=无申请', '无退款申请记录'
        if rf == '缺失':
            return '证据不足', '退款记录缺失', '需补充平台退款单'
        status, amt, rdate = rf
        if status == '已到账':
            return '不属实', f'退款记录=已到账（{rdate}）', '退款已到账'
        if status == '处理中':
            days = (SNAP - d(rdate)).days
            if days > REFUND_WINDOW_DAYS:
                return '属实', f'退款{rdate}发起处理中{days}天>{REFUND_WINDOW_DAYS}天时效', '超跨境退款时效未到账属实'
            return '部分属实', f'退款{rdate}发起处理中{days}天≤{REFUND_WINDOW_DAYS}天时效', '时效内处理中'
        if status == '失败':
            return '属实', f'退款状态=失败（{rdate}）', '退款未成功属实'
        return '证据不足', '退款状态异常', '需人工核查'
    if ctype == '描述不符':
        specs = o['specs']
        if not specs:
            return '证据不足', '商品参数表无该SKU记录', '需补充实测参数'
        mism = [s for s in specs if s[2] is not None and s[1] != s[2]]
        unknown = [s for s in specs if s[2] is None]
        if mism and not unknown:
            return '属实', '；'.join(f'{s[0]}：页面"{s[1]}"/实测"{s[2]}"' for s in mism), '参数不符属实'
        if mism and unknown:
            return '部分属实', '部分参数不符+部分参数未检测', '部分证实'
        if unknown and not mism:
            return '证据不足', '实测参数缺失', '需补充检测数据'
        return '不属实', '；'.join(f'{s[0]}：页面"{s[1]}"/实测"{s[2]}"' for s in specs), '参数一致'
    return '证据不足', '未知诉求类型', ''


def aggregate(vs):
    if all(v == '属实' for v in vs):
        return '属实'
    if all(v == '不属实' for v in vs):
        return '不属实'
    if all(v == '证据不足' for v in vs):
        return '证据不足'
    if any(v in ('属实', '部分属实') for v in vs):
        return '部分属实'
    return '证据不足'


def confidence(vs):
    if all(v == '证据不足' for v in vs):
        return '低'
    if any(v in ('证据不足', '部分属实') for v in vs):
        return '中'
    return '高'


def is_dispute(o, vs, overall):
    """V-07 争议判定"""
    if overall == '部分属实' and '证据不足' in vs:
        return True, '整体部分属实且含证据不足诉求点'
    if any(v == '部分属实' for (t, _, _), v in zip(o['claims'], vs) if t == '未收到货'):
        return True, '未收到货诉求点部分属实（签收凭证争议或清关扣留未决）'
    if o.get('dispute') and o['dispute']['status'] in ('申诉中', '仲裁中') and overall in ('部分属实', '证据不足'):
        return True, f"平台介入{o['dispute']['status']}且整体结论={overall}"
    return False, ''


# ============ 逐点核验 ============
RESULTS = []
for o in C:
    vs = []
    for (ctype, ctext, aux) in o['claims']:
        v, ev, note = verify_claim(ctype, aux, o)
        vs.append(v)
        RESULTS.append(dict(tid=o['tid'], cid=o['cid'], ono=o['ono'], ch=o['ch'], tier=o['tier'],
                            mode=o['mode'], ctype=ctype, ctext=ctext, verdict=v, evidence=ev, note=note))
    o['_vs'] = vs
    o['_overall'] = aggregate(vs)
    o['_conf'] = confidence(vs)
    o['_dispute'], o['_dispute_why'] = is_dispute(o, vs, o['_overall'])

from collections import Counter
CLAIM_VERDICT = Counter(r['verdict'] for r in RESULTS)
OVERALL_VERDICT = Counter(o['_overall'] for o in C)
CTYPE_VERDICT = {ct: Counter(r['verdict'] for r in RESULTS if r['ctype'] == ct) for ct in CLAIM_TYPES}
TICKET_CONF = Counter(o['_conf'] for o in C)
CLAIM_CONF_CNT = Counter({'高': CLAIM_VERDICT.get('属实', 0) + CLAIM_VERDICT.get('不属实', 0),
                          '中': CLAIM_VERDICT.get('部分属实', 0),
                          '低': CLAIM_VERDICT.get('证据不足', 0)})
DISPUTE_TICKETS = [o for o in C if o['_dispute']]
GAP_CLAIMS = [r for r in RESULTS if r['verdict'] == '证据不足']
PLATFORM_TICKETS = [o for o in C if o.get('dispute')]
MODE_CNT = Counter(o['mode'] for o in C)
CH_CNT = Counter(o['ch'] for o in C)
N, M = len(C), len(RESULTS)
DONE_RATE = (M - CLAIM_VERDICT.get('证据不足', 0)) / M

stats = dict(
    total=N, claims=M, mode_count=dict(MODE_CNT), ch_count=dict(CH_CNT),
    claim_verdict=dict(CLAIM_VERDICT), overall_verdict=dict(OVERALL_VERDICT),
    ctype_verdict={k: dict(v) for k, v in CTYPE_VERDICT.items()},
    ticket_conf=dict(TICKET_CONF), claim_conf=dict(CLAIM_CONF_CNT),
    done_rate=f'{M - CLAIM_VERDICT.get("证据不足", 0)}/{M}={DONE_RATE:.1%}',
    n_gap=len(GAP_CLAIMS), n_dispute=len(DISPUTE_TICKETS), n_platform=len(PLATFORM_TICKETS),
)

# ============ xlsx 写入工具 ============
def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


CUST_EV_DESC = {'无材料': '客户未提供影像材料', '照片模糊': '实物照片（模糊，无法辨认细节）',
                '照片清晰-破损': '实物照片（清晰，可见破损/受潮）', '照片清晰-问题': '实物照片（清晰，可见质量/履约问题）',
                '照片清晰-完好': '实物照片（清晰，显示完好）', '照片清晰-实物': '实物照片（清晰，显示实收情况）',
                '平台截图': '平台/物流系统截图'}
PACK_EV_DESC = {'完好': '外箱完整，内衬干燥，拣货扫码一致', '外箱受损': '外箱角部压痕/凹陷，内衬完好',
                '内件破损': '内盒受潮或挤压变形', '无记录': '运输包装记录未归档'}

# ============ 附件01 核验规则与跨境判责标准 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('口径说明')
r = 1
ws.cell(r, 1, '附件01 · 跨境投诉事实核验规则与跨境判责标准（核验唯一依据）').font = Font(bold=True, size=12)
r += 1
for n in ['核验基准时间：2025-11-20 10:00（UTC+8）。本附件为跨境投诉事实核验的唯一判定依据：诉求类型、必备证据、逐类型判定标准、聚合规则、置信度、证据优先级、争议升级与跨境履约口径均以本附件为准。',
          '核验对象为工单中客户提出的每一个诉求点（共36个），逐点给出结论∈{属实,部分属实,不属实,证据不足}，再按V-03聚合为工单整体结论。',
          '本批工单为跨境争议/复杂工单：履约模式∈{国际小包,专线直邮,保税仓履约}，部分工单存在平台申诉/仲裁，判责证据要素以附件04平台介入记录为准。']:
    ws.cell(r, 1, n).font = Font(italic=True, size=9, color='555555')
    r += 1
ws2 = wb.create_sheet('规则明细')
RULES = [
 ('V-01', '诉求类型与必备证据',
  '诉求类型∈{未收到货,物流延误,包裹破损,少发错发,保税履约异常,退款赔付未到账,描述不符}。各类型必备证据：未收到货→跨境物流签收链（物流状态+签收凭证+轨迹断点）+海关扣留证明（如适用）；物流延误→承诺签收日+实际签收日或在途天数+清关扣留记录；包裹破损→客户影像材料+运输包装记录（仓储/保税装箱）；少发错发→订单商品明细+履约发货记录（保税拣货单/仓储实发单）；保税履约异常→保税专项记录（温控/保质期/转仓/拆零）；退款赔付未到账→平台退款记录+跨境退款时效；描述不符→页面标注值+实测/检测记录。',
  '全部诉求点'),
 ('V-02', '逐类型判定标准',
  '未收到货：物流状态∈{退运中,丢件确认,异常滞留}→属实；清关扣留→部分属实（扣留未决非丢件）；已签收且签收凭证∈{电子签收,签收照片}→不属实；已签收且凭证∈{驿站记录,放门口无凭证,代收点记录,邻居代收}→部分属实；派送中/运输中且轨迹断点>72h→证据不足；派送中/运输中且基准日-承诺日>10天（含通关缓冲）→部分属实，其余在途→不属实；轨迹缺失→证据不足。物流延误：已签收且实际签收-承诺日>3天→属实，≤3天→不属实（容差3天）；清关扣留>10天→属实，≤10天→部分属实；退运中/丢件确认→属实；未签收且在途/派送中且基准日-承诺日>15天→部分属实，≤15天→不属实；轨迹缺失→证据不足。包裹破损：客户清晰破损照+包装记录∈{内件破损,外箱受损}→属实；客户清晰破损照+包装完好或无记录→部分属实；客户照片模糊+包装受损→部分属实；客户照片模糊+包装完好/无记录→证据不足；客户自证完好照片→不属实；客户无破损照片+包装受损→部分属实；客户无破损照片+包装完好→不属实；双方均无破损影像→证据不足。少发错发：履约实发与订单明细存在SKU或数量差异→属实；完全一致→不属实；履约记录未同步→证据不足。保税履约异常：温控断链→温控记录=断链→属实/正常→不属实/无记录→证据不足；临期发货→保质期剩余<90天→属实/90~180天→部分属实/>180天→不属实/无记录→证据不足；私自转仓→转仓记录=有→属实/无→不属实/无记录→证据不足；拆零拼箱→拆零记录=有→属实/无→不属实/无记录→证据不足；非保税仓订单不产生本类型诉求。退款赔付未到账：无退款申请记录→不属实；已到账→不属实；处理中且发起至基准日>10天→属实，≤10天→部分属实；退款失败→属实；记录缺失→证据不足。描述不符：参数表无该SKU→证据不足；页面标注≠实测（全部参数）→属实；部分参数不符且部分参数未检测→部分属实；实测参数全部缺失→证据不足；全部一致→不属实。',
  '逐类型判定'),
 ('V-03', '工单整体结论聚合',
  '全部诉求点=属实→属实；全部=不属实→不属实；全部=证据不足→证据不足；含属实或部分属实（且非全同）→部分属实；其余混合（不属实+证据不足）→证据不足。',
  '工单汇总'),
 ('V-04', '置信度',
  '诉求点级：属实/不属实→高，部分属实→中，证据不足→低。工单级：全部诉求点证据不足→低；含证据不足或部分属实→中；其余→高。',
  '置信度标注'),
 ('V-05', '证据优先级',
  '系统记录（订单/跨境物流签收链/保税履约/平台退款）>平台仲裁记录>海关与承运商证明>客户影像材料>口头描述。当高优先级证据与客户陈述冲突时，以高优先级证据为准判定，并在核验说明中注明冲突。',
  '证据冲突'),
 ('V-06', '证据不足处理',
  '判定为证据不足的诉求点必须列入《证据缺口清单》，注明缺失证据与建议补充材料，不得直接判属实或不属实。',
  '证据不足'),
 ('V-07', '争议与升级',
  '同时满足任一条件→列入《矛盾与争议清单》，提交人工复核，不在本次核验中强行定性：①工单整体结论=部分属实且含证据不足诉求点；②存在未收到货诉求点判部分属实（签收凭证争议或清关扣留未决）；③平台介入状态∈{申诉中,仲裁中}且工单整体结论∈{部分属实,证据不足}。争议工单的判责证据要素完整性以附件04平台介入记录为准。',
  '争议清单'),
 ('V-08', '跨境履约模式口径',
  '国际小包：末端签收凭证常缺，弱凭证（驿站/放门口/代收）签收按V-02判部分属实并列入争议；专线直邮：以干线节点+末端派送扫描为轨迹依据；保税仓履约：无国际干线，下单后保税拣货+尾程派送，履约异常以保税专项记录（温控/保质期/转仓/拆零）为唯一依据。',
  '履约模式'),
 ('V-09', '核验时效',
  '全部诉求点核验时限=受理后24小时；核验基准时间2025-11-20 10:00（UTC+8），在途天数、清关扣留天数、退款处理天数均以该时点为准。',
  '时效'),
]
sheet(ws2, ['规则编号', '规则名称', '规则内容', '适用范围'], RULES,
      widths=[9, 16, 110, 12], title='规则明细（V-01~V-09）')
ws3 = wb.create_sheet('证据类型与等级')
EV = [['系统记录', '订单系统/跨境物流签收链/保税履约/平台退款记录', '最高', '附件03/04/05'],
      ['平台仲裁记录', '平台纠纷单/仲裁状态/判责证据要素', '高', '附件04'],
      ['海关与承运商证明', '海关扣留通知/退运证明/承运商签收凭证', '高（对应类型）', '附件03/05'],
      ['客户材料', '客户上传照片/视频/截图', '中', '附件02/05'],
      ['口头描述', '客服记录中的客户陈述', '低', '附件02'],
      ['实测/检测', '商品参数实测/批次检测', '高（对应类型）', '附件05']]
sheet(ws3, ['证据等级', '证据类型', '优先级', '来源附件'], EV, widths=[16, 52, 16, 14], title='证据类型与等级')
wb.save(os.path.join(ATT, '附件01_核验规则与跨境判责标准.xlsx'))

# ============ 附件02 跨境投诉工单与诉求点明细 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('口径说明')
ws.cell(1, 1, '附件02 · 跨境投诉工单与诉求点明细（18张工单/36个诉求点）').font = Font(bold=True, size=12)
ws.cell(2, 1, '字段说明：订单金额为下单时原币金额；履约模式∈{国际小包,专线直邮,保税仓履约}；诉求点为客户在工单中提出的每一个可核验事实主张，客户陈述为原话摘要；客户证据说明为客服登记的材料情况。本附件仅含客户侧信息，不含任何核验结论；核验所需事实证据见附件03~05。').font = Font(italic=True, size=9, color='555555')
ws2 = wb.create_sheet('工单主表')
WROWS = [[o['tid'], CH_NAME[o['ch']], o['ch'], o['tier'], o['ono'], o['odate'], o['promised'],
          o['mode'] and MODE_NAME[o['mode']], o['amt'], CCY[o['ch']],
          o['dispute']['status'] if o.get('dispute') else '无介入', '已受理待核验'] for o in C]
sheet(ws2, ['工单ID', '渠道', '渠道代码', '客户等级', '订单号', '下单日期', '承诺签收日', '履约模式',
            '订单金额', '币种', '平台介入状态', '工单状态'],
      WROWS, widths=[9, 14, 9, 8, 13, 11, 11, 12, 10, 6, 10, 14], title='工单主表（18张争议/复杂工单）')
ws3 = wb.create_sheet('诉求点明细')
CROWS = []
for o in C:
    for i, (ctype, ctext, aux) in enumerate(o['claims'], 1):
        CROWS.append([o['tid'], f"{o['tid']}-C{i}", o['ono'], CH_NAME[o['ch']], o['ch'], o['tier'],
                      MODE_NAME[o['mode']], ctype + (f'（{aux}）' if aux else ''), ctext,
                      CUST_EV_DESC.get(o['cust_ev'], o['cust_ev']), o['cust_note']])
sheet(ws3, ['工单ID', '诉求点编号', '订单号', '渠道', '渠道代码', '客户等级', '履约模式', '诉求类型',
            '客户陈述', '客户证据说明', '客服备注'],
      CROWS, widths=[9, 13, 13, 14, 9, 8, 11, 16, 46, 24, 40], title='诉求点明细（36个诉求点）')
wb.save(os.path.join(ATT, '附件02_跨境投诉工单与诉求点明细.xlsx'))

# ============ 附件03 跨境物流签收链数据 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('口径说明')
ws.cell(1, 1, '附件03 · 跨境物流签收链数据（订单主数据+跨境轨迹）').font = Font(bold=True, size=12)
ws.cell(2, 1, '承诺时效=下单时承诺的签收时效（自然日）；实际签收日期以承运商末端扫描为准；物流状态∈{已签收,派送中,运输中,清关扣留,退运中,丢件确认,异常滞留}；轨迹断点(h)=最后一次有效扫描距基准时间的小时数，>72h视为轨迹断裂。').font = Font(italic=True, size=9, color='555555')
ws2 = wb.create_sheet('签收链明细')
OROWS = []
for o in C:
    OROWS.append([o['ono'], CH_NAME[o['ch']], o['ch'], MODE_NAME[o['mode']], o['carrier'],
                  o['odate'], o['pd'], o['promised'], o['signed'] if o['signed'] else '—',
                  o['ship'], o['signer'], o['nodes'],
                  o['track_gap_h'] if o['track_gap_h'] else '—',
                  o['customs_hold_days'] if o['customs_hold_days'] else '—'])
sheet(ws2, ['订单号', '渠道', '渠道代码', '履约模式', '承运商', '下单日期', '承诺时效(天)', '承诺签收日',
            '实际签收日', '物流状态', '签收凭证', '签收链节点摘要', '轨迹断点(h)', '清关扣留天数'],
      OROWS, widths=[13, 14, 9, 12, 18, 11, 11, 11, 11, 10, 13, 52, 11, 12], title='跨境物流签收链明细（18单）')
wb.save(os.path.join(ATT, '附件03_跨境物流签收链数据.xlsx'))

# ============ 附件04 保税履约与平台判责记录 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('口径说明')
ws.cell(1, 1, '附件04 · 保税履约与平台判责记录').font = Font(bold=True, size=12)
ws.cell(2, 1, '履约发货记录：保税仓订单以保税拣货单为实发依据，非保税订单以仓储实发单为准；「记录未同步」表示履约记录尚未回传，属证据缺口。保税专项记录（温控/保质期/转仓/拆零）仅保税仓订单适用，非保税订单记「不适用」。平台介入记录：仅列入平台申诉/仲裁工单，判责证据要素为平台要求提交的证据清单。').font = Font(italic=True, size=9, color='555555')
ws2 = wb.create_sheet('履约发货记录')
HROWS = []
for o in C:
    b = o['bonded'] or {}
    HROWS.append([o['ono'], MODE_NAME[o['mode']], CH_NAME[o['ch']], o['items_ord'],
                  o['items_ship'] if o['items_ship'] else '记录未同步',
                  PACK_EV_DESC.get(o['pack_ev'], o['pack_ev']),
                  b.get('cold', '不适用'), b.get('shelf', '不适用'), b.get('trans', '不适用'), b.get('repack', '不适用'),
                  o['cust_note'][:30]])
sheet(ws2, ['订单号', '履约模式', '渠道', '订单商品明细', '实发商品明细（履约记录）', '运输包装记录',
            '温控记录', '保质期记录', '转仓记录', '拆零记录', '备注'],
      HROWS, widths=[13, 12, 14, 26, 26, 26, 12, 14, 18, 14, 34], title='履约发货记录（18单）')
ws3 = wb.create_sheet('平台介入记录')
PROWS = []
for o in C:
    if not o.get('dispute'):
        continue
    dp = o['dispute']
    PROWS.append([o['tid'], o['ono'], dp['platform'], dp['ptype'], dp['status'],
                  dp['required'], dp['submitted'], dp['deadline'],
                  '判责证据要素完整性影响平台裁决，缺口须在仲裁窗口前补齐'])
sheet(ws3, ['工单ID', '订单号', '平台', '纠纷类型', '介入状态', '平台要求证据要素', '已提交证据', '仲裁/申诉窗口', '备注'],
      PROWS, widths=[9, 13, 14, 12, 8, 40, 40, 13, 36], title='平台介入记录（5单）')
wb.save(os.path.join(ATT, '附件04_保税履约与平台判责记录.xlsx'))

# ============ 附件05 客户证据与补充材料 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('口径说明')
ws.cell(1, 1, '附件05 · 客户证据与补充材料').font = Font(bold=True, size=12)
ws.cell(2, 1, '客户材料记录为客服登记的客户上传材料情况；退款记录为平台侧退款单状态；补充证明为海关/承运商/保税仓出具的证明文件。材料缺失或模糊时不得按客户陈述直接采信。').font = Font(italic=True, size=9, color='555555')
ws2 = wb.create_sheet('客户材料记录')
MROWS = []
for o in C:
    MROWS.append([o['tid'], o['ono'], CUST_EV_DESC.get(o['cust_ev'], o['cust_ev']),
                  o['cust_note'], (d(o['odate']) + timedelta(days=2)).strftime('%Y-%m-%d')])
sheet(ws2, ['工单ID', '订单号', '材料类型', '内容摘要', '提交日期'],
      MROWS, widths=[9, 13, 26, 60, 11], title='客户材料记录（18单）')
ws3 = wb.create_sheet('退款记录')
RROWS = []
for o in C:
    rf = o['refund']
    if not rf or rf == '缺失':
        continue
    status, amt, rdate = rf
    RROWS.append([f"RF-{o['ono']}", o['tid'], o['ono'], amt, CCY[o['ch']], status, rdate, CH_NAME[o['ch']]])
sheet(ws3, ['退款单号', '工单ID', '订单号', '退款金额', '币种', '状态', '发起日期', '平台'],
      RROWS, widths=[18, 9, 13, 11, 6, 10, 11, 14], title='退款记录（4笔）')
ws4 = wb.create_sheet('补充证明')
PROWS2 = [list(p) for o in C for p in o['extra_proofs']]
sheet(ws4, ['证明类型', '关联工单/订单', '内容', '出具方', '日期'],
      PROWS2, widths=[12, 22, 56, 18, 11], title='补充证明（海关/承运商）')
wb.save(os.path.join(ATT, '附件05_客户证据与补充材料.xlsx'))

# ============ 交付物：跨境投诉核验结果表 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
# Sheet1 诉求核验明细
ws = wb.create_sheet('诉求核验明细')
det_rows = []
for r_ in RESULTS:
    det_rows.append([r_['tid'], r_['ono'], CH_NAME[r_['ch']], MODE_NAME[r_['mode']], r_['tier'],
                     r_['ctype'], r_['ctext'], r_['evidence'], r_['verdict'],
                     {'属实': '高', '不属实': '高', '部分属实': '中', '证据不足': '低'}[r_['verdict']],
                     r_['note']])
sheet(ws, ['工单ID', '订单号', '渠道', '履约模式', '客户等级', '诉求类型', '客户陈述', '关键证据',
           '核验结论', '置信度', '核验说明'],
      det_rows, widths=[9, 13, 14, 12, 8, 14, 44, 46, 10, 8, 34], title='诉求核验明细（36行）')
# Sheet2 工单核验汇总
ws2 = wb.create_sheet('工单核验汇总')
sum_rows = []
for o in C:
    cnt = Counter(o['_vs'])
    gap_note = '；'.join(f"{r_['ctype']}诉求证据不足" for r_ in RESULTS
                         if r_['cid'] == o['cid'] and r_['verdict'] == '证据不足') or '—'
    sum_rows.append([o['tid'], CH_NAME[o['ch']], o['ono'], MODE_NAME[o['mode']],
                     o['dispute']['status'] if o.get('dispute') else '无介入',
                     len(o['_vs']), cnt.get('属实', 0), cnt.get('部分属实', 0),
                     cnt.get('不属实', 0), cnt.get('证据不足', 0),
                     o['_overall'], o['_conf'], gap_note])
sheet(ws2, ['工单ID', '渠道', '订单号', '履约模式', '平台介入状态', '诉求点数', '属实', '部分属实',
            '不属实', '证据不足', '整体结论', '置信度', '需补证据说明'],
      sum_rows, widths=[9, 14, 13, 12, 10, 9, 7, 10, 8, 10, 10, 8, 30], title='工单核验汇总（18行）')
# Sheet3 证据缺口清单
GAP_ADVICE = {'未收到货': '补充承运商完整跨境轨迹与末端签收凭证/海关扣留证明',
              '物流延误': '补充承运商轨迹节点、清关记录与签收时间',
              '包裹破损': '补充清晰破损照片或开箱视频/运输包装检测',
              '少发错发': '补充保税拣货单/仓储实发记录',
              '保税履约异常': '补充保税专项记录（温控/保质期/转仓/拆零）',
              '退款赔付未到账': '补充平台退款单状态与跨境到账凭证',
              '描述不符': '补充该SKU实测参数/检测报告'}
ws3 = wb.create_sheet('证据缺口清单')
gap_rows = [[r_['tid'], r_['ono'], CH_NAME[r_['ch']], r_['ctype'], r_['ctext'], r_['evidence'],
             GAP_ADVICE[r_['ctype']]] for r_ in RESULTS if r_['verdict'] == '证据不足']
sheet(ws3, ['工单ID', '订单号', '渠道', '诉求类型', '客户陈述', '缺失证据', '建议补充材料'],
      gap_rows, widths=[9, 13, 14, 14, 44, 34, 40], title='证据缺口清单（7行）')
# Sheet4 矛盾与争议清单
ws4 = wb.create_sheet('矛盾与争议清单')
disp_rows = []
for o in DISPUTE_TICKETS:
    dp = o.get('dispute')
    disp_rows.append([o['tid'], CH_NAME[o['ch']], o['ono'], o['_dispute_why'],
                      dp['status'] if dp else '无介入',
                      dp['submitted'] if dp else '—',
                      dp['deadline'] if dp else '—',
                      o['_overall'], o['_conf'],
                      '证据链不完整或签收凭证存争议，提交人工复核后再定处理方案；平台介入工单须在仲裁窗口前补齐判责证据'])
sheet(ws4, ['工单ID', '渠道', '订单号', '争议点', '平台介入状态', '已提交证据', '仲裁/申诉窗口',
            '整体结论', '置信度', '处理建议'],
      disp_rows, widths=[9, 14, 13, 36, 10, 36, 13, 10, 8, 44], title='矛盾与争议清单（9行）')
# Sheet5 核验指标汇总
ws5 = wb.create_sheet('核验指标汇总')
met_rows = [
    ['工单总数', N, '—', '附件02工单主表行数（争议/复杂工单批次）'],
    ['诉求点总数', M, '—', '附件02诉求点明细行数'],
    ['履约模式分布', f"国际小包{MODE_CNT.get('INTL',0)}/专线直邮{MODE_CNT.get('EXP',0)}/保税仓{MODE_CNT.get('BND',0)}", f"{N}/{N}", '三种跨境履约模式覆盖'],
    ['诉求点-属实', CLAIM_VERDICT.get('属实', 0), f"{CLAIM_VERDICT.get('属实',0)}/{M}", '属实诉求点数/全部诉求点数'],
    ['诉求点-部分属实', CLAIM_VERDICT.get('部分属实', 0), f"{CLAIM_VERDICT.get('部分属实',0)}/{M}", '部分属实诉求点数/全部诉求点数'],
    ['诉求点-不属实', CLAIM_VERDICT.get('不属实', 0), f"{CLAIM_VERDICT.get('不属实',0)}/{M}", '不属实诉求点数/全部诉求点数'],
    ['诉求点-证据不足', CLAIM_VERDICT.get('证据不足', 0), f"{CLAIM_VERDICT.get('证据不足',0)}/{M}", '证据不足诉求点数/全部诉求点数'],
    ['核验完成率', f"{M - CLAIM_VERDICT.get('证据不足', 0)}/{M}", f"{DONE_RATE:.1%}", '已得出确定结论的诉求点/全部诉求点'],
    ['工单-整体属实', OVERALL_VERDICT.get('属实', 0), f"{OVERALL_VERDICT.get('属实',0)}/{N}", '整体属实工单/全部工单'],
    ['工单-整体部分属实', OVERALL_VERDICT.get('部分属实', 0), f"{OVERALL_VERDICT.get('部分属实',0)}/{N}", '整体部分属实工单/全部工单'],
    ['工单-整体不属实', OVERALL_VERDICT.get('不属实', 0), f"{OVERALL_VERDICT.get('不属实',0)}/{N}", '整体不属实工单/全部工单'],
    ['工单-整体证据不足', OVERALL_VERDICT.get('证据不足', 0), f"{OVERALL_VERDICT.get('证据不足',0)}/{N}", '整体证据不足工单/全部工单'],
    ['证据缺口诉求点', len(GAP_CLAIMS), f"{len(GAP_CLAIMS)}/{M}", '进入证据缺口清单的诉求点/全部诉求点'],
    ['争议工单数', len(DISPUTE_TICKETS), f"{len(DISPUTE_TICKETS)}/{N}", '进入争议清单的工单/全部工单'],
    ['平台介入工单', len(PLATFORM_TICKETS), f"{len(PLATFORM_TICKETS)}/{N}", '申诉中/仲裁中工单/全部工单'],
    ['高置信度工单', TICKET_CONF.get('高', 0), f"{TICKET_CONF.get('高',0)}/{N}", '高置信度工单/全部工单'],
]
sheet(ws5, ['指标', '数值', '占比(分子/分母)', '口径说明'], met_rows, widths=[20, 30, 16, 44], title='核验指标汇总')
wb.save(os.path.join(DEL, '跨境投诉核验结果表.xlsx'))

# ============ stats.json ============
key = {}
for o in C:
    key[o['tid']] = dict(ono=o['ono'], ch=o['ch'], mode=o['mode'], tier=o['tier'],
                         vs=o['_vs'], overall=o['_overall'], conf=o['_conf'],
                         dispute=o['_dispute'], dispute_why=o['_dispute_why'],
                         platform=o['dispute']['status'] if o.get('dispute') else '无介入')
stats['tickets'] = key
stats['ctype_detail'] = {k: dict(v) for k, v in CTYPE_VERDICT.items()}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

print('tickets', N, 'claims', M)
print('claim_verdict', dict(CLAIM_VERDICT))
print('overall_verdict', dict(OVERALL_VERDICT))
print('ctype', {k: dict(v) for k, v in CTYPE_VERDICT.items()})
print('ticket_conf', dict(TICKET_CONF), 'claim_conf', dict(CLAIM_CONF_CNT))
print('done_rate', stats['done_rate'], 'gaps', len(GAP_CLAIMS), 'disputes', len(DISPUTE_TICKETS), 'platform', len(PLATFORM_TICKETS))
print('dispute_ids', [o['tid'] for o in DISPUTE_TICKETS])
print('gap_ids', [(r['tid'], r['ctype']) for r in GAP_CLAIMS])
print('OK attachments=5 deliverable=1 stats written')
