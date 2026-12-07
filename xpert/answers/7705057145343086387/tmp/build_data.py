#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057145343086387 · 客户投诉处理工作流/核验客户投诉事实
30张工单×2~3个诉求点≈75条核验明细；证据附件与核验结论均由本脚本计算。
"""
import os, sys, json
from datetime import datetime, timedelta
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave56_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

TODAY = datetime(2025, 11, 1)
REFUND_WINDOW_DAYS = 7   # 平台退款时效（自然日近似，规则附件声明）

# ============ 1. 工单与事实数据 ============
# 每单: cid,ch,tier,ono,odate,promised,signed,ship,signer,carrier,
#       items_ord,items_ship,amt,ccy,pack_ev,cust_ev,batch,refund,specs,claims,cust_note
# pack_ev: 无照片/完好/外箱受损/内件破损 ; cust_ev: 无照片/照片模糊/照片清晰-破损/照片清晰-完好/照片清晰-问题
# batch: None/正常/异常 ; batch_sku: 批次检测覆盖的SKU(缺省=订单首SKU) ; claim_sku: {诉求点序号:SKU} 多SKU订单质量诉求归属
# refund: None/(status,amt,date) ; specs: [(param,page,actual)]
C = [
 dict(cid='VF-001',ch='AMZ-US',tier='普通',ono='AMZ-88421033',odate='2025-10-18',promised='2025-10-24',signed='2025-10-26',ship='已签收',signer='签收照片',carrier='UPS',items_ord='NB-DB01×2+FW-80×1',items_ship='NB-DB01×2+FW-80×1',amt=59.80,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('物流延误','承诺10-24送达，实际10-26才签收，延误2天'),('包裹破损','称外箱有压痕怀疑内件受损')],cust_note='客户称未拆封拍照，未提供内件照片'),
 dict(cid='VF-002',ch='AMZ-US',tier='VIP',ono='AMZ-90117742',odate='2025-10-22',promised='2025-10-28',signed=None,ship='派送中',signer='—',carrier='FedEx',items_ord='BB-1000×1',items_ship='BB-1000×1',amt=199.00,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('未收到货','婴儿车至今未收到，多次致电'),('物流延误','承诺10-28送达至今未送到')],cust_note='客户提供派送中物流截图'),
 dict(cid='VF-003',ch='AMZ-DE',tier='普通',ono='DE-55201',odate='2025-10-15',promised='2025-10-22',signed='2025-10-21',ship='已签收',signer='驿站记录',carrier='DHL',items_ord='FW-80×3',items_ship='FW-80×2',amt=34.90,ccy='EUR',pack_ev='完好',cust_ev='照片清晰-破损',batch=None,refund=None,specs=[],claims=[('发错漏发','实收只有2包湿巾，应为3包'),('包裹破损','其中1包边角折损')],cust_note='客户提供拆包照片2张，内件折损可见'),
 dict(cid='VF-004',ch='AMZ-DE',tier='VIP',ono='DE-51002',odate='2025-10-10',promised='2025-10-17',signed='2025-10-16',ship='已签收',signer='签收照片',carrier='DPD',items_ord='CM-90×1',items_ship='CM-90×1',amt=89.00,ccy='EUR',pack_ev='完好',cust_ev='照片清晰-问题',batch='异常',refund=None,claims=[('质量问题','床垫异味刺鼻且硬度不均'),('描述不符','页面标注乳胶床垫实物为椰棕')],cust_note='客户提供异味视频与硬度测量照片',specs=[('床垫材质','乳胶','椰棕棕丝')]),
 dict(cid='VF-005',ch='AMZ-UK',tier='普通',ono='UK-77310',odate='2025-10-25',promised='2025-10-31',signed='2025-10-30',ship='已签收',signer='签收照片',carrier='Royal Mail',items_ord='SC-250×2',items_ship='SC-250×2',amt=49.80,ccy='GBP',pack_ev='完好',cust_ev='照片清晰-完好',batch=None,refund=None,specs=[('杯盖旋转','可360度旋转','固定不可旋转')],claims=[('描述不符','页面标注可360度旋转，实物吸管固定'),('质量问题','吸管有毛刺扎嘴')],cust_note='客户自证照片显示吸管固定结构',specs_note=''),
 dict(cid='VF-006',ch='TT-US',tier='普通',ono='TT-3301',odate='2025-10-28',promised='2025-11-01',signed='2025-10-31',ship='已签收',signer='签收照片',carrier='UniUni',items_ord='TK-100×1+SW-60×1',items_ship='TK-100×1',amt=39.99,ccy='USD',pack_ev='完好',cust_ev='照片清晰-问题',batch=None,refund=None,specs=[],claims=[('发错漏发','只收到积木没收到感统球'),('质量问题','积木掉漆')],cust_note='客户提供开箱视频截图'),
 dict(cid='VF-007',ch='TT-UK',tier='VIP',ono='TT-UK-881',odate='2025-10-12',promised='2025-10-18',signed='2025-10-16',ship='已签收',signer='签收照片',carrier='Yodel',items_ord='NB-Pull×2',items_ship='NB-Pull×1',amt=28.00,ccy='GBP',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('发错漏发','下单2包实收1包'),('包裹破损','纸箱外观有挤压')],cust_note='客户称拆包时发现少1包，无照片'),
 dict(cid='VF-008',ch='ML-MX',tier='普通',ono='MX-99201',odate='2025-10-08',promised='2025-10-15',signed='2025-10-14',ship='已签收',signer='签收照片',carrier='Estafeta',items_ord='NB-DB01×1+FW-80×2',items_ship='NB-DB01×1+FW-80×2',amt=599.00,ccy='MXN',pack_ev='完好',cust_ev='无照片',batch=None,refund=('处理中',599.00,'2025-10-20'),specs=[],claims=[('退款未到账','10-20申请退款至今未到账'),('物流延误','虽已签收但派送晚于承诺时效')],cust_note='客户提供平台退款申请截图'),
 dict(cid='VF-009',ch='SF-US',tier='普通',ono='SF-5521',odate='2025-10-26',promised='2025-11-01',signed='2025-10-30',ship='已签收',signer='签收照片',carrier='USPS',items_ord='BF-150×1+SC-250×1',items_ship='BF-150×1+SC-250×1',amt=45.00,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('未收到货','称快递员未按约定时间送达且本人不在'),('包裹破损','瓶身有裂痕')],cust_note='客户仅口头描述，无任何照片'),
 dict(cid='VF-010',ch='SF-EU',tier='VIP',ono='SF-EU-118',odate='2025-09-28',promised='2025-10-05',signed='2025-10-08',ship='已签收',signer='签收照片',carrier='GLS',items_ord='TK-100×3+SW-60×1',items_ship='TK-100×2',amt=119.00,ccy='EUR',pack_ev='内件破损',cust_ev='照片清晰-破损',batch=None,refund=None,specs=[],claims=[('包裹破损','积木散落包装破损'),('发错漏发','感统球与1盒积木缺失')],cust_note='客户提供破损现场照片4张',pack_note='装箱照片显示内盒受潮'),
 dict(cid='VF-011',ch='AMZ-US',tier='普通',ono='AMZ-77412',odate='2025-10-20',promised='2025-10-26',signed='2025-10-25',ship='已签收',signer='签收照片',carrier='UPS',items_ord='CM-50×1',items_ship='CM-50×1',amt=22.50,ccy='USD',pack_ev='完好',cust_ev='照片清晰-问题',batch='正常',refund=None,specs=[],claims=[('质量问题','护臀膏质地偏稀有油水分离'),('描述不符','页面标称0酒精实物含酒精')],cust_note='客户提供产品特写照片1张',batch_note='同批次留样检测正常'),
 dict(cid='VF-012',ch='AMZ-US',tier='普通',ono='AMZ-66021',odate='2025-10-05',promised='2025-10-12',signed='2025-10-19',ship='已签收',signer='签收照片',carrier='Amazon Logistics',items_ord='NB-DB02×1',items_ship='NB-DB02×1',amt=18.90,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('物流延误','承诺10-12送达实际10-19签收延误7天')],cust_note='客户未提供佐证'),
 dict(cid='VF-013',ch='AMZ-DE',tier='普通',ono='DE-60088',odate='2025-10-24',promised='2025-10-31',signed='2025-10-30',ship='已签收',signer='签收照片',carrier='Hermes',items_ord='BF-250×1+FM-02×1',items_ship='BF-150×1+FM-02×1',amt=56.00,ccy='EUR',pack_ev='完好',cust_ev='照片清晰-完好',batch=None,refund=None,specs=[],claims=[('发错漏发','收到的是BF-150而非下单BF-250'),('描述不符','页面型号与实物不符')],cust_note='客户提供瓶身标签照片，型号确为BF-150'),
 dict(cid='VF-014',ch='AMZ-UK',tier='普通',ono='UK-78102',odate='2025-10-14',promised='2025-10-21',signed='2025-10-20',ship='已签收',signer='签收照片',carrier='DPD UK',items_ord='FW-80×4',items_ship='FW-80×4',amt=32.00,ccy='GBP',pack_ev='完好',cust_ev='照片模糊',batch=None,refund=None,specs=[],claims=[('包裹破损','4包湿巾全部受潮变质'),('发错漏发','实收3包应为4包')],cust_note='客户照片模糊无法辨认湿痕',pack_note='装箱照片显示内衬干燥'),
 dict(cid='VF-015',ch='TT-US',tier='普通',ono='TT-3355',odate='2025-10-30',promised='2025-11-03',signed='2025-11-01',ship='已签收',signer='签收照片',carrier='UniUni',items_ord='SW-60×1',items_ship='SW-60×1',amt=19.99,ccy='USD',pack_ev='完好',cust_ev='照片清晰-完好',batch=None,refund=None,specs=[('球体结构','可充气','实心不可充气')],claims=[('描述不符','页面标注可充气但实物为实心款')],cust_note='客户自证照片显示实心球体',specs_note='设计组确认页面参数错误'),
 dict(cid='VF-016',ch='ML-MX',tier='普通',ono='MX-10442',odate='2025-10-19',promised='2025-10-26',signed=None,ship='退回',signer='—',carrier='Estafeta',items_ord='NB-Pull×1',items_ship='NB-Pull×1',amt=450.00,ccy='MXN',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('未收到货','包裹退回未收到货'),('物流延误','派送三次失败退回')],cust_note='客户提供退回物流单号截图'),
 dict(cid='VF-017',ch='AMZ-US',tier='VIP',ono='AMZ-99301',odate='2025-10-27',promised='2025-11-02',signed='2025-11-01',ship='已签收',signer='签收照片',carrier='UPS',items_ord='TK-Xmas×1+TK-100×1',items_ship='TK-Xmas×1+TK-100×1',amt=89.00,ccy='USD',pack_ev='完好',cust_ev='照片清晰-问题',batch=None,refund=None,specs=[],claims=[('质量问题','圣诞积木掉漆，另称感统球异味')],cust_note='客户提供积木掉漆特写，感统球异味无照片',pack_note='两SKU分开发货'),
 dict(cid='VF-018',ch='AMZ-DE',tier='普通',ono='DE-62017',odate='2025-10-21',promised='2025-10-28',signed='2025-10-27',ship='已签收',signer='签收照片',carrier='DHL',items_ord='SW-01×1',items_ship='SW-01×1',amt=42.00,ccy='EUR',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('发错漏发','称漏发说明书')],cust_note='仓储扫码记录显示说明书已装箱',cust_note2='客户未提供开箱照片'),
 dict(cid='VF-019',ch='TT-UK',tier='普通',ono='TT-UK-902',odate='2025-10-15',promised='2025-10-21',signed='2025-10-20',ship='已签收',signer='签收照片',carrier='Yodel',items_ord='BS-4P×1+CM-50×1',items_ship='BS-4P×1+CM-50×1',amt=36.00,ccy='GBP',pack_ev='完好',cust_ev='照片清晰-破损',batch=None,refund=None,specs=[],claims=[('包裹破损','床品一角开线'),('质量问题','面料起球严重')],cust_note='客户提供开线部位照片2张',batch_note='面料检测达标'),
 dict(cid='VF-020',ch='AMZ-US',tier='普通',ono='AMZ-10293',odate='2025-10-02',promised='2025-10-09',signed='2025-10-11',ship='已签收',signer='签收照片',carrier='UPS',items_ord='FW-80×3',items_ship='FW-80×3',amt=15.90,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('物流延误','承诺10-09送达实际10-11签收')],cust_note='延误2天在容差内'),
 dict(cid='VF-021',ch='SF-US',tier='VIP',ono='SF-6102',odate='2025-10-30',promised='2025-11-05',signed=None,ship='运输中',signer='—',carrier='USPS',items_ord='NP-01×1+MP-60×1',items_ship=None,amt=59.00,ccy='USD',pack_ev='无照片',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('未收到货','订单30小时未更新物流'),('发错漏发','怀疑仓库未发货')],cust_note='物流单号刚生成，仓储记录未同步'),
 dict(cid='VF-022',ch='AMZ-UK',tier='普通',ono='UK-79033',odate='2025-10-23',promised='2025-10-30',signed='2025-10-29',ship='已签收',signer='签收照片',carrier='DPD UK',items_ord='NB-DB01×1',items_ship='NB-DB01×1',amt=27.50,ccy='GBP',pack_ev='完好',cust_ev='照片清晰-问题',batch='异常',refund=None,specs=[],claims=[('质量问题','尿不湿内层SAP结块吸收性差')],cust_note='客户提供结块部位照片',batch_note='该批次SAP含水率超标已停发'),
 dict(cid='VF-023',ch='TT-US',tier='普通',ono='TT-3402',odate='2025-10-29',promised='2025-11-03',signed='2025-11-01',ship='已签收',signer='签收照片',carrier='UniUni',items_ord='TK-100×2',items_ship='TK-100×1',amt=24.99,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('发错漏发','应发2盒实发1盒'),('包裹破损','外箱淋湿')],cust_note='客户称拆包时发现少1盒，无照片'),
 dict(cid='VF-024',ch='AMZ-US',tier='普通',ono='AMZ-11203',odate='2025-10-16',promised='2025-10-23',signed=None,ship='派送中',signer='—',carrier='FedEx',items_ord='BB-1000×1',items_ship='BB-1000×1',amt=199.00,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('未收到货','婴儿车仍未送达'),('物流延误','承诺10-23至今未送达')],cust_note='物流显示派送中'),
 dict(cid='VF-025',ch='AMZ-DE',tier='普通',ono='DE-63310',odate='2025-10-26',promised='2025-11-02',signed='2025-11-01',ship='已签收',signer='签收照片',carrier='Hermes',items_ord='BS-300×2',items_ship='BS-300×2',amt=38.00,ccy='EUR',pack_ev='完好',cust_ev='照片清晰-完好',batch='正常',refund=None,specs=[],claims=[('质量问题','沐浴露有颗粒物异物')],cust_note='客户自证照片显示液体澄清无颗粒',batch_note='同批次检测正常'),
 dict(cid='VF-026',ch='ML-MX',tier='VIP',ono='MX-11088',odate='2025-10-25',promised='2025-11-01',signed='2025-10-31',ship='已签收',signer='签收照片',carrier='Estafeta',items_ord='TK-100×2+SW-60×1',items_ship='TK-100×2+SW-60×1',amt=799.00,ccy='MXN',pack_ev='完好',cust_ev='照片清晰-完好',batch=None,refund=None,specs=[('木材等级','食品级木材','普通松木未标注等级'),('涂层安全','无味水性漆','标准水性漆')],claims=[('描述不符','页面标注食品级木材实物为普通松木')],cust_note='客户提供木材纹理照片',specs_note='供应商确认页面参数虚标'),
 dict(cid='VF-027',ch='AMZ-US',tier='普通',ono='AMZ-12077',odate='2025-10-30',promised='2025-11-05',signed='2025-10-31',ship='已签收',signer='放门口无凭证',carrier='Amazon Logistics',items_ord='SC-250×1',items_ship='SC-250×1',amt=27.90,ccy='USD',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('未收到货','派送照片显示放门口但客户称未发现'),('物流延误','承诺11-05送达客户催促')],cust_note='承运商提供驿站/门口签收照片，客户否认知情'),
 dict(cid='VF-028',ch='SF-EU',tier='普通',ono='SF-EU-140',odate='2025-10-17',promised='2025-10-24',signed='2025-10-23',ship='已签收',signer='签收照片',carrier='GLS',items_ord='CM-Winter×1+BS-300×1',items_ship='CM-Winter×1+BS-300×1',amt=64.00,ccy='EUR',pack_ev='完好',cust_ev='照片清晰-破损',batch=None,refund=None,specs=[],claims=[('包裹破损','连体睡衣破洞+洗护液瓶盖裂开')],cust_note='客户提供两处破损照片3张'),
 dict(cid='VF-029',ch='AMZ-UK',tier='普通',ono='UK-80119',odate='2025-10-11',promised='2025-10-18',signed='2025-10-17',ship='已签收',signer='签收照片',carrier='DPD UK',items_ord='BF-150×2',items_ship='BF-150×1',amt=41.00,ccy='GBP',pack_ev='完好',cust_ev='无照片',batch=None,refund=None,specs=[],claims=[('发错漏发','实收1只瓶子应为2只'),('包裹破损','瓶身有运输压痕')],cust_note='客户称拆包时发现少1只，无照片'),
 dict(cid='VF-030',ch='AMZ-US',tier='VIP',ono='AMZ-15019',odate='2025-10-25',promised='2025-11-01',signed='2025-10-31',ship='已签收',signer='签收照片',carrier='UPS',items_ord='CS-200×1+TP-02×1',items_ship='CS-200×1+TP-02×1',amt=156.00,ccy='USD',pack_ev='完好',cust_ev='照片清晰-问题',batch='异常',batch_sku='CS-200',claim_sku={1:'CS-200',2:'TP-02'},refund=None,specs=[],claims=[('质量问题','安全座椅卡扣失灵存在安全隐患'),('质量问题','体温计测温偏差>0.5℃'),('发错漏发','少发体温计1支')],cust_note='客户提供卡扣特写与测温对比照片',batch_note='该批次座椅卡扣强度抽检不合格已召回'),
]

# ============ 2. 证据与核验逻辑 ============
def d(s): return datetime.strptime(s, '%Y-%m-%d') if s else None

def days_late(promised, signed):
    if not promised or not signed: return None
    return (d(signed) - d(promised)).days

def verify_claim(claim_type, c, ctext='', cidx=0):
    """返回 (verdict, evidence_desc, note)"""
    dl = days_late(c['promised'], c['signed'])
    if claim_type == '未收到货':
        if c['ship'] in ('派送中', '运输中', '退回', '异常滞留'):
            return '属实', f"物流状态={c['ship']}，签收凭证=无", '包裹确实未签收'
        if c['ship'] == '已签收':
            if c['signer'] == '签收照片':
                return '不属实', '物流轨迹+签收照片', '存在签收凭证，客户未能反证'
            return '部分属实', f"签收凭证={c['signer']}", '已签收但签收点存争议'
        return '证据不足', '物流轨迹缺失', '需补充承运商轨迹'
    if claim_type == '物流延误':
        if c['signed']:
            if dl is not None and dl > 2:
                return '属实', f'承诺{c["promised"]}实际签收{c["signed"]}（+{dl}天）', '超容差2天延误属实'
            return '不属实', f'承诺{c["promised"]}实际签收{c["signed"]}（+{dl}天）', '在2天容差内不算延误'
        if c['ship'] in ('派送中', '运输中', '退回', '异常滞留'):
            gap = (TODAY - d(c['promised'])).days if c['promised'] else 0
            if gap > 5:
                return '部分属实', f'承诺{c["promised"]}未签收（已超{gap}天，状态={c["ship"]}）', '仍在途/退回但已超承诺时效'
            return '不属实', '承诺时效内仍在途', '未超承诺时效'
        return '证据不足', '无签收时间与轨迹', '需补充物流轨迹'
    if claim_type == '包裹破损':
        pe, ce = c['pack_ev'], c['cust_ev']
        if ce == '照片清晰-完好':
            return '不属实', '客户自证照片显示包装/内件完好', '客户证据反驳破损诉求'
        if '破损' in ce or '问题' in ce:
            if pe in ('内件破损', '外箱受损'):
                return '属实', f'客户照片+装箱记录={pe}', '双方证据一致'
            if pe == '完好':
                return '部分属实', '客户照片清晰但装箱记录完好', '无法排除运输环节损坏'
            return '部分属实', '仅客户照片，装箱无记录', '单方证据'
        if ce == '照片模糊':
            if pe in ('内件破损', '外箱受损'):
                return '部分属实', f'装箱记录={pe}，客户照片模糊', '仓储侧证据支持'
            return '证据不足', '客户照片模糊+装箱完好', '需清晰照片或检测'
        # cust_ev 无照片
        if pe == '内件破损':
            return '部分属实', '装箱记录内件破损，客户无照片', '仓储侧证据支持'
        if pe == '外箱受损':
            return '部分属实', '装箱记录外箱受损，客户无照片', '仓储侧证据支持'
        if pe == '完好':
            return '不属实', '装箱记录完好+客户无照片', '无破损证据'
        return '证据不足', '双方均无照片', '需补充破损照片'
    if claim_type == '发错漏发':
        if c['items_ship'] is None:
            return '证据不足', '仓储拣货记录未同步', '需补充仓储记录'
        miss = set()
        ord_d = {}
        for p in c['items_ord'].split('+'):
            m = p.split('×'); ord_d[m[0]] = int(m[1])
        ship_d = {}
        for p in c['items_ship'].split('+'):
            m = p.split('×'); ship_d[m[0]] = int(m[1])
        for s, q in ord_d.items():
            if ship_d.get(s, 0) < q: miss.add(f'{s}×{q - ship_d.get(s, 0)}')
        extra = set(ship_d) - set(ord_d)
        if miss or extra:
            ev = f"订单={c['items_ord']}；仓储实发={c['items_ship']}"
            return '属实', ev, '仓储记录证实差异'
        return '不属实', f"订单={c['items_ord']}；仓储实发={c['items_ship']}", '实发与订单一致'
    if claim_type == '退款未到账':
        rf = c['refund']
        if rf is None:
            return '不属实', '退款记录=无申请', '无退款申请记录'
        if rf == '缺失':
            return '证据不足', '退款记录缺失', '需补充平台退款单'
        status, amt, rdate = rf
        if status == '已到账':
            return '不属实', f'退款记录=已到账{rdate}', '退款已到账'
        if status == '处理中':
            days = (TODAY - d(rdate)).days
            if days > REFUND_WINDOW_DAYS:
                return '属实', f'退款{rdate}发起，处理中{days}天>时效{REFUND_WINDOW_DAYS}天', '超时效未到账属实'
            return '部分属实', f'退款{rdate}发起，处理中{days}天≤时效', '时效内处理中'
        if status == '失败':
            return '属实', f'退款状态=失败（{rdate}）', '退款未成功属实'
        return '证据不足', '退款状态异常', '需人工核查'
    if claim_type == '质量问题':
        bt, ce = c['batch'], c['cust_ev']
        # SKU级口径：批次检测记录按SKU归集（附件05批次检测记录含SKU列），
        # 订单含多SKU时仅诉求点指向被检SKU（batch_sku/claim_sku映射）才适用「批次检测=异常→属实」
        bs = c.get('batch_sku') or (c['items_ord'].split('+')[0].split('×')[0] if c['items_ord'] else None)
        cs = (c.get('claim_sku') or {}).get(cidx)
        bt_eff = bt
        if bt == '异常' and cs and cs != bs:
            bt_eff = None  # 订单级批次异常不覆盖本诉求SKU，该SKU无批次记录
        if bt_eff == '异常':
            return '属实', f'批次检测=异常（SKU={cs or bs}）；客户照片={ce}', '批次记录证实'
        if bt == '异常' and cs and cs != bs and ce in ('照片清晰-问题', '照片清晰-破损'):
            return '部分属实', f'批次检测仅覆盖SKU {bs}，本诉求SKU {cs}无批次记录；客户照片={ce}', '单方证据'
        if ce in ('照片清晰-问题', '照片清晰-破损'):
            if bt_eff == '正常':
                return '部分属实', '客户照片显示问题但批次检测正常', '单方证据待复检'
            return '部分属实', '仅客户照片，无批次记录', '单方证据'
        if ce == '照片清晰-完好':
            return '不属实', '客户自证照片显示产品完好', '客户证据反驳其诉求'
        if ce == '照片模糊':
            return '证据不足', '客户照片模糊', '需清晰照片或检测'
        if bt_eff == '正常':
            return '不属实', '批次检测正常+客户无照片', '无质量问题证据'
        return '证据不足', '无批次记录且客户无照片', '需补充检测或照片'
    if claim_type == '描述不符':
        # specs: [(param,page,actual)]; actual=None→参数表缺失
        if not c['specs']:
            return '证据不足', '商品参数表无该SKU记录', '需补充实测参数'
        mism = [s for s in c['specs'] if s[2] is not None and s[1] != s[2]]
        unknown = [s for s in c['specs'] if s[2] is None]
        if mism and not unknown:
            return '属实', '；'.join(f'{s[0]}：页面"{s[1]}"/实测"{s[2]}"' for s in mism), '参数不符属实'
        if mism and unknown:
            return '部分属实', '部分参数不符+部分参数表缺失', '部分证实'
        if unknown and not mism:
            return '证据不足', '实测参数缺失', '需补充检测数据'
        return '不属实', '；'.join(f'{s[0]}：页面"{s[1]}"/实测"{s[2]}"' for s in c['specs']), '参数一致'
    return '证据不足', '未知诉求类型', ''

def aggregate(vs):
    if all(v == '属实' for v in vs): return '属实'
    if all(v == '不属实' for v in vs): return '不属实'
    if all(v == '证据不足' for v in vs): return '证据不足'
    if any(v == '属实' for v in vs) and any(v == '不属实' for v in vs): return '部分属实'
    if any(v in ('属实', '部分属实') for v in vs): return '部分属实'
    return '证据不足'

def confidence(vs, c):
    if all(v == '证据不足' for v in vs): return '低'
    if any(v == '证据不足' for v in vs) or any(v == '部分属实' for v in vs): return '中'
    return '高'

# 展开诉求点
CLAIMS = []
for c in C:
    for i, cl in enumerate(c['claims'], 1):
        CLAIMS.append((c, cl, i))

results = []
for c, (ctype, ctext), cidx in CLAIMS:
    v, ev, note = verify_claim(ctype, c, ctext=ctext, cidx=cidx)
    results.append(dict(cid=c['cid'], ono=c['ono'], ch=c['ch'], tier=c['tier'], ctype=ctype,
                        ctext=ctext, verdict=v, evidence=ev, note=note))
# 工单汇总
comp_agg = {}
for c in C:
    vs = [r['verdict'] for r in results if r['cid'] == c['cid']]
    comp_agg[c['cid']] = dict(n=len(vs), verdicts=vs, overall=aggregate(vs), conf=confidence(vs, c))

# ============ 3. 汇总 ============
from collections import Counter
claim_verdict = Counter(r['verdict'] for r in results)
overall_verdict = Counter(v['overall'] for v in comp_agg.values())
ctype_verdict = {}
for ct in ['未收到货','物流延误','包裹破损','发错漏发','退款未到账','质量问题','描述不符']:
    vs = [r['verdict'] for r in results if r['ctype'] == ct]
    ctype_verdict[ct] = Counter(vs)
conflict_ids = [cid for cid, v in comp_agg.items() if '证据不足' in v['verdicts'] and any(x in ('属实','部分属实') for x in v['verdicts'])]
summary = dict(n_comp=len(C), n_claims=len(results), claim_verdict=dict(claim_verdict),
               overall_verdict=dict(overall_verdict), ctype_verdict={k: dict(v) for k, v in ctype_verdict.items()},
               comp_agg=comp_agg, conflict_ids=conflict_ids,
               gap_claims=[r for r in results if r['verdict'] == '证据不足'])
json.dump(dict(results=results, comp_agg=comp_agg, summary=summary, complaints=C),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print(json.dumps({k: summary[k] for k in ['n_comp','n_claims','claim_verdict','overall_verdict','conflict_ids']}, ensure_ascii=False, indent=1))
print('ctype:', json.dumps(summary['ctype_verdict'], ensure_ascii=False))

# ============ 9. xlsx 写入工具 ============
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color='1F4E78')
NOTE_FONT = Font(size=9, color='808080', italic=True)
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

def parse_items(s):
    if not s: return []
    return [(p.split('×')[0], int(p.split('×')[1])) for p in s.split('+')]

def items_weight(s):
    if not s: return None
    return round(sum(W.SKU_ECON.get(sk, {}).get('weight', 0) * q for sk, q in parse_items(s)), 1)

def first_sku(s):
    return parse_items(s)[0][0] if s else ''

CUST_EV_DESC = {'无照片': '仅文字描述，无影像材料', '照片模糊': '实物照片（模糊，无法辨认细节）',
                '照片清晰-破损': '实物照片（清晰，可见破损/瑕疵）', '照片清晰-问题': '实物照片（清晰，可见质量问题）',
                '照片清晰-完好': '实物照片（清晰，显示完好）'}
PACK_EV_DESC = {'无照片': '未执行装箱拍照', '完好': '外箱完整无破损，内衬干燥',
                '外箱受损': '外箱角部压痕/凹陷，内衬完好', '内件破损': '内盒受潮或挤压变形'}
WAREHOUSE = {'AMZ-US': '美西仓ONT8', 'SF-US': '美西仓ONT8', 'TT-US': '美东仓EWR2',
             'AMZ-DE': '欧洲仓FRA1', 'AMZ-UK': '欧洲仓LBA2', 'SF-EU': '欧洲仓FRA1', 'TT-UK': '欧洲仓LBA2',
             'ML-MX': '墨西哥仓MEX1'}
CARRIER_ZONE = {'AMZ-US': 'UPS', 'SF-US': 'USPS', 'TT-US': 'UniUni', 'AMZ-DE': 'DHL', 'AMZ-UK': 'DPD UK',
                'SF-EU': 'GLS', 'TT-UK': 'Yodel', 'ML-MX': 'Estafeta'}

def track_summary(c):
    if c['ship'] == '已签收':
        return f"{c['signed']} 末端签收（{c['signer']}），承运商扫描链路完整"
    if c['ship'] == '退回':
        return "派送失败已退回发货仓，承运商记录退回原因：地址异常/收件人拒收"
    if c['ship'] in ('派送中', '运输中'):
        return f"{c['ship']}，最后扫描节点正常，承运商承诺{c['promised']}前送达"
    return '物流轨迹缺失'

# ============ 10. 附件01 核验规则与证据标准 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件01 · 投诉事实核验规则与证据标准（核验唯一依据）')
r = note(ws, r + 1, '核验基准时间：2025-11-01 09:00（CST）。本附件为投诉事实核验的唯一判定依据：诉求类型、必备证据、逐类型判定标准、聚合规则、置信度与证据优先级均以本附件为准。')
r = note(ws, r, '核验对象为工单中客户提出的每一个诉求点（共52个），逐点给出结论∈{属实,部分属实,不属实,证据不足}，再按V-03聚合为工单整体结论。')
ws2 = wb.create_sheet('规则明细')
RULES = [
 ('V-01','诉求类型与必备证据','诉求类型∈{未收到货,物流延误,包裹破损,发错漏发,退款未到账,质量问题,描述不符}。各类型必备证据：未收到货→物流轨迹+签收凭证；物流延误→承诺送达日期+实际签收日期+物流轨迹；包裹破损→客户影像材料+仓储装箱记录；发错漏发→订单商品明细+仓储拣货/实发记录；退款未到账→平台退款记录；质量问题→批次检测记录+客户影像材料；描述不符→商品参数实测表+页面标注值。','全部诉求点'),
 ('V-02','逐类型判定标准','未收到货：物流状态∈{派送中,运输中,退回,异常滞留}→属实；已签收且签收凭证=签收照片→不属实；已签收但凭证∈{驿站记录,放门口无凭证,其他无照片凭证}→部分属实；轨迹缺失→证据不足。物流延误：已签收且签收日-承诺日>2天→属实，≤2天→不属实（容差2天）；未签收且在途/退回且基准日-承诺日>5天→部分属实，≤5天→不属实；无签收时间且无轨迹→证据不足。包裹破损：客户清晰破损照+装箱记录∈{内件破损,外箱受损}→属实；客户清晰破损照+装箱完好或无记录→部分属实；客户照片模糊+装箱受损→部分属实；客户照片模糊+装箱完好→证据不足；客户自证完好照片→不属实；客户无照片+装箱受损→部分属实；客户无照片+装箱完好→不属实；双方均无照片→证据不足。发错漏发：仓储实发与订单明细存在SKU或数量差异→属实；完全一致→不属实；仓储记录缺失→证据不足。退款未到账：无退款申请记录→不属实；已到账→不属实；处理中且发起至基准日>7天→属实，≤7天→部分属实；退款失败→属实；记录缺失→证据不足。质量问题：批次检测=异常→属实；客户清晰问题照+批次正常或无记录→部分属实；客户照片模糊→证据不足；客户自证完好→不属实；批次正常+客户无照片→不属实；无批次+无照片→证据不足。描述不符：参数表无该SKU→证据不足；页面标注≠实测（全部参数）→属实；部分参数不符且部分参数缺失→部分属实；实测参数全部缺失→证据不足；全部一致→不属实。','逐类型判定'),
 ('V-03','工单整体结论聚合','全部诉求点=属实→属实；全部=不属实→不属实；全部=证据不足→证据不足；含属实或部分属实（且非全同）→部分属实；其余混合（不属实+证据不足）→证据不足。','工单汇总'),
 ('V-04','置信度','诉求点级：属实/不属实→高，部分属实→中，证据不足→低。工单级：全部诉求点证据不足→低；含证据不足或部分属实→中；其余→高。','置信度标注'),
 ('V-05','证据优先级','系统记录（订单/物流/仓储/退款）>平台记录>客户影像材料>口头描述。当高优先级证据与客户陈述冲突时，以高优先级证据为准判定，并在核验说明中注明冲突。','证据冲突'),
 ('V-06','证据不足处理','判定为证据不足的诉求点必须列入《证据缺口清单》，注明缺失证据与建议补充材料，不得直接判属实或不属实。','证据不足'),
 ('V-07','争议与升级','同时满足①工单整体结论=部分属实 ②含证据不足诉求点，或③存在签收凭证与客户否认并存的未收到货争议→列入《矛盾与争议清单》，提交人工复核，不在本次核验中强行定性。','争议清单'),
 ('V-08','核验时效','全部诉求点核验时限=受理后24小时；核验基准时间2025-11-01 09:00（CST），物流在途判定以该时点为准。','时效'),
]
put_table(ws2, 1, ['规则编号','规则名称','规则内容','适用范围'], RULES, widths=[9,16,110,12])
ws3 = wb.create_sheet('证据类型与等级')
EV = [['系统记录','订单系统/物流轨迹/仓储履约/退款记录','最高','附件03/04/06'],
      ['平台记录','平台客服记录/平台退款状态','高','附件06'],
      ['客户材料','客户上传照片/视频/截图','中','附件02/06'],
      ['口头描述','客服记录中的客户陈述','低','附件02'],
      ['实测/检测','商品参数实测/批次检测','高（对应类型）','附件05']]
put_table(ws3, 1, ['证据等级','证据类型','优先级','来源附件'], EV, widths=[12,44,14,14])
wb.save(os.path.join(ATT, '附件01_核验规则与证据标准.xlsx'))

# ============ 11. 附件02 投诉工单与诉求明细 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件02 · 投诉工单与诉求明细（30张工单/52个诉求点）')
r = note(ws, r + 1, '字段说明：订单金额为下单时原币金额；诉求点为客户在工单中提出的每一个可核验事实主张，客户陈述为原话摘要；客户证据说明为客服登记的材料情况。')
r = note(ws, r, '本附件仅含客户侧信息，不含任何核验结论；核验所需事实证据见附件03~06。')
ws2 = wb.create_sheet('工单主表')
WROWS = [[c['cid'], W.CH_NAME[c['ch']], c['ch'], c['tier'], c['ono'], c['odate'],
          c['amt'], c['ccy'], '已受理待核验'] for c in C]
put_table(ws2, 1, ['工单ID','渠道','渠道代码','客户等级','订单号','下单日期','订单金额','币种','工单状态'],
          WROWS, fmts={7:'#,##0.00'}, widths=[9,14,9,8,13,11,10,6,14])
ws3 = wb.create_sheet('诉求点明细')
CROWS = []
for c in C:
    for i, (ctype, ctext) in enumerate(c['claims'], 1):
        CROWS.append([c['cid'], f"{c['cid']}-C{i}", c['ono'], W.CH_NAME[c['ch']], c['ch'], c['tier'],
                      ctype, ctext, CUST_EV_DESC.get(c['cust_ev'], c['cust_ev']), c['cust_note']])
put_table(ws3, 1, ['工单ID','诉求点编号','订单号','渠道','渠道代码','客户等级','诉求类型','客户陈述','客户证据说明','客服备注'],
          CROWS, widths=[9,13,13,14,9,8,10,52,26,40])
wb.save(os.path.join(ATT, '附件02_投诉工单与诉求明细.xlsx'))

# ============ 12. 附件03 订单与物流数据 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件03 · 订单与物流数据（订单主数据+承运商轨迹）')
r = note(ws, r + 1, '承诺送达日期为下单时承诺的妥投时效；实际签收日期以承运商末端扫描为准；物流状态∈{已签收,派送中,运输中,退回,异常滞留}；签收凭证为末端签收方式记录。')
ws2 = wb.create_sheet('订单物流明细')
OROWS = [[c['ono'], W.CH_NAME[c['ch']], c['ch'], c['odate'], c['promised'],
          c['signed'] if c['signed'] else '—', c['ship'], c['carrier'],
          c['signer'], track_summary(c)] for c in C]
put_table(ws2, 1, ['订单号','渠道','渠道代码','下单日期','承诺送达日期','实际签收日期','物流状态','承运商','签收凭证','轨迹摘要'],
          OROWS, widths=[13,14,9,11,13,12,10,12,14,52])
wb.save(os.path.join(ATT, '附件03_订单与物流数据.xlsx'))

# ============ 13. 附件04 仓储履约记录 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件04 · 仓储履约记录（拣货/实发/装箱）')
r = note(ws, r + 1, '订单商品为客户下单明细；实发商品为仓储拣货扫码记录；实发=“记录未同步”表示该订单仓储记录尚未回传，属证据缺口。')
r = note(ws, r, '包装实重=仓储称重记录；装箱照片内容为仓库装箱环节拍照记录；质检备注为仓储质检/扫码备注。')
ws2 = wb.create_sheet('仓储履约明细')
HROWS = []
for idx, c in enumerate(C):
    n_photos = (idx % 3) + 1 if c['pack_ev'] != '无照片' else 0
    pack_desc = c.get('pack_note') or PACK_EV_DESC.get(c['pack_ev'], c['pack_ev'])
    qc = c.get('cust_note2') or '常规质检通过，SKU条码扫码一致'
    HROWS.append([c['ono'], WAREHOUSE.get(c['ch'], '集货仓'), c['items_ord'],
                  c['items_ship'] if c['items_ship'] else '记录未同步',
                  items_weight(c['items_ship']) if c['items_ship'] else '—',
                  n_photos, pack_desc, qc])
put_table(ws2, 1, ['订单号','发货仓','订单商品明细','实发商品明细','包装实重(kg)','装箱照片数','装箱照片内容','质检备注'],
          HROWS, fmts={5:'#,##0.0'}, widths=[13,12,30,30,12,10,34,32])
wb.save(os.path.join(ATT, '附件04_仓储履约记录.xlsx'))

# ============ 14. 附件05 商品参数与检测记录 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件05 · 商品参数实测表与批次检测记录')
r = note(ws, r + 1, '商品参数实测表：页面标注值取自商品详情页；实测值取自供应商送检/第三方检测报告；某SKU无记录表示参数表未覆盖，不得推断为一致或不一致。')
r = note(ws, r, '批次检测记录：仅列出已执行批次检测的订单；无记录表示该订单SKU未做批次检测或记录未归档，属证据缺口而非“检测正常”。')
ws2 = wb.create_sheet('商品参数实测表')
PROWS = []
seen = set()
for c in C:
    for param, page, actual in c['specs']:
        sku = first_sku(c['items_ord'])
        key = (sku, param)
        if key in seen: continue
        seen.add(key)
        PROWS.append([sku, W.SKU_NAME.get(sku, sku), param, page,
                      actual if actual is not None else '未检测', c.get('specs_note') or '—'])
put_table(ws2, 1, ['SKU','商品名称','参数项','页面标注值','实测值','备注'], PROWS, widths=[10,18,16,22,22,30])
ws3 = wb.create_sheet('批次检测记录')
BROWS = []
for c in C:
    if c['batch'] is None: continue
    sku = c.get('batch_sku') or first_sku(c['items_ord'])
    BROWS.append([c['ono'], sku, W.SKU_NAME.get(sku, sku), f"LOT-{c['ono'].split('-')[-1]}",
                  '出厂常规检测+针对性项目', c['batch'], 'SGS/华测' if c['ch'].startswith('AMZ') else 'TUV',
                  c['odate'], c.get('batch_note') or '—'])
put_table(ws3, 1, ['订单号','SKU','商品名称','批次号','检测项目','检测结果','检测机构','检测日期','备注'],
          BROWS, widths=[13,10,18,14,20,10,12,11,34])
wb.save(os.path.join(ATT, '附件05_商品参数与检测记录.xlsx'))

# ============ 15. 附件06 客户证据与平台记录 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件06 · 客户证据与平台记录')
r = note(ws, r + 1, '客户材料记录为客服登记的客户上传材料情况；退款记录为平台侧退款单状态。材料缺失或模糊时不得按客户陈述直接采信。')
ws2 = wb.create_sheet('客户材料记录')
MROWS = []
for i, c in enumerate(C):
    mat = CUST_EV_DESC.get(c['cust_ev'], c['cust_ev'])
    if '视频' in (c['cust_note'] or ''): mat += '+视频截图'
    if '截图' in (c['cust_note'] or '') and '视频' not in (c['cust_note'] or ''): mat += '+平台截图'
    MROWS.append([c['cid'], c['ono'], mat, c['cust_note'] or '客户未提供补充说明',
                  (d(c['odate']) + timedelta(days=3)).strftime('%Y-%m-%d')])
put_table(ws2, 1, ['工单ID','订单号','材料类型','内容摘要','提交日期'], MROWS, widths=[9,13,30,56,11])
ws3 = wb.create_sheet('退款记录')
RROWS = []
for c in C:
    if c['refund'] is None: continue
    if c['refund'] == '缺失': continue
    status, amt, rdate = c['refund']
    RROWS.append([f"RF-{c['ono']}", c['cid'], c['ono'], amt, c['ccy'], status, rdate,
                  W.CH_NAME[c['ch']]])
put_table(ws3, 1, ['退款单号','工单ID','订单号','退款金额','币种','状态','发起日期','平台'],
          RROWS, fmts={4:'#,##0.00'}, widths=[18,9,13,11,6,10,11,14])
wb.save(os.path.join(ATT, '附件06_客户证据与平台记录.xlsx'))

# ============ 16. 附件07 任务单与验收标准 ============
wb = Workbook(); ws = wb.active; ws.title = '任务单'
r = title(ws, 1, '任务单 · 投诉事实核验（核验客户投诉事实）')
r = note(ws, r + 1, '背景：棉朵BloomBaby客服团队在双11前夕积压30张投诉工单、共52个客户诉求点。每个诉求点是一个可核验的事实主张（如“包裹未收到”“实收数量少发”“页面参数与实物不符”）。你的任务是逐点核验证据并给出结论，为后续投诉处理方案提供事实基础。')
r = note(ws, r, '输入：附件01~06。输出：核验结果表.xlsx（交付物）。核验口径以附件01规则为唯一依据。')
TASKS = [
 ('T-01','逐点核验','对附件02《诉求点明细》52个诉求点，逐一对照附件03~06证据，按附件01 V-02判定标准给出核验结论∈{属实,部分属实,不属实,证据不足}、关键证据与核验说明。'),
 ('T-02','工单聚合','按V-03规则将同工单诉求点结论聚合为工单整体结论，并按V-04标注工单级置信度。'),
 ('T-03','证据缺口','将判定为证据不足的诉求点列入《证据缺口清单》，注明缺失证据与建议补充材料（V-06）。'),
 ('T-04','争议识别','按V-07识别需人工复核的争议工单，列入《矛盾与争议清单》。'),
 ('T-05','指标汇总','输出《核验指标汇总》，所有比例注明分母。'),
]
put_table(ws, r + 1, ['任务编号','任务','要求'], TASKS, widths=[9,12,110])
ws2 = wb.create_sheet('验收标准')
ACC = [
 ('A-01','诉求点覆盖','核验明细须覆盖全部52个诉求点，无遗漏、无重复、无凭空新增。'),
 ('A-02','结论口径','每个诉求点结论∈{属实,部分属实,不属实,证据不足}，判定依据可回溯至附件01 V-02具体条款。'),
 ('A-03','证据引用','每个诉求点须写明关键证据（来源附件+字段），不得仅写“查无此证”。'),
 ('A-04','聚合一致','工单整体结论与其诉求点结论的聚合关系符合V-03；置信度符合V-04。'),
 ('A-05','缺口清单','证据不足诉求点全部进入证据缺口清单且注明需补充材料；不得把证据不足改判为属实/不属实。'),
 ('A-06','争议清单','符合V-07条件的工单进入争议清单并给出处置建议。'),
 ('A-07','数字一致','汇总表工单数=30、诉求点数=52，各结论计数与明细行一致；所有百分比注明分母。'),
 ('A-08','交付结构','核验结果表.xlsx含5个sheet：诉求核验明细/工单核验汇总/证据缺口清单/矛盾与争议清单/核验指标汇总。'),
]
put_table(ws2, 1, ['验收编号','验收项','标准'], ACC, widths=[9,14,110])
wb.save(os.path.join(ATT, '附件07_任务单与验收标准.xlsx'))
print('attachments written:', len(os.listdir(ATT)))

# ============ 17. 交付物 核验结果表 ============
CLAIM_CONF = {'属实': '高', '不属实': '高', '部分属实': '中', '证据不足': '低'}
wb = Workbook()
# Sheet1 诉求核验明细
ws = wb.active; ws.title = '诉求核验明细'
det_rows = []
for r_ in results:
    det_rows.append([r_['cid'], r_['ono'], W.CH_NAME[r_['ch']], r_['tier'], r_['ctype'],
                     r_['ctext'], r_['evidence'], r_['verdict'], CLAIM_CONF[r_['verdict']], r_['note']])
put_table(ws, 1, ['工单ID','订单号','渠道','客户等级','诉求类型','客户陈述','关键证据','核验结论','置信度','核验说明'],
          det_rows, widths=[9,13,14,8,10,50,44,10,8,36])
# Sheet2 工单核验汇总
ws2 = wb.create_sheet('工单核验汇总')
sum_rows = []
for c in C:
    agg = comp_agg[c['cid']]
    cnt = Counter(agg['verdicts'])
    gap_note = '；'.join(f"{r_['ctype']}诉求证据不足" for r_ in results if r_['cid'] == c['cid'] and r_['verdict'] == '证据不足') or '—'
    sum_rows.append([c['cid'], W.CH_NAME[c['ch']], c['ono'], agg['n'],
                     cnt.get('属实', 0), cnt.get('部分属实', 0), cnt.get('不属实', 0), cnt.get('证据不足', 0),
                     agg['overall'], agg['conf'], gap_note])
put_table(ws2, 1, ['工单ID','渠道','订单号','诉求点数','属实','部分属实','不属实','证据不足','整体结论','置信度','需补证据说明'],
          sum_rows, widths=[9,14,13,9,7,10,8,10,10,8,30])
# Sheet3 证据缺口清单
ws3 = wb.create_sheet('证据缺口清单')
GAP_ADVICE = {'未收到货': '补充承运商完整物流轨迹与签收凭证', '物流延误': '补充承运商轨迹节点与签收时间',
              '包裹破损': '补充清晰破损照片或装箱照片', '发错漏发': '补充仓储拣货/实发记录',
              '退款未到账': '补充平台退款单状态', '质量问题': '补充批次检测报告或清晰问题照片',
              '描述不符': '补充该SKU实测参数/检测报告'}
gap_rows = [[r_['cid'], r_['ono'], r_['ctype'], r_['ctext'], r_['evidence'], GAP_ADVICE[r_['ctype']]]
            for r_ in results if r_['verdict'] == '证据不足']
put_table(ws3, 1, ['工单ID','订单号','诉求类型','客户陈述','缺失证据','建议补充材料'],
          gap_rows, widths=[9,13,10,44,30,34])
# Sheet4 矛盾与争议清单
dispute_ids = list(dict.fromkeys(summary['conflict_ids'] +
    [r_['cid'] for r_ in results if r_['ctype'] == '未收到货' and r_['verdict'] == '部分属实']))
disp_rows = []
for cid in dispute_ids:
    c = next(x for x in C if x['cid'] == cid)
    agg = comp_agg[cid]
    why = []
    if '证据不足' in agg['verdicts']: why.append('含证据不足诉求点')
    if any(r_['ctype'] == '未收到货' and r_['verdict'] == '部分属实' for r_ in results if r_['cid'] == cid):
        why.append('签收凭证与客户否认并存')
    disp_rows.append([cid, W.CH_NAME[c['ch']], c['ono'], '；'.join(why), agg['overall'],
                      '证据链不完整，提交人工复核后再定处理方案'])
put_table(ws4 := wb.create_sheet('矛盾与争议清单'), 1, ['工单ID','渠道','订单号','争议点','整体结论','处理建议'],
          disp_rows, widths=[9,14,13,30,10,36])
# Sheet5 核验指标汇总
ws5 = wb.create_sheet('核验指标汇总')
N, M = len(C), len(results)
cv = summary['claim_verdict']; ov = summary['overall_verdict']
conf_cnt = Counter(r_['verdict'] for r_ in results)
claim_conf_cnt = Counter(comp_agg[cid]['conf'] for cid in comp_agg)
met_rows = [
 ['工单总数', N, '—', '附件02工单主表行数'],
 ['诉求点总数', M, '—', '附件02诉求点明细行数'],
 ['诉求点-属实', cv.get('属实', 0), f"{cv.get('属实',0)}/{M}", '属实诉求点数/全部诉求点数'],
 ['诉求点-部分属实', cv.get('部分属实', 0), f"{cv.get('部分属实',0)}/{M}", '部分属实诉求点数/全部诉求点数'],
 ['诉求点-不属实', cv.get('不属实', 0), f"{cv.get('不属实',0)}/{M}", '不属实诉求点数/全部诉求点数'],
 ['诉求点-证据不足', cv.get('证据不足', 0), f"{cv.get('证据不足',0)}/{M}", '证据不足诉求点数/全部诉求点数'],
 ['核验完成率', f"{(M-cv.get('证据不足',0))}/{M}", f"{(M-cv.get('证据不足',0))/M:.1%}", '已得出确定结论的诉求点/全部诉求点'],
 ['工单-整体属实', ov.get('属实', 0), f"{ov.get('属实',0)}/{N}", '整体属实工单/全部工单'],
 ['工单-整体部分属实', ov.get('部分属实', 0), f"{ov.get('部分属实',0)}/{N}", '整体部分属实工单/全部工单'],
 ['工单-整体不属实', ov.get('不属实', 0), f"{ov.get('不属实',0)}/{N}", '整体不属实工单/全部工单'],
 ['工单-整体证据不足', ov.get('证据不足', 0), f"{ov.get('证据不足',0)}/{N}", '整体证据不足工单/全部工单'],
 ['证据缺口诉求点', cv.get('证据不足', 0), f"{cv.get('证据不足',0)}/{M}", '进入证据缺口清单的诉求点/全部诉求点'],
 ['争议工单数', len(dispute_ids), f"{len(dispute_ids)}/{N}", '进入争议清单的工单/全部工单'],
 ['高置信度工单', claim_conf_cnt.get('高', 0), f"{claim_conf_cnt.get('高',0)}/{N}", '高置信度工单/全部工单'],
]
put_table(ws5, 1, ['指标','数值','占比(分子/分母)','口径说明'], met_rows, widths=[20,12,16,44])
wb.save(os.path.join(DEL, '核验结果表.xlsx'))
print('deliverable written')

