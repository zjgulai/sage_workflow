#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037500568653611 · 客户投诉处理工作流/核验客户投诉事实（P1，meta_hit=true）
场景：棉朵BloomBaby 客户体验部 2026年3月月度投诉事实核验批次——国内渠道
（天猫/抖音/快手/自营小程序/线下门店）28张工单×1~2个诉求点共55个诉求点，
按附件01 V-01~08 逐点核验：七类诉求×订单/物流/仓储/参数检测/客户材料/平台记录
证据链交叉核验，四级判定（属实/部分属实/不属实/证据不足）+工单聚合+置信度+
证据缺口+争议工单识别。
与同 s3 姊妹题 T4（7709037531724091190，复杂/跨境事实核验：跨境物流签收链+
保税履约+平台判责+争议判例）差异：本题为国内常规批量口径，渠道全部为国内
五渠道、币种仅人民币、承运商为国内快递、无跨境/保税/多币种证据链。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json，全部数字由本脚本重算。
单位：金额=人民币元(CNY)，保留2位小数。核验基准时间 2026-03-16 09:00。
"""
import os, sys, json
from datetime import datetime, timedelta
from collections import Counter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BASE = os.path.join(ROOT, "answers", "7709037500568653611")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
TODAY = datetime(2026, 3, 16)          # 核验基准日
BASELINE_TS = "2026-03-16 09:00"      # 核验基准时间
REFUND_WINDOW_DAYS = 5                # 退款时效（自然日）
DELAY_TOLERANCE_DAYS = 3              # 物流延误容差（自然日）
INTRANSIT_GAP_DAYS = 6                # 在途超期判定（自然日）

# ============ 1. SKU 主数据（国内零售价，元） ============
SKUS = {
    "DP-NB": ("纸尿裤·NB段(0-5kg)", "纸尿裤", 79.0),
    "DP-ML": ("纸尿裤·M/L段(6-12kg)", "纸尿裤", 89.0),
    "DP-PT": ("纸尿裤·拉拉裤", "纸尿裤", 99.0),
    "MF-1S": ("奶粉·1段(0-6月)", "奶粉", 268.0),
    "MF-2S": ("奶粉·2段(6-12月)", "奶粉", 288.0),
    "MF-3O": ("奶粉·3段有机", "奶粉", 358.0),
    "FC-RC": ("辅食·婴儿米粉", "辅食", 45.0),
    "FC-AP": ("辅食·吸吸乐", "辅食", 52.0),
    "FC-SN": ("辅食·果泥", "辅食", 39.0),
    "BT-SH": ("洗护·婴儿洗发沐浴", "洗护", 39.0),
    "BT-CR": ("洗护·护臀霜", "洗护", 45.0),
    "BT-BB": ("洗护·泡泡浴", "洗护", 55.0),
    "TY-SQ": ("玩具·挤压玩具", "玩具", 49.0),
    "TY-BS": ("玩具·早教布书", "玩具", 56.0),
    "TY-BL": ("玩具·积木套装", "玩具", 69.0),
    "TY-ST": ("玩具·感统球", "玩具", 42.0),
    "TR-BC": ("出行·婴儿背带", "出行装备", 129.0),
    "TR-SP": ("出行·婴儿防晒衣", "出行装备", 89.0),
    "TR-SE": ("出行·安全座椅", "出行装备", 899.0),
    "TR-ST": ("出行·轻便婴儿车", "出行装备", 1299.0),
}
CH = {  # 渠道代码 -> (渠道名, 平台名)
    "TM": ("天猫旗舰店", "天猫"),
    "DY": ("抖音小店", "抖音"),
    "KS": ("快手小店", "快手"),
    "SZ": ("自营小程序", "小程序"),
    "OFF": ("线下门店", "线下门店"),
}
WAREHOUSE = {"TM": "华东仓(绍兴)", "DY": "华南仓(广州)", "KS": "华北仓(廊坊)",
             "SZ": "华东仓(绍兴)", "OFF": "就近仓(杭州/广州)"}
STRONG_SIGN = {"签收照片", "本人签收", "快递员电子签收"}          # 有效签收凭证
WEAK_SIGN = {"家人代收", "快递柜签收", "驿站代收", "放门口自提无凭证"}  # 弱签收凭证
INTRANSIT = {"派送中", "运输中", "退回", "异常滞留"}               # 在途/退回状态集

# ============ 2. 工单与事实数据 ============
# 字段: cid,ch,tier,odate,promised,signed,ship,signer,carrier,prov,city,
#       items_ord,items_ship,pack_ev,cust_ev,batch,batch_sku,claim_sku,
#       refund,specs,claims,cust_note,pack_note,batch_note,accept,hist
# pack_ev: 无照片/完好/外箱受损/内件破损
# cust_ev: 无照片/照片模糊/照片清晰-破损/照片清晰-问题/照片清晰-完好
# batch: None/正常/异常 ; batch_sku: 批次检测覆盖SKU(缺省=订单首SKU)
# claim_sku: {诉求点序号(1-based):SKU} 多SKU订单质量诉求归属
# refund: None/(status,amt,date) ; specs: [(param,page,actual)] actual=None→参数表缺失
C = [
    # ---------- 工单整体=属实（4单） ----------
    dict(cid="GD-001", ch="TM", tier="普通", odate="2026-03-05", promised="2026-03-09",
         signed="2026-03-11", ship="已签收", signer="签收照片", carrier="顺丰速运",
         prov="江苏", city="南京", items_ord="DP-ML×2+FC-AP×1", items_ship="DP-ML×2+FC-AP×1",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("物流延误", "承诺03-09送达，实际03-11签收，延误2天"),
                 ("包裹破损", "称纸箱有压痕怀疑湿巾受潮")],
         cust_note="客户称未拆封拍照，未提供内件照片", accept="2026-03-13", hist=0),
    dict(cid="GD-002", ch="DY", tier="VIP", odate="2026-03-03", promised="2026-03-09",
         signed=None, ship="运输中", signer="—", carrier="京东物流",
         prov="广东", city="深圳", items_ord="TR-ST×1", items_ship="TR-ST×1",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "婴儿车至今未收到，多次致电催促"),
                 ("物流延误", "承诺03-09送达至今未送到")],
         cust_note="客户提供派送中物流截图", accept="2026-03-15", hist=0),
    dict(cid="GD-003", ch="KS", tier="普通", odate="2026-02-26", promised="2026-03-01",
         signed="2026-03-02", ship="已签收", signer="本人签收", carrier="韵达快递",
         prov="山东", city="青岛", items_ord="MF-2S×1+DP-NB×1", items_ship="MF-2S×1+DP-NB×1",
         pack_ev="完好", cust_ev="照片清晰-问题", batch="异常", batch_sku="MF-2S",
         claim_sku={1: "MF-2S"}, refund=None, specs=[],
         claims=[("质量问题", "奶粉有结块结块发硬，冲泡不均匀"),
                 ("描述不符", "纸尿裤NB码尺寸偏小，与详情页标注不符")],
         cust_note="客户提供奶粉结块特写照片", batch_note="该批次奶粉溶解性抽检不合格已停发",
         accept="2026-03-04", hist=0),
    dict(cid="GD-004", ch="SZ", tier="银卡", odate="2026-02-28", promised="2026-03-02",
         signed="2026-03-03", ship="已签收", signer="签收照片", carrier="京东物流",
         prov="浙江", city="杭州", items_ord="TY-BL×1+TY-ST×1", items_ship="TY-ST×1",
         pack_ev="完好", cust_ev="照片清晰-问题", batch=None, refund=None, specs=[],
         claims=[("发错漏发", "实收只有感统球1个，应为积木套装1盒+感统球1个"),
                 ("质量问题", "感统球表面掉漆，漆皮疑似脱落")],
         cust_note="客户提供开箱视频截图与掉漆特写", accept="2026-03-06", hist=1),
    dict(cid="GD-005", ch="OFF", tier="普通", odate="2026-03-06", promised="2026-03-10",
         signed="2026-03-11", ship="已签收", signer="本人签收", carrier="顺丰速运",
         prov="广东", city="广州", items_ord="BT-SH×2", items_ship="BT-SH×2",
         pack_ev="完好", cust_ev="照片清晰-问题", batch="正常", batch_sku="BT-SH",
         refund=None, specs=[("是否含酒精", "页面标注0酒精配方", "实测含酒精0.3%")],
         claims=[("质量问题", "洗发沐浴有黑色颗粒物，疑似杂质"),
                 ("描述不符", "页面标注0酒精，实物标签含酒精")],
         cust_note="客户提供颗粒物特写照片与标签照片", batch_note="同批次留样检测正常",
         accept="2026-03-13", hist=0),
    dict(cid="GD-006", ch="TM", tier="金卡", odate="2026-03-06", promised="2026-03-10",
         signed="2026-03-11", ship="已签收", signer="本人签收", carrier="顺丰速运",
         prov="江苏", city="苏州", items_ord="DP-NB×3", items_ship="DP-NB×3",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "称快递员未按约定时间送达且本人不在"),
                 ("物流延误", "承诺03-10送达，实际03-11签收")],
         cust_note="客户仅口头描述，无任何照片", accept="2026-03-13", hist=0),
    dict(cid="GD-007", ch="DY", tier="普通", odate="2026-03-04", promised="2026-03-08",
         signed="2026-03-09", ship="已签收", signer="家人代收", carrier="中通快递",
         prov="四川", city="成都", items_ord="TR-BC×1", items_ship="TR-BC×1",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None,
         specs=[("承重", "页面标注承重20kg", "实测承重15kg")],
         claims=[("未收到货", "称快递员未按约定时间送达"),
                 ("描述不符", "页面标注承重20kg，实物标注仅15kg")],
         cust_note="客户称本人不在家，快递由家人代收", accept="2026-03-11", hist=0),
    dict(cid="GD-008", ch="KS", tier="VIP", odate="2026-02-24", promised="2026-02-28",
         signed="2026-03-01", ship="已签收", signer="签收照片", carrier="中通快递",
         prov="河南", city="郑州", items_ord="MF-3O×1", items_ship="MF-3O×1",
         pack_ev="完好", cust_ev="照片清晰-问题", batch="异常", batch_sku="MF-3O",
         refund=("处理中", 358.00, "2026-03-08"), specs=[],
         claims=[("退款未到账", "03-08申请退款至今未到账"),
                 ("质量问题", "奶粉有刺鼻异味，开罐即闻到")],
         cust_note="客户提供平台退款申请截图与异味视频截图", batch_note="该批次奶粉感官检测不合格已停发",
         accept="2026-03-10", hist=0),
    dict(cid="GD-009", ch="SZ", tier="普通", odate="2026-03-02", promised="2026-03-08",
         signed=None, ship="退回", signer="—", carrier="极兔速递",
         prov="湖南", city="长沙", items_ord="FC-RC×2", items_ship="FC-RC×2",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "包裹退回未收到货"),
                 ("物流延误", "派送三次失败已退回")],
         cust_note="客户提供退回物流单号截图", accept="2026-03-12", hist=0),
    dict(cid="GD-010", ch="OFF", tier="银卡", odate="2026-03-03", promised="2026-03-08",
         signed="2026-03-09", ship="已签收", signer="本人签收", carrier="顺丰速运",
         prov="福建", city="厦门", items_ord="TY-SQ×2", items_ship="TY-SQ×2",
         pack_ev="外箱受损", cust_ev="照片清晰-破损", batch=None, refund=None, specs=[],
         claims=[("包裹破损", "挤压玩具包装破损，内部海绵外露"),
                 ("发错漏发", "称实收数量与下单不符")],
         cust_note="客户提供破损现场照片3张", pack_note="装箱照片显示外箱角部压痕",
         accept="2026-03-11", hist=0),
    dict(cid="GD-011", ch="TM", tier="普通", odate="2026-03-07", promised="2026-03-11",
         signed="2026-03-12", ship="已签收", signer="快递柜签收", carrier="圆通速递",
         prov="安徽", city="合肥", items_ord="BT-CR×1", items_ship="BT-CR×1",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "坚称未收到货，快递柜取件码短信未收到"),
                 ("包裹破损", "称外箱有压痕怀疑护臀霜漏液")],
         cust_note="客户坚称未收到货，快递柜记录显示已取出", accept="2026-03-14", hist=2),
    dict(cid="GD-012", ch="DY", tier="普通", odate="2026-03-04", promised="2026-03-08",
         signed="2026-03-12", ship="已签收", signer="本人签收", carrier="中通快递",
         prov="湖北", city="武汉", items_ord="DP-PT×1", items_ship="DP-PT×1",
         pack_ev="完好", cust_ev="照片模糊", batch=None, refund=None, specs=[],
         claims=[("物流延误", "承诺03-08送达实际03-12签收延误4天"),
                 ("包裹破损", "4包拉拉裤全部受潮变质")],
         cust_note="客户照片模糊无法辨认湿痕", accept="2026-03-15", hist=0),
    dict(cid="GD-013", ch="KS", tier="银卡", odate="2026-03-05", promised="2026-03-09",
         signed="2026-03-10", ship="已签收", signer="本人签收", carrier="韵达快递",
         prov="河北", city="石家庄", items_ord="MF-1S×1+FC-AP×1", items_ship="MF-1S×1+FC-AP×1",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("发错漏发", "称漏发吸吸乐1包"),
                 ("退款未到账", "申请退款至今未到账")],
         cust_note="仓储扫码记录显示两SKU均已装箱；客户未提供开箱照片",
         accept="2026-03-12", hist=0),
    dict(cid="GD-014", ch="SZ", tier="普通", odate="2026-03-08", promised="2026-03-10",
         signed=None, ship="派送中", signer="—", carrier="京东物流",
         prov="江苏", city="无锡", items_ord="TR-SP×3", items_ship="TR-SP×3",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "防晒衣至今未收到"),
                 ("物流延误", "承诺03-10送达至今未送达")],
         cust_note="物流显示派送中", accept="2026-03-15", hist=0),
    dict(cid="GD-015", ch="OFF", tier="VIP", odate="2026-03-05", promised="2026-03-09",
         signed="2026-03-10", ship="已签收", signer="本人签收", carrier="顺丰速运",
         prov="广东", city="东莞", items_ord="TY-BS×1", items_ship="TY-BS×1",
         pack_ev="完好", cust_ev="照片清晰-问题", batch=None, refund=None,
         specs=[("面料材质", "页面标注天然麻布", "实测涤棉混纺")],
         claims=[("描述不符", "页面标注天然麻布，实物疑似化纤面料"),
                 ("质量问题", "布书面料起球严重")],
         cust_note="客户提供面料特写照片", specs_note="供应商确认页面参数虚标",
         accept="2026-03-12", hist=1),
    dict(cid="GD-016", ch="TM", tier="普通", odate="2026-03-08", promised="2026-03-12",
         signed=None, ship="轨迹缺失", signer="—", carrier="圆通速递",
         prov="辽宁", city="沈阳", items_ord="DP-ML×1", items_ship="DP-ML×1",
         pack_ev="无照片", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "纸尿裤至今未收到，物流单号无轨迹"),
                 ("物流延误", "承诺03-12送达至今无更新")],
         cust_note="客户称物流单号已生成但无轨迹", accept="2026-03-15", hist=0),
    dict(cid="GD-017", ch="DY", tier="金卡", odate="2026-03-09", promised="2026-03-15",
         signed="2026-03-15", ship="已签收", signer="本人签收", carrier="京东物流",
         prov="浙江", city="温州", items_ord="TR-SE×1", items_ship="TR-SE×1",
         pack_ev="完好", cust_ev="照片清晰-问题", batch="异常", batch_sku="TR-SE",
         refund=None, specs=[],
         claims=[("质量问题", "安全座椅卡扣失灵，存在安全隐患")],
         cust_note="客户提供卡扣特写照片", batch_note="该批次座椅卡扣强度抽检不合格已召回",
         accept="2026-03-15", hist=0),
    dict(cid="GD-018", ch="KS", tier="普通", odate="2026-03-04", promised="2026-03-08",
         signed="2026-03-09", ship="已签收", signer="驿站代收", carrier="极兔速递",
         prov="江西", city="南昌", items_ord="BT-BB×1", items_ship="BT-BB×1",
         pack_ev="完好", cust_ev="无照片", batch=None,
         refund=("失败", 55.00, "2026-03-10"), specs=[],
         claims=[("未收到货", "称快递员未按约定时间送达"),
                 ("退款未到账", "03-10申请退款至今未到账")],
         cust_note="客户知悉驿站代收，主要诉求为退款未到账", accept="2026-03-12", hist=0),
    dict(cid="GD-019", ch="SZ", tier="银卡", odate="2026-03-02", promised="2026-03-06",
         signed="2026-03-07", ship="已签收", signer="签收照片", carrier="顺丰速运",
         prov="上海", city="上海", items_ord="TY-BL×2", items_ship="TY-BL×1",
         pack_ev="内件破损", cust_ev="照片清晰-破损", batch=None, refund=None, specs=[],
         claims=[("发错漏发", "应发2盒积木套装，实收仅1盒"),
                 ("包裹破损", "实收积木盒角部破损")],
         cust_note="客户提供破损部位照片2张", pack_note="装箱照片显示内盒受压变形",
         accept="2026-03-09", hist=1),
    dict(cid="GD-020", ch="OFF", tier="普通", odate="2026-03-07", promised="2026-03-11",
         signed="2026-03-13", ship="已签收", signer="本人签收", carrier="顺丰速运",
         prov="浙江", city="宁波", items_ord="FC-AP×3", items_ship="FC-AP×3",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("物流延误", "承诺03-11送达实际03-13签收延误2天"),
                 ("描述不符", "吸吸乐图案与详情页不符")],
         cust_note="客户未提供佐证", accept="2026-03-14", hist=0),
    dict(cid="GD-021", ch="TM", tier="VIP", odate="2026-02-24", promised="2026-02-28",
         signed="2026-03-01", ship="已签收", signer="本人签收", carrier="京东物流",
         prov="江苏", city="南京", items_ord="MF-2S×2", items_ship="MF-2S×2",
         pack_ev="完好", cust_ev="照片清晰-问题", batch="异常", batch_sku="MF-2S",
         refund=None, specs=[("乳铁蛋白", "页面标注添加乳铁蛋白", "实测未检出")],
         claims=[("质量问题", "奶粉结块严重，开罐有异味"),
                 ("描述不符", "页面标注添加乳铁蛋白，实测未检出")],
         cust_note="客户提供结块部位照片", specs_note="供应商确认页面参数虚标",
         accept="2026-03-05", hist=0),
    dict(cid="GD-022", ch="DY", tier="普通", odate="2026-03-10", promised="2026-03-13",
         signed="2026-03-14", ship="已签收", signer="本人签收", carrier="圆通速递",
         prov="重庆", city="重庆", items_ord="TY-SQ×1", items_ship="TY-SQ×1",
         pack_ev="完好", cust_ev="照片清晰-完好", batch=None, refund=None, specs=[],
         claims=[("质量问题", "挤压玩具异响疑似内部零件松动"),
                 ("包裹破损", "称包装破损内件受潮")],
         cust_note="客户自证照片显示玩具完好无异响", accept="2026-03-15", hist=0),
    dict(cid="GD-023", ch="KS", tier="银卡", odate="2026-03-02", promised="2026-03-06",
         signed="2026-03-11", ship="已签收", signer="签收照片", carrier="中通快递",
         prov="陕西", city="西安", items_ord="TR-BC×2", items_ship="TR-BC×2",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("物流延误", "承诺03-06送达实际03-11签收延误5天"),
                 ("未收到货", "称快递员未按约定时间送达")],
         cust_note="客户未提供佐证", accept="2026-03-13", hist=0),
    dict(cid="GD-024", ch="SZ", tier="普通", odate="2026-02-28", promised="2026-03-06",
         signed=None, ship="退回", signer="—", carrier="京东物流",
         prov="贵州", city="贵阳", items_ord="DP-NB×2", items_ship="DP-NB×2",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "纸尿裤包裹退回未收到货"),
                 ("物流延误", "派送两次失败退回")],
         cust_note="客户提供退回物流单号截图", accept="2026-03-10", hist=0),
    dict(cid="GD-025", ch="OFF", tier="金卡", odate="2026-03-06", promised="2026-03-10",
         signed="2026-03-11", ship="已签收", signer="本人签收", carrier="顺丰速运",
         prov="广东", city="深圳", items_ord="BT-CR×2", items_ship="BT-CR×2",
         pack_ev="完好", cust_ev="照片清晰-问题", batch="正常", batch_sku="BT-CR",
         refund=("已到账", 90.00, "2026-03-12"), specs=[],
         claims=[("退款未到账", "称03-08申请退款至今未到账"),
                 ("质量问题", "护臀霜有油水分离现象")],
         cust_note="客户提供平台退款申请截图", batch_note="同批次留样检测正常",
         accept="2026-03-14", hist=0),
    dict(cid="GD-026", ch="TM", tier="普通", odate="2026-03-08", promised="2026-03-12",
         signed="2026-03-13", ship="已签收", signer="本人签收", carrier="顺丰速运",
         prov="湖北", city="宜昌", items_ord="TY-ST×1", items_ship="TY-ST×1",
         pack_ev="完好", cust_ev="照片清晰-问题", batch=None, refund=None,
         specs=[("球体结构", "页面标注可充气", "实测实心不可充气")],
         claims=[("质量问题", "感统球表面掉漆"),
                 ("描述不符", "页面标注可充气，实物为实心款")],
         cust_note="客户提供掉漆特写与球体结构照片", accept="2026-03-14", hist=0),
    dict(cid="GD-027", ch="DY", tier="VIP", odate="2026-03-01", promised="2026-03-05",
         signed="2026-03-08", ship="已签收", signer="放门口自提无凭证", carrier="中通快递",
         prov="浙江", city="宁波", items_ord="TR-ST×1", items_ship="TR-ST×1",
         pack_ev="完好", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "派送照片显示放门口但客户称未发现"),
                 ("物流延误", "承诺03-05送达客户催促")],
         cust_note="承运商提供放门口签收照片，客户否认知情", accept="2026-03-11", hist=1),
    dict(cid="GD-028", ch="KS", tier="普通", odate="2026-03-06", promised="2026-03-11",
         signed=None, ship="运输中", signer="—", carrier="极兔速递",
         prov="广西", city="南宁", items_ord="MF-1S×1", items_ship=None,
         pack_ev="无照片", cust_ev="无照片", batch=None, refund=None, specs=[],
         claims=[("未收到货", "奶粉至今未收到"),
                 ("发错漏发", "怀疑仓库未发货")],
         cust_note="物流单号刚生成，仓储记录未同步", accept="2026-03-14", hist=1),
]

# ============ 3. 订单号生成（渠道+下单日期+序号） ============
_seq = {}
for c in C:
    key = (c["ch"], c["odate"])
    _seq[key] = _seq.get(key, 0) + 1
    c["ono"] = f"{c['ch']}-{c['odate'].replace('-', '')}-{_seq[key]:02d}"
    items = []
    amt = 0.0
    for p in c["items_ord"].split("+"):
        m = p.split("×")
        items.append((m[0], int(m[1])))
        amt += SKUS[m[0]][2] * int(m[1])
    c["items"] = items
    c["amt"] = round(amt, 2)


def parse_items(s):
    if not s:
        return []
    return [(p.split("×")[0], int(p.split("×")[1])) for p in s.split("+")]


def d(s):
    return datetime.strptime(s, "%Y-%m-%d") if s else None


def days_late(promised, signed):
    if not promised or not signed:
        return None
    return (d(signed) - d(promised)).days


# ============ 4. 证据与核验逻辑（V-02 逐类型判定标准） ============
def verify_claim(claim_type, c, cidx=0):
    """返回 (verdict, evidence_desc, note)"""
    dl = days_late(c["promised"], c["signed"])
    if claim_type == "未收到货":
        if c["ship"] in INTRANSIT:
            return "属实", f"物流状态={c['ship']}，签收凭证=无", "包裹确实未签收"
        if c["ship"] == "已签收":
            if c["signer"] in STRONG_SIGN:
                return "不属实", "物流轨迹+有效签收凭证", "存在有效签收凭证，客户未能反证"
            return "部分属实", f"签收凭证={c['signer']}", "已签收但签收凭证较弱/客户否认知情"
        return "证据不足", "物流轨迹缺失", "需补充承运商轨迹"
    if claim_type == "物流延误":
        if c["signed"]:
            if dl is not None and dl > DELAY_TOLERANCE_DAYS:
                return "属实", (f"承诺{c['promised']}实际签收{c['signed']}"
                                f"（+{dl}天）"), f"超容差{DELAY_TOLERANCE_DAYS}天延误属实"
            return "不属实", (f"承诺{c['promised']}实际签收{c['signed']}"
                              f"（+{dl}天）"), f"在{DELAY_TOLERANCE_DAYS}天容差内不算延误"
        if c["ship"] in INTRANSIT:
            gap = (TODAY - d(c["promised"])).days if c["promised"] else 0
            if gap > INTRANSIT_GAP_DAYS:
                return "部分属实", (f"承诺{c['promised']}未签收（已超{gap}天，"
                                    f"状态={c['ship']}）"), "仍在途/退回但已超承诺时效"
            return "不属实", "承诺时效内仍在途", "未超承诺时效"
        return "证据不足", "无签收时间与轨迹", "需补充物流轨迹"
    if claim_type == "包裹破损":
        pe, ce = c["pack_ev"], c["cust_ev"]
        if ce == "照片清晰-完好":
            return "不属实", "客户自证照片显示包装/内件完好", "客户证据反驳破损诉求"
        if "破损" in ce or "问题" in ce:
            if pe in ("内件破损", "外箱受损"):
                return "属实", f"客户照片+装箱记录={pe}", "双方证据一致"
            if pe == "完好":
                return "部分属实", "客户照片清晰但装箱记录完好", "无法排除运输环节损坏"
            return "部分属实", "仅客户照片，装箱无记录", "单方证据"
        if ce == "照片模糊":
            if pe in ("内件破损", "外箱受损"):
                return "部分属实", f"装箱记录={pe}，客户照片模糊", "仓储侧证据支持"
            return "证据不足", "客户照片模糊+装箱完好", "需清晰照片或检测"
        if pe == "内件破损":
            return "部分属实", "装箱记录内件破损，客户无照片", "仓储侧证据支持"
        if pe == "外箱受损":
            return "部分属实", "装箱记录外箱受损，客户无照片", "仓储侧证据支持"
        if pe == "完好":
            return "不属实", "装箱记录完好+客户无照片", "无破损证据"
        return "证据不足", "双方均无照片", "需补充破损照片"
    if claim_type == "发错漏发":
        if c["items_ship"] is None:
            return "证据不足", "仓储拣货/实发记录未同步", "需补充仓储记录"
        ord_d = {}
        for s, q in parse_items(c["items_ord"]):
            ord_d[s] = ord_d.get(s, 0) + q
        ship_d = {}
        for s, q in parse_items(c["items_ship"]):
            ship_d[s] = ship_d.get(s, 0) + q
        miss = {f"{s}×{q - ship_d.get(s, 0)}" for s, q in ord_d.items() if ship_d.get(s, 0) < q}
        extra = set(ship_d) - set(ord_d)
        if miss or extra:
            ev = f"订单={c['items_ord']}；仓储实发={c['items_ship']}"
            return "属实", ev, "仓储记录证实差异"
        return "不属实", f"订单={c['items_ord']}；仓储实发={c['items_ship']}", "实发与订单一致"
    if claim_type == "退款未到账":
        rf = c["refund"]
        if rf is None:
            return "不属实", "退款记录=无申请", "无退款申请记录"
        if rf == "缺失":
            return "证据不足", "退款记录缺失", "需补充平台退款单"
        status, amt, rdate = rf
        if status == "已到账":
            return "不属实", f"退款记录=已到账{rdate}", "退款已到账"
        if status == "处理中":
            days = (TODAY - d(rdate)).days
            if days > REFUND_WINDOW_DAYS:
                return "属实", (f"退款{rdate}发起，处理中{days}天"
                                f">时效{REFUND_WINDOW_DAYS}天"), "超时效未到账属实"
            return "部分属实", f"退款{rdate}发起，处理中{days}天≤时效", "时效内处理中"
        if status == "失败":
            return "属实", f"退款状态=失败（{rdate}）", "退款未成功属实"
        return "证据不足", "退款状态异常", "需人工核查"
    if claim_type == "质量问题":
        bt, ce = c["batch"], c["cust_ev"]
        # SKU级口径：批次检测记录按SKU归集；订单含多SKU时仅诉求点指向被检SKU
        # （batch_sku/claim_sku映射）才适用「批次检测=异常→属实」
        bs = c.get("batch_sku") or (parse_items(c["items_ord"])[0][0] if c["items_ord"] else None)
        cs = (c.get("claim_sku") or {}).get(cidx)
        bt_eff = bt
        if bt == "异常" and cs and cs != bs:
            bt_eff = None
        if bt_eff == "异常":
            return "属实", f"批次检测=异常（SKU={cs or bs}）；客户照片={ce}", "批次记录证实"
        if bt == "异常" and cs and cs != bs and ce in ("照片清晰-问题", "照片清晰-破损"):
            return "部分属实", (f"批次检测仅覆盖SKU {bs}，本诉求SKU {cs}无批次记录；"
                                f"客户照片={ce}"), "单方证据"
        if ce in ("照片清晰-问题", "照片清晰-破损"):
            if bt_eff == "正常":
                return "部分属实", "客户照片显示问题但批次检测正常", "单方证据待复检"
            return "部分属实", "仅客户照片，无批次记录", "单方证据"
        if ce == "照片清晰-完好":
            return "不属实", "客户自证照片显示产品完好", "客户证据反驳其诉求"
        if ce == "照片模糊":
            return "证据不足", "客户照片模糊", "需清晰照片或检测"
        if bt_eff == "正常":
            return "不属实", "批次检测正常+客户无照片", "无质量问题证据"
        return "证据不足", "无批次记录且客户无照片", "需补充检测或照片"
    if claim_type == "描述不符":
        if not c["specs"]:
            return "证据不足", "商品参数表无该SKU记录", "需补充实测参数"
        mism = [s for s in c["specs"] if s[2] is not None and s[1] != s[2]]
        unknown = [s for s in c["specs"] if s[2] is None]
        if mism and not unknown:
            return "属实", "；".join(f"{s[0]}：页面\"{s[1]}\"/实测\"{s[2]}\"" for s in mism), "参数不符属实"
        if mism and unknown:
            return "部分属实", "部分参数不符+部分参数表缺失", "部分证实"
        if unknown and not mism:
            return "证据不足", "实测参数缺失", "需补充检测数据"
        return "不属实", "；".join(f"{s[0]}：页面\"{s[1]}\"/实测\"{s[2]}\"" for s in c["specs"]), "参数一致"
    return "证据不足", "未知诉求类型", ""


def aggregate(vs):
    """V-03 工单整体结论聚合"""
    if all(v == "属实" for v in vs):
        return "属实"
    if all(v == "不属实" for v in vs):
        return "不属实"
    if all(v == "证据不足" for v in vs):
        return "证据不足"
    if any(v in ("属实", "部分属实") for v in vs):
        return "部分属实"
    return "证据不足"


def confidence(vs):
    """V-04 置信度：诉求点级属实/不属实→高，部分属实→中，证据不足→低；工单级同理"""
    if all(v == "证据不足" for v in vs):
        return "低"
    if any(v in ("证据不足", "部分属实") for v in vs):
        return "中"
    return "高"


CLAIM_CONF = {"属实": "高", "不属实": "高", "部分属实": "中", "证据不足": "低"}

# ============ 5. 展开诉求点并逐点核验 ============
CLAIMS = []
for c in C:
    for i, cl in enumerate(c["claims"], 1):
        CLAIMS.append((c, cl, i))

results = []
for c, (ctype, ctext), cidx in CLAIMS:
    v, ev, note = verify_claim(ctype, c, cidx=cidx)
    results.append(dict(cid=c["cid"], ono=c["ono"], ch=c["ch"], tier=c["tier"],
                        ctype=ctype, ctext=ctext, verdict=v, evidence=ev, note=note))

comp_agg = {}
for c in C:
    vs = [r["verdict"] for r in results if r["cid"] == c["cid"]]
    comp_agg[c["cid"]] = dict(n=len(vs), verdicts=vs, overall=aggregate(vs),
                              conf=confidence(vs))

# ============ 6. 汇总 ============
claim_verdict = Counter(r["verdict"] for r in results)
overall_verdict = Counter(v["overall"] for v in comp_agg.values())
ctype_verdict = {}
for ct in ["未收到货", "物流延误", "包裹破损", "发错漏发", "退款未到账", "质量问题", "描述不符"]:
    vs = [r["verdict"] for r in results if r["ctype"] == ct]
    ctype_verdict[ct] = Counter(vs)
claim_conf_cnt = Counter(CLAIM_CONF[r["verdict"]] for r in results)
comp_conf_cnt = Counter(v["conf"] for v in comp_agg.values())

# V-07 争议：①工单整体=部分属实且含证据不足诉求点；②未收到货诉求点=部分属实
# 且签收凭证为弱凭证类且客服备注记载客户否认/坚称未收到
def is_sign_dispute(c):
    for r in results:
        if r["cid"] == c["cid"] and r["ctype"] == "未收到货" and r["verdict"] == "部分属实":
            if c["signer"] in WEAK_SIGN and any(k in (c["cust_note"] or "") for k in ("否认", "坚称", "称未收到")):
                return True
    return False


dispute_ids = []
for c in C:
    agg = comp_agg[c["cid"]]
    cond1 = agg["overall"] == "部分属实" and "证据不足" in agg["verdicts"]
    cond2 = is_sign_dispute(c)
    if cond1 or cond2:
        dispute_ids.append(c["cid"])

gap_claims = [r for r in results if r["verdict"] == "证据不足"]

channel_counts = Counter(c["ch"] for c in C)
channel_counts = {CH[k][0]: v for k, v in sorted(channel_counts.items(), key=lambda kv: kv[0])}
tier_counts = Counter(c["tier"] for c in C)

summary = dict(n_comp=len(C), n_claims=len(results),
               claim_verdict=dict(claim_verdict),
               overall_verdict=dict(overall_verdict),
               ctype_verdict={k: dict(v) for k, v in ctype_verdict.items()},
               comp_agg=comp_agg, dispute_ids=dispute_ids,
               gap_claims=gap_claims, channel_counts=channel_counts,
               tier_counts=dict(tier_counts), claim_conf=dict(claim_conf_cnt),
               comp_conf=dict(comp_conf_cnt))
json.dump(dict(results=results, comp_agg=comp_agg, summary={k: v for k, v in summary.items() if k != "comp_agg"},
               complaints=C),
          open(os.path.join(TMP, "derived.json"), "w"), ensure_ascii=False, indent=1, default=str)
print(json.dumps({k: summary[k] for k in ["n_comp", "n_claims", "claim_verdict", "overall_verdict",
                                          "dispute_ids", "channel_counts", "tier_counts",
                                          "claim_conf", "comp_conf"]}, ensure_ascii=False, indent=1))
print("ctype:", json.dumps(summary["ctype_verdict"], ensure_ascii=False))

# ============ 7. xlsx 写入工具 ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
NOTE_FONT = Font(size=9, color="808080", italic=True)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def sheet_title(ws, text):
    c = ws.cell(row=1, column=1, value=text)
    c.font = TITLE_FONT
    return 2


def sheet_note(ws, r, text):
    c = ws.cell(row=r, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return r + 1


def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            from openpyxl.utils import get_column_letter
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


CUST_EV_DESC = {"无照片": "仅文字描述，无影像材料", "照片模糊": "实物照片（模糊，无法辨认细节）",
                "照片清晰-破损": "实物照片（清晰，可见破损/瑕疵）", "照片清晰-问题": "实物照片（清晰，可见质量问题）",
                "照片清晰-完好": "实物照片（清晰，显示完好）"}
PACK_EV_DESC = {"无照片": "未执行装箱拍照", "完好": "外箱完整无破损，内衬干燥",
                "外箱受损": "外箱角部压痕/凹陷，内衬完好", "内件破损": "内盒受压变形或受潮"}
SIGN_DESC = {"签收照片": "末端签收照片留存", "本人签收": "收件人本人签收",
             "家人代收": "家人代收（非收件人本人）", "快递柜签收": "快递柜签收",
             "驿站代收": "菜鸟驿站代收", "放门口自提无凭证": "放门口自提（无签收凭证）",
             "—": "未签收"}


def track_summary(c):
    if c["ship"] == "已签收":
        return f"{c['signed']} 末端签收（{c['signer']}），承运商扫描链路完整"
    if c["ship"] == "退回":
        return "派送失败已退回发货仓，承运商记录退回原因：地址异常/收件人拒收"
    if c["ship"] in ("派送中", "运输中", "异常滞留"):
        return f"{c['ship']}，最后扫描节点正常，承运商承诺{c['promised']}前送达"
    return "物流轨迹缺失，承运商未回传扫描节点"


# ============ 8. 附件01 核验规则与证据标准（含任务单+验收标准） ============
wb = Workbook()
ws = wb.active
ws.title = "口径说明"
r = sheet_title(ws, f"附件01 · 投诉事实核验规则与证据标准（核验唯一依据，{BRAND}）")
r = sheet_note(ws, r + 1, f"核验基准时间：{BASELINE_TS}（CST）。本附件为投诉事实核验的唯一判定依据："
                        "诉求类型、必备证据、逐类型判定标准、聚合规则、置信度与证据优先级均以本附件为准。")
r = sheet_note(ws, r, "核验对象为工单中客户提出的每一个诉求点（共55个），逐点给出结论∈{属实,部分属实,不属实,证据不足}，"
                        "再按V-03聚合为工单整体结论。本批次为国内常规渠道口径，不涉及跨境/保税/多币种场景。")
ws2 = wb.create_sheet("规则明细")
RULES = [
    ("V-01", "诉求类型与必备证据",
     "诉求类型∈{未收到货,物流延误,包裹破损,发错漏发,退款未到账,质量问题,描述不符}。各类型必备证据："
     "未收到货→物流轨迹+签收凭证（附件03）；物流延误→承诺送达日期+实际签收日期+物流轨迹（附件03）；"
     "包裹破损→客户影像材料（附件05）+仓储装箱记录（附件04）；发错漏发→订单商品明细+仓储拣货/实发记录（附件03/04）；"
     "退款未到账→平台退款/赔付记录（附件05）；质量问题→批次检测记录（附件04）+客户影像材料（附件05）；"
     "描述不符→商品参数实测表（附件04）+页面标注值（附件04）。", "全部诉求点"),
    ("V-02", "逐类型判定标准",
     "未收到货：物流状态∈{派送中,运输中,退回,异常滞留}→属实；已签收且签收凭证∈{签收照片,本人签收,快递员电子签收}→不属实；"
     "已签收但凭证∈{家人代收,快递柜签收,驿站代收,放门口自提无凭证}→部分属实；轨迹缺失→证据不足。"
     "物流延误：已签收且签收日-承诺日>3天→属实，≤3天→不属实（容差3天）；未签收且在途/退回且基准日-承诺日>6天→部分属实，"
     "≤6天→不属实；无签收时间且无轨迹→证据不足。"
     "包裹破损：客户清晰破损照+装箱记录∈{内件破损,外箱受损}→属实；客户清晰破损照+装箱完好或无记录→部分属实；"
     "客户照片模糊+装箱受损→部分属实；客户照片模糊+装箱完好→证据不足；客户自证完好照片→不属实；"
     "客户无照片+装箱受损→部分属实；客户无照片+装箱完好→不属实；双方均无照片→证据不足。"
     "发错漏发：仓储实发与订单明细存在SKU或数量差异→属实；完全一致→不属实；仓储记录缺失→证据不足。"
     "退款未到账：无退款申请记录→不属实；已到账→不属实；处理中且发起至基准日>5天→属实，≤5天→部分属实；"
     "退款失败→属实；记录缺失→证据不足。"
     "质量问题：批次检测=异常（覆盖诉求SKU）→属实；客户清晰问题照+批次正常或无记录→部分属实；客户照片模糊→证据不足；"
     "客户自证完好→不属实；批次正常+客户无照片→不属实；无批次+无照片→证据不足。"
     "描述不符：参数表无该SKU→证据不足；页面标注≠实测（全部参数）→属实；部分参数不符且部分参数缺失→部分属实；"
     "实测参数全部缺失→证据不足；全部一致→不属实。", "逐类型判定"),
    ("V-03", "工单整体结论聚合",
     "全部诉求点=属实→属实；全部=不属实→不属实；全部=证据不足→证据不足；"
     "含属实或部分属实（且非全同）→部分属实；其余混合（不属实+证据不足）→证据不足。", "工单汇总"),
    ("V-04", "置信度",
     "诉求点级：属实/不属实→高，部分属实→中，证据不足→低。"
     "工单级：全部诉求点证据不足→低；含证据不足或部分属实→中；其余→高。", "置信度标注"),
    ("V-05", "证据优先级",
     "系统记录（订单/物流轨迹/仓储履约/商品参数实测/批次检测）>平台记录（客服处理/退款赔付）"
     ">客户材料（照片/视频/截图）>口头描述。当高优先级证据与客户陈述冲突时，以高优先级证据为准判定，"
     "并在核验说明中注明冲突。", "证据冲突"),
    ("V-06", "证据不足处理",
     "判定为证据不足的诉求点必须列入《证据缺口清单》，注明缺失证据与建议补充材料，不得直接判属实或不属实。", "证据不足"),
    ("V-07", "争议与升级",
     "同时满足①工单整体结论=部分属实 ②含证据不足诉求点，或③存在签收凭证与客户否认/坚称未收到并存的"
     "未收到货争议→列入《矛盾与争议清单》，提交人工复核，不在本次核验中强行定性。", "争议清单"),
    ("V-08", "核验时效",
     f"全部诉求点核验时限=受理后24小时；核验基准时间{BASELINE_TS}（CST），物流在途判定以该时点为准。", "时效"),
]
put_table(ws2, 1, ["规则编号", "规则名称", "规则内容", "适用范围"], RULES,
          widths=[9, 16, 110, 12])
ws3 = wb.create_sheet("证据类型与等级")
EV = [["系统记录", "订单系统/物流轨迹/仓储履约/商品参数实测/批次检测", "最高", "附件03/04"],
      ["平台记录", "客服处理记录/平台退款与赔付状态/历史工单", "高", "附件05"],
      ["客户材料", "客户上传照片/视频/截图/物流单号截图", "中", "附件05"],
      ["口头描述", "客服记录中的客户陈述", "低", "附件02"],
      ["实测/检测", "商品参数实测值/批次检测报告", "高（对应类型）", "附件04"]]
put_table(ws3, 1, ["证据等级", "证据类型", "优先级", "来源附件"], EV, widths=[12, 44, 14, 14])
ws4 = wb.create_sheet("任务单")
r4 = sheet_title(ws4, "任务单 · 投诉事实核验（核验客户投诉事实）")
r4 = sheet_note(ws4, r4 + 1, f"背景：{BRAND}客户体验部2026年3月月度投诉事实核验批次，需清理"
                          "2026-02-20~03-15期间国内渠道新建的28张投诉工单、共55个客户诉求点。"
                          "每个诉求点是一个可核验的事实主张（如“包裹未收到”“实收数量少发”"
                          "“页面参数与实物不符”）。你的任务是逐点核验证据并给出结论，为后续投诉处理方案提供事实基础。")
r4 = sheet_note(ws4, r4, "输入：附件01~05。输出：核验结果表.xlsx（交付物）。核验口径以附件01规则为唯一依据。")
TASKS = [
    ("T-01", "逐点核验", "对附件02《诉求点明细》55个诉求点，逐一对照附件03~05证据，按附件01 V-02判定标准给出核验结论∈{属实,部分属实,不属实,证据不足}、关键证据与核验说明。"),
    ("T-02", "工单聚合", "按V-03规则将同工单诉求点结论聚合为工单整体结论，并按V-04标注工单级置信度。"),
    ("T-03", "证据缺口", "将判定为证据不足的诉求点列入《证据缺口清单》，注明缺失证据与建议补充材料（V-06）。"),
    ("T-04", "争议识别", "按V-07识别需人工复核的争议工单，列入《矛盾与争议清单》。"),
    ("T-05", "指标汇总", "输出《核验指标汇总》，所有比例注明分母。"),
]
put_table(ws4, r4 + 1, ["任务编号", "任务", "要求"], TASKS, widths=[9, 12, 110])
ws5 = wb.create_sheet("验收标准")
ACC = [
    ("A-01", "诉求点覆盖", "核验明细须覆盖全部55个诉求点，无遗漏、无重复、无凭空新增。"),
    ("A-02", "结论口径", "每个诉求点结论∈{属实,部分属实,不属实,证据不足}，判定依据可回溯至附件01 V-02具体条款。"),
    ("A-03", "证据引用", "每个诉求点须写明关键证据（来源附件+字段），不得仅写“查无此证”。"),
    ("A-04", "聚合一致", "工单整体结论与其诉求点结论的聚合关系符合V-03；置信度符合V-04。"),
    ("A-05", "缺口清单", "证据不足诉求点全部进入证据缺口清单且注明需补充材料；不得把证据不足改判为属实/不属实。"),
    ("A-06", "争议清单", "符合V-07条件的工单进入争议清单并给出处置建议。"),
    ("A-07", "数字一致", "汇总表工单数=28、诉求点数=55，各结论计数与明细行一致；所有百分比注明分母。"),
    ("A-08", "交付结构", "核验结果表.xlsx含5个sheet：诉求核验明细/工单核验汇总/证据缺口清单/矛盾与争议清单/核验指标汇总。"),
]
put_table(ws5, 1, ["验收编号", "验收项", "标准"], ACC, widths=[9, 14, 110])
wb.save(os.path.join(ATT, "附件01_核验规则与证据标准.xlsx"))

# ============ 9. 附件02 投诉工单与诉求明细 ============
wb = Workbook()
ws = wb.active
ws.title = "口径说明"
r = sheet_title(ws, f"附件02 · 投诉工单与诉求明细（28张工单/55个诉求点，{BRAND}）")
r = sheet_note(ws, r + 1, "字段说明：订单金额为人民币元；诉求点为客户在工单中提出的每一个可核验事实主张，"
                        "客户陈述为原话摘要；客户证据说明为客服登记的材料情况；历史工单数为该客户近90天同渠道工单数。")
r = sheet_note(ws, r, "本附件仅含客户侧信息，不含任何核验结论；核验所需事实证据见附件03~05。")
ws2 = wb.create_sheet("工单主表")
WROWS = [[c["cid"], CH[c["ch"]][0], CH[c["ch"]][1], c["tier"], c["ono"], c["odate"],
          c["amt"], "人民币元", c["accept"], "已受理待核验", c["hist"]] for c in C]
put_table(ws2, 1, ["工单ID", "渠道", "渠道代码", "客户等级", "订单号", "下单日期",
                   "订单金额", "币种", "受理日期", "工单状态", "历史工单数"],
          WROWS, fmts={7: "#,##0.00"}, widths=[9, 14, 9, 8, 20, 11, 10, 8, 11, 14, 11])
ws3 = wb.create_sheet("诉求点明细")
CROWS = []
for c in C:
    for i, (ctype, ctext) in enumerate(c["claims"], 1):
        CROWS.append([c["cid"], f"{c['cid']}-C{i}", c["ono"], CH[c["ch"]][0], CH[c["ch"]][1],
                      c["tier"], ctype, ctext, CUST_EV_DESC.get(c["cust_ev"], c["cust_ev"]),
                      c["cust_note"]])
put_table(ws3, 1, ["工单ID", "诉求点编号", "订单号", "渠道", "渠道代码", "客户等级",
                   "诉求类型", "客户陈述", "客户证据说明", "客服备注"],
          CROWS, widths=[9, 13, 20, 14, 9, 8, 10, 52, 26, 44])
wb.save(os.path.join(ATT, "附件02_投诉工单与诉求明细.xlsx"))

# ============ 10. 附件03 订单与物流数据 ============
wb = Workbook()
ws = wb.active
ws.title = "口径说明"
r = sheet_title(ws, f"附件03 · 订单与物流数据（订单明细+承运商轨迹，{BRAND}）")
r = sheet_note(ws, r + 1, "承诺送达日期为下单时承诺的妥投时效；实际签收日期以承运商末端扫描为准；"
                        "物流状态∈{已签收,派送中,运输中,退回,异常滞留,轨迹缺失}；签收凭证为末端签收方式记录。")
ws2 = wb.create_sheet("订单物流明细")
OROWS = [[c["ono"], CH[c["ch"]][0], CH[c["ch"]][1], c["odate"], c["promised"],
          c["signed"] if c["signed"] else "—", c["ship"], c["carrier"],
          SIGN_DESC.get(c["signer"], c["signer"]), c["prov"], c["city"],
          c["amt"], track_summary(c)] for c in C]
put_table(ws2, 1, ["订单号", "渠道", "渠道代码", "下单日期", "承诺送达日期", "实际签收日期",
                   "物流状态", "承运商", "签收凭证", "收货省", "收货市", "订单金额(元)", "轨迹摘要"],
          OROWS, fmts={12: "#,##0.00"}, widths=[20, 14, 9, 11, 13, 12, 10, 11, 18, 9, 11, 11, 50])
ws3 = wb.create_sheet("承运商轨迹节点")
TROWS = []
for idx, c in enumerate(C):
    wh = WAREHOUSE[c["ch"]]
    city = f"{c['prov']}{c['city']}"
    if c["ship"] == "已签收":
        nodes = [
            (c["odate"], f"仓库出库扫描（{wh}）", wh.split("(")[0]),
            ((d(c["odate"]) + timedelta(days=1)).strftime("%Y-%m-%d"), "干线运输中转", "上海转运中心"),
            (c["signed"], f"末端签收（{c['signer']}）", city),
        ]
    elif c["ship"] == "退回":
        nodes = [
            (c["odate"], f"仓库出库扫描（{wh}）", wh.split("(")[0]),
            (c["promised"], "派送失败（收件人拒收/地址异常）", city),
            ((d(c["promised"]) + timedelta(days=1)).strftime("%Y-%m-%d"), "退回运输中", "退回转运中心"),
            (TODAY.strftime("%Y-%m-%d"), "退回发货仓签收", wh.split("(")[0]),
        ]
    elif c["ship"] == "派送中":
        nodes = [
            (c["odate"], f"仓库出库扫描（{wh}）", wh.split("(")[0]),
            ((d(c["odate"]) + timedelta(days=2)).strftime("%Y-%m-%d"), "干线运输中转", "上海转运中心"),
            (TODAY.strftime("%Y-%m-%d"), "派送中（今日派送）", city),
        ]
    elif c["ship"] == "运输中":
        nodes = [
            (c["odate"], f"仓库出库扫描（{wh}）", wh.split("(")[0]),
            ((d(c["odate"]) + timedelta(days=2)).strftime("%Y-%m-%d"), "干线运输中转", "上海转运中心"),
            (TODAY.strftime("%Y-%m-%d"), "干线运输中（未到派送网点）", "上海转运中心"),
        ]
    elif c["ship"] == "异常滞留":
        nodes = [
            (c["odate"], f"仓库出库扫描（{wh}）", wh.split("(")[0]),
            ((d(c["odate"]) + timedelta(days=2)).strftime("%Y-%m-%d"), "干线滞留（转运中心积压）", "上海转运中心"),
            (TODAY.strftime("%Y-%m-%d"), "异常滞留未更新", "上海转运中心"),
        ]
    else:  # 轨迹缺失
        nodes = [(TODAY.strftime("%Y-%m-%d"), "承运商轨迹未回传，单号已生成", "—")]
    for nd in nodes:
        TROWS.append([c["ono"], *nd, c["carrier"]])
put_table(ws3, 1, ["订单号", "节点时间", "节点描述", "所在节点", "操作方"], TROWS,
          widths=[20, 12, 36, 18, 12])
wb.save(os.path.join(ATT, "附件03_订单与物流数据.xlsx"))

# ============ 11. 附件04 仓储履约与商品检测 ============
wb = Workbook()
ws = wb.active
ws.title = "口径说明"
r = sheet_title(ws, f"附件04 · 仓储履约与商品检测记录（{BRAND}）")
r = sheet_note(ws, r + 1, "订单商品为客户下单明细；实发商品为仓储拣货扫码记录；实发=“记录未同步”表示该订单"
                        "仓储记录尚未回传，属证据缺口。包装实重=仓储称重记录；装箱照片内容为仓库装箱环节拍照记录；"
                        "质检备注为仓储质检/扫码备注。")
ws2 = wb.create_sheet("仓储履约明细")
HROWS = []
for idx, c in enumerate(C):
    n_photos = (idx % 3) + 1 if c["pack_ev"] != "无照片" else 0
    pack_desc = c.get("pack_note") or PACK_EV_DESC.get(c["pack_ev"], c["pack_ev"])
    qc = "常规质检通过，SKU条码扫码一致" if c["items_ship"] else "仓储记录未同步，质检备注缺失"
    if c["items_ship"] and c["items_ord"] != c["items_ship"]:
        qc = "拣货差异已标记，复核待处理"
    if c["items_ship"]:
        weight = round(sum((0.3 if SKUS[s][1] in ("纸尿裤", "奶粉", "辅食", "洗护") else 1.2) * q
                            for s, q in parse_items(c["items_ship"])), 1)
    else:
        weight = "—"
    HROWS.append([c["ono"], WAREHOUSE[c["ch"]], c["items_ord"],
                  c["items_ship"] if c["items_ship"] else "记录未同步",
                  weight, n_photos, pack_desc, qc])
put_table(ws2, 1, ["订单号", "发货仓", "订单商品明细", "实发商品明细", "包装实重(kg)",
                   "装箱照片数", "装箱照片内容", "质检备注"],
          HROWS, widths=[20, 16, 26, 26, 12, 10, 32, 30])
ws3 = wb.create_sheet("商品参数实测表")
PROWS = []
seen = set()
for c in C:
    for param, page, actual in c["specs"]:
        sku = parse_items(c["items_ord"])[0][0]
        key = (sku, param)
        if key in seen:
            continue
        seen.add(key)
        PROWS.append([sku, SKUS[sku][0], param, page,
                      actual if actual is not None else "未检测", c.get("specs_note") or "—"])
put_table(ws3, 1, ["SKU", "商品名称", "参数项", "页面标注值", "实测值", "备注"],
          PROWS, widths=[10, 22, 14, 22, 22, 30])
ws4 = wb.create_sheet("批次检测记录")
BROWS = []
for c in C:
    if c["batch"] is None:
        continue
    sku = c.get("batch_sku") or parse_items(c["items_ord"])[0][0]
    BROWS.append([c["ono"], sku, SKUS[sku][0], f"LOT-{c['ono'].split('-')[-1]}-{c['cid'].split('-')[-1]}",
                  "出厂常规检测+针对性项目", c["batch"], "SGS/华测", c["odate"],
                  c.get("batch_note") or "—"])
put_table(ws4, 1, ["订单号", "SKU", "商品名称", "批次号", "检测项目", "检测结果",
                   "检测机构", "检测日期", "备注"],
          BROWS, widths=[20, 10, 22, 16, 20, 10, 12, 11, 36])
wb.save(os.path.join(ATT, "附件04_仓储履约与商品检测.xlsx"))

# ============ 12. 附件05 客户证据与平台记录 ============
wb = Workbook()
ws = wb.active
ws.title = "口径说明"
r = sheet_title(ws, f"附件05 · 客户证据与平台记录（{BRAND}）")
r = sheet_note(ws, r + 1, "客户材料记录为客服登记的客户上传材料情况；客服与工单记录为平台侧工单流转/"
                        "处理记录与该客户历史工单；退款与赔付记录为平台侧退款单状态。"
                        "材料缺失或模糊时不得按客户陈述直接采信。")
ws2 = wb.create_sheet("客户材料记录")
MROWS = []
for c in C:
    mat = CUST_EV_DESC.get(c["cust_ev"], c["cust_ev"])
    if "视频" in (c["cust_note"] or ""):
        mat += "+视频截图"
    if "截图" in (c["cust_note"] or "") and "视频" not in (c["cust_note"] or ""):
        mat += "+平台截图"
    MROWS.append([c["cid"], c["ono"], mat, c["cust_note"] or "客户未提供补充说明",
                  (d(c["odate"]) + timedelta(days=3)).strftime("%Y-%m-%d")])
put_table(ws2, 1, ["工单ID", "订单号", "材料类型", "内容摘要", "提交日期"],
          MROWS, widths=[9, 20, 30, 56, 11])
ws3 = wb.create_sheet("客服与工单记录")
SROWS = []
for idx, c in enumerate(C):
    resp = (d(c["accept"]) + timedelta(hours=2)).strftime("%Y-%m-%d %H:%M")
    if c["hist"] == 0:
        hnote = "无历史工单"
    else:
        hnote = f"近90天同渠道工单{c['hist']}张（2026-01月度批次，已结案）"
    SROWS.append([c["cid"], c["ono"], resp, hnote,
                  "首次响应已登记客户材料", "24h内", c["tier"]])
put_table(ws3, 1, ["工单ID", "订单号", "客服首次响应", "历史工单情况", "处理记录摘要",
                   "处理时限", "客户等级"],
          SROWS, widths=[9, 20, 18, 34, 30, 10, 9])
ws4 = wb.create_sheet("退款与赔付记录")
RROWS = []
for c in C:
    if c["refund"] is None or c["refund"] == "缺失":
        continue
    status, amt, rdate = c["refund"]
    RROWS.append([f"RF-{c['ono']}", c["cid"], c["ono"], amt, status, rdate, CH[c["ch"]][0]])
put_table(ws4, 1, ["退款单号", "工单ID", "订单号", "退款金额(元)", "状态", "发起日期", "平台"],
          RROWS, fmts={4: "#,##0.00"}, widths=[24, 9, 20, 13, 10, 11, 14])
wb.save(os.path.join(ATT, "附件05_客户证据与平台记录.xlsx"))

# ============ 13. 交付物 核验结果表 ============
wb = Workbook()
ws = wb.active
ws.title = "诉求核验明细"
det_rows = []
for r_ in results:
    det_rows.append([r_["cid"], r_["ono"], CH[r_["ch"]][0], r_["tier"], r_["ctype"],
                     r_["ctext"], r_["evidence"], r_["verdict"], CLAIM_CONF[r_["verdict"]],
                     r_["note"]])
put_table(ws, 1, ["工单ID", "订单号", "渠道", "客户等级", "诉求类型", "客户陈述",
                  "关键证据", "核验结论", "置信度", "核验说明"],
          det_rows, widths=[9, 20, 14, 8, 10, 50, 44, 10, 8, 36])
ws2 = wb.create_sheet("工单核验汇总")
sum_rows = []
for c in C:
    agg = comp_agg[c["cid"]]
    cnt = Counter(agg["verdicts"])
    gap_note = "；".join(f"{r_['ctype']}诉求证据不足" for r_ in results
                        if r_["cid"] == c["cid"] and r_["verdict"] == "证据不足") or "—"
    sum_rows.append([c["cid"], CH[c["ch"]][0], c["ono"], agg["n"],
                     cnt.get("属实", 0), cnt.get("部分属实", 0), cnt.get("不属实", 0),
                     cnt.get("证据不足", 0), agg["overall"], agg["conf"], gap_note])
put_table(ws2, 1, ["工单ID", "渠道", "订单号", "诉求点数", "属实", "部分属实", "不属实",
                   "证据不足", "整体结论", "置信度", "需补证据说明"],
          sum_rows, widths=[9, 14, 20, 9, 7, 10, 8, 10, 10, 8, 30])
ws3 = wb.create_sheet("证据缺口清单")
GAP_ADVICE = {"未收到货": "补充承运商完整物流轨迹与签收凭证", "物流延误": "补充承运商轨迹节点与签收时间",
              "包裹破损": "补充清晰破损照片或装箱照片", "发错漏发": "补充仓储拣货/实发记录",
              "退款未到账": "补充平台退款单状态", "质量问题": "补充批次检测报告或清晰问题照片",
              "描述不符": "补充该SKU实测参数/检测报告"}
gap_rows = [[r_["cid"], r_["ono"], r_["ctype"], r_["ctext"], r_["evidence"],
             GAP_ADVICE[r_["ctype"]]] for r_ in results if r_["verdict"] == "证据不足"]
put_table(ws3, 1, ["工单ID", "订单号", "诉求类型", "客户陈述", "缺失证据", "建议补充材料"],
          gap_rows, widths=[9, 20, 10, 44, 30, 34])
ws4 = wb.create_sheet("矛盾与争议清单")
disp_rows = []
for cid in dispute_ids:
    c = next(x for x in C if x["cid"] == cid)
    agg = comp_agg[cid]
    why = []
    if "证据不足" in agg["verdicts"]:
        why.append("含证据不足诉求点")
    if is_sign_dispute(c):
        why.append("签收凭证与客户否认/坚称未收到并存")
    disp_rows.append([cid, CH[c["ch"]][0], c["ono"], "；".join(why), agg["overall"],
                      "证据链不完整，提交人工复核后再定处理方案"])
put_table(ws4, 1, ["工单ID", "渠道", "订单号", "争议点", "整体结论", "处理建议"],
          disp_rows, widths=[9, 14, 20, 34, 10, 36])
ws5 = wb.create_sheet("核验指标汇总")
N, M = len(C), len(results)
cv, ov = summary["claim_verdict"], summary["overall_verdict"]
met_rows = [
    ["工单总数", N, "—", "附件02工单主表行数"],
    ["诉求点总数", M, "—", "附件02诉求点明细行数"],
    ["诉求点-属实", cv.get("属实", 0), f"{cv.get('属实', 0)}/{M}", "属实诉求点数/全部诉求点数"],
    ["诉求点-部分属实", cv.get("部分属实", 0), f"{cv.get('部分属实', 0)}/{M}", "部分属实诉求点数/全部诉求点数"],
    ["诉求点-不属实", cv.get("不属实", 0), f"{cv.get('不属实', 0)}/{M}", "不属实诉求点数/全部诉求点数"],
    ["诉求点-证据不足", cv.get("证据不足", 0), f"{cv.get('证据不足', 0)}/{M}", "证据不足诉求点数/全部诉求点数"],
    ["核验完成率", f"{(M - cv.get('证据不足', 0))}/{M}",
     f"{(M - cv.get('证据不足', 0)) / M:.1%}", "已得出确定结论的诉求点/全部诉求点"],
    ["工单-整体属实", ov.get("属实", 0), f"{ov.get('属实', 0)}/{N}", "整体属实工单/全部工单"],
    ["工单-整体部分属实", ov.get("部分属实", 0), f"{ov.get('部分属实', 0)}/{N}", "整体部分属实工单/全部工单"],
    ["工单-整体不属实", ov.get("不属实", 0), f"{ov.get('不属实', 0)}/{N}", "整体不属实工单/全部工单"],
    ["工单-整体证据不足", ov.get("证据不足", 0), f"{ov.get('证据不足', 0)}/{N}", "整体证据不足工单/全部工单"],
    ["证据缺口诉求点", cv.get("证据不足", 0), f"{cv.get('证据不足', 0)}/{M}", "进入证据缺口清单的诉求点/全部诉求点"],
    ["争议工单数", len(dispute_ids), f"{len(dispute_ids)}/{N}", "进入争议清单的工单/全部工单"],
    ["高置信度工单", comp_conf_cnt.get("高", 0), f"{comp_conf_cnt.get('高', 0)}/{N}", "高置信度工单/全部工单"],
]
put_table(ws5, 1, ["指标", "数值", "占比(分子/分母)", "口径说明"], met_rows, widths=[20, 12, 16, 44])
wb.save(os.path.join(DEL, "核验结果表.xlsx"))

# ============ 14. stats.json ============
stats = {
    "tid": "7709037500568653611",
    "scene": "棉朵BloomBaby客户体验部2026年3月月度投诉事实核验批次：国内五渠道28张工单55个诉求点，"
             "七类诉求证据链交叉核验+四级判定+工单聚合+置信度+证据缺口+争议识别",
    "brand": BRAND,
    "baseline_ts": BASELINE_TS,
    "ticket_window": "2026-02-20~2026-03-15受理",
    "n_tickets": N,
    "n_claims": M,
    "claim_verdict": dict(claim_verdict),
    "claim_verdict_rate": {k: round(v / M * 100, 1) for k, v in claim_verdict.items()},
    "overall_verdict": dict(overall_verdict),
    "overall_verdict_rate": {k: round(v / N * 100, 1) for k, v in overall_verdict.items()},
    "ctype_verdict": {k: dict(v) for k, v in ctype_verdict.items()},
    "claim_confidence": dict(claim_conf_cnt),
    "ticket_confidence": dict(comp_conf_cnt),
    "gap_claims": [{"cid": r_["cid"], "ono": r_["ono"], "ctype": r_["ctype"],
                    "evidence": r_["evidence"]} for r_ in gap_claims],
    "n_gap_claims": len(gap_claims),
    "dispute_ids": dispute_ids,
    "n_disputes": len(dispute_ids),
    "channel_counts": channel_counts,
    "tier_counts": dict(tier_counts),
    "thresholds": {"delay_tolerance_days": DELAY_TOLERANCE_DAYS,
                   "intransit_gap_days": INTRANSIT_GAP_DAYS,
                   "refund_window_days": REFUND_WINDOW_DAYS},
    "n_orders": N,
    "n_refund_records": sum(1 for c in C if c["refund"] not in (None, "缺失")),
    "n_batch_tests": sum(1 for c in C if c["batch"] is not None),
    "n_spec_params": len({(parse_items(c["items_ord"])[0][0], p[0])
                          for c in C for p in c["specs"]}),
    "boundary_cases": {
        "延误恰3天": [c["cid"] for c in C for r in results
                      if r["cid"] == c["cid"] and r["ctype"] == "物流延误"
                      and c["signed"] and days_late(c["promised"], c["signed"]) == 3],
        "延误恰4天": [c["cid"] for c in C for r in results
                      if r["cid"] == c["cid"] and r["ctype"] == "物流延误"
                      and c["signed"] and days_late(c["promised"], c["signed"]) == 4],
        "在途恰6天": [c["cid"] for c in C if c["signed"] is None and c["promised"]
                      and (TODAY - d(c["promised"])).days == INTRANSIT_GAP_DAYS],
        "在途超6天": [c["cid"] for c in C if c["signed"] is None and c["promised"]
                      and (TODAY - d(c["promised"])).days > INTRANSIT_GAP_DAYS],
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=1)

print("--- boundary ---")
print(json.dumps(stats["boundary_cases"], ensure_ascii=False))
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
