#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446131175209 核验商品原产地信息（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby年货节东南亚站首批出口备货，12个SKU经RCEP通道发往越南/泰国/马来西亚。
# 核验基准日2025-12-10，计划装运日2025-12-18，年货节首发窗口2026-01-10。
# 核验依据附件01 ORIG-01~10：核验范围/原产标准WO/RVC≥40%公式/累积规则/微小加工/直接运输/
# 证明文件五项核验/四级结论/处置口径。
# 自包含：商品/BOM/文件台账/物流税率全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE = '2025-12-10'        # 核验基准日
SHIP = '2025-12-18'        # 计划装运日

RCEP = {'中国', '日本', '韩国', '越南', '泰国', '马来西亚', '印度尼西亚', '新加坡', '菲律宾',
        '文莱', '柬埔寨', '老挝', '缅甸', '澳大利亚', '新西兰'}   # 15缔约方

# ============================================================
# 主数据：12 SKU
# (sku, 品名, HS, 出厂价EXW, 数量, 目的国, 目的港, 申报原产地, 申报标准, 成品生产/供应商)
# ============================================================
SKUS = [
 ('OG-01', 'NB-DB03云感纸尿裤', '9619.00', 18.0, 20000, '越南', '胡志明港', '中国', 'WO', '棉朵杭州工厂'),
 ('OG-02', 'FW-80婴儿湿巾', '3401.19', 3.2, 60000, '越南', '胡志明港', '中国', 'WO', '棉朵杭州工厂'),
 ('OG-03', 'BB-1000V2轻便婴儿车', '8715.00', 1280.0, 300, '泰国', '曼谷港', '中国', 'RVC', '宁波优贝车业'),
 ('OG-04', 'FM-02婴儿辅食机', '8509.40', 320.0, 1000, '泰国', '曼谷港', '中国', 'RVC', '宁波优贝电器'),
 ('OG-05', 'BF-150防胀气奶瓶', '3924.10', 45.0, 8000, '马来西亚', '巴生港', '中国', 'RVC', '东莞励勤塑胶'),
 ('OG-06', 'AF-01婴儿安抚巾', '6111.20', 36.0, 10000, '马来西亚', '巴生港', '中国', 'RVC', '杭州云柔纺织'),
 ('OG-07', 'CM-90护脊床垫', '9404.21', 520.0, 400, '越南', '胡志明港', '中国', 'RVC', '嘉兴寝安家居'),
 ('OG-08', 'SW-60感官训练球', '9503.00', 28.0, 15000, '马来西亚', '巴生港', '中国', 'RVC', '东莞励勤塑胶'),
 ('OG-09', 'BS-4床品四件套', '6302.31', 210.0, 2000, '越南', '胡志明港', '中国', 'RVC', '杭州云柔纺织'),
 ('OG-10', 'BF-701玻璃奶瓶（贴标成品）', '7013.42', 88.0, 3000, '泰国', '曼谷港', '中国', 'WO', '杭州保税区贴标仓'),
 ('OG-11', 'CM-50婴儿护臀膏', '3304.99', 26.0, 12000, '越南', '胡志明港', '中国', 'WO', '广州蓓安日化'),
 ('OG-12', 'BS-10竹棉婴儿毯', '6301.30', 96.0, 4000, '马来西亚', '巴生港', '中国', 'WO', '杭州云柔纺织'),
]
assert len(SKUS) == 12

# ============================================================
# 附件03 BOM与物料来源明细
# (sku, 材料/工序, 供应商, 来源国, 价值EXW占比元, 佐证文件)
# VNM = 非RCEP缔约方材料价值；缔约方材料按ORIG-05累积计入原产
# ============================================================
BOM = {
 'OG-01': [('水刺无纺布面层', '宁波蓝湾无纺布', '中国', 7.2, '采购发票INV-NB-2510'),
           ('SAP高分子芯体', '浙江卫星新材料', '中国', 5.4, '采购发票INV-WX-2511'),
           ('绒毛浆', '福建青山纸业', '中国', 3.6, '采购发票INV-QS-2509'),
           ('橡筋+魔术贴', '东莞励勤塑胶', '中国', 1.8, '采购发票INV-LQ-2510')],
 'OG-02': [('水刺无纺布', '杭州恒润纸业', '中国', 1.6, '采购发票INV-HR-2511'),
           ('纯化水+护肤液', '广州美加日化', '中国', 0.9, '采购发票INV-MJ-2510'),
           ('包装膜+盖贴', '东莞励勤塑胶', '中国', 0.7, '采购发票INV-LQ-2511')],
 'OG-03': [('铝合金车架', '山东鲁豫铝业', '中国', 420.0, '采购发票INV-LY-2508'),
           ('座垫布料', '杭州云柔纺织', '中国', 160.0, '采购发票INV-YR-2510'),
           ('塑胶件', '东莞励勤塑胶', '中国', 180.0, '采购发票INV-LQ-2509'),
           ('避震组件', 'Nippon Shock Co.', '日本', 210.0, '日本原产地声明+D-02关联进口单证'),
           ('精密轴承', 'Midwest Bearing Inc.', '美国', 60.0, '进口报关单+原产地发票'),
           ('组装/检验/利润', '宁波优贝车业', '中国', 250.0, '成本核算表')],
 'OG-04': [('驱动电机', 'Bavaria Motor GmbH', '德国', 145.0, '进口报关单+商业发票'),
           ('搅拌杯体', '东莞励勤塑胶', '中国', 60.0, '采购发票INV-LQ-2510'),
           ('刀组', '阳江刀具厂', '中国', 30.0, '采购发票INV-YJ-2510'),
           ('电控板', '深圳联控电子', '中国', 40.0, '采购发票INV-LK-2511'),
           ('组装/检验', '宁波优贝电器', '中国', 45.0, '成本核算表')],
 'OG-05': [('PPSU原料粒', 'Hessen Polymer GmbH', '德国', 20.0, '进口报关单+商业发票'),
           ('硅胶奶嘴', '广州蓓安日化', '中国', 8.0, '采购发票INV-BA-2511'),
           ('防尘盖+旋盖', '东莞励勤塑胶', '中国', 5.0, '采购发票INV-LQ-2511'),
           ('成型/检验', '东莞励勤塑胶', '中国', 12.0, '成本核算表')],
 'OG-06': [('棉坯布', 'Saigon Fabric JSC', '越南', 14.0, 'D-03供应商自主声明（待补佐证）+采购合同'),
           ('精梳棉纱', 'Surat Yarn Pvt Ltd', '印度', 8.0, '进口报关单+原产地发票'),
           ('染色/缝制/检针', '杭州云柔纺织', '中国', 14.0, '成本核算表')],
 'OG-07': [('天然乳胶芯', 'Thai Latex Corp', '泰国', 180.0, 'D-06背对背原产地证明+采购发票'),
           ('椰棕垫层', 'Klang Coco Fibre Sdn Bhd', '马来西亚', 60.0, '原产地声明+采购发票'),
           ('针织外套', '杭州云柔纺织', '中国', 90.0, '采购发票INV-YR-2511'),
           ('绗缝/组装', '嘉兴寝安家居', '中国', 190.0, '成本核算表')],
 'OG-08': [('TPE颗粒', 'US TPE Materials LLC', '美国', 16.0, '进口报关单+商业发票'),
           ('注塑成型', '东莞励勤塑胶', '中国', 8.0, '成本核算表'),
           ('彩卡包装', '东莞励勤塑胶', '中国', 4.0, '成本核算表')],
 'OG-09': [('棉坯布', 'Rajkot Textile Mills', '印度', 138.0, '进口报关单+原产地发票'),
           ('印染加工', '杭州云柔纺织', '中国', 30.0, '成本核算表'),
           ('缝制/检品', '杭州云柔纺织', '中国', 42.0, '成本核算表')],
 'OG-10': [('成品玻璃奶瓶', 'Milano Vetro S.p.A', '意大利', 75.0, '进口报关单+商业发票'),
           ('彩盒', '东莞励勤塑胶', '中国', 6.0, '采购发票INV-LQ-2511'),
           ('贴标/换包装工序', '杭州保税区贴标仓', '中国', 7.0, '加工工单')],
 'OG-11': [('甘油基质', '广州美加日化', '中国', 9.0, '采购发票INV-MJ-2511'),
           ('氧化锌', '湖南锌业', '中国', 6.0, '采购发票INV-HN-2510'),
           ('灌装/乳化', '广州蓓安日化', '中国', 8.0, '成本核算表'),
           ('软管+外盒', '东莞励勤塑胶', '中国', 3.0, '采购发票INV-LQ-2510')],
 'OG-12': [('精梳棉纱', '绍兴恒纺纺织', '中国（声明）', 44.0,
            'D-07产地声明「中国产」与采购发票INV-SUR-2025-1187产地印度矛盾→按发票印度计VNM'),
           ('竹纤维', '四川竹源新材料', '中国', 30.0, '采购发票INV-ZY-2510'),
           ('织造/缝制', '杭州云柔纺织', '中国', 22.0, '成本核算表')],
}

def vnm(sku):
    """非RCEP缔约方材料价值合计；OG-12按真实发票（印度）计"""
    tot = 0.0
    for mat, sup, ctry, val, ev in BOM[sku]:
        real = '印度' if sku == 'OG-12' and mat == '精梳棉纱' else ctry
        if real not in RCEP:
            tot += val
    return tot

def rvc(sku):
    exw = dict((s[0], s[3]) for s in SKUS)[sku]
    return (exw - vnm(sku)) / exw * 100

# 判定逻辑（ORIG-02/04/05/06）
def judge(sku):
    s = dict((x[0], x) for x in SKUS)[sku]
    exw = s[3]
    v = vnm(sku); r = rvc(sku)
    if sku == 'OG-10':
        return dict(std='微小加工（不获原产）', rvc=r, vnm=v, concl='不得申报优惠',
                    basis='ORIG-06：进口成品仅贴标+换彩盒包装属微小加工，不赋予中国原产；意大利非缔约方；D-08证书无效')
    if v == 0:
        if sku == 'OG-11':
            return dict(std='WO', rvc=100.0, vnm=0.0, concl='有条件确认',
                        basis='ORIG-02完全获得成立；但ORIG-07直接运输不满足（香港中转拆柜无证明）→补证后享受')
        return dict(std='WO' if sku != 'OG-07' else '累积视同原产（RVC=100%）', rvc=100.0, vnm=0.0,
                    concl='原产确认', basis='ORIG-02/05：材料全部中国+RCEP缔约方原产')
    if sku == 'OG-12':
        return dict(std='RVC', rvc=r, vnm=v, concl='有条件确认',
                    basis='D-07声明造假不予采信→按真实BOM重算RVC=54.2%≥40%→更正申报要素WO→RVC并重签声明后享受')
    if r >= 40.0:
        return dict(std='RVC', rvc=r, vnm=v, concl='原产确认',
                    basis='ORIG-04：RVC=%.1f%%≥40%%' % r)
    return dict(std='RVC', rvc=r, vnm=v, concl='不享受协定税率',
                basis='ORIG-04：RVC=%.1f%%<40%%→按MFN税率申报' % r)

J = {s[0]: judge(s[0]) for s in SKUS}
CONCL_ORDER = ['原产确认', '有条件确认', '不享受协定税率', '不得申报优惠']

# ============================================================
# 附件04 产地证明文件台账（8份）
# (did, 类型, 签发机构, 编号, 签发日, 有效期至, 关联SKU, 货描, 签章核验, 佐证齐备, 核验结论, 处置/影响)
# ============================================================
DOCS = [
 ('D-01', '一般原产地证书（C/O）', '中国贸促会CCPIT', 'CO-CCPIT-2025-118234', '2025-11-20', '2026-11-19',
  'OG-01/OG-02', '婴儿纸尿裤/婴儿湿巾（中国产）', '通过', '齐备（发票+装箱单）',
  '有效', '签证机构在授权名录；有效期12个月内；货描一致——采信'),
 ('D-02', 'RCEP原产地声明（经核准出口商）', '棉朵BloomBaby（经核准出口商CN-AEO-2024-0089）', 'RCEP-DCL-2025-0417', '2025-11-25', '2026-11-24',
  'OG-03/OG-04/OG-05', '婴儿车/辅食机/奶瓶（中国原产，累积规则适用）', '通过', '齐备（BOM+材料发票）',
  '有效', '经核准出口商声明权限有效；累积声明口径正确——采信'),
 ('D-03', '供应商产地自主声明', 'Saigon Fabric JSC（越南）', 'DCL-SF-2025-0096', '2025-11-08', '—',
  'OG-06（越南坯布）', '越南原产棉坯布', '—', '缺BOM与采购发票佐证',
  '待补证', '补BOM+采购发票佐证后采信（限2025-12-15）；越南坯布累积资格暂以采购合同+付款凭证支撑，判定结论不变'),
 ('D-04', '一般原产地证书（C/O）', '泰国商会', 'CO-THA-2024-098812', '2024-12-05', '2025-12-05',
  'OG-07（泰国乳胶补充批次存档）', '泰国原产天然乳胶', '通过', '齐备',
  '待补证', '核验基准日2025-12-10已过期5天→换发存档（限2025-12-16）；泰国原产事实由D-06背对背证明+采购发票支撑，OG-07结论不受影响'),
 ('D-05', '一般原产地证书（C/O）', '中国贸促会CCPIT', 'CO-CCPIT-2025-102376', '2025-10-15', '2026-10-14',
  'OG-12', '「100%棉制婴儿毯」与实际竹棉混纺毯货描不符', '通过', '齐备',
  '待补证', '货描不一致→更正重签（限2025-12-16，与OG-12申报要素更正联动）'),
 ('D-06', '背对背原产地证明', '越南海关', 'BTB-VN-2025-03321', '2025-11-02', '2026-05-01',
  'OG-07（泰国乳胶经越南中转链）', '泰国原产乳胶（背对背证明，中转未再加工）', '通过', '齐备（原泰国RCEP证书+中转单证）',
  '有效', '背对背证明链完整，中转未拆封未再加工——采信'),
 ('D-07', '供应商产地自主声明', '绍兴恒纺纺织', 'DCL-HF-2025-0118', '2025-10-28', '—',
  'OG-12（精梳棉纱）', '声明「中国产精梳棉纱」；采购发票INV-SUR-2025-1187记载产地印度',
  '不通过', '无BOM佐证且与发票矛盾',
  '无效', '声明与发票穿透比对矛盾=造假，不予采信；绍兴恒纺列入供应商观察名单并启动合规调查（限2025-12-12）'),
 ('D-08', '原产地证书（C/O）', '华东联合进出口商会', 'CO-HD-2025-07655', '2025-11-15', '2026-11-14',
  'OG-10（中国原产申报用）', '「玻璃奶瓶（中国产）」', '—', '签发机构不在授权签证机构名录',
  '待补证（自始无效）', '无权机构签发证书自始无效，不得随附申报；且OG-10系微小加工不获中国原产，应改按意大利原产申报或撤出本批'),
]
assert len(DOCS) == 8
DOC_CONCL = {'有效': 3, '待补证': 4, '无效': 1}

# ============================================================
# 附件05 物流运输与税率
# (sku, 起运港, 中转港, 是否拆柜, 运输单据, 直运满足, MFN%, RCEP%)
# ============================================================
SHIP_LOG = {
 'OG-01': ('宁波港', '—（直航胡志明）', '否', '全程海运提单', True, 15.0, 5.0),
 'OG-02': ('宁波港', '—（直航胡志明）', '否', '全程海运提单', True, 12.0, 4.0),
 'OG-03': ('宁波港', '—（直航曼谷）', '否', '全程海运提单', True, 20.0, 0.0),
 'OG-04': ('宁波港', '—（直航曼谷）', '否', '全程海运提单', True, 20.0, 5.0),
 'OG-05': ('宁波港', '—（直航巴生港）', '否', '全程海运提单', True, 15.0, 5.0),
 'OG-06': ('宁波港', '—（直航巴生港）', '否', '全程海运提单', True, 15.0, 5.0),
 'OG-07': ('宁波港', '—（直航胡志明）', '否', '全程海运提单', True, 20.0, 8.0),
 'OG-08': ('宁波港', '—（直航巴生港）', '否', '全程海运提单', True, 10.0, 0.0),
 'OG-09': ('宁波港', '—（直航胡志明）', '否', '全程海运提单', True, 15.0, 5.0),
 'OG-10': ('上海港', '—（直航曼谷）', '否', '全程海运提单', True, 18.0, 6.0),
 'OG-11': ('蛇口港', '香港（非缔约方中转）', '是（拆柜拼柜）', '分段提单，无未再加工证明/联运提单',
           False, 12.0, 4.0),
 'OG-12': ('宁波港', '—（直航巴生港）', '否', '全程海运提单', True, 15.0, 5.0),
}

# ============ 汇总计算 ============
def fob(sku):
    s = dict((x[0], x) for x in SKUS)[sku]
    return s[3] * s[4]

FOB = {s[0]: fob(s[0]) for s in SKUS}
TOTAL_FOB = sum(FOB.values())
ELIGIBLE = [k for k in J if J[k]['concl'] in ('原产确认', '有条件确认')]
INELIG = [k for k in J if J[k]['concl'] in ('不享受协定税率', '不得申报优惠')]
ELIG_FOB = sum(FOB[k] for k in ELIGIBLE)
INELIG_FOB = sum(FOB[k] for k in INELIG)
SAVE = {k: FOB[k] * (SHIP_LOG[k][5] - SHIP_LOG[k][6]) / 100 for k in ELIGIBLE}
SAVE_TOT = sum(SAVE.values())
DUTY_DELTA = {k: FOB[k] * (SHIP_LOG[k][5] - SHIP_LOG[k][6]) / 100 for k in INELIG}
DUTY_DELTA_TOT = sum(DUTY_DELTA.values())

print('FOB合计=%s | 享受资格=%s | 不享受=%s' % (TOTAL_FOB, ELIG_FOB, INELIG_FOB))
for k in sorted(J, key=lambda x: x):
    print('%s %s VNM=%.1f RVC=%.1f%% → %s | 节税/多缴=%.0f' % (
        k, J[k]['std'], J[k]['vnm'], J[k]['rvc'], J[k]['concl'],
        SAVE.get(k, -DUTY_DELTA.get(k, 0))))
print('节税合计=%.0f | 不享受多缴=%.0f' % (SAVE_TOT, DUTY_DELTA_TOT))

# ============================================================
# 附件01 原产地核验规则 ORIG-01~10
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
write_title(ws, '棉朵BloomBaby · 附件01 商品原产地核验规则（ORIG-01~10，RCEP东南亚线版，核验基准日%s）' % BASE, 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['ORIG-01', '核验范围', '本批=附件02清单12个SKU（OG-01~12）×附件04产地证明文件8份；目的国越南/泰国/马来西亚均为RCEP缔约方；核验基准日%s，装运日%s' % (BASE, SHIP), '全量核验，不得抽样'],
 ['ORIG-02', '完全获得（WO）', '全部原产于中国的材料且在中国完成全部实质性工序→WO；任一进口材料（含缔约方）则不适用WO，转入RVC/CTC判定', 'WO件按原产地证书或声明申报'],
 ['ORIG-03', '原产材料范围与累积规则', 'RCEP缔约方原产材料（东盟10国+中国/日本/韩国/澳大利亚/新西兰，共15方）可累积计入原产材料；非缔约方材料（如德国/美国/意大利/印度）计入非原产材料价值VNM', '缔约方材料不计VNM'],
 ['ORIG-04', '区域价值成分（RVC≥40%）', 'RVC=（出厂价EXW-非缔约方材料价值VNM）÷出厂价×100%；RVC≥40%（含40.0%）满足原产标准；本批纺织品/家居品类PSR指定RVC标准时须满足RVC≥40%，不得以品目改变替代', '逐SKU计算并保留1位小数'],
 ['ORIG-05', '累积规则适用', '缔约方原产材料视为原产（日本避震组件/泰国乳胶/马来西亚椰棕/越南坯布计入原产）；累积须以该材料的缔约方原产地证明或进口环节单证为佐证', '无佐证的缔约方材料列待补证'],
 ['ORIG-06', '微小加工排除', '仅贴标/刷唛/换包装/简单组装/分拣/稀释/装瓶等微小加工不赋予原产地；进口成品经微小加工后出口仍按原产国计', '命中清单者不得申报中国原产'],
 ['ORIG-07', '直接运输', '货物由缔约方直接运至目的缔约方；经非缔约方（如香港）中转须同时满足①未拆封②未再加工③持中转地海关未再加工证明或全程联运提单；不满足→优惠资格待补证（补证明或改直航后享受）', '逐SKU核验运输路径与单据'],
 ['ORIG-08', '证明文件五项核验', '①签发机构须在授权签证机构名录（中国贸促会CCPIT/中国海关/经核准出口商/缔约方有权机构/中转地海关背对背证明）；②有效期=签发日起12个月内（核验基准日须未过期）；③货描与商品一致；④签章核验通过；⑤供应商自主声明须附BOM+采购发票佐证且与发票穿透比对一致，矛盾=造假不予采信', '结论：有效/待补证/无效'],
 ['ORIG-09', '四级结论分级', 'A原产确认（可按RCEP协定税率申报）/B有条件确认（补证或更正要素后享受）/C不享受协定税率（可出口但按MFN申报）/D不得申报优惠（原产资格不成立或证书无效，须改申报或撤出）', '逐SKU输出结论+依据'],
 ['ORIG-10', '处置与复核', '待补证件列明补证内容与时限（装运日前闭环）；造假声明供应商列入观察名单并启动合规调查；申报要素更正与证书重签联动', '复核清单≥6项'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 22, 96, 30]); wrap_all(ws, 4)

ws2 = wb.create_sheet('四级结论与微小加工清单')
ws2.append(['结论级别', '定义', '申报处置']); style_header(ws2, 1, 3)
for a, b, c in [
 ['A 原产确认', '原产资格成立且运输/证明文件条件满足', '按RCEP协定税率申报，附有效C/O或经核准出口商声明'],
 ['B 有条件确认', '原产资格成立但运输证明/文件佐证/申报要素需补正', '补证或更正完成后按协定税率申报'],
 ['C 不享受协定税率', '原产标准不满足（如RVC<40%）', '可出口但按目的国MFN税率申报，报关单标注不享受协定'],
 ['D 不得申报优惠', '原产资格不成立（微小加工）或证明文件无效/造假', '不得按中国原产申报优惠；改按真实原产国申报或撤出本批'],
]:
    ws2.append([a, b, c])
autowidth(ws2, [16, 52, 60]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('授权签证机构名录')
ws3.append(['机构类型', '具体机构', '可签发文件']); style_header(ws3, 1, 3)
for a, b, c in [
 ['中国签证机构', '中国贸促会CCPIT / 中国海关', '一般原产地证书C/O、RCEP原产地证书'],
 ['经核准出口商', '海关核准的经核准出口商（如棉朵CN-AEO-2024-0089）', 'RCEP原产地声明'],
 ['缔约方有权机构', '出口缔约方海关/商会（如泰国商会、越南海关）', '缔约方原产地证书'],
 ['中转地证明', '中转缔约方海关', '背对背原产地证明/未再加工证明'],
 ['非授权（示例）', '未经备案的商会/行业协会（如“华东联合进出口商会”）', '其签发证书自始无效'],
]:
    ws3.append([a, b, c])
autowidth(ws3, [18, 52, 52]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_原产地核验规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 待核验商品清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待核验商品清单'
write_title(ws, '棉朵BloomBaby · 附件02 待核验商品清单（12 SKU，年货节东南亚首批，装运日%s）' % SHIP, 10)
ws.append([])
hdr = ['SKU', '品名', 'HS编码', '出厂价EXW(元)', '本批数量', '申报货值(元)', '目的国', '目的港', '申报原产地', '申报标准/供应商']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    ws.append([sku, name, hs, exw, qty, exw * qty, ctry, port, org, '%s / %s' % (std, sup)])
autowidth(ws, [8, 26, 10, 13, 10, 13, 9, 10, 11, 34]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('清单口径', '本表为年货节东南亚站首批出口备货12个SKU（OG-01~12）；申报货值=出厂价EXW×本批数量，合计3,984,000元'),
 ('申报口径', '申报原产地与申报标准为出口单证预填口径：OG-10供应商建议按WO申报、OG-12依据D-07声明按WO申报，均待核验'),
 ('PSR口径', '本批纺织/家居品类（6301/6302/6111）原产标准按附件01 ORIG-04指定RVC≥40%；其余品类以WO或RVC判定'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_待核验商品清单.xlsx')); print('att02 done')

# ============================================================
# 附件03 BOM与物料来源明细
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'BOM与VNM明细'
write_title(ws, '棉朵BloomBaby · 附件03 BOM与物料来源明细（材料级国别/价值/佐证，RCEP成员属性决定VNM归集）', 8)
ws.append([])
hdr = ['SKU', '材料/工序', '供应商', '来源国', '价值(元)', 'RCEP缔约方', '计入VNM', '佐证文件']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    for i, (mat, msup, mcc, val, ev) in enumerate(BOM[sku]):
        real = '印度' if sku == 'OG-12' and mat == '精梳棉纱' else mcc
        member = '是' if real in RCEP else '否'
        ws.append([sku if i == 0 else '', mat, msup, mcc, val, member,
                   '否' if member == '是' else '是（VNM=%.1f）' % val, ev])
autowidth(ws, [8, 20, 26, 12, 10, 11, 18, 56]); wrap_all(ws, 4)

ws2 = wb.create_sheet('VNM归集与RVC计算')
write_title(ws2, '附件03 VNM归集与RVC计算表（RVC=（出厂价-VNM）/出厂价，缔约方材料按累积不计VNM）', 7)
ws2.append([])
hdr2 = ['SKU', '出厂价EXW(元)', 'VNM非缔约方材料(元)', '缔约方材料(元)', 'RVC(%)', '原产标准', '说明']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    v = vnm(sku)
    cum = exw - v
    ws2.append([sku, exw, v, cum, round(rvc(sku), 1), J[sku]['std'],
                J[sku]['basis'] if sku in ('OG-10', 'OG-11', 'OG-12') else ''])
autowidth(ws2, [8, 14, 20, 16, 10, 22, 70]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('VNM口径', 'VNM=非RCEP缔约方材料价值合计（德国/美国/意大利/印度等）；中国+RCEP缔约方材料按ORIG-05累积计入原产不计VNM'),
 ('OG-12口径', '绍兴恒纺精梳棉纱声明「中国产」，采购发票INV-SUR-2025-1187记载产地印度→按发票真实产地印度计VNM=44.0'),
 ('OG-10口径', '意大利成品奶瓶75.0元计VNM；贴标/换包装7.0元为中国境内微小加工工序成本，不赋予原产'),
 ('佐证口径', '缔约方材料须以缔约方原产地证明或进口单证佐证（D-06背对背证明/D-03声明待补）；无佐证项列待补证'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_BOM与物料来源明细.xlsx')); print('att03 done')

# ============================================================
# 附件04 产地证明文件台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '证明文件台账'
write_title(ws, '棉朵BloomBaby · 附件04 产地证明文件台账（8份，核验基准日%s，按ORIG-08五项核验）' % BASE, 11)
ws.append([])
hdr = ['文件号', '文件类型', '签发机构', '文件编号', '签发日', '有效期至', '关联SKU', '货物描述/声明内容', '签章核验', '佐证齐备性', '核验备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for did, typ, org, no, iss, exp, sku, desc, seal, ev, concl, act in DOCS:
    ws.append([did, typ, org, no, iss, exp, sku, desc, seal, ev,
               '%s → %s' % (concl, act)])
autowidth(ws, [7, 22, 30, 20, 11, 11, 22, 42, 8, 24, 64]); wrap_all(ws, 4)

ws2 = wb.create_sheet('五项核验明细')
write_title(ws2, '附件04 五项核验明细（①签发机构权限 ②有效期12个月 ③货描一致 ④签章 ⑤佐证齐备/发票穿透）', 7)
ws2.append([])
hdr2 = ['文件号', '①机构权限', '②有效期（基准日%s未过期）' % BASE, '③货描一致', '④签章', '⑤佐证齐备/穿透比对', '核验结论']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
FIVE = {
 'D-01': ['有权（CCPIT）', '通过（至2026-11-19）', '一致', '通过', '齐备', '有效'],
 'D-02': ['有权（经核准出口商）', '通过（至2026-11-24）', '一致', '通过', '齐备', '有效'],
 'D-03': ['供应商自主声明', '—（声明类）', '一致', '—', '缺BOM+发票佐证', '待补证'],
 'D-04': ['有权（泰国商会）', '不通过（2025-12-05已过期5天）', '一致', '通过', '齐备', '待补证（换发）'],
 'D-05': ['有权（CCPIT）', '通过（至2026-10-14）', '不一致（棉毯vs竹棉混纺）', '通过', '齐备', '待补证（更正重签）'],
 'D-06': ['有权（越南海关）', '通过（至2026-05-01）', '一致', '通过', '齐备', '有效'],
 'D-07': ['供应商自主声明', '—（声明类）', '声明中国产vs发票印度→矛盾', '不通过', '无BOM且穿透比对矛盾', '无效（造假）'],
 'D-08': ['无权（不在授权名录）', '—', '—', '—', '机构无权签发', '待补证（自始无效）'],
}
for did, *_ in DOCS:
    ws2.append([did] + FIVE[did])
autowidth(ws2, [7, 20, 30, 28, 8, 28, 18]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('有效期口径', '证书有效期=签发日起12个月；核验基准日2025-12-10：D-04签发2024-12-05→2025-12-05到期已过期5天'),
 ('穿透比对口径', '供应商自主声明须与采购发票/BOM穿透比对：D-07声明「中国产」与发票INV-SUR-2025-1187「印度」矛盾→造假不予采信'),
 ('佐证替代口径', 'D-04过期为存档件：泰国原产事实已由D-06背对背证明+采购发票支撑，OG-07判定不受影响；D-03佐证缺失暂以采购合同+付款凭证支撑，OG-06判定不变'),
 ('机构口径', '授权签证机构名录见附件01：D-08「华东联合进出口商会」不在名录→证书自始无效'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_产地证明文件台账.xlsx')); print('att04 done')

# ============================================================
# 附件05 物流运输与税率表
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '运输路径与税率'
write_title(ws, '棉朵BloomBaby · 附件05 物流运输与目的国税率表（装运日%s，ORIG-07直接运输核验输入）' % SHIP, 9)
ws.append([])
hdr = ['SKU', '起运港', '中转港', '是否拆柜', '运输单据', '直接运输满足', '目的国MFN税率(%)', 'RCEP协定税率(%)', '税差(pt)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    op, transit, brk, doc, ok, mfn, r = SHIP_LOG[sku]
    ws.append([sku, op, transit, brk, doc, '满足' if ok else '不满足（待补证）',
               mfn, r, round(mfn - r, 1)])
autowidth(ws, [8, 10, 20, 13, 34, 16, 15, 15, 9]); wrap_all(ws, 4)

ws2 = wb.create_sheet('业务节点与口径')
ws2.append(['项目', '内容', '说明']); style_header(ws2, 1, 3)
for a, b, c in [
 ['核验基准日', BASE + '（周三）', 'T日；有效期判定/补证时限起算日'],
 ['计划装运日', SHIP, '全部补证/更正须在装运日前闭环'],
 ['首发窗口', '2026-01-10起（年货节）', '东南亚站首发销售窗口'],
 ['直接运输口径', '直航→满足；经非缔约方中转须未拆封+未再加工证明或全程联运提单', '香港=非缔约方中转地；OG-11拆柜拼柜且无证明→不满足'],
 ['税率口径', 'MFN税率/RCEP协定税率为目的国税则口径（越南/泰国/马来西亚）', '节税=申报货值×（MFN-RCEP）'],
 ['货值口径', '申报货值=出厂价EXW×数量，合计3,984,000元', '本批FOB申报口径'],
]:
    ws2.append([a, b, c])
autowidth(ws2, [14, 66, 56]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_物流运输与税率表.xlsx')); print('att05 done')

# ============================================================
# deliverable《商品原产地核验报告.xlsx》（7 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验总览'
write_title(ws, '棉朵BloomBaby · 商品原产地核验报告 · 核验总览（核验基准日%s · 装运日%s）' % (BASE, SHIP), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
concl_count = {c: sum(1 for k in J if J[k]['concl'] == c) for c in CONCL_ORDER}
for a, b, c, d in [
 ['待核验对象', '12个SKU + 8份产地证明文件', '附件02/04，ORIG-01', '年货节东南亚首批'],
 ['SKU结论分布', '原产确认8 / 有条件确认2 / 不享受协定税率1 / 不得申报优惠1', 'ORIG-09四级', 'OG-09 RVC=34.3%%；OG-10微小加工'],
 ['证明文件核验', '有效3 / 待补证4 / 无效1（D-07造假）', 'ORIG-08五项核验', '绍兴恒纺列入观察名单'],
 ['直接运输核验', '满足11 / 不满足1', 'ORIG-07', 'OG-11香港中转拆柜无证明→补证'],
 ['享受资格货值', '3,300,000元（确认8+有条件2补证后）', '申报货值口径附件05', '占总货值3,984,000的82.8%'],
 ['关税影响', '节税378,480元；不享受货值684,000元按MFN多缴73,680元', '附件05税率', '节税=货值×（MFN-RCEP）'],
 ['核验结论', '10个SKU可按/补证后按RCEP协定税率申报；1个按MFN；1个不得申报中国原产优惠', 'ORIG-09/10', '8项处置2025-12-18前闭环'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 62, 26, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('SKU原产资格判定')
write_title(ws, '报告 · SKU原产资格判定（12个，ORIG-02/04/05/06/07/09）', 11)
ws.append([])
hdr = ['SKU', '品名', '出厂价EXW(元)', 'VNM(元)', 'RVC(%)', '原产标准', '四级结论', '判定依据', '申报建议', '目的国', '申报货值(元)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ADVICE = {
 'OG-09': '按MFN税率申报，报关单标注不享受协定',
 'OG-10': '不得按中国原产申报；改按意大利原产申报或撤出本批',
 'OG-11': '补中转地未再加工证明或改直航后按协定税率申报',
 'OG-12': '申报要素WO→RVC更正+D-05重签声明后按协定税率申报',
}
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    j = J[sku]
    ws.append([sku, name, exw, j['vnm'], round(j['rvc'], 1), j['std'], j['concl'], j['basis'],
               ADVICE.get(sku, '按RCEP协定税率申报'), ctry, FOB[sku]])
autowidth(ws, [8, 24, 14, 10, 9, 24, 15, 62, 44, 9, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('BOM与VNM明细')
write_title(ws, '报告 · BOM与VNM归集明细（缔约方材料按累积计入原产，非缔约方材料计VNM）', 8)
ws.append([])
hdr = ['SKU', '材料/工序', '供应商', '来源国', '价值(元)', '缔约方属性', 'VNM归集', '判定要点']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    for i, (mat, msup, mcc, val, ev) in enumerate(BOM[sku]):
        real = '印度' if sku == 'OG-12' and mat == '精梳棉纱' else mcc
        member = real in RCEP
        note = {'OG-10': '微小加工不获原产' if mat == '贴标/换包装工序' else '',
                'OG-12': '声明中国产与发票印度矛盾→按发票计VNM' if mat == '精梳棉纱' else '',
               }.get(sku, '')
        ws.append([sku if i == 0 else '', mat, msup,
                   '%s%s' % (mcc, '（实印度）' if real != mcc else ''), val,
                   '缔约方' if member else '非缔约方', '计入原产' if member else '计入VNM', note])
autowidth(ws, [8, 20, 26, 16, 10, 11, 12, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('证明文件核验')
write_title(ws, '报告 · 产地证明文件核验（8份：有效3/待补证4/无效1，ORIG-08）', 8)
ws.append([])
hdr = ['文件号', '类型', '签发机构', '编号', '关联SKU', '五项核验结果', '结论', '处置与时限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for did, typ, org, no, iss, exp, sku, desc, seal, ev, concl, act in DOCS:
    ws.append([did, typ, org, no, sku, '；'.join(FIVE[did][:5]), concl, act])
autowidth(ws, [7, 24, 30, 20, 20, 62, 14, 64]); wrap_all(ws, 4)

ws = wb.create_sheet('直接运输核验')
write_title(ws, '报告 · 直接运输核验（12个SKU，ORIG-07；满足11/不满足1）', 7)
ws.append([])
hdr = ['SKU', '起运港', '中转港', '是否拆柜', '运输单据', '判定', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    op, transit, brk, doc, ok, mfn, r = SHIP_LOG[sku]
    ws.append([sku, op, transit, brk, doc, '满足' if ok else '不满足',
               '—' if ok else '补中转地海关未再加工证明或改直航（限2025-12-15）'])
autowidth(ws, [8, 10, 20, 13, 34, 10, 50]); wrap_all(ws, 4)

ws = wb.create_sheet('关税影响测算')
write_title(ws, '报告 · 关税影响测算（享受货值3,300,000元节税378,480元；不享受684,000元多缴73,680元）', 8)
ws.append([])
hdr = ['SKU', '申报货值(元)', '资格结论', 'MFN税率(%)', 'RCEP税率(%)', 'MFN税额(元)', 'RCEP税额(元)', '节税/多缴(元)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, name, hs, exw, qty, ctry, port, org, std, sup in SKUS:
    op, transit, brk, doc, ok, mfn, r = SHIP_LOG[sku]
    mfn_tax = FOB[sku] * mfn / 100
    r_tax = FOB[sku] * r / 100
    delta = SAVE.get(sku)
    note = '节税 %.0f（补证后）' % delta if sku in ('OG-11', 'OG-12') else (
           '节税 %.0f' % delta if delta is not None else '多缴 %.0f' % DUTY_DELTA[sku])
    ws.append([sku, FOB[sku], J[sku]['concl'], mfn, r, mfn_tax, r_tax, note])
ws.append([])
ws.append(['合计', TOTAL_FOB, '', '', '', '', '',
           '享受资格货值3,300,000；节税378,480；不享受货值684,000多缴73,680'])
autowidth(ws, [8, 14, 15, 12, 12, 13, 13, 56]); wrap_all(ws, 4)

ws = wb.create_sheet('处置与口径说明')
write_title(ws, '报告 · 处置与复核清单（8项，装运日%s前闭环）+ 口径说明' % SHIP, 4)
ws.append([])
ws.append(['序号', '处置项', '责任方/依据', '时限']); style_header(ws, ws.max_row, 4)
ACTIONS = [
 ('1', 'D-03补BOM+采购发票佐证（Saigon Fabric越南坯布声明）', '供应商+采购部 / ORIG-08⑤', '2025-12-15'),
 ('2', 'D-04泰国商会C/O换发存档', '采购部 / ORIG-08②', '2025-12-16'),
 ('3', 'D-05货描更正重签+OG-12申报要素WO→RVC更正（联动）', '关务+贸促会 / ORIG-08③', '2025-12-16'),
 ('4', 'D-07绍兴恒纺声明造假→供应商观察名单+合规调查', '法务+采购 / ORIG-08⑤', '2025-12-12'),
 ('5', 'OG-11补中转地海关未再加工证明或改直航', '物流部 / ORIG-07', '2025-12-15'),
 ('6', 'OG-09按MFN申报并在报关单标注不享受协定', '关务 / ORIG-04/09', '装运前'),
 ('7', 'OG-10撤出本批或改按意大利原产申报', '关务+采购 / ORIG-06/09', '2025-12-15'),
 ('8', 'D-08无权机构证书作废留档不得随附申报', '关务 / ORIG-08①', '即日'),
]
for a in ACTIONS:
    ws.append(list(a))
ws.append([])
ws.append(['说明项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('核验口径', '基准日%s；原产标准WO/RVC≥40%%（含等号）；累积范围=中国+RCEP14缔约方；VNM仅计非缔约方材料' % BASE),
 ('资格口径', '四级结论=原产确认/有条件确认/不享受协定税率/不得申报优惠（ORIG-09）'),
 ('测算口径', '节税=申报货值×（MFN-RCEP）；有条件确认2项按补证完成后享受计入享受资格货值'),
 ('数据来源', '全部数字可由附件01~05按ORIG-01~10独立复算'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [7, 62, 40, 14]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '商品原产地核验报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE, ship_date=SHIP,
    sku_n=len(SKUS), doc_n=len(DOCS),
    concl={c: dict(n=concl_count[c], skus=[k for k in J if J[k]['concl'] == c]) for c in CONCL_ORDER},
    rvc={k: round(J[k]['rvc'], 1) for k in J},
    vnm={k: J[k]['vnm'] for k in J},
    fob={k: FOB[k] for k in FOB}, total_fob=TOTAL_FOB,
    eligible_fob=ELIG_FOB, ineligible_fob=INELIG_FOB,
    save=SAVE, save_total=SAVE_TOT,
    duty_delta=DUTY_DELTA, duty_delta_total=DUTY_DELTA_TOT,
    doc_concl=DOC_CONCL,
    transport=dict(ok=sum(1 for v in SHIP_LOG.values() if v[4]), ng=[k for k, v in SHIP_LOG.items() if not v[4]]),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
