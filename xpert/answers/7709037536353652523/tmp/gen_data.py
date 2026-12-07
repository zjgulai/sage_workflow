#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037536353652523 制定目标市场进入方案（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，拟以斋月销售窗口为锚点进入中东GCC市场（沙特/阿联酋首站）。
# 方案=窗口节奏（R0=2026-02-18斋月首日，±2天观月弹性）+清真认证准入倒排（halal/SABER/G-mark三线）
# +渠道排期（Amazon双站/Noon/Mumzworld/独立站/TikTok Shop）+物流截仓与铺货测算。
# 与同s3姊妹题差异化：T6=墨西哥三年进入路线图（渠道模式演进+本土仓+定价阶梯，多年期战略）；
# 本题=单一斋月窗口执行方案（窗口倒排节奏+清真认证门槛+渠道大促排期，窗口内可执行）。
# 自包含：货盘主数据/窗口规则/认证矩阵/渠道日历/物流计划全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
MARKET = '中东GCC市场（首站：沙特阿拉伯+阿联酋）'
PLAN = '中东GCC斋月窗口市场进入方案'

def D(s):
    return dt.date.fromisoformat(s)

# ============ 时间锚点（附件02 WR-01） ============
T0 = D('2025-11-10')        # 方案基准日（第0里程碑）
R0 = D('2026-02-18')        # 斋月首日（暂按天文推算1447H，±2天以沙特观月公告为准）
EID = D('2026-03-20')       # 开斋节 Eid al-Fitr（=R+30）
CERT_DEADLINE = D('2026-01-07')  # 出证齐备截止=海运截仓日（WR-03放舱前提，R-42）
SEA_SAIL = D('2026-01-07')       # 截仓发运
SEA_TRANSIT_D = 22               # 深圳蛇口→Jebel Ali航程
PORT_ARRIVAL = SEA_SAIL + dt.timedelta(days=SEA_TRANSIT_D)   # 2026-01-29
INBOUND_D = 11                   # 到港→清关5d+预约送仓6d
INBOUND_READY = PORT_ARRIVAL + dt.timedelta(days=INBOUND_D)  # 2026-02-09=R-9
AIR_CUTOFF = D('2026-02-08')     # 空运补货截单 R-10
AIR_LEAD_D = 7                   # 空运+清关+送仓
AIR_ARRIVAL = AIR_CUTOFF + dt.timedelta(days=AIR_LEAD_D)     # 2026-02-15=R-3
PREHEAT_START = D('2026-02-04')  # 蓄水预热开闸 R-14
WAVE_B_START = R0 + dt.timedelta(days=14)   # 2026-03-04 波段B（斋月末10天+Eid送礼峰）
WAVE_C_START = EID                          # 波段C Eid返场
WAVE_C_END = EID + dt.timedelta(days=7)     # 2026-03-27 窗口收官
REVIEW_DAY = R0 + dt.timedelta(days=45)     # 2026-04-04 复盘与常态切换

def R(d):
    """相对斋月首日的偏移：R-42/R-9/R+30 形式"""
    n = (d - R0).days
    if n == 0:
        return 'R0'
    return f'R{n:+d}'  # R-42 / R+30

# ============ 附件01 出海货盘SKU主数据（SKU-01~SKU-12，首期11款+剔除1款） ============
# (sku, 品名, 类目, halal敏感性, 认证路线, 均价USD, 首批海运件, 空运垫件, 单件CBM, 铺市渠道, 备注)
# 渠道代码: A=Amazon.ae/.sa N=Noon M=Mumzworld W=独立站 T=TikTok Shop
SKUS = [
 ('SKU-01','棉柔云感纸尿裤NB-S码箱装','婴儿纸尿裤','不适用','SABER',11.5,4000,300,0.028,'A/N/M/W','TOP1引流款'),
 ('SKU-02','柔薄透气拉拉裤XL码箱装','婴儿纸尿裤','不适用','SABER',12.9,3200,240,0.030,'A/N/M/W/T','TOP2引流款'),
 ('SKU-03','婴儿手口湿巾80抽×3包','婴儿湿巾','需清真（水基无酒精，直接送审）','HALAL',6.9,3000,200,0.009,'A/N/M/W/T','TOP3高频刚需'),
 ('SKU-04','婴儿洗发沐浴二合一300ml','婴童洗护','需清真（无动物源，直接送审）','HALAL',8.5,1800,0,0.006,'A/N/M/W/T','斋月夜间洗护场景主推'),
 ('SKU-05','婴儿保湿面霜50g（无醇B版）','婴童洗护','需清真（原含变性酒精→无醇B版送审）','HALAL',9.9,1200,0,0.0025,'A/N/W','配方B版锁定2025-11-15'),
 ('SKU-06','婴儿抚触按摩油100ml','婴童洗护','不可过审（含变性酒精基底，不可替换）','剔除',0,0,0,0,'—','剔出中东货盘：halal不可过，斋月窗口与常态批次均不进'),
 ('SKU-07','婴幼儿PPSU奶瓶240ml','喂养用品','不适用','SABER',13.5,1600,0,0.0045,'A/N/M/W','食品接触材料线'),
 ('SKU-08','婴儿硅胶奶嘴M号2只装','喂养用品','不适用','SABER',5.5,1400,0,0.0015,'A/N/M/W','食品接触材料线'),
 ('SKU-09','磁力建构片玩具64件','婴童玩具','不适用','GMARK',24.9,900,0,0.009,'A/N/W/T','Eid送礼款，客单最高'),
 ('SKU-10','婴幼儿早教布书套装','婴童玩具','不适用','GMARK',14.9,800,0,0.004,'A/N/W/T','Eid送礼款'),
 ('SKU-11','婴儿纯棉连体衣0-6月','婴儿服饰','不适用','SABER',10.9,2200,260,0.0035,'A/N/M/W','TOP4引流款'),
 ('SKU-12','婴儿恒温睡袋秋冬款','婴儿寝居','不适用','SABER',19.9,1100,0,0.008,'A/N/M/W','Eid送礼高毛利款'),
]
assert len(SKUS) == 12
FIRST = [s for s in SKUS if s[4] != '剔除']          # 首期进窗货盘
DROPPED = [s for s in SKUS if s[4] == '剔除']
assert len(FIRST) == 11 and [s[0] for s in DROPPED] == ['SKU-06']

# ============ 附件03 认证准入线（halal/SABER/G-mark） ============
# (认证线, 标准/平台, 适用SKU, 周期天, 费用USD/款, 出证截止, 备注)
CERTS = OrderedDict([
 ('HALAL', dict(name='清真认证', std='UAE.S 2055-1 / GSO 2055-1（ESMA认可机构出证）',
                skus=['SKU-03','SKU-04','SKU-05'], lead=42, fee=2200)),
 ('SABER', dict(name='SASO/SABER产品注册+批次CoC', std='SASO技术法规（纸尿裤/食品接触/纺织标签）',
                skus=['SKU-01','SKU-02','SKU-07','SKU-08','SKU-11','SKU-12'], lead=28, fee=950)),
 ('GMARK', dict(name='GCC玩具G-mark合格评定', std='GSO玩具安全技术法规（海湾七国强制）',
                skus=['SKU-09','SKU-10'], lead=35, fee=1350)),
])
for k, c in CERTS.items():
    c['submit_by'] = CERT_DEADLINE - dt.timedelta(days=c['lead'])
    c['fee_total'] = c['fee'] * len(c['skus'])
    assert c['submit_by'] >= T0, f'{k} 送审截止{c["submit_by"]}早于基准日{T0}'
CERT_SKUS = sorted(s for c in CERTS.values() for s in c['skus'])
assert CERT_SKUS == sorted(s[0] for s in FIRST), CERT_SKUS   # 首期11款全覆盖
CERT_FEE_TOTAL = sum(c['fee_total'] for c in CERTS.values())
assert CERT_FEE_TOTAL == 15000

# ============ 附件04 渠道排期 ============
# (渠道, 代码, 模式, 入驻提交, 开通日, 窗口关键截止, 上架日, 铺市SKU数, 备注)
CHANNELS = [
 ('Amazon.ae+Amazon.sa双站','A','第三方平台自营（FBA）','2025-11-13','2025-11-27',
  '斋月Deal/大促报名截止2026-01-28（R-21）；FBA送仓预约2026-02-05','2026-01-14',11,
  '欧美品牌备案迁移至中东站，开通2周；上架先挂预售标，现货R0同步'),
 ('Noon（本地头部平台）','N','第三方平台自营（FBN）','2025-11-13','2025-12-11',
  'Ramadan Sale货盘锁价截止2026-01-21（R-28）；FBN送仓窗口2026-02-02~02-09','2026-01-26',11,
  'KYC+VAT审查4周；锁价后不得改价改盘'),
 ('Mumzworld（母婴垂直）','M','采购制供货','2025-12-04','2025-12-22',
  '选品会2025-12-04→PO签订2025-12-22→交货入仓2026-01-28（R-21）','2026-02-04',8,
  '采购制精选8款；PO量2400件含在海运21200件内'),
 ('品牌独立站.ae/.sa','W','自营DTC（COD货到付款）','2026-01-14','2026-01-21',
  'COD+本地物流（Aramex/SMSA）联调2026-01-14；阿语站+斋月LP上线2026-01-21（R-28）','2026-01-21',11,
  '开售=R0；斋月落地页+阿语客服同步'),
 ('TikTok Shop沙特站','T','社交电商（内容+直播）','2025-12-01','2025-12-22',
  '入驻审查3周；KOL斋月内容排期自2026-01-28（R-21）起；波段A每周3场直播/波段B每周5场','2026-01-19',5,
  '内容演示性强的5款；夜间班次（iftar后20:00-02:00流量峰）'),
]
PLACE_UNITS = sum(c[7] for c in CHANNELS)
assert PLACE_UNITS == 46
CH_SKU_N = {c[1]: c[7] for c in CHANNELS}
# 反算SKU×渠道矩阵核对
CH_MAP = {'A':'Amazon.ae/.sa','N':'Noon','M':'Mumzworld','W':'独立站','T':'TikTok Shop'}
for s in FIRST:
    codes = s[9].split('/')
    for code in codes:
        assert code in CH_MAP, (s[0], code)
    assert len(codes) >= 3
for c in CHANNELS:
    n = sum(1 for s in FIRST if c[1] in s[9].split('/'))
    assert n == c[7], (c[0], n, c[7])

# ============ 附件05 物流与铺货 ============
SEA_UNITS = sum(s[6] for s in FIRST)
AIR_UNITS = sum(s[7] for s in FIRST)
CBM = sum(s[6]*s[8] for s in FIRST)
CONT_N, CONT_CBM = 5, 68.0            # 5×40HQ，单柜可用68CBM
LOAD_RATE = CBM / (CONT_N * CONT_CBM)
VALUE_SEA = sum(s[6]*s[5] for s in FIRST)
VALUE_AIR = sum(s[7]*s[5] for s in FIRST)
VALUE_TOTAL = VALUE_SEA + VALUE_AIR
SEA_COST, AIR_COST_PER = 1850, 3.8    # 40HQ海运费USD/柜；空运USD/件
LOGI_COST = CONT_N*SEA_COST + AIR_UNITS*AIR_COST_PER
assert SEA_UNITS == 21200 and AIR_UNITS == 1000, (SEA_UNITS, AIR_UNITS)
assert abs(CBM - 285.9) < 0.01, CBM
# 仓位分配（海运21200件）
WH_ALLOC = [('Amazon FBA仓',8400), ('Noon FBN仓',8400), ('Mumzworld采购仓PO',2400), ('独立站3PL仓',2000)]
assert sum(q for _, q in WH_ALLOC) == SEA_UNITS

# ============ 销售目标与预算 ============
SELL_THROUGH = 0.68                   # 窗口期售罄率目标
GMV = VALUE_TOTAL * SELL_THROUGH      # 窗口期GMV目标
WAVES = OrderedDict([                 # 波段GMV占比（WR-05）
 ('波段A 斋月刚需段（R0~R+13，2026-02-18~03-03）', 0.42),
 ('波段B 末10天+Eid送礼段（R+14~R+29，2026-03-04~03-19）', 0.38),
 ('波段C Eid返场段（R+30~R+37，2026-03-20~03-27）', 0.20)])
assert abs(sum(WAVES.values()) - 1.0) < 1e-9
WAVE_GMV = OrderedDict((k, round(GMV*v)) for k, v in WAVES.items())
MKT_BUDGET = 48000                    # 营销预算USD
MKT_SPLIT = OrderedDict([('KOL斋月内容+直播', 0.40), ('平台大促资源位+站内广告', 0.35),
                         ('社媒投放（夜间时段）', 0.15), ('Eid返场PR', 0.10)])
TOTAL_INVEST = CERT_FEE_TOTAL + LOGI_COST + MKT_BUDGET
assert TOTAL_INVEST == 15000 + 13050 + 48000 == 76050

print('首期SKU', len(FIRST), '剔除', [s[0] for s in DROPPED])
print('认证费', CERT_FEE_TOTAL, '物流费', LOGI_COST, '营销', MKT_BUDGET, '总投入', TOTAL_INVEST)
print('海运件', SEA_UNITS, 'CBM', round(CBM,1), '柜', CONT_N, '装载率', f'{LOAD_RATE:.1%}')
print('货值', VALUE_TOTAL, 'GMV目标', round(GMV), '波段', dict((k[:3], v) for k, v in WAVE_GMV.items()))
print('铺市单元', PLACE_UNITS, CH_SKU_N)

# ============ 里程碑表（附件02/交付物共用） ============
MILESTONES = [
 ('M-00','2025-11-10',T0,'方案基准日T0：货盘定稿+预算批核启动','—','国际市场部'),
 ('M-01','2025-11-13',D('2025-11-13'),'Amazon.ae/.sa与Noon入驻提交','T0','渠道组'),
 ('M-02','2025-11-15',D('2025-11-15'),'SKU-05面霜无醇B版配方锁定（halal送审前置）','T0','研发/合规'),
 ('M-03','2025-11-26',D('2025-11-26'),'HALAL认证送审截止（SKU-03/04/05，周期42天）','M-02','合规'),
 ('M-04','2025-12-01',D('2025-12-01'),'TikTok Shop沙特站入驻提交','T0','渠道组'),
 ('M-05','2025-12-03',D('2025-12-03'),'G-mark送审截止（SKU-09/10，周期35天）','—','合规'),
 ('M-06','2025-12-04',D('2025-12-04'),'Mumzworld选品会（采购制准入）','T0','渠道组'),
 ('M-07','2025-12-10',D('2025-12-10'),'SABER送审截止（SKU-01/02/07/08/11/12，周期28天）','—','合规'),
 ('M-08','2025-12-11',D('2025-12-11'),'Noon开通（KYC+VAT审查4周通过）','M-01','渠道组'),
 ('M-09','2025-12-22',D('2025-12-22'),'Mumzworld PO签订+TikTok Shop开通','M-06','渠道组'),
 ('M-10','2026-01-07',CERT_DEADLINE,'三线认证全部出证（R-42）；同日海运截仓5×40HQ发运','M-03/05/07','合规+供应链'),
 ('M-11','2026-01-14',D('2026-01-14'),'Amazon.ae/.sa上架（预售标）+独立站COD/物流联调完成','M-10','渠道组'),
 ('M-12','2026-01-21',D('2026-01-21'),'Noon Ramadan Sale锁价截止+独立站斋月LP上线','M-08','渠道组'),
 ('M-13','2026-01-28',D('2026-01-28'),'Amazon斋月Deal报名截止+Mumzworld交货入仓+KOL排期启动','M-09','渠道组'),
 ('M-14','2026-01-29',PORT_ARRIVAL,'海运到港Jebel Ali（航程22天）','M-10','供应链'),
 ('M-15','2026-02-04',PREHEAT_START,'蓄水预热开闸+Mumzworld上架（预售/种草/预约）','M-13','市场部'),
 ('M-16','2026-02-08',AIR_CUTOFF,'空运补货截单（TOP4安全垫1000件）','M-14','供应链'),
 ('M-17','2026-02-09',INBOUND_READY,'清关+送仓完成，全渠道现货就绪（R-9）','M-14','供应链'),
 ('M-18','2026-02-15',AIR_ARRIVAL,'空运到仓并入FBA（R-3）','M-16','供应链'),
 ('M-19','2026-02-18',R0,'斋月首日R0：波段A启动，全渠道现货开卖（±2天观月弹性）','M-15/17/18','全员'),
 ('M-20','2026-03-04',WAVE_B_START,'波段B启动：末10天+Eid送礼峰（Laylat al-Qadr备货加码）','M-19','市场部'),
 ('M-21','2026-03-20',EID,'开斋节Eid：波段C返场启动（R+30）','M-20','市场部'),
 ('M-22','2026-03-27',WAVE_C_END,'窗口收官：余货转常态销售','M-21','渠道组'),
 ('M-23','2026-04-04',REVIEW_DAY,'窗口复盘与常态运营切换（R+45）','M-22','国际市场部'),
]

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU主数据'
write_title(ws, f'{BRAND} · 附件01 斋月窗口出海货盘SKU主数据（方案基准日{T0}）', 13)
ws.append([])
hdr = ['SKU编号','品名','类目','halal敏感性','认证路线','斋月均价(USD)','首批海运(件)','空运安全垫(件)',
       '单件CBM','海运货值(USD)','空运货值(USD)','铺市渠道(A/N/M/W/T)','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8],
               round(s[6]*s[5],1), round(s[7]*s[5],1), s[9], s[10]])
ws.append(['合计', f'首期{len(FIRST)}款+剔除{len(DROPPED)}款', '', '', '', '',
           SEA_UNITS, AIR_UNITS, '', round(VALUE_SEA,1), round(VALUE_AIR,1), '', ''])
autowidth(ws, [9,30,11,30,9,12,11,12,10,13,13,18,40]); wrap_all(ws, ws.max_row - len(SKUS))
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('货盘口径', f'候选货盘12款→首期斋月货盘{len(FIRST)}款：SKU-06按摩油含变性酒精基底不可替换、清真认证不可过，剔出中东货盘（首期与常态批次均不进）'),
 ('渠道代码', 'A=Amazon.ae/.sa双站，N=Noon，M=Mumzworld采购制，W=品牌独立站，T=TikTok Shop沙特站'),
 ('铺市单元', f'SKU×渠道铺市单元合计{PLACE_UNITS}个：Amazon {CH_SKU_N["A"]}款/Noon {CH_SKU_N["N"]}款/Mumzworld {CH_SKU_N["M"]}款/独立站 {CH_SKU_N["W"]}款/TikTok {CH_SKU_N["T"]}款'),
 ('空运安全垫', f'限TOP4引流款SKU-01/02/03/11共{AIR_UNITS}件，截单{AIR_CUTOFF}（R-10）到仓{AIR_ARRIVAL}（R-3）'),
 ('均价口径', '斋月窗口零售价（USD/件），已含平台佣金前口径；货值=均价×件数，用于售罄率与GMV测算'),
]: ws2.append([a, b])
autowidth(ws2, [14,110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_斋月窗口货盘SKU主数据.xlsx')); print('att01 done')

# ============ 附件02 ============
RULES = [
 ('WR-01','窗口锚定与弹性','斋月首日R0=2026-02-18（暂按天文推算1447H）；以沙特最高法院观月公告为准±2天；公告偏移时：营销/预热/波段/直播排期按公告日整体平移，认证出证与海运截仓为锚定里程碑不随公告移动','R0±2天弹性是斋月方案的必备口径'),
 ('WR-02','窗口阶段划分',f'P0筹备定盘（{T0}~{CERT_DEADLINE-dt.timedelta(days=1)}）：认证送审+渠道入驻+货盘定稿；P1出证锁仓（{CERT_DEADLINE}~2026-01-20）：出证齐备→截仓发运；P2蓄水预热（2026-01-21~{R0-dt.timedelta(days=1)}）：上架+锁价+种草+预售；P3斋月正期（{R0}~{R0+dt.timedelta(days=29)}）：波段A刚需+波段B送礼；P4 Eid返场衔接（{EID}~{REVIEW_DAY}）：返场+复盘+常态切换','阶段闭合不重叠'),
 ('WR-03','出证放舱前提','首期11款认证须全部在2026-01-07（R-42）前出证；出证齐备当日为海运截仓日；任何SKU未出证→该SKU不得放舱，转常态批次补进','认证是斋月窗口的第一硬约束'),
 ('WR-04','渠道排期倒排','各渠道以大促报名截止/送仓窗口倒排入驻提交；上架不得早于开通+审核通过；Mumzworld采购制以PO交货入仓为准；锁价/报名截止后不得改价改盘','渠道日历与窗口里程碑互锁'),
 ('WR-05','波段GMV分配','波段A（R0~R+13）42%：纸尿裤/湿巾/喂养等日刚需；波段B（R+14~R+29）38%：末10天Laylat al-Qadr+Eid送礼峰，玩具/服饰/睡袋加码；波段C（R+30~R+37）20%：Eid返场+礼盒清仓','占比按售罄目标GMV分配'),
 ('WR-06','库存与售罄规则',f'海运货承载首期全量{SEA_UNITS}件（5×40HQ）；空运安全垫限TOP4款{AIR_UNITS}件；窗口售罄率目标{SELL_THROUGH:.0%}；余货转常态销售不折价倾销','售罄率是首窗核心KPI'),
 ('WR-07','斋月运营适配','投放/客服/直播班次切夜间（iftar后20:00-02:00流量峰）；末10天加码送礼内容；斋月海关工时缩短→不再追加海运批次，仅空运兜底','斋月作息与海关节奏是中东特有约束'),
 ('WR-08','交付物结构','方案xlsx须含5表：方案总览/窗口节奏排期/认证准入倒排/渠道排期/货盘与测算；全部数字可由附件01~05复算','复核链=市场经理编制→国际市场负责人复核→总经理签批'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '窗口节奏规则'
write_title(ws, f'{BRAND} · 附件02 斋月窗口节奏规则WR-01~08（R0={R0}±2天）', 4)
ws.append([])
hdr = ['规则编号','规则名称','判定条件/规则','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9,16,110,30]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('里程碑速查')
ws2.append(['里程碑','日期','R偏移','事项']); style_header(ws2, 1, 4)
for m in MILESTONES:
    ws2.append([m[0], m[1], R(m[2]), m[3]])
autowidth(ws2, [9,12,8,80]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_斋月窗口节奏规则WR.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '认证线矩阵'
write_title(ws, f'{BRAND} · 附件03 清真认证与准入倒排矩阵（出证截止{CERT_DEADLINE}=R-42=截仓日）', 9)
ws.append([])
hdr = ['认证线','标准/出证','适用SKU','款数','周期(天)','送审截止','出证截止','费用(USD/款)','费用小计(USD)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k, c in CERTS.items():
    ws.append([c['name'], c['std'], '/'.join(c['skus']), len(c['skus']), c['lead'],
               str(c['submit_by']), str(CERT_DEADLINE), c['fee'], c['fee_total']])
ws.append(['合计','','', len(CERT_SKUS), '', '', '', '', CERT_FEE_TOTAL])
autowidth(ws, [22,42,30,7,9,12,12,13,14]); wrap_all(ws, ws.max_row - len(CERTS))
ws = wb.create_sheet('SKU认证明细')
write_title(ws, 'SKU×认证映射（含halal敏感性与剔除判定）', 7)
ws.append([])
hdr = ['SKU编号','品名','认证线','halal敏感性','送审截止','出证截止','准入结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    if s[4] == '剔除':
        ws.append([s[0], s[1], '—', s[3], '—', '—', '剔出中东货盘：halal不可过'])
        continue
    c = CERTS[s[4]]
    ws.append([s[0], s[1], c['name'], s[3], str(c['submit_by']), str(CERT_DEADLINE),
               '首期进窗' + ('（无醇B版送审）' if s[0] == 'SKU-05' else '')])
autowidth(ws, [9,30,26,32,12,12,26]); wrap_all(ws, ws.max_row - len(SKUS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('出证放舱前提（WR-03）', f'全部首期SKU认证出证截止{CERT_DEADLINE}（R-42）=海运截仓日；未出证不得放舱'),
 ('送审倒排', f'送审截止=出证截止-周期：HALAL 42天→{CERTS["HALAL"]["submit_by"]}；G-mark 35天→{CERTS["GMARK"]["submit_by"]}；SABER 28天→{CERTS["SABER"]["submit_by"]}'),
 ('halal判定', 'SKU-03/04成分表无酒精无动物源→直接送审；SKU-05原配方含变性酒精→切换无醇B版（锁定2025-11-15）后同批送审；SKU-06酒精基底不可替换→halal不可过，剔出货盘'),
 ('认证覆盖', f'首期11款全覆盖：HALAL×{len(CERTS["HALAL"]["skus"])}+SABER×{len(CERTS["SABER"]["skus"])}+GMARK×{len(CERTS["GMARK"]["skus"])}={len(CERT_SKUS)}款；认证费合计{CERT_FEE_TOTAL}USD'),
]: ws2.append([a, b])
autowidth(ws2, [18,110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_清真认证与准入倒排矩阵.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道排期'
write_title(ws, f'{BRAND} · 附件04 渠道入驻与大促日历（R0={R0}）', 9)
ws.append([])
hdr = ['渠道','代码','模式','入驻/动作提交','开通/动作完成','窗口关键截止','上架日','铺市SKU数','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHANNELS:
    ws.append(list(c))
ws.append(['铺市单元合计','','','','','', '', PLACE_UNITS, 'SKU×渠道'])
autowidth(ws, [26,7,22,12,12,52,12,11,44]); wrap_all(ws, ws.max_row - len(CHANNELS))
ws2 = wb.create_sheet('渠道×SKU矩阵')
write_title(ws2, '铺市矩阵（●=铺市；合计46单元）', 7)
ws2.append([])
hdr = ['SKU编号','Amazon(A)','Noon(N)','Mumzworld(M)','独立站(W)','TikTok(T)','渠道数']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for s in FIRST:
    codes = set(s[9].split('/'))
    ws2.append([s[0]] + ['●' if code in codes else '—' for code in ['A','N','M','W','T']] + [len(codes)])
ws2.append(['渠道SKU数'] + [CH_SKU_N[c] for c in ['A','N','M','W','T']] + [PLACE_UNITS])
autowidth(ws2, [9,12,10,14,11,11,9]); wrap_all(ws2, ws2.max_row - len(FIRST))
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项','内容']); style_header(ws3, 1, 2)
for a, b in [
 ('排期互锁（WR-04）', '上架日不得早于开通+审核通过；大促报名/锁价截止后不得改价改盘；采购制渠道以PO交货入仓为准'),
 ('大促日历', 'Noon Ramadan Sale锁价截止2026-01-21（R-28）；Amazon斋月Deal报名截止2026-01-28（R-21）；Mumzworld交货2026-01-28'),
 ('线下渠道边界', '本期仅与母婴连锁签LOI摸底，不进斋月窗口货盘；线下谈判自2026-04常态期推进'),
 ('时段适配（WR-07）', '斋月流量峰=iftar后20:00-02:00；TikTok直播波段A每周3场/波段B每周5场；客服阿语夜间班次'),
]: ws3.append([a, b])
autowidth(ws3, [18,110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_渠道入驻与大促日历.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '物流排程'
write_title(ws, f'{BRAND} · 附件05 物流截仓与铺货计划（截仓{SEA_SAIL}=R-42）', 8)
ws.append([])
hdr = ['批次','运输方式','截单/截仓','离港/截单','到港/到仓','周期','货量','装载/仓位']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ws.append(['海运首批','海运整柜（深圳蛇口→Jebel Ali）',str(SEA_SAIL),str(SEA_SAIL),str(PORT_ARRIVAL),
           f'航程{SEA_TRANSIT_D}天',f'{SEA_UNITS}件/{CBM:.1f}CBM',f'{CONT_N}×40HQ，装载率{LOAD_RATE:.1%}'])
ws.append(['海运清关入仓','清关+预约送仓','—',str(PORT_ARRIVAL),str(INBOUND_READY),
           f'{INBOUND_D}天（清关5+送仓6）',f'{SEA_UNITS}件','FBA/FBN/Mumzworld PO/3PL四仓'])
ws.append(['空运安全垫','空运（限TOP4款）',str(AIR_CUTOFF),str(AIR_CUTOFF),str(AIR_ARRIVAL),
           f'{AIR_LEAD_D}天',f'{AIR_UNITS}件',f'{AIR_UNITS}×{AIR_COST_PER}USD={AIR_UNITS*AIR_COST_PER:.0f}USD'])
autowidth(ws, [12,30,12,12,12,22,20,30]); wrap_all(ws, ws.max_row - 3)
ws = wb.create_sheet('铺货与装载')
write_title(ws, 'SKU装载与仓位分配（海运21200件→四仓）', 7)
ws.append([])
hdr = ['SKU编号','首批海运(件)','单件CBM','海运CBM','空运垫(件)','均价(USD)','货值小计(USD)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in FIRST:
    ws.append([s[0], s[6], s[8], round(s[6]*s[8],1), s[7], s[5], round((s[6]+s[7])*s[5],1)])
ws.append(['合计', SEA_UNITS, '', round(CBM,1), AIR_UNITS, '', round(VALUE_TOTAL,1)])
autowidth(ws, [9,13,10,10,11,10,15]); wrap_all(ws, ws.max_row - len(FIRST))
ws2 = wb.create_sheet('仓位分配与费用')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('仓位分配', '；'.join(f'{n}{q}件' for n, q in WH_ALLOC) + f'；合计{SEA_UNITS}件'),
 ('柜量校验', f'货量{CBM:.1f}CBM ÷ ({CONT_N}柜×{CONT_CBM}CBM) = 装载率{LOAD_RATE:.1%}（≤95%安全线）'),
 ('物流费用', f'海运{CONT_N}×{SEA_COST}USD={CONT_N*SEA_COST}USD；空运{AIR_UNITS}×{AIR_COST_PER}USD={AIR_UNITS*AIR_COST_PER:.0f}USD；合计{LOGI_COST:.0f}USD'),
 ('窗口约束（WR-07）', f'斋月海关工时缩短：{R0}后不再追加海运批次；断货风险仅以空运{AIR_UNITS}件安全垫与波段间调拨兜底'),
]: ws2.append([a, b])
autowidth(ws2, [18,110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_物流截仓与铺货计划.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '方案总览'
write_title(ws, f'{BRAND} · {PLAN}（R0={R0}±2天 · 依据附件02 WR-01~08）', 2)
ws.append([])
for a, b in [
 ('进入定位', f'{MARKET}；以2026斋月销售窗口为锚点单窗口执行进入（区别于多年期路线图：本方案交付窗口内可执行排期与货账）'),
 ('窗口锚定', f'方案基准{T0}→斋月首日R0={R0}（±2天观月弹性）→开斋节{EID}；窗口正期+返场共38天（{R0}~{WAVE_C_END}）'),
 ('货盘结论', f'候选12款→首期{len(FIRST)}款进窗（SKU-06按摩油halal不可过剔出）；铺市{PLACE_UNITS}单元（5渠道）'),
 ('认证结论', f'三线11款全覆盖：HALAL×3+SABER×6+G-mark×2；出证截止{CERT_DEADLINE}（R-42）=截仓日；认证费{CERT_FEE_TOTAL}USD'),
 ('物流结论', f'海运{SEA_UNITS}件/{CBM:.1f}CBM/{CONT_N}×40HQ（装载{LOAD_RATE:.1%}）{SEA_SAIL}截仓→{PORT_ARRIVAL}到港→{INBOUND_READY}就绪；空运{AIR_UNITS}件TOP4垫{AIR_ARRIVAL}到仓'),
 ('销售目标', f'售罄率{SELL_THROUGH:.0%}→窗口GMV目标{GMV:.0f}USD≈{GMV/10000:.2f}万USD；波段A/B/C={WAVES["波段A 斋月刚需段（R0~R+13，2026-02-18~03-03）"]:.0%}/{WAVES["波段B 末10天+Eid送礼段（R+14~R+29，2026-03-04~03-19）"]:.0%}/{WAVES["波段C Eid返场段（R+30~R+37，2026-03-20~03-27）"]:.0%}'),
 ('投入测算', f'认证{CERT_FEE_TOTAL}+物流{LOGI_COST:.0f}+营销{MKT_BUDGET}={TOTAL_INVEST}USD；首窗KPI=售罄率+渠道跑通（窗口期不以当期盈利为门槛，回收靠常态季复购）'),
 ('复核链', '市场经理编制→国际市场负责人复核→总经理签批（WR-08）'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [12,130]); wrap_all(ws, 3)

ws = wb.create_sheet('窗口节奏排期')
hdr = ['里程碑','日期','R偏移','阶段','事项','前置依赖','责任方']
ws.append(hdr); style_header(ws, 1, len(hdr))
PHASE_OF = [(D('2025-11-10'), 'P0筹备定盘'), (CERT_DEADLINE, 'P1出证锁仓'),
            (D('2026-01-21'), 'P2蓄水预热'), (R0, 'P3斋月正期'), (EID, 'P4 Eid返场衔接')]
def phase_of(d):
    p = 'P0筹备定盘'
    for start, name in PHASE_OF:
        if d >= start:
            p = name
    return p
for m in MILESTONES:
    ws.append([m[0], m[1], R(m[2]), phase_of(m[2]), m[3], m[4], m[5]])
autowidth(ws, [9,12,8,14,62,12,13]); wrap_all(ws, 2)

ws = wb.create_sheet('认证准入倒排')
hdr = ['SKU编号','品名','认证线','送审截止','出证截止(=截仓)','费用(USD)','准入结论']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in SKUS:
    if s[4] == '剔除':
        ws.append([s[0], s[1], '—', '—', '—', 0, '剔出：halal不可过（含变性酒精不可替换）'])
        continue
    c = CERTS[s[4]]
    ws.append([s[0], s[1], c['name'], str(c['submit_by']), str(CERT_DEADLINE), c['fee'], '首期进窗'])
ws.append(['合计', f'{len(FIRST)}款进窗/1款剔除', '', '', '', CERT_FEE_TOTAL, ''])
autowidth(ws, [9,30,26,12,17,11,34]); wrap_all(ws, 2)

ws = wb.create_sheet('渠道排期')
hdr = ['渠道','模式','提交','开通','窗口关键截止','上架日','铺市SKU','现货开卖']
ws.append(hdr); style_header(ws, 1, len(hdr))
for c in CHANNELS:
    ws.append([c[0], c[2], c[3], c[4], c[5], c[6], c[7], str(R0)])
ws.append(['合计（铺市单元）','','','','','',PLACE_UNITS,''])
autowidth(ws, [26,22,12,12,52,12,9,11]); wrap_all(ws, 2)

ws = wb.create_sheet('货盘与测算')
hdr = ['SKU编号','品名','均价(USD)','海运(件)','空运垫(件)','货值(USD)','售罄目标(件)','GMV贡献(USD)']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in FIRST:
    units = s[6] + s[7]
    ws.append([s[0], s[1], s[5], s[6], s[7], round(units*s[5],1),
               round(units*SELL_THROUGH), round(units*s[5]*SELL_THROUGH,1)])
ws.append(['合计', f'{len(FIRST)}款', '', SEA_UNITS, AIR_UNITS, round(VALUE_TOTAL,1),
           round((SEA_UNITS+AIR_UNITS)*SELL_THROUGH), round(GMV,1)])
autowidth(ws, [9,30,11,11,11,13,13,14]); wrap_all(ws, 2)
ws.append([])
ws.append(['波段','GMV占比','GMV(USD)','时段','主推','','',''])
style_header(ws, ws.max_row, 7)
WAVE_INFO = [
 ('波段A 斋月刚需段','2026-02-18~03-03','纸尿裤/湿巾/喂养/服饰日刚需'),
 ('波段B 末10天+Eid送礼段','2026-03-04~03-19','玩具/睡袋/连体衣送礼+Eid备货'),
 ('波段C Eid返场段','2026-03-20~03-27','礼盒返场+余货清仓衔接常态'),
]
for (k, v), (nm, span, main) in zip(WAVES.items(), WAVE_INFO):
    ws.append([nm, f'{v:.0%}', round(GMV*v), span, main, '', '', ''])
ws.append([])
ws.append(['投入项','金额(USD)','说明','','','','',''])
style_header(ws, ws.max_row, 7)
for a, b, c in [
 ('认证准入', CERT_FEE_TOTAL, 'HALAL×3+SABER×6+G-mark×2'),
 ('物流（海运+空运）', round(LOGI_COST), f'{CONT_N}×40HQ+空运{AIR_UNITS}件'),
 ('斋月营销', MKT_BUDGET, '；'.join(f'{k}{v:.0%}' for k, v in MKT_SPLIT.items())),
 ('总投入', TOTAL_INVEST, '窗口期投入合计'),
]: ws.append([a, b, c, '', '', '', '', ''])
wb.save(os.path.join(DEL, '中东GCC斋月窗口市场进入方案.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('t0', str(T0)), ('r0', str(R0)), ('r0_flex', '±2天以沙特观月公告为准'),
 ('eid', str(EID)), ('cert_deadline', str(CERT_DEADLINE)),
 ('sea_sail', str(SEA_SAIL)), ('sea_transit_d', SEA_TRANSIT_D),
 ('port_arrival', str(PORT_ARRIVAL)), ('inbound_ready', str(INBOUND_READY)),
 ('air_cutoff', str(AIR_CUTOFF)), ('air_arrival', str(AIR_ARRIVAL)),
 ('preheat_start', str(PREHEAT_START)), ('wave_c_end', str(WAVE_C_END)),
 ('review_day', str(REVIEW_DAY)), ('milestones_n', len(MILESTONES)),
 ('sku', OrderedDict([('candidates', 12), ('first_n', len(FIRST)),
                      ('dropped', [s[0] for s in DROPPED]),
                      ('first_skus', [s[0] for s in FIRST])])),
 ('cert', OrderedDict(list(
     OrderedDict([(k, OrderedDict([('skus', c['skus']), ('lead_d', c['lead']),
                                   ('submit_by', str(c['submit_by'])),
                                   ('fee_per', c['fee']), ('fee_total', c['fee_total'])]))
                  for k, c in CERTS.items()]).items()) + [('fee_total', CERT_FEE_TOTAL)])),
 ('channels', OrderedDict([('n', len(CHANNELS)), ('place_units', PLACE_UNITS),
                           ('sku_n', CH_SKU_N)])),
 ('cargo', OrderedDict([('sea_units', SEA_UNITS), ('air_units', AIR_UNITS),
                        ('cbm', round(CBM, 1)), ('containers', CONT_N),
                        ('load_rate', round(LOAD_RATE, 3)),
                        ('value_sea', round(VALUE_SEA, 1)), ('value_air', round(VALUE_AIR, 1)),
                        ('value_total', round(VALUE_TOTAL, 1)),
                        ('wh_alloc', OrderedDict(WH_ALLOC))])),
 ('sales', OrderedDict([('sell_through', SELL_THROUGH), ('gmv_target', round(GMV, 1)),
                        ('wave_gmv', OrderedDict((k.split(' ')[0], v) for k, v in WAVE_GMV.items()))])),
 ('budget', OrderedDict([('cert', CERT_FEE_TOTAL), ('logistics', round(LOGI_COST)),
                         ('marketing', MKT_BUDGET), ('total', TOTAL_INVEST),
                         ('mkt_split', OrderedDict((k, round(MKT_BUDGET*v)) for k, v in MKT_SPLIT.items()))])),
 ('closure', f'货盘12=首期11+剔除1；认证11=halal3+saber6+gmark2；铺市46=11+11+8+11+5；'
             f'货值{VALUE_TOTAL:.0f}={VALUE_SEA:.0f}海运+{VALUE_AIR:.0f}空运；投入{TOTAL_INVEST}=15000+13050+48000'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
