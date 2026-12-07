#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037530175278867 测算市场进入成本（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，中东市场拓展团队2026-04进入中东市场（首站沙特利雅得，线上辐射UAE）。
# 四大成本分项：A合规认证47.20万+B物流首单102.26万(VAT垫资14.05万可抵扣单列)+C渠道保证金23.44万+D营销首年50.00万
# →进入投入I=222.90万；首年GMV爬坡1,232万×边际贡献率19%−营销50−固定66→首年净贡献+118.08万；
# M4(2026-07)首个月度盈利、M7(2026-10)经营累计转正、稳态BEP GMV 44.74万/月；
# 回收期=12+104.82/33.3≈15.1个月(M16=2027-07回本)；峰值资金占用263.59万；首年ROI 53.0%。
# 与同s3姊妹题差异化：T1=GCC立项审批（预算包+ROI上会决策），本题=全成本分项测算底稿
# （四分项逐项溯源+月度损益爬坡+盈亏平衡/回收期），为审批材料上游输入。
# 自包含：认证/备货/保证金/营销/规则参数全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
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
UNIT = '万元'
FX_SAR = 1.92        # 1 SAR = 1.92 CNY（CR-02）
FX_USD = 7.2         # 1 USD = 7.2 CNY（CR-02）
DUTY_RATE = 0.05     # GCC共同对外关税5%（CR-03）
VAT_RATE = 0.15      # 沙特VAT 15%（CR-03，进项可抵扣）
CM_RATE = 0.19       # 边际贡献率=45-15-1.5-7-2.5=19%（CR-05）
GMV_Y2 = 220.0       # 次年稳态月GMV（万）
MKT_Y2 = 2.5         # 次年营销摊销（万/月）
FIX_Y2 = 6.0         # 次年固定费（万/月）
LAUNCH = '2026-04'   # M1上线月

def sar2wan(sar):
    return round(sar * FX_SAR / 10000, 2)

def usd2wan(usd):
    return round(usd * FX_USD / 10000, 2)

# ============ 附件01 合规认证成本明细（10项） ============
# (编号, 项目, 适用类目/SKU数, 数量, 单价原币, 币种, 金额万元, 性质, 备注)
CERTS = [
 ('A-01','SASO/SABER产品符合性认证（PCOC）','纸尿裤 3 SKU',3,9375,'SAR',sar2wan(3*9375),'一次性','PCOC按SKU注册，含首次审厂文件费'),
 ('A-02','SFDA化妆品注册（eCosma）','洗护类 4 SKU',4,6250,'SAR',sar2wan(4*6250),'一次性','面霜/洗发沐浴/按摩油/湿巾（消毒类并轨）'),
 ('A-03','SASO食品接触材料技术法规检测','喂养类 3 SKU',3,7812.5,'SAR',sar2wan(3*7812.5),'一次性','奶瓶/奶嘴/辅食容器，SASO TR备案'),
 ('A-04','清真认证（Halal Certificate）','洗护+喂养配方',1,15625,'SAR',sar2wan(15625),'一次性','GAC认可机构发证，2年有效期'),
 ('A-05','阿语标签与包装合规改造','首批10 SKU',10,0.4,'CNY',4.0,'一次性','双语标签设计+警语/成分阿语化+打样'),
 ('A-06','第三方送检测试（SGS）','首批10 SKU',10,0.45,'CNY',4.5,'一次性','理化/微生物/重金属全项送检'),
 ('A-07','商标GCC注册（沙特+阿联酋）','2国',2,7812.5,'SAR',sar2wan(2*7812.5),'一次性','第3/5/10/12类多类注册'),
 ('A-08','IOR本地责任代理年费','首年',1,31250,'SAR',sar2wan(31250),'年费','进口商责任代理+监管联络'),
 ('A-09','沙特子公司设立（律所+公证+执照）','一次性',1,8.0,'CNY',8.0,'一次性','CR营业执照+公证+开户辅导'),
 ('A-10','准入合规咨询（尽调+申报项目管理）','一次性',1,4.0,'CNY',4.0,'一次性','准入尽调报告+申报排期管理'),
]
A_TOTAL = round(sum(c[6] for c in CERTS), 2)
assert A_TOTAL == 47.2, A_TOTAL

# ============ 附件02 首批备货 + 首单物流税费 ============
# (sku, 品名, 类目, 数量件, FOB单价元, 货值元)
STOCK = [
 ('BBD-01','棉柔云感纸尿裤NB/S码','纸尿裤',6000,28,168000),
 ('BBD-02','柔芯环腰纸尿裤M/L码','纸尿裤',5000,32,160000),
 ('BBD-03','柔薄透气拉拉裤XL码','纸尿裤',5000,30,150000),
 ('BBW-01','婴儿洗发沐浴露二合一300ml','洗护',4000,18,72000),
 ('BBW-02','婴儿保湿面霜50g','洗护',3000,22,66000),
 ('BBW-03','婴儿手口湿巾80抽×3包','洗护',4000,12,48000),
 ('BBF-01','婴幼儿PPSU奶瓶240ml','喂养',3000,24,72000),
 ('BBF-02','婴儿硅胶奶嘴M号','喂养',2000,8,16000),
 ('BBS-01','婴儿纱布口水巾6条装','纺织',1800,10,18000),
 ('BBS-02','婴儿六层纱布浴巾','纺织',2000,15,30000),
]
FOB = round(sum(s[5] for s in STOCK) / 10000, 2)
UNITS = sum(s[3] for s in STOCK)
assert FOB == 80.0 and UNITS == 35800, (FOB, UNITS)
FREIGHT_USD = 12222          # 2×40HQ 海运整柜（USD）
FREIGHT = usd2wan(FREIGHT_USD)   # 8.80万
INSURANCE = 0.40
CIF = round(FOB + FREIGHT + INSURANCE, 2)
DUTY = round(CIF * DUTY_RATE, 2)
VAT = round((CIF + DUTY) * VAT_RATE, 2)
assert CIF == 89.2 and DUTY == 4.46 and VAT == 14.05, (CIF, DUTY, VAT)
CLEAR = 1.20                 # 清关代理+文件
INLAND = 0.80                # 港口→海外仓陆运
WH_DEPOSIT = 2.00            # 海外仓押金（可退）
WH_RENT6 = 3.60              # 首6个月仓租 0.6/月
WH_IN = 0.40                 # 入库操作费
WH = WH_DEPOSIT + WH_RENT6 + WH_IN
HEAD = 0.60                  # 平台仓/FBN头程
B_ITEMS = [
 ('B-01','首批备货货款（FOB）',FOB,'10 SKU×35,800件，见首批备货明细表'),
 ('B-02','国际海运（2×40HQ 吉达港）',FREIGHT,f'{FREIGHT_USD} USD×{FX_USD}，含港杂'),
 ('B-03','海运保险',INSURANCE,'一切险，按CIF×0.45%投保'),
 ('B-04','进口关税',DUTY,f'CIF {CIF}×{int(DUTY_RATE*100)}%（GCC共同对外关税口径）'),
 ('B-05','清关代理与文件费',CLEAR,'SABER清关申报+单证'),
 ('B-06','港口→海外仓陆运',INLAND,'吉达港→利雅得3PL仓'),
 ('B-07','海外仓启动（押金+首6月租+入库）',WH,'押金2.0可退+租金0.6/月×6+入库操作0.4'),
 ('B-08','平台仓/FBN头程配送',HEAD,'3PL→FBA/FBN入仓运输'),
]
B_TOTAL = round(sum(b[2] for b in B_ITEMS), 2)
B_WITH_VAT = round(B_TOTAL + VAT, 2)
assert B_TOTAL == 102.26 and B_WITH_VAT == 116.31, (B_TOTAL, B_WITH_VAT)

# ============ 附件03 渠道保证金与进场费用台账（5项） ============
# (编号, 渠道, 项目, 原币金额SAR, 万元, 性质, 回收条件/说明)
CHAN = [
 ('C-01','Amazon.sa','类目销售保证金10,000+专业计划首年年费7,080',17080,sar2wan(17080),'保证金1.92可退+年费1.36不可退','保证金退出时退还；年费按月摊销'),
 ('C-02','Noon','平台销售保证金',15000,sar2wan(15000),'全额可退保证金','退店结清后60日内退还'),
 ('C-03','Mumzworld','联营保证金20,000+进场费5,000',25000,sar2wan(25000),'保证金3.84可退+进场费0.96不可退','保证金合同期满退还；进场费一次性'),
 ('C-04','线下药房连锁（Nahdi/Al-Dawaa）','进场条码费20,000+年度保证金15,000',35000,sar2wan(35000),'保证金2.88可退+条码费3.84不可退','条码费10 SKU一次性；保证金年度续签'),
 ('C-05','平台履约账户预充值（FBA/FBN）','履约预充额度',30000,sar2wan(30000),'可抵用/可退','余额可抵扣后续履约费或申请退回'),
]
C_TOTAL = round(sum(c[4] for c in CHAN), 2)
REFUND = round(sar2wan(10000) + sar2wan(15000) + sar2wan(20000) + sar2wan(15000) + sar2wan(30000), 2)
NONREF = round(C_TOTAL - REFUND, 2)
assert C_TOTAL == 23.44 and REFUND == 17.28 and NONREF == 6.16, (C_TOTAL, REFUND, NONREF)

# ============ 附件04 营销首年预算（6类×12月） ============
MONTHS = ['2026-04','2026-05','2026-06','2026-07','2026-08','2026-09',
          '2026-10','2026-11','2026-12','2027-01','2027-02','2027-03']
# 类别: (名称, [12个月分配], 说明)
MKT = OrderedDict([
 ('品牌上市campaign', ([4.0,4.0,4.0]+[0.0]*9, 'M1~M3上市期集中投放（信息流+搜索+开屏）')),
 ('KOL种草', ([0.0,4.0]+[0.0]*5+[4.0]+[0.0]*4, 'M2母婴达人种草波+M8 White Friday波')),
 ('Ramadan campaign', ([0.0]*10+[4.0,6.0], '2027斋月（2-3月）大促+M12 Eid返场')),
 ('阿语内容本地化', ([3.0,2.0]+[0.0]*10, '详情页/素材/客服话术阿语化（前置）')),
 ('平台站内广告', ([1.0]*12, 'Amazon.sa PPC+Noon Ads常态投放')),
 ('社群测评样品', ([0.25]*12, '母婴社群试用+测评寄样')),
])
D_TOTAL = round(sum(sum(v[0]) for v in MKT.values()), 2)
MKT_M = [round(sum(v[0][m] for v in MKT.values()), 2) for m in range(12)]
assert D_TOTAL == 50.0, D_TOTAL
assert MKT_M == [8.25,11.25,5.25,1.25,1.25,1.25,1.25,5.25,1.25,1.25,5.25,7.25], MKT_M

# ============ 附件05 测算规则与参数（CR-01~08） ============
GMV = [12,22,35,50,68,90,110,130,150,165,190,210]
GMV_Y1 = sum(GMV); assert GMV_Y1 == 1232
FIX = [5.0]*6 + [6.0]*6
FIX_Y1 = sum(FIX); assert FIX_Y1 == 66.0
CM = OrderedDict([('毛利率',0.45),('平台佣金',-0.15),('支付与汇损',-0.015),('履约仓配',-0.07),('退货与补贴',-0.025)])
assert round(sum(CM.values()),4) == CM_RATE

# ============ 月度损益爬坡 ============
rows = []
cum = 0.0
trough = 0.0
for i in range(12):
    contrib = round(GMV[i] * CM_RATE, 2)
    net = round(contrib - MKT_M[i] - FIX[i], 2)
    cum = round(cum + net, 2)
    trough = min(trough, cum)
    rows.append((f'M{i+1}', MONTHS[i], GMV[i], contrib, MKT_M[i], FIX[i], net, cum))
EXP_NET = [-10.97,-12.07,-3.60,3.25,6.67,10.85,13.65,13.45,21.25,24.10,24.85,26.65]
assert [r[6] for r in rows] == EXP_NET, [r[6] for r in rows]
Y1_NET = round(sum(r[6] for r in rows), 2)
assert Y1_NET == 118.08 and trough == -26.64, (Y1_NET, trough)
FIRST_PROFIT_M = next(r for r in rows if r[6] > 0)
FIRST_CUM_M = next(r for r in rows if r[7] > 0)
assert FIRST_PROFIT_M[1] == '2026-07' and FIRST_CUM_M[1] == '2026-10'

# ============ 进入投入 / 回收期 / 峰值占用 ============
I_TOTAL = round(A_TOTAL + B_TOTAL + C_TOTAL + D_TOTAL, 2)
assert I_TOTAL == 222.9, I_TOTAL
GAP = round(I_TOTAL - Y1_NET, 2)
SS_NET = round(GMV_Y2 * CM_RATE - MKT_Y2 - FIX_Y2, 2)   # 稳态月净贡献
PAYBACK = 12 + GAP / SS_NET
BEP_GMV = round((FIX_Y2 + MKT_Y2) / CM_RATE, 2)
PEAK = round(I_TOTAL + abs(trough) + VAT, 2)
ROI_Y1 = round(Y1_NET / I_TOTAL * 100, 1)
SCEN_GMV_DOWN = round(GMV_Y1 * 0.9 * CM_RATE - D_TOTAL - FIX_Y1, 2)
SCEN_PAYBACK = 12 + (I_TOTAL - SCEN_GMV_DOWN) / SS_NET
assert abs(GAP - 104.82) < 1e-6 and abs(SS_NET - 33.3) < 1e-6
assert round(PAYBACK,1) == 15.1 and BEP_GMV == 44.74 and PEAK == 263.59 and ROI_Y1 == 53.0
print(f'A={A_TOTAL} B={B_TOTAL}(+VAT{VAT}) C={C_TOTAL} D={D_TOTAL} I={I_TOTAL}')
print(f'Y1: GMV={GMV_Y1} net={Y1_NET} trough={trough} M+={FIRST_PROFIT_M[1]} Cum+={FIRST_CUM_M[1]}')
print(f'payback={PAYBACK:.2f}月 BEP={BEP_GMV} peak={PEAK} ROI={ROI_Y1}% 敏感net={SCEN_GMV_DOWN} pb={SCEN_PAYBACK:.2f}')

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合规认证成本明细'
write_title(ws, f'{BRAND} · 附件01 合规认证成本明细（中东市场进入·沙特首站）', 9)
ws.append([])
hdr = ['编号','认证/服务项目','适用类目·数量','数量','单价（原币）','币种','金额（万元）','性质','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CERTS: ws.append(list(c))
ws.append(['合计','','','','','',A_TOTAL,'','SAR项按1 SAR=1.92元换算'])
autowidth(ws,[7,30,14,7,12,7,11,9,42]); wrap_all(ws, ws.max_row - len(CERTS) - 1 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a,b in [
 ('汇率口径','1 SAR=1.92元（1万SAR=1.92万元）；原币报价×汇率/10000=万元，保留两位小数（CR-02）'),
 ('分项合计',f'合规认证分项合计={A_TOTAL}万元，全部为进入期一次性投入（IOR为年费预付首年计入进入投入）'),
 ('类目覆盖','首批10 SKU：纸尿裤3/洗护4/喂养2/纺织1映射——SABER 3 SKU、SFDA eCosma 4 SKU、SASO食品接触3 SKU（纺织1项随SASO纺织标准检测并入A-06送检）'),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,'附件01_合规认证成本明细.xlsx')); print('att01 done')

# ============ 附件02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '首批备货明细'
write_title(ws, f'{BRAND} · 附件02 首批备货明细（10 SKU·{UNITS:,}件·FOB {FOB}万元）', 7)
ws.append([])
hdr = ['SKU编号','品名','类目','首单数量（件）','FOB单价（元）','货值（元）','货值（万元）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in STOCK: ws.append(list(s)+[round(s[5]/10000,2)])
ws.append(['合计','','',UNITS,'',sum(s[5] for s in STOCK),FOB])
autowidth(ws,[9,26,9,13,12,12,11]); wrap_all(ws, ws.max_row - len(STOCK) - 1 + 1)
ws = wb.create_sheet('首单物流税费测算')
write_title(ws,'首单物流与清关税费测算（海运2×40HQ→吉达港→利雅得3PL仓）',4)
ws.append([])
hdr = ['编号','费用项目','金额（万元）','测算说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for b in B_ITEMS: ws.append(list(b))
ws.append(['B小计','物流首单分项合计（损益口径）',B_TOTAL,'不含VAT垫资'])
ws.append(['B-09','进口VAT（15%）',VAT,f'(CIF {CIF}+关税 {DUTY})×15%，进项可抵扣→计入资金占用不计损益'])
ws.append(['B含VAT','物流首单资金占用口径',B_WITH_VAT,'=B小计+VAT垫资'])
autowidth(ws,[8,34,12,56]); wrap_all(ws, ws.max_row - len(B_ITEMS) - 3 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2,1,2)
for a,b in [
 ('计税链',f'FOB {FOB}+海运 {FREIGHT}+保险 {INSURANCE}=CIF {CIF}万；关税=CIF×5%={DUTY}万；VAT=(CIF+关税)×15%={VAT}万'),
 ('VAT口径','沙特VAT 15%为进项税可抵扣：计入资金占用（峰值口径），不计入损益成本（CR-03）'),
 ('补货边界','首批备货计入进入投入；M2起滚动补货由销售回款覆盖，不计入进入投入（CR-04）'),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,'附件02_物流首单与首批备货测算.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道保证金台账'
write_title(ws, f'{BRAND} · 附件03 渠道保证金与进场费用台账（SAR计价·汇率1.92）', 7)
ws.append([])
hdr = ['编号','渠道','项目明细','原币金额（SAR）','金额（万元）','性质拆分','回收条件/说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHAN: ws.append(list(c))
ws.append(['合计','','',sum(c[3] for c in CHAN),C_TOTAL,f'可退或可抵用{REFUND}万/不可退{NONREF}万',''])
autowidth(ws,[7,26,38,15,11,30,36]); wrap_all(ws, ws.max_row - len(CHAN) - 1 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2,1,2)
for a,b in [
 ('性质拆分',f'可退或可抵用合计{REFUND}万=Amazon保证金1.92+Noon 2.88+Mumzworld保证金3.84+药房保证金2.88+履约预充5.76；不可退费用{NONREF}万=Amazon年费1.36+Mumzworld进场费0.96+药房条码费3.84'),
 ('计量口径','保证金为押金性质计入进入投入（资金占用），退出时收回；进场费/年费为费用性质（CR-04）'),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,'附件03_渠道保证金与进场费用台账.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '营销预算分项'
write_title(ws, f'{BRAND} · 附件04 营销首年预算分项（6类费用·合计{D_TOTAL}万）', 4)
ws.append([])
hdr = ['费用类别','首年预算（万元）','分配说明','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k,(arr,note) in MKT.items():
    ws.append([k, round(sum(arr),2), note, ''])
ws.append(['合计',D_TOTAL,'',''])
autowidth(ws,[20,14,52,10]); wrap_all(ws, ws.max_row - len(MKT) - 1 + 1)
ws = wb.create_sheet('月度分配矩阵')
write_title(ws,'营销预算月度分配（M1~M12=2026-04~2027-03）',8)
ws.append([])
hdr = ['费用类别']+MONTHS+['合计']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k,(arr,_) in MKT.items():
    ws.append([k]+list(arr)+[round(sum(arr),2)])
ws.append(['月度合计']+MKT_M+[D_TOTAL])
autowidth(ws,[18]+[10]*12+[9]); wrap_all(ws, ws.max_row - len(MKT) - 1 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2,1,2)
for a,b in [
 ('分配闭合',f'六类费用合计{D_TOTAL}万=月度合计50.0万；Ramadan窗口M11~M12（2027-02/03）加投10.0万'),
 ('口径','营销预算为费用性质计入进入投入与当期损益；次年营销按站内+社群延续2.5万/月估算（CR-06）'),
]: ws2.append([a,b])
autowidth(ws2,[14,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,'附件04_营销首年预算分项.xlsx')); print('att04 done')

# ============ 附件05 ============
RULES = [
 ('CR-01','基准与范围',f'基准币种=人民币万元（保留两位小数）；测算对象=中东市场进入（首站沙特利雅得，线上辐射UAE）；进入投入=合规认证+物流首单+渠道保证金+营销首年四大分项；上线时点M1={LAUNCH}，首年=M1~M12（2026-04~2027-03）','与立项审批材料互为上下游，本表为成本测算底稿'),
 ('CR-02','汇率','1 SAR=1.92元；1 USD=7.2元；原币×汇率/10000=万元','测算基准日汇率，复审时按月末中间价校核'),
 ('CR-03','进口税费','关税=CIF×5%（GCC共同对外关税口径）；VAT=(CIF+关税)×15%（沙特），VAT为可抵扣进项→计入资金占用不计损益；CIF=FOB+海运+保险','VAT垫资单列是损益口径与资金占用口径的分界'),
 ('CR-04','分项边界','物流首单含首批备货货款+国际段+清关税费+仓配启动；后续补货由销售回款滚动覆盖不计入进入投入；保证金按性质拆分可退/不可退','不可把首年补货计入进入投入'),
 ('CR-05','边际贡献率','边际贡献率=毛利率45%−平台佣金15%−支付与汇损1.5%−履约仓配7%−退货与补贴2.5%=19%；毛利率已含补货段COGS与头程分摊','19%为混合类目加权口径'),
 ('CR-06','收入爬坡与费用','GMV爬坡按东南亚进入首年曲线+中东客单上调校准：M1~M12=12/22/35/50/68/90/110/130/150/165/190/210合计1,232万；固定运营费=M1~M6月5.0万（本地运营4.5+办公0.5）/M7起6.0万（+仓租续租1.0）；当月净贡献=GMV×19%−当月营销−当月固定费','营销月度分配见附件04矩阵'),
 ('CR-07','盈亏平衡与回收期',f'首个月度盈利月份=当月净贡献>0首月（M4 {FIRST_PROFIT_M[1]}）；经营累计转正=累计净贡献>0首月（M7 {FIRST_CUM_M[1]}）；稳态月度BEP GMV=（次年固定费6.0+营销摊销2.5）÷19%={BEP_GMV}万/月；投资回收期=12+（进入投入−首年净贡献）÷稳态月净贡献，稳态月净贡献=次年GMV {GMV_Y2}万×19%−2.5−6.0={SS_NET}万','回收期按次年稳态口径外推'),
 ('CR-08','汇总与复核',f'进入投入I=各分项加总={I_TOTAL}万；峰值资金占用=I+经营累计亏损谷底|{trough}|+VAT垫资{VAT}={PEAK}万；首年ROI=首年净贡献÷I；复核链=商业分析师测算→财务负责人复核→拓展VP上会签批；敏感性至少给出GMV−10%情景','测算表5张工作表为交付标准'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '测算规则CR-01~08'
write_title(ws, f'{BRAND} · 附件05 测算规则与参数口径（CR-01~08）', 4)
ws.append([])
hdr = ['规则编号','规则名称','口径/公式','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws,[9,16,100,34]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws = wb.create_sheet('收入爬坡与损益参数')
write_title(ws,'首年GMV爬坡与损益参数（依据CR-05/06）',8)
ws.append([])
hdr = ['月次','月份','GMV（万元）','边际贡献（19%）','当月营销','当月固定费','当月净贡献','累计净贡献']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in rows: ws.append(list(r))
ws.append(['合计','',GMV_Y1,round(GMV_Y1*CM_RATE,2),D_TOTAL,FIX_Y1,Y1_NET,''])
autowidth(ws,[7,10,12,14,10,11,12,12]); wrap_all(ws, ws.max_row - len(rows) - 1 + 1)
ws = wb.create_sheet('边际贡献率拆解')
ws.append(['构成项','费率','说明']); style_header(ws,1,3)
for k,v in CM.items():
    ws.append([k,f'{v*100:.1f}%' if abs(v)<1 else v, '母婴混合类目加权'])
ws.append(['边际贡献率合计',f'{CM_RATE*100:.0f}%','=45%−15%−1.5%−7%−2.5%'])
autowidth(ws,[16,10,40]); wrap_all(ws,2)
wb.save(os.path.join(ATT,'附件05_测算规则与参数口径.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '测算概况'
write_title(ws, f'{BRAND} · 中东市场进入全成本测算表（首站沙特利雅得 · M1={LAUNCH} · 依据附件05 CR-01~08）', 2)
ws.append([])
for a,b in [
 ('测算口径','基准币种人民币万元；汇率1 SAR=1.92元/1 USD=7.2元；进入投入=合规认证+物流首单+渠道保证金+营销首年；VAT垫资可抵扣计入资金占用不计损益'),
 ('进入投入合计',f'{I_TOTAL}万元 = A合规认证{A_TOTAL}+B物流首单{B_TOTAL}+C渠道保证金{C_TOTAL}+D营销首年{D_TOTAL}；另VAT垫资{VAT}万单列'),
 ('首年经营结果',f'GMV爬坡合计{GMV_Y1}万；边际贡献率19%→边际贡献{round(GMV_Y1*CM_RATE,2)}万−营销{D_TOTAL}−固定费{FIX_Y1}=首年累计净贡献+{Y1_NET}万'),
 ('盈亏平衡',f'首个月度盈利={FIRST_PROFIT_M[0]}（{FIRST_PROFIT_M[1]}，+{FIRST_PROFIT_M[6]}万）；经营累计转正={FIRST_CUM_M[0]}（{FIRST_CUM_M[1]}，累计+{FIRST_CUM_M[7]}万）；亏损谷底={trough}万（M3末）；稳态月度BEP GMV={BEP_GMV}万'),
 ('投资回收',f'缺口{GAP}万÷稳态月净贡献{SS_NET}万→回收期≈{PAYBACK:.1f}个月，预计M16（2027-07）回本；首年ROI={ROI_Y1}%'),
 ('峰值资金占用',f'{PEAK}万 = 进入投入{I_TOTAL}+经营亏损谷底{abs(trough)}+VAT垫资{VAT}'),
 ('敏感性',f'GMV−10%情景：首年净贡献{SCEN_GMV_DOWN}万，回收期延至约{SCEN_PAYBACK:.1f}个月'),
]: ws.append([a,b])
style_header(ws,2,2); autowidth(ws,[16,120]); wrap_all(ws,3)

ws = wb.create_sheet('成本分项汇总')
hdr = ['分项','金额（万元）','构成明细','附件溯源','备注']
ws.append(hdr); style_header(ws,1,len(hdr))
for a,b,c,d,e in [
 ('A 合规认证',A_TOTAL,'SABER 5.40+SFDA注册4.80+SASO食品接触4.50+清真3.00+阿语标签4.00+送检4.50+商标3.00+IOR 6.00+公司设立8.00+准入咨询4.00','附件01','一次性前置投入'),
 ('B 物流首单',B_TOTAL,'首批备货FOB 80.00+海运保险9.20+关税4.46+清关内陆2.00+海外仓启动6.00+平台头程0.60','附件02',f'另VAT垫资{VAT}万单列（可抵扣）'),
 ('C 渠道保证金',C_TOTAL,'Amazon.sa 3.28+Noon 2.88+Mumzworld 4.80+药房连锁6.72+履约预充5.76','附件03',f'可退或可抵用{REFUND}万/不可退{NONREF}万'),
 ('D 营销首年',D_TOTAL,'上市campaign 12.0+KOL 8.0+Ramadan 10.0+内容本地化5.0+站内广告12.0+社群测评3.0','附件04','费用性质，月度分配见爬坡表'),
 ('进入投入合计',I_TOTAL,'A+B+C+D','附件01~05',f'峰值资金占用{PEAK}万含VAT与经营谷底'),
]:
    ws.append([a,b,c,d,e])
autowidth(ws,[14,12,80,11,34]); wrap_all(ws,2)

ws = wb.create_sheet('月度损益爬坡')
hdr = ['月次','月份','GMV（万元）','边际贡献（19%）','当月营销','当月固定费','当月净贡献','累计净贡献']
ws.append(hdr); style_header(ws,1,len(hdr))
for r in rows: ws.append(list(r))
ws.append(['合计','',GMV_Y1,round(GMV_Y1*CM_RATE,2),D_TOTAL,FIX_Y1,Y1_NET,'M4当月转正/M7累计转正'])
autowidth(ws,[7,10,12,15,10,11,12,24]); wrap_all(ws,2)

ws = wb.create_sheet('盈亏平衡与回收期')
hdr = ['测算项','数值','口径/公式']
ws.append(hdr); style_header(ws,1,len(hdr))
for a,b,c in [
 ('首个月度盈利月份',f'{FIRST_PROFIT_M[0]}（{FIRST_PROFIT_M[1]}）',f'当月净贡献+{FIRST_PROFIT_M[6]}万首次>0'),
 ('经营累计转正月份',f'{FIRST_CUM_M[0]}（{FIRST_CUM_M[1]}）',f'累计净贡献+{FIRST_CUM_M[7]}万首次>0'),
 ('经营亏损谷底',f'{trough}万（M3末）','上市期营销前置所致，为资金占用组成部分'),
 ('稳态月度BEP GMV',f'{BEP_GMV}万/月','=（固定费6.0+次年营销摊销2.5）÷边际贡献率19%'),
 ('进入投入I',f'{I_TOTAL}万','四大分项加总（CR-08）'),
 ('首年净贡献',f'+{Y1_NET}万','=边际贡献234.08−营销50.00−固定费66.00'),
 ('回收缺口',f'{GAP}万','=I−首年净贡献'),
 ('稳态月净贡献（次年）',f'{SS_NET}万/月','=GMV 220×19%−营销2.5−固定费6.0'),
 ('投资回收期',f'≈{PAYBACK:.1f}个月','=12+缺口÷稳态月净贡献；预计第16个月（2027-07）回本'),
 ('峰值资金占用',f'{PEAK}万','=I 222.90+经营谷底26.64+VAT垫资14.05'),
 ('首年ROI',f'{ROI_Y1}%','=首年净贡献118.08÷进入投入222.90'),
 ('敏感性（GMV−10%）',f'首年净贡献{SCEN_GMV_DOWN}万/回收期≈{SCEN_PAYBACK:.1f}个月','贡献率与费用不变，仅收入下修'),
]: ws.append([a,b,c])
autowidth(ws,[22,34,62]); wrap_all(ws,2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项','内容']
ws.append(hdr); style_header(ws,1,len(hdr))
for a,b in [
 ('规则引用','测算规则见附件05 CR-01~08：币种汇率（CR-02）、进口税费与VAT口径（CR-03）、分项边界（CR-04）、边际贡献率拆解（CR-05）、爬坡与费用（CR-06）、盈亏平衡与回收期（CR-07）、汇总复核（CR-08）'),
 ('VAT口径','VAT 14.05万为可抵扣进项垫资：计入峰值资金占用，不计入损益成本；若误判为损益成本会使进入投入虚增至236.95万'),
 ('保证金口径',f'渠道保证金23.44万中17.28万可退或可抵用、6.16万不可退；退出场景收回可退部分'),
 ('补货假设','首批备货80.0万计入物流首单；M2起滚动补货由销售回款覆盖，不计入进入投入'),
 ('复核链','商业分析师测算→财务负责人复核→拓展VP上会签批；本表为立项审批材料的上游成本底稿，审批决策表另行编制'),
 ('可复算性','全部数字可由附件01~05按CR-01~08独立复算；stats.json留存计算过程证据'),
]: ws.append([a,b])
autowidth(ws,[14,120]); wrap_all(ws,2)
wb.save(os.path.join(DEL,'中东市场进入全成本测算表.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('currency_base', UNIT), ('fx', OrderedDict([('SAR', FX_SAR), ('USD', FX_USD)])),
 ('launch_m1', LAUNCH), ('tax', OrderedDict([('duty_rate', DUTY_RATE), ('vat_rate', VAT_RATE), ('cif', CIF), ('duty', DUTY), ('vat', VAT)])),
 ('buckets', OrderedDict([
   ('A_compliance', A_TOTAL),
   ('B_logistics_first_order', OrderedDict([('fob', FOB), ('units', UNITS), ('freight_usd', FREIGHT_USD), ('freight', FREIGHT), ('insurance', INSURANCE), ('duty', DUTY), ('clear_inland', 2.0), ('wh_setup', WH), ('head', HEAD), ('total', B_TOTAL), ('with_vat', B_WITH_VAT)])),
   ('C_channel_deposit', OrderedDict([('total', C_TOTAL), ('refundable', REFUND), ('non_refundable', NONREF)])),
   ('D_marketing_y1', OrderedDict([('total', D_TOTAL), ('monthly', MKT_M)])),
   ('I_total', I_TOTAL)])),
 ('margin', OrderedDict([(k, v) for k, v in CM.items()] + [('cm_rate', CM_RATE)])),
 ('y1_pnl', OrderedDict([('gmv', GMV), ('gmv_total', GMV_Y1), ('marketing_total', D_TOTAL), ('fix_total', FIX_Y1), ('monthly_net', EXP_NET), ('y1_net', Y1_NET), ('trough', trough)])),
 ('breakeven', OrderedDict([('first_profit_month', 'M4/2026-07'), ('first_cum_positive', 'M7/2026-10'), ('steady_bep_gmv', BEP_GMV)])),
 ('payback', OrderedDict([('gap', GAP), ('steady_net', SS_NET), ('payback_months', round(PAYBACK,1)), ('payback_month', 'M16/2027-07'), ('peak_funding', PEAK), ('y1_roi_pct', ROI_Y1)])),
 ('sensitivity', OrderedDict([('gmv_-10pct_net', SCEN_GMV_DOWN), ('gmv_-10pct_payback', round(SCEN_PAYBACK,1))])),
 ('closure', f'I=47.20+102.26+23.44+50.00={I_TOTAL}; 贡献234.08−营销50.00−固定66.00={Y1_NET}'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
