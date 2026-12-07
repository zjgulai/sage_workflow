#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 双11欧洲线海关放行状态跟踪 任务数据生成器
任务：7709037514232860457 关务与贸易合规工作流 > 跟踪海关放行状态（wave05 T10）
场景：双11（2025-11-11）备货欧洲线，基准日2025-11-03，14票在途报关货物
      AMS阿姆斯特丹8票→NL海外仓(AliExpress官方仓/Bol.com代发)、
      FRA法兰克福6票→DE海外仓(Amazon DE/Kaufland)，空运+海运混合
与T1/T5差异：欧洲线双口岸（AMS/FRA）而非美国LAX/JFK或东南亚SG/MY；
      双11需到货日2025-11-07；查验时限5个工作日（T1美国线4wd，勿套用）；
      金额EUR口径（T1/T5为USD）；ENS经ICS2预申报+MRN跟踪；
      CE/GPSR(EU)2019/1020欧代核查、(EU)10/2011食品接触检测、EN71送检、
      Zoll估价调增税基等EU特有监管事件与风险项
生成：
  attachments/附件01_欧洲线在途货物清单.xlsx（14票）
  attachments/附件02_海关放行状态台账.xlsx（14票）
  attachments/附件03_双11到货排期与安全库存要求.xlsx（12排期行+线路汇总）
  attachments/附件04_关务异常处置SOP与判定规则.xlsx（EU-01~06+扣留原因分类表+EU与CBP差异）
  attachments/附件05_滞期与查验成本参数.xlsx
  deliverables/双11欧洲线在途货物海关放行状态跟踪与异常处置表.xlsx
  tmp/stats.json
判定口径（附件04权威）：
  EU-01 已放行=正常；查验中申报日至基准日工作日数>5wd=异常·超期(P1)，≤5wd=关注(P2)；扣留=异常
  EU-02 P0=扣留且品类在双11到货缺口内；P1=扣留但品类不在缺口内或查验超期；P2=查验正常时限内
  EU-03 处置时限自扣留通知日起算(工作日)：CE/GPSR核查5wd/食品接触检测7wd/EN71送检7wd/
        归类质疑5wd/单证不符2wd(48h)/低报嫌疑10wd
  EU-04 覆盖量=已放行且预计入仓日≤11-07，或查验中正常时限内且预计入仓日≤11-07；扣留/超期=0；按线路×品类封顶
  EU-05 滞期天数=基准日−扣留通知日(自然日)；滞港费(海运)=max(0,滞期−5)×EUR180/天/柜、
        空港仓储费(空运)=max(0,滞期−2)×EUR130/天/票；仓储费=件数×0.30×滞期天数全程计；
        查验费仅查验中票(文检40/扫描90/开箱280/送检450)
  EU-06 放行率=已放行/在途总票数；异常=扣留+查验超期；EUR口径
本批结果：已放行5(35.7%)/查验中5(超期2+关注3)/扣留4(P0×3+P1×1)；
  缺口57,500件(需100,500/覆盖43,000)；滞期EUR32,330+查验费EUR1,190=33,520；
  风险项：FRA-04估价调增税基EUR26,250（不计合计）
"""
import json, os, sys
from datetime import date, timedelta

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

BASE = date(2025, 11, 3)           # 基准日（周一）
NEED_BY = date(2025, 11, 7)        # 双11需到货日
INSPECT_LIMIT_WD = 5               # EU-01 查验时限（工作日，EU口岸双11高峰SLA）
FREE_SEA, FREE_AIR = 5, 2          # EU-05 免费期（天）
RATE_SEA, RATE_AIR = 180, 130      # EU-05 滞港/空港仓储费（EUR/天）
STORAGE_RATE = 0.30                # 仓储费 EUR/件/天
EXAM_FEE = {'文检': 40, 'X-ray扫描': 90, '开箱查验': 280, '抽样送检': 450}
REF_PRICE_MT9 = 12.00              # FRA-04 托腹带口岸参考价 EUR/件
DECL_PRICE_MT9 = 4.50              # FRA-04 申报单价 EUR/件
D = lambda s: date.fromisoformat('2025-' + s)


def workdays(a, b):
    """a~b 区间内周一至周五天数（含两端）"""
    d, n = a, 0
    while d <= b:
        if d.weekday() < 5:
            n += 1
        d += timedelta(days=1)
    return n


def add_workdays(a, n):
    """自 a 起第 n 个工作日（a 为工作日则计入）"""
    d, c = a, 0
    while True:
        if d.weekday() < 5:
            c += 1
            if c == n:
                return d
        d += timedelta(days=1)


# ============ 在途货物清单（14票，附件01/02数据源） ============
# (票号, MRN报关号, 运单/提单号, 口岸, 渠道仓, 运输方式, 离境日, 到港日, 预计入仓日,
#  品类, 件数, 申报货值EUR, 单证状态, 清关状态, 查验类型, 申报日期, 放行日期, 扣留通知日, 扣留原因, 补充资料状态, 海关状态说明)
SHIPS = [
 ('D11-AMS-01', '25NLD110001AMS0101', 'COSU6310D11017', 'AMS', 'NL海外仓(AliExpress/Bol)', '海运', '10-01', '10-28', '11-05',
  '硅胶辅食盒FD-3', 8000, 32000, '齐全', '已放行', 'X-ray扫描', '10-28', '10-31', None, None, '无',
  'Douane X-ray扫描通过，10-31放行'),
 ('D11-AMS-02', '25NLD110002AMS0102', '074-23451892', 'AMS', 'NL海外仓(AliExpress/Bol)', '空运', '10-26', '10-28', '11-04',
  '恒温睡袋SL-200', 5000, 45000, '齐全', '已放行', '文检', '10-28', '10-30', None, None, '无',
  'Douane文检通过，10-30放行'),
 ('D11-AMS-03', '25NLD110003AMS0103', '074-23561208', 'AMS', 'NL海外仓(AliExpress/Bol)', '空运', '10-19', '10-21', '11-06',
  '婴儿牙胶TG-88', 10000, 35000, '齐全', '查验中', '抽样送检', '10-23', None, None, None, '送检中',
  'Douane抽样送检EN71-3迁移测试，实验室排队中'),
 ('D11-AMS-04', '25NLD110004AMS0104', '020-85731644', 'AMS', 'NL海外仓(AliExpress/Bol)', '空运', '10-20', '10-22', '11-04',
  '电动辅食机BL-9', 3000, 54000, 'DoC待补', '扣留', '—', '10-24', None, '10-28',
  'CE/GPSR符合性核查', 'DoC已补齐，EU责任人(欧代)备案回执待传',
  'Douane按GPSR(EU)2019/1020核查：缺CE符合性声明DoC与EU责任人信息'),
 ('D11-AMS-05', '25NLD110005AMS0105', 'MAEU8821D11452', 'AMS', 'NL海外仓(AliExpress/Bol)', '海运', '09-30', '10-24', '11-05',
  '婴儿床品BD-7', 7000, 49000, '齐全', '查验中', '开箱查验', '10-27', None, None, None, '不需要',
  'Douane开箱查验中，双11查验高峰排队'),
 ('D11-AMS-06', '25NLD110006AMS0106', '074-23601957', 'AMS', 'NL海外仓(AliExpress/Bol)', '空运', '10-29', '10-31', '11-06',
  '学饮杯SC-10', 6000, 27000, '齐全', '已放行', 'X-ray扫描', '10-31', '11-03', None, None, '无',
  'Douane X-ray扫描通过，11-03放行'),
 ('D11-AMS-07', '25NLD110007AMS0107', 'ONEY2510AMS7036', 'AMS', 'NL海外仓(AliExpress/Bol)', '海运', '09-28', '10-19', '11-05',
  '硅胶餐盘PL-6', 9000, 40500, '迁移报告待补', '扣留', '—', '10-21', None, '10-28',
  '食品接触材料检测', '(EU)10/2011迁移量检测报告待补交',
  'Douane食品接触材料核查：要求补(EU)10/2011迁移量检测报告与FCM符合性声明'),
 ('D11-AMS-08', '25NLD110008AMS0108', '020-85902113', 'AMS', 'NL海外仓(AliExpress/Bol)', '空运', '10-25', '10-27', '11-06',
  '硅胶辅食盒FD-3', 7000, 28000, '齐全', '查验中', 'X-ray扫描', '10-28', None, None, None, '不需要',
  'Douane X-ray扫描排队中，正常时限内'),
 ('D11-FRA-01', '25DED110009FRA0109', 'HLCU2509FRA1218', 'FRA', 'DE海外仓(AmazonDE/Kaufland)', '海运', '09-29', '10-27', '11-04',
  '婴儿棉袜SK-12', 12000, 21600, '齐全', '已放行', '文检', '10-28', '10-30', None, None, '无',
  'Zoll文检通过，10-30放行（汉堡港转关FRA内陆清关）'),
 ('D11-FRA-02', '25DED110010FRA0110', 'EGLV1442D10833', 'FRA', 'DE海外仓(AmazonDE/Kaufland)', '海运', '09-26', '10-26', '11-06',
  '婴儿背带CA-5', 4500, 76500, '发票待更正', '扣留', '—', '10-27', None, '10-29',
  '单证不符', '更正发票与说明函待提交（已逾48h时限）',
  'Zoll单证不符扣留：商业发票总金额与装箱单/ENS不一致（差异EUR3,200）'),
 ('D11-FRA-03', '25DED110011FRA0111', '020-77294458', 'FRA', 'DE海外仓(AmazonDE/Kaufland)', '空运', '10-27', '10-29', '11-06',
  '学饮杯SC-10', 5500, 24750, '齐全', '查验中', '开箱查验', '10-30', None, None, None, '不需要',
  'Zoll开箱查验中，正常时限内'),
 ('D11-FRA-04', '25DED110012FRA0112', '074-90381127', 'FRA', 'DE海外仓(AmazonDE/Kaufland)', '空运', '10-28', '10-30', '11-09',
  '孕妇托腹带MT-9', 3500, 15750, '待补价格凭证', '扣留', '—', '10-30', None, '10-31',
  '低报价格嫌疑', '待提供采购合同与付款凭证',
  'Zoll低报价格嫌疑扣留：申报EUR4.50/件 vs 口岸参考价EUR12.00/件'),
 ('D11-FRA-05', '25DED110013FRA0113', '020-77632901', 'FRA', 'DE海外仓(AmazonDE/Kaufland)', '空运', '10-29', '10-31', '11-08',
  '安抚巾CM-20', 9000, 22500, '齐全', '已放行', 'X-ray扫描', '10-31', '11-03', None, None, '无',
  'Zoll X-ray扫描通过，11-03放行；DE仓预约入仓11-08（双11入仓高峰改约）'),
 ('D11-FRA-06', '25DED110014FRA0114', 'MSCU7410D11965', 'FRA', 'DE海外仓(AmazonDE/Kaufland)', '海运', '10-03', '10-31', '11-10',
  '恒温睡袋SL-200', 4000, 36000, '齐全', '查验中', 'X-ray扫描', '11-03', None, None, None, '不需要',
  'Zoll X-ray扫描排队中；海运整柜到港转FRA内陆清关'),
]
assert len(SHIPS) == 14

# ============ 双11到货排期（附件03） ============
# (线路, 品类, 需到货件数, 需到货日, 口径说明)
DEMAND = [
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '硅胶辅食盒FD-3', 17000, '2025-11-07', '双11主推，安全库存口径'),
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '恒温睡袋SL-200', 11000, '2025-11-07', '双11冬款主推'),
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '学饮杯SC-10', 8000, '2025-11-07', '双11主推'),
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '婴儿牙胶TG-88', 9000, '2025-11-07', '双11引流款'),
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '婴儿床品BD-7', 6000, '2025-11-07', '双11套装搭配款'),
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '电动辅食机BL-9', 2500, '2025-11-07', '高客单主推款'),
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '硅胶餐盘PL-6', 8000, '2025-11-07', '双11套装搭配款'),
 ('DE仓(FRA→Amazon DE/Kaufland)', '婴儿棉袜SK-12', 14000, '2025-11-07', '双11走量款'),
 ('DE仓(FRA→Amazon DE/Kaufland)', '安抚巾CM-20', 10000, '2025-11-07', '双11赠品+售卖两用'),
 ('DE仓(FRA→Amazon DE/Kaufland)', '学饮杯SC-10', 5000, '2025-11-07', '双11主推，德仓补位'),
 ('DE仓(FRA→Amazon DE/Kaufland)', '恒温睡袋SL-200', 6000, '2025-11-07', '双11冬款，德仓补位'),
 ('DE仓(FRA→Amazon DE/Kaufland)', '婴儿背带CA-5', 4000, '2025-11-07', '高客单引流款'),
]
assert len(DEMAND) == 12

# ============ EU 判定规则（附件04权威） ============
RULES = [
 ('EU-01', '放行状态判定', '清关状态三态：已放行=正常；查验中=按申报日至基准日(2025-11-03)工作日数判定，>5个工作日=异常(查验超期)，≤5个工作日=关注；扣留=异常。工作日=周一至周五，申报日当日与基准日当日均计入；基准窗口内NL/DE无影响工作日数的口岸法定假日'),
 ('EU-02', '异常等级划分', 'P0=扣留且品类在双11到货缺口内（按附件03排期行，需到货日2025-11-07）；P1=扣留但品类不在双11到货缺口内，或查验中已超期；P2=查验中正常时限内（关注）；已放行=正常'),
 ('EU-03', '扣留处置时限', '处置时限自扣留通知日起算（工作日）：CE/GPSR符合性核查5个工作日、食品接触材料(EU)10/2011检测7个工作日、EN71玩具安全送检7个工作日、归类质疑5个工作日、单证不符2个工作日(48h)、低报价格嫌疑10个工作日；逾处置时限未闭环→按升级路径上报'),
 ('EU-04', '到货覆盖规则', '覆盖量=已放行且预计入仓日≤需到货日(2025-11-07)的件数，或查验中正常时限内(≤5wd)且预计入仓日≤需到货日的件数；扣留票与查验超期票覆盖量=0；同一线路×品类覆盖量按需到货件数封顶；缺口=需到货件数−覆盖量'),
 ('EU-05', '滞期与查验成本', '滞期天数=基准日−扣留通知日(自然日)；滞港费(海运)=max(0,滞期天数−免费用箱期5天)×EUR180/天/柜、空港仓储费(空运)=max(0,滞期天数−免费仓储期2天)×EUR130/天/票；仓储费=件数×EUR0.30/件/天×滞期天数全程计；查验费仅对当前查验中票按类型一次性计（文检40/X-ray扫描90/开箱查验280/抽样送检450 EUR/票），扣留票与已放行票不计查验费；低报价格嫌疑票另列海关估价调增税基=(口岸参考价−申报单价)×件数，为风险项不计入成本合计'),
 ('EU-06', '汇总口径', '放行率=已放行票数/在途总票数；异常=扣留+查验超期；关注=查验中正常时限内；到货缺口按双11需到货日2025-11-07口径；金额一律EUR'),
]
DETENTION_RULES = [
 ('CE/GPSR符合性核查', '带电产品缺CE符合性声明(DoC)或EU责任人(欧代)信息，GPSR(EU)2019/1020市场监督核查', '补交DoC与检测报告，完成EU责任人备案并回传凭证', '5个工作日', '关务专员+合规+欧代', '逾期→关务经理→法务部'),
 ('食品接触材料检测', '食品接触品（辅食盒/餐盘/学饮杯）缺(EU)10/2011迁移量检测报告或FCM符合性声明', '补交迁移量检测报告与FCM符合性声明', '7个工作日', '关务专员+供应商质检+实验室', '逾期→关务经理→法务部'),
 ('EN71玩具安全送检', '牙胶/安抚巾等玩具类EN71-1/2/3抽样送检', '跟进实验室出报告，补交EN71报告与CE技术文档', '7个工作日', '关务专员+供应商+实验室', '逾期→关务经理'),
 ('归类质疑', '申报CN 8位编码与海关认定不符，要求说明归类理由', '启动归类复核（引品目注释/BTI先例裁定），提交材质/用途/结构说明', '5个工作日', '关务专员+报关行归类师', '逾期→关务经理→法务部'),
 ('单证不符', '发票/装箱单/ENS金额或品名不一致', '核对单证差异，向海关提交更正发票与说明函', '2个工作日(48h)', '单证专员+报关行', '逾期→关务经理'),
 ('低报价格嫌疑', '申报单价明显低于口岸参考价，海关要求价格证明', '提供采购合同、付款凭证与价格构成说明', '10个工作日', '关务经理+财务', '逾期→法务部'),
]
COST_PARAMS = [
 ('滞港费DEMURRAGE(海运)', '180', 'EUR/天/柜', '40HQ柜NL/DE目的港滞期费率，AMS/FRA海运票按柜计（每票对应一个柜）'),
 ('空港仓储费(空运)', '130', 'EUR/天/票', 'AMS/FRA空港货站仓储费率，空运票按票计'),
 ('免费用箱期(海运)', '5', '天', '自扣留通知日起算，滞期天数>5天的部分计滞港费'),
 ('空港免费仓储期(空运)', '2', '天', '自扣留通知日起算，滞期天数>2天的部分计空港仓储费'),
 ('目的港仓储费', '0.30', 'EUR/件/天', 'AMS/FRA口岸仓储费率，按件数×滞期天数全程计（免费期不免）'),
 ('查验费-文检', '40', 'EUR/票', '一次性已发生费用，仅当前查验中票计'),
 ('查验费-X-ray扫描', '90', 'EUR/票', '一次性已发生费用，仅当前查验中票计'),
 ('查验费-开箱查验', '280', 'EUR/票', '一次性已发生费用，仅当前查验中票计'),
 ('查验费-抽样送检', '450', 'EUR/票', '一次性已发生费用，含EN71实验室送检费，仅当前查验中票计'),
 ('滞期天数口径', '基准日−扣留通知日', '自然日', '仅扣留票计滞期；查验中票不计滞期；扣留票与已放行票不计查验费'),
 ('口岸参考价(孕妇托腹带)', '12.00', 'EUR/件', 'Zoll估价参考价，用于低报价格嫌疑票的估价调增税基风险测算'),
 ('估价调增税基口径', '(口岸参考价−申报单价)×件数', 'EUR', '仅低报价格嫌疑票列示为风险项，不计入滞期/查验费成本合计'),
]
EU_VS_CBP = [
 ('预申报', '美国CBP：ISF 10+2（海运装船前24h）', 'EU：ENS经ICS2申报（装船前/到港前分时），凭MRN跟踪'),
 ('产品合规', '美国：FDA食品接触(FCN)、CPSC/CPC儿童产品证书', 'EU：CE/GPSR(EU)2019/1020须EU责任人(欧代)、EN71玩具、(EU)10/2011食品接触'),
 ('归类', '美国：HTS 10位+CBP绑定裁定(Binding Ruling)', 'EU：CN 8位+BTI约束性归类信息'),
 ('低值豁免', '美国：Section 321/Type86 de minimis USD800', 'EU：IOSS适用≤EUR150 B2C，无de minimis关税豁免'),
 ('进口税', '美国：关税+MPF/HMF', 'EU：关税+进口VAT（荷兰可凭Article 23许可递延）'),
 ('本批口径', '不适用：本题为EU口岸(Douane/Zoll)场景', '适用：ENS/ICS2+MRN、CE/GPSR/EN71/FCM监管事件、EUR金额、5个工作日查验SLA'),
]

# ============ 计算 ============
# 状态统计
st_cnt = {}
for s in SHIPS:
    st_cnt[s[13]] = st_cnt.get(s[13], 0) + 1
n_released, n_inspecting, n_detained = st_cnt['已放行'], st_cnt['查验中'], st_cnt['扣留']

# 查验中票工作日数与判定
inspect_wd = {s[0]: workdays(D(s[15]), BASE) for s in SHIPS if s[13] == '查验中'}
overdue = [t for t, n in inspect_wd.items() if n > INSPECT_LIMIT_WD]
watch = [t for t, n in inspect_wd.items() if n <= INSPECT_LIMIT_WD]

# 需求行键 → 排期
dem_rows = {}   # (线路简称, 品类) -> 需到货件数
for lane, cat, qty, need_by, note in DEMAND:
    dem_rows[(lane.split('(')[0], cat)] = qty


def lane_of(s):
    return 'NL仓' if s[3] == 'AMS' else 'DE仓'


# 覆盖量（EU-04）：逐票
cover = {}      # 票号 -> 覆盖件数
for s in SHIPS:
    tid, status = s[0], s[13]
    eta_in = D(s[8])
    cat, qty = s[9], s[10]
    need = dem_rows.get((lane_of(s), cat), 0)
    cv = 0
    if status == '已放行' and eta_in <= NEED_BY:
        cv = qty
    elif status == '查验中' and inspect_wd[tid] <= INSPECT_LIMIT_WD and eta_in <= NEED_BY:
        cv = qty
    cover[tid] = min(cv, need)

# 缺口表
gap_rows = []
for lane, cat, qty, need_by, note in DEMAND:
    lane_key = lane.split('(')[0]
    cv = sum(cover[s[0]] for s in SHIPS if (lane_of(s), s[9]) == (lane_key, cat))
    gap_rows.append((lane, cat, qty, cv, qty - cv))
need_total = sum(r[2] for r in gap_rows)
cover_total = sum(r[3] for r in gap_rows)
gap_total = sum(r[4] for r in gap_rows)
gap_nl = sum(r[4] for r in gap_rows if 'NL仓' in r[0])
gap_de = sum(r[4] for r in gap_rows if 'DE仓' in r[0])

# 等级判定（EU-02）
level = {}
for s in SHIPS:
    tid, cat, status = s[0], s[9], s[13]
    lane = lane_of(s)
    in_gap = any(g[0].split('(')[0] == lane and g[1] == cat and g[4] > 0 for g in gap_rows)
    if status == '已放行':
        level[tid] = '—'
    elif status == '查验中':
        level[tid] = 'P1' if inspect_wd[tid] > INSPECT_LIMIT_WD else 'P2'
    else:  # 扣留
        level[tid] = 'P0' if in_gap else 'P1'

# 滞期成本（EU-05）
det_cost = []
for s in SHIPS:
    if s[13] != '扣留':
        continue
    tid, mode, qty, noti = s[0], s[5], s[10], D(s[17])
    days = (BASE - noti).days
    free, rate = (FREE_SEA, RATE_SEA) if mode == '海运' else (FREE_AIR, RATE_AIR)
    dem = max(0, days - free) * rate
    storage = round(qty * STORAGE_RATE * days, 2)
    det_cost.append((tid, s[9], qty, s[17], days, dem, storage, dem + storage))
dem_total = sum(r[7] for r in det_cost)

# 查验费
exam_rows = [(s[0], s[14], EXAM_FEE[s[14]]) for s in SHIPS if s[13] == '查验中']
exam_total = sum(r[2] for r in exam_rows)

# 估价调增税基（风险项，仅低报嫌疑票）
uplift = round((REF_PRICE_MT9 - DECL_PRICE_MT9) * 3500, 2)

# 处置时限（EU-03）
LIMIT_WD = {'CE/GPSR符合性核查': 5, '食品接触材料检测': 7, 'EN71玩具安全送检': 7,
            '归类质疑': 5, '单证不符': 2, '低报价格嫌疑': 10}
deadlines = {}
for s in SHIPS:
    if s[13] == '扣留':
        deadlines[s[0]] = add_workdays(D(s[17]), LIMIT_WD[s[18]])

# ============ 断言（数字自洽） ============
assert n_released == 5 and n_inspecting == 5 and n_detained == 4
assert inspect_wd == {'D11-AMS-03': 8, 'D11-AMS-05': 6, 'D11-AMS-08': 5,
                      'D11-FRA-03': 3, 'D11-FRA-06': 1}
assert sorted(overdue) == ['D11-AMS-03', 'D11-AMS-05']
assert sorted(watch) == ['D11-AMS-08', 'D11-FRA-03', 'D11-FRA-06']
assert level == {'D11-AMS-01': '—', 'D11-AMS-02': '—', 'D11-AMS-03': 'P1', 'D11-AMS-04': 'P0',
                 'D11-AMS-05': 'P1', 'D11-AMS-06': '—', 'D11-AMS-07': 'P0', 'D11-AMS-08': 'P2',
                 'D11-FRA-01': '—', 'D11-FRA-02': 'P0', 'D11-FRA-03': 'P2', 'D11-FRA-04': 'P1',
                 'D11-FRA-05': '—', 'D11-FRA-06': 'P2'}
assert need_total == 100500 and cover_total == 43000 and gap_total == 57500
assert gap_nl == 35500 and gap_de == 22000
assert cover == {'D11-AMS-01': 8000, 'D11-AMS-02': 5000, 'D11-AMS-03': 0, 'D11-AMS-04': 0,
                 'D11-AMS-05': 0, 'D11-AMS-06': 6000, 'D11-AMS-07': 0, 'D11-AMS-08': 7000,
                 'D11-FRA-01': 12000, 'D11-FRA-02': 0, 'D11-FRA-03': 5000, 'D11-FRA-04': 0,
                 'D11-FRA-05': 0, 'D11-FRA-06': 0}
assert [round(r[7], 2) for r in det_cost] == [5920.0, 16380.0, 6750.0, 3280.0]
assert dem_total == 32330.0 and exam_total == 1190
assert uplift == 26250.0
assert deadlines == {'D11-AMS-04': date(2025, 11, 3), 'D11-AMS-07': date(2025, 11, 5),
                     'D11-FRA-02': date(2025, 10, 30), 'D11-FRA-04': date(2025, 11, 13)}
p0 = sorted(t for t, v in level.items() if v == 'P0')
p1 = sorted(t for t, v in level.items() if v == 'P1')
p2 = sorted(t for t, v in level.items() if v == 'P2')
assert p0 == ['D11-AMS-04', 'D11-AMS-07', 'D11-FRA-02']
assert p1 == ['D11-AMS-03', 'D11-AMS-05', 'D11-FRA-04']
assert p2 == ['D11-AMS-08', 'D11-FRA-03', 'D11-FRA-06']
print('counts:', st_cnt, '| 放行率', pct(n_released, 14), '| 缺口', gap_total, '| 滞期', dem_total, '| 查验费', exam_total)

# ============ 附件01 在途货物清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途货物清单'
write_title(ws, '棉朵BloomBaby · 海外运营中心 · 附件01 欧洲线在途货物清单（14票，基准日2025-11-03）', 13)
ws.append(['口径说明：①件数为物流件数（SKU件数合计）；②预计入仓日为货代/仓配预约口径，是EU-04覆盖判定字段；③申报货值为商业发票申报金额（EUR）；④本清单与附件02台账按票号一一关联；⑤ENS经ICS2预申报，凭MRN跟踪。', '', '', '', '', '', '', '', '', '', '', '', ''])
ws.append(['票号', 'MRN报关号', '运单/提单号', '口岸', '渠道仓', '运输方式', '离境日', '到港日', '预计入仓日', '品类', '件数', '申报货值(EUR)', '单证状态'])
style_header(ws, 3, 13)
for s in SHIPS:
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5], '2025-' + s[6], '2025-' + s[7], '2025-' + s[8], s[9], s[10], s[11], s[12]])
autowidth(ws, [13, 19, 16, 7, 27, 9, 11, 11, 12, 15, 8, 14, 14]); wrap_all(ws)
ws.append([]); ws.append(['口径', '口岸枚举=AMS(阿姆斯特丹,荷兰Douane)/FRA(法兰克福,德国Zoll)；运输方式=空运/海运；预计入仓日>需到货日2025-11-07即不覆盖双11缺口（EU-04）；D11-FRA-04孕妇托腹带MT-9为常规补货非双11排期品类；FRA海运票为汉堡港入境转法兰克福内陆清关。'])
wb.save(os.path.join(ATT, '附件01_欧洲线在途货物清单.xlsx'))

# ============ 附件02 海关放行状态台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '放行状态台账'
write_title(ws, '棉朵BloomBaby · 附件02 海关放行状态台账（14票，状态查询时间2025-11-03）', 10)
ws.append(['口径说明：①清关状态三态=已放行/查验中/扣留；②查验类型仅查验中票有值（文检/X-ray扫描/开箱查验/抽样送检）；③申报日期为向Douane/Zoll提交进口申报之日，是EU-01查验工作日数起算点；④扣留通知日期是EU-03处置时限与EU-05滞期天数起算点；⑤扣留票查验类型记"—"。', '', '', '', '', '', '', '', '', ''])
ws.append(['票号', '清关状态', '查验类型', '申报日期', '放行日期', '扣留通知日期', '扣留原因', '补充资料状态', '海关/代理状态说明', '状态查询时间'])
style_header(ws, 3, 10)
for s in SHIPS:
    ws.append([s[0], s[13], s[14], '2025-' + s[15], ('2025-' + s[16]) if s[16] else '—',
               ('2025-' + s[17]) if s[17] else '—', s[18] or '—', s[19], s[20], '2025-11-03'])
autowidth(ws, [13, 10, 11, 12, 12, 13, 20, 34, 56, 13]); wrap_all(ws)
ws.append([]); ws.append(['口径', '扣留原因枚举=CE/GPSR符合性核查/食品接触材料检测/EN71玩具安全送检/归类质疑/单证不符/低报价格嫌疑（附件04 EU-03）；本批次实际触发4类4票（CE/GPSR、食品接触检测、单证不符、低报嫌疑），EN71送检与归类质疑未触发但列入处置表备查。'])
wb.save(os.path.join(ATT, '附件02_海关放行状态台账.xlsx'))

# ============ 附件03 到货排期 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '到货排期'
write_title(ws, '棉朵BloomBaby · 附件03 双11到货排期与安全库存要求（需到货日2025-11-07）', 5)
ws.append(['口径说明：①需到货件数=双11安全库存口径下该线路×品类必须在2025-11-07前完成入仓的件数；②仅双11排期品类列入本表，孕妇托腹带MT-9等常规补货品类不在缺口口径内；③需到货日为入仓截止日（双11于2025-11-11开卖，预留4天入库上架）。', '', '', '', ''])
ws.append(['线路/渠道仓', '品类', '需到货件数', '需到货日', '口径说明'])
style_header(ws, 3, 5)
for r in DEMAND:
    ws.append(list(r))
autowidth(ws, [33, 15, 12, 12, 30]); wrap_all(ws)
ws2 = wb.create_sheet('线路汇总')
write_title(ws2, '分线路到货需求汇总', 5)
ws2.append(['口径说明：需到货件数为各品类合计；在途票数含已放行/查验中/扣留。', '', '', '', ''])
ws2.append(['线路', '需到货日', '品类数', '需到货件数合计', '当前在途票数'])
style_header(ws2, 3, 5)
ws2.append(['NL仓(AMS→AliExpress官方仓/Bol代发)', '2025-11-07', 7, sum(r[2] for r in DEMAND if 'NL仓' in r[0]), 8])
ws2.append(['DE仓(FRA→Amazon DE/Kaufland)', '2025-11-07', 5, sum(r[2] for r in DEMAND if 'DE仓' in r[0]), 6])
ws2.append(['合计', '—', 12, need_total, 14])
autowidth(ws2, [33, 12, 8, 15, 13]); wrap_all(ws2)
ws2.append([]); ws2.append(['备注', 'D11-FRA-04（孕妇托腹带MT-9）在途但不占排期行，故DE线在途6票>排期5行；排期行与覆盖票按线路×品类关联。'])
wb.save(os.path.join(ATT, '附件03_双11到货排期与安全库存要求.xlsx'))

# ============ 附件04 SOP与判定规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
write_title(ws, '棉朵BloomBaby · 海外运营中心 · 附件04 关务异常处置SOP与判定规则（EU-01~06）', 3)
ws.append(['口径说明：①本SOP为公司级关务治理规则（EU口岸版），跟踪结论须引用规则编号；②工作日=周一至周五；③金额一律EUR。', '', ''])
ws.append(['规则编号', '规则名称', '规则内容'])
style_header(ws, 3, 3)
for r in RULES:
    ws.append(list(r))
autowidth(ws, [10, 16, 125]); wrap_all(ws)
ws2 = wb.create_sheet('扣留原因分类与处置')
write_title(ws2, '扣留原因分类处置表（EU-03引用）', 6)
ws2.append(['口径说明：处置时限自扣留通知日起算（工作日）；本批次扣留4票覆盖其中4类（CE/GPSR核查/食品接触检测/单证不符/低报嫌疑），EN71送检与归类质疑本批未触发。', '', '', '', '', ''])
ws2.append(['扣留原因', '典型情形', '处置动作', '时限', '责任方', '升级路径'])
style_header(ws2, 3, 6)
for r in DETENTION_RULES:
    ws2.append(list(r))
autowidth(ws2, [20, 48, 44, 14, 26, 22]); wrap_all(ws2)
ws3 = wb.create_sheet('EU与CBP流程差异')
write_title(ws3, 'EU海关（Douane/Zoll）与美国CBP流程差异速查', 3)
ws3.append(['口径说明：本表为EU口岸场景下的口径锚点，防止误用美国线规则（如4个工作日查验阈值、FDA/CPSC监管名、USD口径）。', '', ''])
ws3.append(['环节', '美国CBP口径', 'EU口岸口径（本题适用）'])
style_header(ws3, 3, 3)
for r in EU_VS_CBP:
    ws3.append(list(r))
autowidth(ws3, [12, 52, 72]); wrap_all(ws3)
wb.save(os.path.join(ATT, '附件04_关务异常处置SOP与判定规则.xlsx'))

# ============ 附件05 成本参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成本参数'
write_title(ws, '棉朵BloomBaby · 附件05 滞期与查验成本参数（EUR口径）', 4)
ws.append(['口径说明：①滞期成本估算按EU-05公式执行；②查验费仅对当前查验中票按类型一次性计，扣留票与已放行票不计；③滞港/空港费仅计超免费期部分，仓储费全程计；④估价调增税基为风险项，不计入成本合计。', '', '', ''])
ws.append(['参数项', '数值', '单位', '口径说明'])
style_header(ws, 3, 4)
for r in COST_PARAMS:
    ws.append(list(r))
autowidth(ws, [26, 26, 12, 82]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件05_滞期与查验成本参数.xlsx'))

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '放行状态汇总'
write_title(w, '棉朵BloomBaby · 双11欧洲线在途货物海关放行状态跟踪与异常处置表（基准日2025-11-03）', 3)
w.append(['核查口径：EU-01~06（附件04）；放行率=已放行/在途总票数；需到货日2025-11-07；金额EUR。', '', ''])
w.append(['指标', '数值', '口径'])
style_header(w, 3, 3)
for r in [
 ['在途总票数', '14', '附件01全部14票（AMS 8+FRA 6）'],
 ['已放行', '5', '5/14=35.7%，放行率'],
 ['查验中', '5', '正常时限内3票（D11-AMS-08 5wd恰达上限、D11-FRA-03 3wd、D11-FRA-06 1wd）+超期2票（D11-AMS-03 8wd、D11-AMS-05 6wd）'],
 ['扣留', '4', 'CE/GPSR核查1+食品接触检测1+单证不符1+低报嫌疑1'],
 ['正常', '5', '已放行5票'],
 ['关注(P2)', '3', '查验中正常时限内：D11-AMS-08、D11-FRA-03、D11-FRA-06'],
 ['异常合计', '6', '扣留4+查验超期2；其中P0×3、P1×3'],
 ['P0级', '3', 'D11-AMS-04、D11-AMS-07、D11-FRA-02（扣留且品类在双11缺口内）'],
 ['P1级', '3', 'D11-AMS-03、D11-AMS-05（查验超期）、D11-FRA-04（扣留非双11品类）'],
 ['需到货件数', '100,500', '附件03双11排期12行合计（需到货日2025-11-07）'],
 ['覆盖量', '43,000', '覆盖率43,000/100,500=42.8%（EU-04）'],
 ['到货缺口', '57,500', 'NL仓35,500+DE仓22,000'],
 ['滞期成本', 'EUR 32,330', '扣留4票合计（EU-05）'],
 ['查验费', 'EUR 1,190', '查验中5票一次性费用（EU-05）'],
 ['异常相关成本', 'EUR 33,520', '滞期32,330+查验费1,190'],
 ['风险项：估价调增税基', 'EUR 26,250', 'D11-FRA-04低报嫌疑：(12.00−4.50)×3,500；不计入成本合计'],
 ['处置时限逾期', '1票', 'D11-FRA-02单证不符48h时限至10-30已逾期→升级关务经理；D11-AMS-04时限至11-03今日到期'],
]:
    w.append(list(r))
autowidth(w, [20, 14, 80]); wrap_all(w)

w = wbk.create_sheet('逐票跟踪明细')
write_title(w, '逐票跟踪明细与处置建议（14票）', 14)
w.append(['口径说明：①判定=EU-01状态判定结果；②工作日数=申报日至2025-11-03的周一至周五天数（含两端）；③覆盖量=EU-04规则（已放行或查验正常时限内且预计入仓日≤11-07，按需到货件数封顶）；④处置时限=EU-03自扣留通知日起算工作日。', '', '', '', '', '', '', '', '', '', '', '', '', ''])
w.append(['票号', '口岸', '渠道仓', '运输', '品类', '件数', '清关状态', '查验类型', '申报日', '工作日数', '判定', '等级', '覆盖量(件)', '处置时限与建议'])
style_header(w, 3, 14)
ACTION = {
 'D11-AMS-01': '正常跟进；预约入仓11-05≤11-07可覆盖',
 'D11-AMS-02': '正常跟进；预约入仓11-04≤11-07可覆盖',
 'D11-AMS-03': '查验超期P1：每日跟进EN71送检实验室进度，48h内取得查验结果，入仓改紧急slot',
 'D11-AMS-04': 'CE/GPSR核查P0：时限5wd至11-03今日到期，欧代备案回执今日内回传Douane，否则升级关务经理→法务',
 'D11-AMS-05': '查验超期P1：每日跟进开箱查验排队，双11查验高峰催办',
 'D11-AMS-06': '正常跟进；预约入仓11-06≤11-07可覆盖',
 'D11-AMS-07': '食品接触检测P0：(EU)10/2011迁移报告11-05前补交，催实验室出报告',
 'D11-AMS-08': '查验正常时限内P2：恰达5wd上限，跟进X-ray扫描放行',
 'D11-FRA-01': '正常跟进；预约入仓11-04≤11-07可覆盖',
 'D11-FRA-02': '单证不符P0：48h时限至10-30已逾期，更正发票即报Zoll并升级关务经理，评估DE仓改约预案',
 'D11-FRA-03': '查验正常时限内P2：跟进开箱查验放行；覆盖按需求5,000封顶',
 'D11-FRA-04': '低报嫌疑P1：时限10wd至11-13，补采购合同/付款凭证/价格构成说明；非双11品类不占缺口资源',
 'D11-FRA-05': '已放行但预约入仓11-08>11-07：申请加急改约，仍计缺口10,000件',
 'D11-FRA-06': '查验正常时限内P2(1wd)：跟进X-ray扫描；预计入仓11-10>11-07覆盖0',
}
for s in SHIPS:
    tid, status = s[0], s[13]
    if status == '已放行':
        judge = '已放行，正常履约'
        if tid == 'D11-FRA-05':
            judge = '已放行，但预约入仓晚于双11截止→覆盖0'
    elif status == '查验中':
        n = inspect_wd[tid]
        judge = f'查验中{n}个工作日' + ('>时限5个工作日(超期)' if n > INSPECT_LIMIT_WD else '≤时限5个工作日(正常时限内)')
        if tid == 'D11-FRA-06':
            judge += '；预计入仓11-10>11-07→覆盖0'
    else:
        judge = f'扣留({s[18]})'
    wd_cell = inspect_wd.get(tid, '—')
    lim = f'处置时限至{deadlines[tid].strftime("%m-%d")}' if tid in deadlines else ('持续跟进' if status == '查验中' else '—')
    w.append([s[0], s[3], s[4], s[5], s[9], s[10], s[13], s[14], '2025-' + s[15], wd_cell,
              judge, level[tid], cover[tid], lim + '；' + ACTION[tid]])
autowidth(w, [13, 7, 27, 8, 15, 8, 10, 11, 11, 9, 38, 6, 11, 62]); wrap_all(w)

w = wbk.create_sheet('到货缺口测算')
write_title(w, '到货缺口测算（EU-04覆盖规则，需到货日2025-11-07）', 7)
w.append(['口径说明：①覆盖量=已放行且预计入仓日≤11-07，或查验中正常时限内(≤5wd)且预计入仓日≤11-07的件数；②扣留票与查验超期票覆盖=0；③覆盖量按需到货件数封顶。', '', '', '', '', '', ''])
w.append(['线路', '品类', '需到货件数', '需到货日', '覆盖量(件)', '缺口(件)', '缺口成因'])
style_header(w, 3, 7)
CAUSE = {
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '硅胶辅食盒FD-3'): 'AMS-01已放行覆盖8,000+AMS-08查验时限内覆盖7,000=15,000',
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '恒温睡袋SL-200'): 'AMS-02已放行覆盖5,000',
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '学饮杯SC-10'): 'AMS-06已放行覆盖6,000',
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '婴儿牙胶TG-88'): 'AMS-03查验超期(P1)覆盖0',
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '婴儿床品BD-7'): 'AMS-05查验超期(P1)覆盖0',
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '电动辅食机BL-9'): 'AMS-04扣留(P0)覆盖0',
 ('NL仓(AMS→AliExpress官方仓/Bol代发)', '硅胶餐盘PL-6'): 'AMS-07扣留(P0)覆盖0',
 ('DE仓(FRA→Amazon DE/Kaufland)', '婴儿棉袜SK-12'): 'FRA-01已放行覆盖12,000',
 ('DE仓(FRA→Amazon DE/Kaufland)', '安抚巾CM-20'): 'FRA-05已放行但预约入仓11-08>11-07→覆盖0',
 ('DE仓(FRA→Amazon DE/Kaufland)', '学饮杯SC-10'): 'FRA-03查验时限内覆盖5,500→按需求5,000封顶',
 ('DE仓(FRA→Amazon DE/Kaufland)', '恒温睡袋SL-200'): 'FRA-06查验时限内但预计入仓11-10>11-07→覆盖0',
 ('DE仓(FRA→Amazon DE/Kaufland)', '婴儿背带CA-5'): 'FRA-02扣留(P0)覆盖0',
}
for lane, cat, qty, cv, gap in gap_rows:
    w.append([lane, cat, qty, '2025-11-07', cv, gap, CAUSE[(lane, cat)]])
w.append(['小计·NL仓', '', sum(r[2] for r in gap_rows if 'NL仓' in r[0]), '', sum(r[3] for r in gap_rows if 'NL仓' in r[0]), gap_nl, ''])
w.append(['小计·DE仓', '', sum(r[2] for r in gap_rows if 'DE仓' in r[0]), '', sum(r[3] for r in gap_rows if 'DE仓' in r[0]), gap_de, ''])
w.append(['合计', '', need_total, '', cover_total, gap_total, f'覆盖率{pct(cover_total, need_total)}'])
autowidth(w, [33, 15, 12, 12, 11, 10, 56]); wrap_all(w)

w = wbk.create_sheet('滞期成本与查验费')
write_title(w, '滞期成本与查验费估算（EU-05，仅扣留票计滞期/仅查验中票计查验费）', 10)
w.append(['口径说明：①滞期天数=基准日2025-11-03−扣留通知日(自然日)；②滞港费(海运)=max(0,滞期天数−5天)×EUR180/天/柜、空港仓储费(空运)=max(0,滞期天数−2天)×EUR130/天/票；③仓储费=件数×EUR0.30/件/天×滞期天数全程计；④查验费=查验中票按类型一次性计(文检40/扫描90/开箱280/送检450)。', '', '', '', '', '', '', '', '', ''])
w.append(['票号', '品类', '件数', '扣留通知日', '滞期天数', '免费期(天)', '滞港/空港费(EUR)', '仓储费(EUR)', '合计(EUR)', '说明'])
style_header(w, 3, 10)
NOTE = {
 'D11-AMS-04': 'CE/GPSR核查：补DoC与欧代备案回执；空运免2天×EUR130',
 'D11-AMS-07': '食品接触(EU)10/2011检测：餐盘迁移报告待补；海运超免费用箱期1天',
 'D11-FRA-02': '单证不符：发票与装箱单/ENS差EUR3,200；滞期5天=免费期→滞港费0',
 'D11-FRA-04': '低报嫌疑：申报EUR4.50/件vs参考价12.00；空运免2天×EUR130',
}
for tid, cat, qty, noti, days, dem, storage, total in det_cost:
    s = next(x for x in SHIPS if x[0] == tid)
    free = FREE_SEA if s[5] == '海运' else FREE_AIR
    w.append([tid, cat, qty, '2025-' + noti, days, free, dem, storage, total, NOTE[tid]])
w.append(['滞期合计', '', '', '', '', '', '', '', dem_total, '扣留4票'])
w.append([])
w.append(['查验费明细(查验中5票)', '', '', '', '', '', '', '', '', ''])
w.append(['票号', '查验类型', '', '', '', '', '', '', '费用(EUR)', ''])
for tid, typ, fee in exam_rows:
    w.append([tid, typ, '', '', '', '', '', '', fee, ''])
w.append(['查验费合计', '', '', '', '', '', '', '', exam_total, ''])
w.append(['异常相关成本合计', '', '', '', '', '', '', '', dem_total + exam_total, '滞期32,330+查验费1,190'])
w.append([])
w.append(['风险项(不计入合计)', '', '', '', '', '', '', '', '', ''])
w.append(['D11-FRA-04', '海关估价调增税基=(口岸参考价12.00−申报价4.50)×3,500件', '', '', '', '', '', '', uplift, '低报价格嫌疑成立时补税税基；另涉关税+进口VAT补缴与罚款风险，供法务评估'])
autowidth(w, [13, 46, 9, 12, 10, 10, 16, 13, 12, 62]); wrap_all(w)

w = wbk.create_sheet('处置时限与行动计划')
write_title(w, '处置时限与行动计划（EU-02/03）', 5)
w.append(['本页为管理建议与口径声明，供关务经理与运营中心决策参考。', '', '', '', ''])
w.append(['票号/类别', '扣留原因/状态', '时限起算', '处置时限至', '处置动作与升级'])
style_header(w, 3, 5)
for r in [
 ['D11-AMS-04', 'CE/GPSR符合性核查', '通知10-28', '2025-11-03(今日到期)', 'DoC已补齐，欧代备案回执今日内取得并回传Douane→否则升级关务经理→法务'],
 ['D11-AMS-07', '食品接触材料检测', '通知10-28', '2025-11-05', '(EU)10/2011迁移量报告与FCM符合性声明11-05前补交，催实验室出报告'],
 ['D11-FRA-02', '单证不符(48h)', '通知10-29', '2025-10-30(已逾期)', '更正发票与说明函即报Zoll，同步升级关务经理，评估DE仓改约预案'],
 ['D11-FRA-04', '低报价格嫌疑', '通知10-31', '2025-11-13', '补采购合同/付款凭证/价格构成说明，窗口内'],
]:
    w.append(list(r))
w.append([])
for r in [
 ['P0优先处置(3票)', 'D11-AMS-04(CE/GPSR)、D11-AMS-07(食品接触)、D11-FRA-02(单证)——均在双11缺口内，今日起每日早晚两报进度', '', '', ''],
 ['P1跟进(3票)', 'D11-AMS-03/D11-AMS-05查验超期：每日跟进查验进度+入仓改紧急slot；D11-FRA-04低报嫌疑窗口内补凭证', '', '', ''],
 ['P2关注(3票)', 'D11-AMS-08恰达5wd上限重点盯防；D11-FRA-03/D11-FRA-06正常时限内例行跟进防转扣留', '', '', ''],
 ['升级路径', '关务专员→关务经理→法务/财务；触发条件=处置时限逾期或缺口品类超48h未闭环（D11-FRA-02已触发、D11-AMS-04今日到期临界）', '', '', ''],
 ['缺口应对', '双11缺口57,500件(NL 35,500/DE 22,000)已同步运营中心：评估欧洲现货调拨、排播改期与空运补货预案', '', '', ''],
 ['口径说明', '判定依据附件04 EU-01~06；金额EUR；基准日2025-11-03；需到货日2025-11-07；覆盖判定字段=预计入仓日；查验时限5个工作日为EU口岸SLA（勿套用美国线4个工作日）', '', '', ''],
]:
    w.append(list(r))
autowidth(w, [18, 32, 12, 20, 80]); wrap_all(w)
wbk.save(os.path.join(DEL, '双11欧洲线在途货物海关放行状态跟踪与异常处置表.xlsx'))
print('deliverable saved')

# ============ stats.json ============
stats = {
 'baseline': '2025-11-03', 'need_by': '2025-11-07', 'promo': '双11(2025-11-11)',
 'inspect_limit_wd': INSPECT_LIMIT_WD,
 'ship_total': 14, 'lanes': {'AMS': 8, 'FRA': 6}, 'status_cnt': st_cnt,
 'release_rate': {'num': n_released, 'den': 14, 'pct': '35.7%'},
 'inspect_wd': inspect_wd, 'inspect_overdue': overdue, 'inspect_watch': watch,
 'level': level, 'p0': p0, 'p1': p1, 'p2': p2,
 'abnormal_total': 6, 'normal': 5, 'watch': 3,
 'need_total': need_total, 'cover_total': cover_total, 'cover_rate': '42.8%',
 'gap_total': gap_total, 'gap_nl': gap_nl, 'gap_de': gap_de,
 'cover': cover,
 'demurrage': {r[0]: {'days': r[4], 'dem_fee': r[5], 'storage': r[6], 'total': r[7]} for r in det_cost},
 'demurrage_total': dem_total, 'exam_fees': {r[0]: r[2] for r in exam_rows}, 'exam_total': exam_total,
 'abnormal_cost_total': dem_total + exam_total,
 'value_uplift_risk': {'D11-FRA-04': uplift},
 'deadlines': {k: v.isoformat() for k, v in deadlines.items()},
 'overdue_action': 'D11-FRA-02 (48h时限至10-30已逾期→升级)；D11-AMS-04 (时限至11-03今日到期)',
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json saved; gap', gap_total, 'dem', dem_total, 'exam', exam_total, 'uplift', uplift)
