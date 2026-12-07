#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037455094271787 关键客户销售工作流·跟踪客户合同状态：合同到期季度例行跟踪。

场景：棉朵BloomBaby 2026Q4 合同到期季度例行跟踪（例行运营视角，区别于同波 T7 异常专项）。
36份在履行/待签/已到期合同台账 → 到期六桶分桶与状态判定 → 四维风险评分 → 金额敞口与应收逾期测算
→ 续约行动清单与自动续约管理。基准日 2026-12-31，事件滚动窗口 2026-01-01~2026-12-31。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037455094271787"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
TRACK = date(2026, 12, 31)          # 季度跟踪基准日
WIN_START = date(2026, 1, 1)       # 事件滚动窗口起点（首尾日均计入；TRACK-364=2026-01-01）
NOTICE_WINDOW = 30                  # 解约通知窗口天数
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
TODAY = date.today().isoformat()
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 合同台账（附件02）：id, 客户, 客户类型, 台账状态, 生效日期, 到期日期,
# 合同期限月, 年度合同金额(元), 续约方式, 提前解约通知天数, 信用额度(元) ----------
# 续约方式 ∈ {自动续约,协商续约,一次性合同,不适用(待签署)}；待签署的生效/到期日为拟日期。
CONTRACT_ROWS = [
 ("CT-01","沪上母婴连锁有限公司","连锁母婴零售","已到期","2025-12-01","2026-11-30",24,1200000,"自动续约",60,1000000),
 ("CT-02","江南宝贝连锁商贸有限公司","连锁母婴零售","已到期","2025-09-01","2026-08-31",24,1500000,"协商续约",90,4000000),
 ("CT-03","北辰优选母婴超市","商超KA","已到期","2025-07-01","2026-06-30",12,800000,"一次性合同",0,400000),
 ("CT-04","西南童乐园连锁有限公司","连锁母婴零售","已到期","2025-10-15","2026-12-15",14,900000,"协商续约",60,450000),
 ("CT-05","华南婴贝商贸有限公司","区域经销商","已到期","2025-12-01","2026-11-30",12,1100000,"协商续约",90,3000000),
 ("CT-06","泰国曼谷乐母婴贸易有限公司","东南亚经销商","已到期","2025-07-01","2026-06-30",12,700000,"协商续约",60,1800000),
 ("CT-07","北京悦宝母婴连锁","连锁母婴零售","履行中","2025-12-31","2026-12-31",12,1000000,"协商续约",60,2500000),
 ("CT-08","广州安宝商贸有限公司","区域经销商","履行中","2026-01-10","2027-01-10",12,850000,"自动续约",90,500000),
 ("CT-09","杭州童年纪连锁母婴","连锁母婴零售","履行中","2026-01-20","2027-01-20",12,950000,"协商续约",60,2200000),
 ("CT-10","深圳前海母婴优选电商有限公司","电商平台","履行中","2025-01-28","2027-01-28",24,1300000,"自动续约",60,1500000),
 ("CT-11","成都锦官城母婴连锁","连锁母婴零售","履行中","2026-01-30","2027-01-30",12,750000,"协商续约",90,1800000),
 ("CT-12","武汉晴川母婴商贸有限公司","区域经销商","履行中","2026-02-15","2027-02-15",12,1050000,"协商续约",60,2800000),
 ("CT-13","南京金陵婴童连锁","连锁母婴零售","履行中","2025-03-01","2027-02-28",24,1400000,"自动续约",90,4000000),
 ("CT-14","西安长安母婴超市","商超KA","履行中","2026-03-05","2027-03-05",12,900000,"协商续约",60,2200000),
 ("CT-15","重庆山城母婴连锁","连锁母婴零售","履行中","2026-03-10","2027-03-10",12,1150000,"自动续约",60,3000000),
 ("CT-16","长沙湘江母婴商贸有限公司","区域经销商","履行中","2025-03-20","2027-03-20",24,1250000,"协商续约",90,800000),
 ("CT-17","天津海河母婴连锁","连锁母婴零售","履行中","2026-03-31","2027-03-31",12,800000,"自动续约",90,2000000),
 ("CT-18","青岛海岸母婴商贸有限公司","区域经销商","履行中","2026-04-15","2027-04-15",12,1350000,"协商续约",60,3500000),
 ("CT-19","马来西亚吉隆坡安佑商贸有限公司","东南亚经销商","履行中","2025-05-01","2027-05-01",24,1600000,"自动续约",90,1000000),
 ("CT-20","昆明滇池母婴连锁","连锁母婴零售","履行中","2026-05-20","2027-05-20",12,980000,"协商续约",60,2600000),
 ("CT-21","越南河内童伴商行有限公司","东南亚经销商","履行中","2025-06-01","2027-06-01",24,1500000,"自动续约",60,1000000),
 ("CT-22","郑州中原母婴连锁","连锁母婴零售","履行中","2026-06-15","2027-06-15",12,880000,"协商续约",90,300000),
 ("CT-23","印尼雅加达小宝贸易有限公司","东南亚经销商","履行中","2025-07-01","2027-06-29",24,1200000,"自动续约",90,500000),
 ("CT-24","合肥巢湖母婴商贸有限公司","区域经销商","履行中","2026-08-15","2027-08-15",12,1100000,"协商续约",60,2800000),
 ("CT-25","新加坡环球母婴私人有限公司","东南亚经销商","履行中","2025-10-01","2027-09-30",24,1700000,"自动续约",90,5000000),
 ("CT-26","福州榕城母婴连锁","连锁母婴零售","履行中","2026-10-20","2027-10-20",12,920000,"协商续约",60,2400000),
 ("CT-27","菲律宾马尼拉欣悦母婴有限公司","东南亚经销商","履行中","2025-11-15","2027-11-15",24,1450000,"自动续约",60,3800000),
 ("CT-28","南昌赣江母婴商贸有限公司","区域经销商","履行中","2026-12-31","2027-12-31",12,1000000,"协商续约",90,2600000),
 ("CT-29","苏州金鸡湖母婴连锁","连锁母婴零售","履行中","2026-04-01","2028-03-31",24,1800000,"自动续约",90,5000000),
 ("CT-30","泰国清迈雅欣母婴贸易有限公司","东南亚经销商","履行中","2026-07-01","2028-06-30",24,1550000,"协商续约",90,4200000),
 ("CT-31","大连滨海母婴连锁有限公司","连锁母婴零售","待签署","2027-01-10","2028-01-10",12,1050000,"不适用",0,2500000),
 ("CT-32","香港环球母婴采购有限公司","港澳经销商","待签署","2027-01-20","2029-01-20",24,2200000,"不适用",0,6000000),
 ("CT-33","厦门鹭岛母婴连锁","连锁母婴零售","待签署","2027-02-01","2028-02-01",12,980000,"不适用",0,2400000),
 ("CT-34","柬埔寨金边暖阳母婴商行有限公司","东南亚经销商","待签署","2027-02-15","2029-02-15",24,2400000,"不适用",0,6500000),
 ("CT-35","石家庄冀中母婴连锁","连锁母婴零售","待签署","2027-03-01","2028-03-01",12,1120000,"不适用",0,2800000),
 ("CT-36","兰州黄河母婴商贸有限公司","区域经销商","待签署","2027-01-05","2027-07-05",6,480000,"不适用",0,1200000),
]
# ---------- 应收账龄台账（附件03）：contract -> (应收总额,已回款总额,应收余额,未到期应收,
# 应收逾期合计,逾期1-30天,逾期31-60天,逾期61-90天,逾期90天以上,最长逾期天数) ----------
# 勾稽：余额=总额-已回款；余额=未到期+逾期合计；逾期合计=四账龄桶之和。
AR_DATA = {
 "CT-01":(2400000,1500000,900000,0,900000,200000,300000,200000,200000,118),
 "CT-02":(3000000,1800000,1200000,0,1200000,400000,400000,200000,200000,132),
 "CT-03":(800000,550000,250000,0,250000,50000,100000,50000,50000,105),
 "CT-04":(1050000,700000,350000,0,350000,150000,100000,50000,50000,98),
 "CT-05":(1100000,950000,150000,0,150000,150000,0,0,0,25),
 "CT-06":(700000,700000,0,0,0,0,0,0,0,0),
 "CT-07":(1000000,600000,400000,200000,200000,100000,100000,0,0,45),
 "CT-08":(850000,400000,450000,0,450000,150000,150000,100000,50000,95),
 "CT-09":(950000,700000,250000,150000,100000,100000,0,0,0,20),
 "CT-10":(2600000,1400000,1200000,600000,600000,200000,200000,100000,100000,110),
 "CT-11":(750000,750000,0,0,0,0,0,0,0,0),
 "CT-12":(1050000,800000,250000,250000,0,0,0,0,0,0),
 "CT-13":(2800000,2000000,800000,500000,300000,300000,0,0,0,28),
 "CT-14":(900000,500000,400000,0,400000,200000,200000,0,0,52),
 "CT-15":(1150000,900000,250000,250000,0,0,0,0,0,0),
 "CT-16":(2500000,1800000,700000,0,700000,300000,200000,100000,100000,120),
 "CT-17":(800000,800000,0,0,0,0,0,0,0,0),
 "CT-18":(1350000,1100000,250000,250000,0,0,0,0,0,0),
 "CT-19":(3200000,2400000,800000,0,800000,400000,200000,100000,100000,125),
 "CT-20":(980000,980000,0,0,0,0,0,0,0,0),
 "CT-21":(3000000,2100000,900000,500000,400000,200000,100000,50000,50000,100),
 "CT-22":(880000,600000,280000,0,280000,80000,100000,50000,50000,96),
 "CT-23":(2400000,1900000,500000,0,500000,250000,150000,50000,50000,102),
 "CT-24":(1100000,950000,150000,150000,0,0,0,0,0,0),
 "CT-25":(3400000,2700000,700000,400000,300000,100000,100000,50000,50000,100),
 "CT-26":(920000,920000,0,0,0,0,0,0,0,0),
 "CT-27":(2900000,2300000,600000,0,600000,300000,200000,50000,50000,108),
 "CT-28":(1000000,1000000,0,0,0,0,0,0,0,0),
 "CT-29":(3600000,3000000,600000,600000,0,0,0,0,0,0),
 "CT-30":(3100000,2600000,500000,500000,0,0,0,0,0,0),
 "CT-31":(0,0,0,0,0,0,0,0,0,0),
 "CT-32":(0,0,0,0,0,0,0,0,0,0),
 "CT-33":(0,0,0,0,0,0,0,0,0,0),
 "CT-34":(0,0,0,0,0,0,0,0,0,0),
 "CT-35":(0,0,0,0,0,0,0,0,0,0),
 "CT-36":(0,0,0,0,0,0,0,0,0,0),
}

# ---------- 续约与通知台账（附件04）：contract -> (解约通知状态,续约谈判状态,最近沟通日期,
# 目标合同金额,责任销售,跟进备注)；解约通知截止日 = 到期日-提前解约通知天数（待签署=拟生效日-7） ----------
RENEWAL_DATA = {
 "CT-01":("未发出","未启动","2026-11-20",1260000,"苏映雪","自动续约条款已生效，需补签新合同文本"),
 "CT-02":("未发出","方案报价","2026-11-28",1575000,"林晚晴","续约报价已提交客户财务审核"),
 "CT-03":("不适用","无需续约","2026-09-15",0,"陈牧野","合同期满自然终止，进入回款清收"),
 "CT-04":("未发出","未启动","2026-08-30",945000,"周既明","到期已超45天仍未启动续约，需立即决策"),
 "CT-05":("未发出","已签新约","2026-12-05",1155000,"顾长风","新合同已签署待归档"),
 "CT-06":("已发出","已终止","2026-10-10",0,"何田田","双方确认终止，剩余应收转入清收"),
 "CT-07":("未发出","意向沟通","2026-12-18",1050000,"江晚舟","客户已表达续约意向待输出方案"),
 "CT-08":("未发出","未启动","2026-09-25",892500,"沈知微","解约通知窗口已过，自动续约将生效"),
 "CT-09":("未发出","未启动","2026-11-30",997500,"林晚晴","建议本周启动续约评估"),
 "CT-10":("已发出","方案报价","2026-12-10",1365000,"陈牧野","已发解约通知，客户同时谈判新条款"),
 "CT-11":("未发出","意向沟通","2026-12-22",787500,"苏映雪","续约意向确认中"),
 "CT-12":("未发出","未启动","2026-11-15",1102500,"周既明","建议12月内启动评估"),
 "CT-13":("未发出","法务审核","2026-12-12",1470000,"顾长风","续约协议法务审核中"),
 "CT-14":("未发出","意向沟通","2026-12-19",945000,"何田田","意向沟通阶段"),
 "CT-15":("未发出","方案报价","2026-12-16",1207500,"江晚舟","解约通知窗口期内需决策"),
 "CT-16":("未发出","未启动","2026-11-08",1312500,"沈知微","建议启动续约评估"),
 "CT-17":("未发出","意向沟通","2026-12-28",840000,"林晚晴","通知截止日即基准日，需今日决策"),
 "CT-18":("未发出","方案报价","2026-11-22",1417500,"陈牧野","续约方案报价已发"),
 "CT-19":("未发出","未启动","2026-10-30",1680000,"苏映雪","自动续约条款在效"),
 "CT-20":("未发出","意向沟通","2026-12-08",1029000,"周既明","常规意向维护"),
 "CT-21":("未发出","法务审核","2026-12-14",1575000,"顾长风","续约协议法务审核中"),
 "CT-22":("未发出","未启动","2026-11-19",924000,"何田田","建议下季启动评估"),
 "CT-23":("未发出","意向沟通","2026-12-20",1260000,"江晚舟","常规意向维护"),
 "CT-24":("未发出","未启动","2026-09-28",1155000,"沈知微","下季纳入跟踪"),
 "CT-25":("未发出","方案报价","2026-11-25",1785000,"林晚晴","续约方案报价已发"),
 "CT-26":("未发出","意向沟通","2026-12-03",966000,"陈牧野","常规意向维护"),
 "CT-27":("未发出","未启动","2026-10-12",1522500,"苏映雪","下季纳入跟踪"),
 "CT-28":("未发出","意向沟通","2026-12-17",1050000,"周既明","年度末例行回访"),
 "CT-29":("未发出","未启动","2026-11-10",1890000,"顾长风","远期合同年度跟踪"),
 "CT-30":("未发出","意向沟通","2026-12-06",1627500,"何田田","远期合同年度跟踪"),
 "CT-31":("不适用","待签署跟进","2026-12-20",1050000,"江晚舟","拟生效前需完成签署"),
 "CT-32":("不适用","待签署跟进","2026-12-15",2200000,"沈知微","香港主体尽调与签署并行"),
 "CT-33":("不适用","待签署跟进","2026-12-22",980000,"林晚晴","拟生效前需完成签署"),
 "CT-34":("不适用","待签署跟进","2026-12-18",2400000,"陈牧野","东南亚新市场准入签署中"),
 "CT-35":("不适用","待签署跟进","2026-12-24",1120000,"苏映雪","拟生效前需完成签署"),
 "CT-36":("不适用","待签署跟进","2026-12-26",480000,"周既明","签署截止日迫近需加急"),
}
# ---------- 风险事件台账（附件05）：(合同编号,事件类型,事件日期,严重程度,状态,事件说明) ----------
# 有效事件 = 日期∈[2026-01-01,2026-12-31] 且 状态≠已撤销；窗口外/撤销仅作排除证据。
# 设计分布：有效61（重大5：CT-01/02/10/13/19，进行中19），排除13（窗口外9+撤销4）。
EVENT_ROWS = [
 # CT-01（有效2：1进行中/1已结案，重大1）
 ("CT-01","逾期回款提醒","2026-02-10","重大","进行中","Q4账期逾期90天以上账龄持续上升"),
 ("CT-01","账龄恶化预警","2026-05-18","一般","已结案","部分账龄由60-90天迁移至90天以上"),
 # CT-02（有效3：1进行中/2结案处理，重大1）
 ("CT-02","逾期回款提醒","2026-03-05","重大","进行中","逾期132天为全台账最长，已发律师函"),
 ("CT-02","投诉升级","2026-06-22","一般","已结案","门店端投诉促销资源支持不到位"),
 ("CT-02","法务函件","2026-09-14","一般","已处理","催收函件已送达，客户承诺分期"),
 # CT-03（有效3：1进行中/2结案处理）
 ("CT-03","逾期回款提醒","2026-04-12","一般","进行中","一次性合同到期后回款未清"),
 ("CT-03","账龄恶化预警","2026-08-20","一般","已结案","90天以上账龄占比升至20%"),
 ("CT-03","质量索赔","2026-11-05","一般","已处理","批次抽检不合格索赔已协商"),
 # CT-04（窗口外1）
 ("CT-04","逾期回款提醒","2025-11-20","一般","已结案","上年同期逾期提醒，已结清"),
 # CT-05（有效3：1进行中/2结案处理）
 ("CT-05","逾期回款提醒","2026-02-25","一般","进行中","新签约首季回款出现逾期"),
 ("CT-05","账龄恶化预警","2026-06-15","一般","已结案","1-30天账龄未按期回笼"),
 ("CT-05","回款承诺","2026-10-08","一般","已处理","客户承诺11月底前清偿150000元"),
 # CT-06（有效3：1进行中/2结案处理）
 ("CT-06","逾期回款提醒","2026-03-18","一般","进行中","东南亚渠道汇率波动影响回款"),
 ("CT-06","履约延迟","2026-07-02","一般","已结案","雨季物流延误致交付推迟两周"),
 ("CT-06","渠道冲突","2026-10-25","一般","已处理","线上线下价格冲突已调和"),
 # CT-07（有效2：1进行中/1结案）
 ("CT-07","账龄恶化预警","2026-09-10","一般","已结案","逾期账龄由31-60天迁移"),
 ("CT-07","续约谈判进展","2026-12-18","一般","进行中","客户已表达续约意向，方案输出中"),
 # CT-08（有效3：1进行中/2结案处理）
 ("CT-08","投诉升级","2026-04-08","一般","已结案","门店陈列执行投诉已整改"),
 ("CT-08","账龄恶化预警","2026-08-15","一般","进行中","自动续约条款下回款仍逾期95天"),
 ("CT-08","价格异议","2026-11-20","一般","已处理","年度返利计算口径异议已澄清"),
 # CT-09（有效3：1进行中/2结案处理）
 ("CT-09","逾期回款提醒","2026-05-22","一般","已结案","部分订单逾期20天"),
 ("CT-09","续约谈判进展","2026-10-30","一般","进行中","续约意向沟通进行中"),
 ("CT-09","订单取消","2026-12-08","一般","已处理","大促备货订单取消已冲减应收"),
 # CT-10（有效3：1进行中/2结案处理，重大1）
 ("CT-10","逾期回款提醒","2026-03-28","重大","进行中","电商平台账期拉长，逾期110天"),
 ("CT-10","账龄恶化预警","2026-07-19","一般","已结案","61-90天账龄新增"),
 ("CT-10","售后纠纷","2026-11-12","一般","已处理","平台售后纠纷3起已了结"),
 # CT-11（有效4：1进行中/3结案处理）
 ("CT-11","逾期回款提醒","2026-04-05","一般","已结案","新签首季小额逾期已结清"),
 ("CT-11","投诉升级","2026-09-16","一般","进行中","促销物料延迟投诉处理中"),
 ("CT-11","续约谈判进展","2026-12-15","一般","已结案","续约意向确认，待输出方案"),
 ("CT-11","交付延误","2026-12-22","一般","已处理","年末配送高峰延误已补发"),
 # CT-12（有效1：进行中）
 ("CT-12","回款承诺","2026-11-08","一般","进行中","客户承诺分两期回款待跟踪"),
 # CT-13（有效3：1进行中/2结案，重大1）
 ("CT-13","法务函件","2026-05-30","一般","进行中","续约协议法务审核流程中"),
 ("CT-13","账龄恶化预警","2026-09-25","一般","已结案","1-30天账龄300000元待回收"),
 ("CT-13","续约谈判进展","2026-12-12","重大","已结案","续约条款重大调整：账期延长至90天"),
 # CT-14（有效3：1进行中/2结案处理）
 ("CT-14","逾期回款提醒","2026-06-18","一般","进行中","逾期账龄52天持续"),
 ("CT-14","投诉升级","2026-10-14","一般","已结案","陈列费用分摊投诉已协商"),
 ("CT-14","账龄恶化预警","2026-12-05","一般","已处理","31-60天账龄占比上升"),
 # CT-15（窗口外1）
 ("CT-15","逾期回款提醒","2025-12-10","一般","已结案","上年末逾期提醒已结清"),
 # CT-16（有效3：1进行中/2结案处理 + 撤销1）
 ("CT-16","逾期回款提醒","2026-04-22","一般","进行中","逾期120天，已列入重点观察"),
 ("CT-16","法务函件","2026-08-30","一般","已结案","律师函已发出"),
 ("CT-16","账龄恶化预警","2026-11-28","一般","已处理","90天以上账龄新增100000元"),
 ("CT-16","价格异议","2026-05-30","一般","已撤销","客户误读返利条款，核实后撤销"),
 # CT-17（有效1：进行中）
 ("CT-17","续约谈判进展","2026-12-28","一般","进行中","通知截止日当日，续约决策待定"),
 # CT-18（窗口外1）
 ("CT-18","履约延迟","2025-10-18","一般","已结案","上年物流延误已了结"),
 # CT-19（有效3：1进行中/2结案处理，重大1）
 ("CT-19","逾期回款提醒","2026-05-15","重大","进行中","东南亚经销逾期125天，信用额度接近上限"),
 ("CT-19","投诉升级","2026-09-08","一般","已结案","市场费用报销流程投诉已整改"),
 ("CT-19","账龄恶化预警","2026-11-30","一般","已处理","90天以上账龄占比升至12.5%"),
 # CT-20（有效1：已处理）
 ("CT-20","回款承诺","2026-11-25","一般","已处理","客户承诺12月内清偿尾款"),
 # CT-21（有效3：0进行中/3结案 + 撤销1）
 ("CT-21","逾期回款提醒","2026-06-05","一般","已结案","逾期100天账龄已部分回收"),
 ("CT-21","续约谈判进展","2026-10-20","一般","已处理","续约意向确认，法务审核启动"),
 ("CT-21","法务函件","2026-12-08","一般","已结案","续约协议条款确认函已签发"),
 ("CT-21","账龄恶化预警","2026-07-14","一般","已撤销","账龄波动系季节性备货，核实后撤销"),
 # CT-22（有效3：1进行中/2结案处理）
 ("CT-22","逾期回款提醒","2026-07-12","一般","进行中","信用额度利用率93%，逾期96天"),
 ("CT-22","质量索赔","2026-10-28","一般","已结案","门店抽检问题已赔付"),
 ("CT-22","续约谈判进展","2026-12-16","一般","已处理","续约意向初步沟通"),
 # CT-23（有效3：0进行中/3结案 + 撤销1）
 ("CT-23","逾期回款提醒","2026-08-05","一般","已结案","印尼市场汇率波动致回款延迟"),
 ("CT-23","投诉升级","2026-11-10","一般","已处理","渠道窜货投诉已处理"),
 ("CT-23","回款承诺","2026-12-20","一般","已结案","客户承诺分批回款"),
 ("CT-23","渠道冲突","2026-06-11","一般","已撤销","渠道冲突系区域调整误报，撤销"),
 # CT-24（窗口外1）
 ("CT-24","账龄恶化预警","2025-11-05","一般","已结案","上年账龄预警已处理"),
 # CT-25（有效3：0进行中/3结案）
 ("CT-25","逾期回款提醒","2026-07-20","一般","已结案","新加坡市场回款正常推进"),
 ("CT-25","续约谈判进展","2026-10-25","一般","已处理","续约方案报价已发"),
 ("CT-25","账龄恶化预警","2026-12-10","一般","已结案","100天账龄占比下降"),
 # CT-26（有效1：已处理）
 ("CT-26","回款承诺","2026-11-15","一般","已处理","尾款回款承诺已兑现"),
 # CT-27（有效3：1进行中/2结案 + 撤销1）
 ("CT-27","逾期回款提醒","2026-08-18","一般","进行中","菲律宾市场回款逾期108天"),
 ("CT-27","法务函件","2026-11-05","一般","已结案","催收函件已送达"),
 ("CT-27","续约谈判进展","2026-12-14","一般","已处理","续约意向初步沟通"),
 ("CT-27","投诉升级","2026-04-02","一般","已撤销","投诉核实为误会，撤销"),
 # CT-28（窗口外1）
 ("CT-28","履约延迟","2025-09-30","一般","已结案","上年履约延误已了结"),
 # CT-29（窗口外1）
 ("CT-29","价格异议","2025-08-14","一般","已结案","上年价格异议已协商"),
 # CT-30（有效1：进行中）
 ("CT-30","续约谈判进展","2026-12-22","一般","进行中","远期合同纳入下季跟踪"),
 # CT-31（窗口外1）
 ("CT-31","履约延迟","2025-12-28","一般","已结案","签约前履约沟通记录"),
 # CT-32（窗口外1）
 ("CT-32","逾期回款提醒","2025-10-22","一般","已结案","尽调期历史回款记录"),
 # CT-33/34/35（无事件）
 # CT-36（窗口外1，边界：2025-12-31恰在窗口外）
 ("CT-36","逾期回款提醒","2025-12-31","一般","已结案","历史逾期提醒，恰在窗口起点前一日"),
]
# ---------- 派生模型：36份合同逐份计算分桶/状态/敞口/逾期/风险/续约 ----------
BUCKETS = ["已到期","30天内到期","31-90天","91-180天","181-365天","365天以上"]
def bucket_of(x):
    if x < 0: return "已到期"
    if x <= 30: return "30天内到期"
    if x <= 90: return "31-90天"
    if x <= 180: return "91-180天"
    if x <= 365: return "181-365天"
    return "365天以上"

def in_window(d): return WIN_START <= d <= TRACK
def event_flags(e):
    _cid,typ,ds,sev,st,note = e
    d = dt(ds); w = in_window(d); valid = w and st != "已撤销"
    return {"in_window":int(w),"valid":int(valid),"major":int(valid and sev=="重大"),"open":int(valid and st=="进行中")}

EV_BY_CID = {r[0]:[] for r in CONTRACT_ROWS}
for e in EVENT_ROWS:
    EV_BY_CID[e[0]].append(e)
assert len(EVENT_ROWS) == 74 and sum(len(v) for v in EV_BY_CID.values()) == 74

ACTION_MAP = [  # 动作类型, 主责岗位, 优先级, SLA天数（续约行动清单映射表，行序即VLOOKUP序）
 ("催签跟进：确认条款并锁定生效计划","合同管理员",2,5),
 ("新约归档：完成签署归档与履约系统切换","合同管理员",2,3),
 ("加速续约谈判：完成商务条款与审批","客户成功经理",2,7),
 ("紧急续约决策：启动续约谈判或确认终止","客户成功经理",1,5),
 ("自动续约生效：补签确认文件并更新台账","合同管理员",3,10),
 ("终止交接：清收应收、确认终止与资料归档","销售运营专员",4,15),
 ("推进续约意向：输出报价方案与条款","海外销售经理",4,21),
 ("自动续约锁定：确认续约条款并衔接新合同","合同管理员",3,10),
 ("终止交接准备：解约通知已发出，按期移交","销售运营专员",2,15),
 ("解约通知窗口：决策是否续约并在截止日前发出通知","客户成功经理",1,10),
 ("启动续约评估：输出续约建议与商务计划","海外销售经理",3,30),
 ("常规监控：自动续约条款在效，按季复核","销售运营专员",5,30),
 ("常规跟进：季度回访与风险观察，纳入下季清单","销售运营专员",5,45),
 ("年度跟踪：远期合同纳入下季清单","销售运营专员",5,60),
]
ACTION_BASIS = {
 "催签跟进：确认条款并锁定生效计划":"台账状态=待签署，按拟生效日倒排催签",
 "新约归档：完成签署归档与履约系统切换":"已到期且续约谈判状态=已签新约",
 "加速续约谈判：完成商务条款与审批":"续约谈判处于方案报价/法务审核阶段",
 "紧急续约决策：启动续约谈判或确认终止":"已到期+协商续约+谈判未启动",
 "自动续约生效：补签确认文件并更新台账":"自动续约条款+通知截止已过+未发通知",
 "终止交接：清收应收、确认终止与资料归档":"到期终止/一次性合同/无需续约",
 "推进续约意向：输出报价方案与条款":"续约谈判状态=意向沟通",
 "自动续约锁定：确认续约条款并衔接新合同":"自动续约+通知窗口已过未发通知",
 "终止交接准备：解约通知已发出，按期移交":"解约通知状态=已发出",
 "解约通知窗口：决策是否续约并在截止日前发出通知":"距通知截止≤30天且未发出",
 "启动续约评估：输出续约建议与商务计划":"协商续约+谈判未启动+进入续约窗口",
 "常规监控：自动续约条款在效，按季复核":"自动续约条款在效且未到窗口",
 "常规跟进：季度回访与风险观察，纳入下季清单":"履行中常规季度跟进",
 "年度跟踪：远期合同纳入下季清单":"剩余天数>365远期跟踪",
}

def risk_dims(m):
    ar = m["ar"]
    d1 = 0 if ar["maxdays"] == 0 else 5 if ar["maxdays"] <= 30 else 10 if ar["maxdays"] <= 60 else 15 if ar["maxdays"] <= 90 else 20 if ar["maxdays"] <= 120 else 25
    ac = m["valid_events"]
    d2 = min(25, (0 if ac == 0 else 8 if ac == 1 else 15 if ac == 2 else 25) + (5 if m["major_events"] > 0 else 0))
    bal, cred = ar["balance"], m["credit"]
    ratio = bal / cred if cred else 0
    d3 = 0 if bal == 0 else 25 if ratio >= 0.95 else 18 if ratio >= 0.85 else 12 if ratio >= 0.70 else 5 if ratio >= 0.50 else 0
    kd = m["key_days"]
    d4 = 0 if kd > 365 else 4 if kd > 180 else 8 if kd > 90 else 14 if kd > 30 else 20 if kd >= 0 else 22
    return d1, d2, d3, d4

def action_for(m):
    if m["status"] == "待签署": return "催签跟进：确认条款并锁定生效计划"
    if m["status"] == "已到期":
        if m["talk"] == "已签新约": return "新约归档：完成签署归档与履约系统切换"
        if m["talk"] in ("方案报价","法务审核"): return "加速续约谈判：完成商务条款与审批"
        if m["talk"] == "意向沟通": return "推进续约意向：输出报价方案与条款"
        if m["auto_flag"]: return "自动续约生效：补签确认文件并更新台账"
        if m["mode"] == "协商续约" and m["talk"] == "未启动": return "紧急续约决策：启动续约谈判或确认终止"
        return "终止交接：清收应收、确认终止与资料归档"
    if m["x"] <= 90:
        if m["notice_window"]: return "解约通知窗口：决策是否续约并在截止日前发出通知"
        if m["notice_status"] == "已发出": return "终止交接准备：解约通知已发出，按期移交"
        if m["talk"] in ("方案报价","法务审核"): return "加速续约谈判：完成商务条款与审批"
        if m["talk"] == "意向沟通": return "推进续约意向：输出报价方案与条款"
        if m["auto_flag"]: return "自动续约锁定：确认续约条款并衔接新合同"
        if m["mode"] == "协商续约" and m["talk"] == "未启动": return "启动续约评估：输出续约建议与商务计划"
        if m["mode"] == "自动续约": return "常规监控：自动续约条款在效，按季复核"
        return "常规跟进：季度回访与风险观察，纳入下季清单"
    if m["x"] <= 365: return "常规跟进：季度回访与风险观察，纳入下季清单"
    return "年度跟踪：远期合同纳入下季清单"

MVALUES = []
for r in CONTRACT_ROWS:
    cid, cust, ctype, status, eff_s, exp_s, term_mo, annual, mode, nd, credit = r
    eff, exp = dt(eff_s), dt(exp_s)
    x = (exp - TRACK).days; term_days = (exp - eff).days
    total = money(D(annual) * D(term_mo) / D(12))
    remaining = 0.0 if (status == "待签署" or x <= 0) else float(money(total * D(x) / D(term_days)))
    ar_t = AR_DATA[cid]
    ar = {"total":float(ar_t[0]),"paid":float(ar_t[1]),"balance":float(ar_t[2]),"undue":float(ar_t[3]),
          "overdue":float(ar_t[4]),"b1":float(ar_t[5]),"b2":float(ar_t[6]),"b3":float(ar_t[7]),
          "b4":float(ar_t[8]),"maxdays":ar_t[9]}
    rn = RENEWAL_DATA[cid]
    notice_dl = (eff if status == "待签署" else exp) - timedelta(days=(7 if status == "待签署" else nd))
    days_n = (notice_dl - TRACK).days
    auto_flag = int(mode == "自动续约" and rn[0] == "未发出" and days_n < 0)
    notice_window = int(mode in ("自动续约","协商续约") and rn[0] == "未发出" and 0 <= days_n <= NOTICE_WINDOW)
    evs = [event_flags(e) for e in EV_BY_CID[cid]]
    m = {"id":cid,"customer":cust,"ctype":ctype,"status":status,"eff":eff,"exp":exp,
         "term_mo":term_mo,"annual":float(annual),"mode":mode,"notice_d":nd,"credit":float(credit),
         "x":x,"term_days":term_days,"total":float(total),"remaining":remaining,
         "bucket":bucket_of(x),"ar":ar,
         "notice_dl":notice_dl,"days_n":days_n,"auto_flag":auto_flag,"notice_window":notice_window,
         "notice_status":rn[0],"talk":rn[1],"last_contact":dt(rn[2]),"target":float(rn[3]),
         "owner_name":rn[4],"note":rn[5],
         "valid_events":sum(e["valid"] for e in evs),"major_events":sum(e["major"] for e in evs),
         "open_events":sum(e["open"] for e in evs)}
    m["key_days"] = (eff - TRACK).days if status == "待签署" else x
    if status == "待签署": m["track_status"] = "待签署"
    elif status == "已到期":
        m["track_status"] = ("已到期·续约已签" if rn[1] == "已签新约" else
                             "已到期·自动续约生效" if auto_flag else "已到期·待处置")
    else: m["track_status"] = "履行中"
    d1,d2,d3,d4 = risk_dims(m); m.update(d1=d1,d2=d2,d3=d3,d4=d4,score=d1+d2+d3+d4)
    m["level"] = "高风险" if m["score"] >= 70 else "中风险" if m["score"] >= 40 else "低风险"
    m["exposure"] = float(money(D(remaining) + D(ar["balance"])))
    m["action"] = action_for(m)
    amap = {a:(o,p,s) for a,o,p,s in ACTION_MAP}
    m["act_owner"],m["act_pri"],m["sla"] = amap[m["action"]]
    m["act_pri"] = 1 if (m["action"] == "催签跟进：确认条款并锁定生效计划" and m["key_days"] <= 14) else m["act_pri"]
    if m["action"] == "催签跟进：确认条款并锁定生效计划": m["act_deadline"] = eff - timedelta(days=7)
    elif m["action"] == "解约通知窗口：决策是否续约并在截止日前发出通知": m["act_deadline"] = notice_dl
    else: m["act_deadline"] = TRACK + timedelta(days=m["sla"])
    m["basis"] = ACTION_BASIS[m["action"]]
    MVALUES.append(m)
assert len(MVALUES) == 36
# ---------- 分布断言（口径自检，防设计漂移） ----------
from collections import Counter
CNT_STATUS = Counter(m["status"] for m in MVALUES)
CNT_TRACK = Counter(m["track_status"] for m in MVALUES)
CNT_BUCKET = Counter(m["bucket"] for m in MVALUES)
CNT_LEVEL = Counter(m["level"] for m in MVALUES)
CNT_ACTION = Counter(m["action"] for m in MVALUES)
EV_VALID = sum(m["valid_events"] for m in MVALUES)
EV_MAJOR = sum(m["major_events"] for m in MVALUES)
EV_OPEN = sum(m["open_events"] for m in MVALUES)
EV_EXCL = len(EVENT_ROWS) - EV_VALID
EV_FLAGS = [event_flags(e) for e in EVENT_ROWS]
EV_WINDOW_OUT = sum(1 for f in EV_FLAGS if f["in_window"] == 0)
EV_REVOKED = sum(1 for e in EVENT_ROWS if e[4] == "已撤销")
AUTO_CNT = sum(m["auto_flag"] for m in MVALUES)
NOTICE_WIN_CNT = sum(m["notice_window"] for m in MVALUES)
NOTICE_SENT_CNT = sum(1 for m in MVALUES if m["notice_status"] == "已发出")
assert (CNT_STATUS["待签署"],CNT_STATUS["履行中"],CNT_STATUS["已到期"]) == (6,24,6)
assert CNT_TRACK["已到期·续约已签"] == 1 and CNT_TRACK["已到期·自动续约生效"] == 1 and CNT_TRACK["已到期·待处置"] == 4
assert [CNT_BUCKET[b] for b in BUCKETS] == [6,5,6,6,6,7]
assert (CNT_LEVEL["高风险"],CNT_LEVEL["中风险"],CNT_LEVEL["低风险"]) == (10,10,16)
assert (EV_VALID,EV_MAJOR,EV_OPEN) == (61,5,19) and EV_EXCL == 13
assert EV_WINDOW_OUT == 9 and EV_REVOKED == 4
assert AUTO_CNT == 3 and NOTICE_WIN_CNT == 3 and NOTICE_SENT_CNT == 2
assert sum(CNT_ACTION.values()) == 36
# 应收勾稽自检
for cid, ar in AR_DATA.items():
    assert ar[0]-ar[1] == ar[2] and ar[2] == ar[3]+ar[4] and ar[4] == ar[5]+ar[6]+ar[7]+ar[8], cid
# 敞口/逾期合计
EXP_TOTAL = float(money(sum(D(m["exposure"]) for m in MVALUES)))
AR_BAL_T = float(money(sum(D(m["ar"]["balance"]) for m in MVALUES)))
AR_OVER_T = float(money(sum(D(m["ar"]["overdue"]) for m in MVALUES)))
AR_TOT_T = float(money(sum(D(m["ar"]["total"]) for m in MVALUES)))
AR_PAID_T = float(money(sum(D(m["ar"]["paid"]) for m in MVALUES)))
REMAIN_T = float(money(sum(D(m["remaining"]) for m in MVALUES)))
TARGET_T = float(money(sum(D(m["target"]) for m in MVALUES)))
MAX_DAYS = max(m["ar"]["maxdays"] for m in MVALUES)
UNDUE_T = float(money(sum(D(m["ar"]["undue"]) for m in MVALUES)))
# 应收余额=未到期+逾期；敞口=剩余履约+应收余额
assert abs(AR_BAL_T - (AR_OVER_T + UNDUE_T)) < 0.005, (AR_BAL_T, AR_OVER_T, UNDUE_T)
assert abs(EXP_TOTAL - (REMAIN_T + AR_BAL_T)) < 0.005
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error
# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"跟踪任务书",f"{ENTITY} · 合同到期季度例行跟踪任务书",["项目","内容"],[
 ["跟踪主体",f"{COMPANY}（平台品牌：{ENTITY}）"],
 ["批次","2026Q4合同到期季度例行跟踪（例行运营视角，非异常专项）"],
 ["基准日","2026-12-31"],
 ["事件滚动窗口","2026-01-01至2026-12-31，首尾日均计入"],
 ["对象","36份合同台账：待签署6、履行中24、已到期6"],
 ["输出","合同到期季度跟踪报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"分桶与状态规则",f"{ENTITY} · 到期分桶与状态判定规则",["规则","口径","判定"],[
 ["剩余天数","到期日-基准日（自然日）；负数表示已到期","分桶唯一依据"],
 ["分桶-已到期","剩余天数<0","6份"],
 ["分桶-30天内到期","0≤剩余天数≤30","5份"],
 ["分桶-31-90天","31≤剩余天数≤90","6份"],
 ["分桶-91-180天","91≤剩余天数≤180","6份"],
 ["分桶-181-365天","181≤剩余天数≤365","6份"],
 ["分桶-365天以上","剩余天数>365","7份"],
 ["待签署处理","按拟生效日评估紧迫度，台账状态独立成桶","6份"],
 ["跟踪状态","待签署/履行中/已到期·续约已签/已到期·自动续约生效/已到期·待处置","五值互斥"],
 ["已到期细分","续约谈判状态=已签新约→续约已签；自动续约条款生效→自动续约生效；其余待处置","依次判定"],
 ["自动续约生效","续约方式=自动续约且解约通知状态=未发出且通知截止日<基准日","合同级标记"]],
 [16,60,60])
sheet_table(wb,"风险评分规则",f"{ENTITY} · 四维风险评分与等级划分",["维度","分值","判定口径"],[
 ["D1回款逾期风险","0-25","最长逾期天数：0→0；≤30→5；≤60→10；≤90→15；≤120→20；>120→25"],
 ["D2客诉履约风险","0-25","有效事件数：0→0；1→8；2→15；≥3→25；另加重大事件+5，合计封顶25"],
 ["D3信用额度风险","0-25","应收余额/信用额度：余额=0→0；≥0.95→25；≥0.85→18；≥0.70→12；≥0.50→5；其余→0"],
 ["D4到期续约风险","0-25","关键日剩余（待签署按拟生效日-基准日，其余按剩余天数）：>365→0；>180→4；>90→8；>30→14；0~30→20；<0→22"],
 ["风险总分","0-100","D1+D2+D3+D4"],
 ["风险等级","三档","总分≥70高风险；40-69中风险；<40低风险"],
 ["有效事件口径","计数","事件日期∈窗口且状态≠已撤销；重大事件单独标记"],
 ["敞口口径","金额","合同敞口=剩余履约金额+应收余额；待签署未生效敞口按0计"]],
 [16,14,100])
sheet_table(wb,"续约与通知规则",f"{ENTITY} · 续约行动与自动续约管理规则",["规则","口径"],[
 ["解约通知截止日","到期日-提前解约通知天数；待签署按拟生效日-7天","唯一公式"],
 ["通知窗口","距截止0~30天且未发出通知→进入解约通知窗口","30天参数"],
 ["自动续约生效","自动续约+通知截止已过+未发通知→条款自动生效","需补签确认文件"],
 ["续约谈判状态","未启动/意向沟通/方案报价/法务审核/已签新约/已终止/无需续约/待签署跟进","八值枚举"],
 ["催签规则","待签署按拟生效日-7天为催签截止，≤14天列P1","倒排管理"],
 ["动作优先级","通知窗口/紧急决策P1；催签/加速谈判/自动生效/交接准备P2；推进意向/启动评估/新约归档P3；终止交接P4；常规跟进/监控/年度跟踪P5","分级执行"],
 ["SLA天数","催签5/新约归档3/加速谈判7/紧急决策5/自动生效10/终止交接15/推进意向21/自动锁定10/交接准备15/通知窗口10/启动评估30/常规监控30/常规跟进45/年度跟踪60","天"]],
 [20,110])
sheet_table(wb,"统计口径",f"{ENTITY} · 跟踪统计与勾稽口径",["项目","口径","闭合要求"],[
 ["合同覆盖","36份台账全量跟踪，不得抽样","台账=明细=统计"],
 ["分桶闭合","六桶+待签署计数合计=36","差异=0"],
 ["跟踪状态闭合","五值计数合计=36","差异=0"],
 ["风险等级闭合","高/中/低计数合计=36","差异=0"],
 ["敞口勾稽","敞口合计=剩余履约合计+应收余额合计","差异<0.005元"],
 ["应收勾稽","应收余额=应收总额-已回款=未到期+逾期合计=四账龄桶之和","逐层闭合"],
 ["事件闭合","有效+窗口外+撤销=74条台账","差异=0"],
 ["续约勾稽","续约目标金额合计=台账逐份加总","差异<0.005元"],
 ["金额精度","Decimal+ROUND_HALF_UP保留2位","禁止浮点漂移"],
 ["百分比精度","比率保留6位小数（0.000000%）","统一格式"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对","不臆造"]],
 [20,80,50])
wb.save(os.path.join(ATT,"附件01_合同跟踪任务书与规则.xlsx"))

# 附件02 合同台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
ch = ["合同编号","客户名称","客户类型","台账状态","生效日期","到期日期","合同期限月","年度合同金额","续约方式","提前解约通知天数","信用额度"]
crows = [[r[0],r[1],r[2],r[3],dt(r[4]),dt(r[5]),r[6],float(r[7]),r[8],r[9],float(r[10])] for r in CONTRACT_ROWS]
sheet_table(wb,"合同台账",f"{ENTITY} · 合同台账（36份）",ch,crows,
 [12,30,14,10,12,12,10,16,12,16,14],
 fmts={5:"yyyy-mm-dd",6:"yyyy-mm-dd",8:"#,##0.00",11:"#,##0"},
 notes=["口径：待签署的生效/到期日为拟日期；年度合同金额为年化口径；信用额度为授信上限（元）。","平台能力选项数量/顺序以领取时为准"])
wb.save(os.path.join(ATT,"附件02_合同台账.xlsx"))

# 附件03 应收账龄台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
ah = ["合同编号","应收总额","已回款总额","应收余额","未到期应收","应收逾期合计","逾期1-30天","逾期31-60天","逾期61-90天","逾期90天以上","最长逾期天数"]
arows = []
for r in CONTRACT_ROWS:
    cid = r[0]; a = AR_DATA[cid]
    arows.append([cid]+[float(v) for v in a])
sheet_table(wb,"应收账龄台账",f"{ENTITY} · 应收账龄台账（36份）",ah,arows,
 [12]+[14]*9+[12],
 fmts={2:"#,##0.00",3:"#,##0.00",4:"#,##0.00",5:"#,##0.00",6:"#,##0.00",7:"#,##0.00",8:"#,##0.00",9:"#,##0.00",10:"#,##0.00",11:"#,##0"},
 notes=["口径：应收余额=应收总额-已回款=未到期应收+应收逾期合计；逾期合计=四账龄桶之和；最长逾期天数为单笔应收最长账龄。","平台能力选项数量/顺序以领取时为准"])
wb.save(os.path.join(ATT,"附件03_应收账龄台账.xlsx"))

# 附件04 续约与通知台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
rh = ["合同编号","解约通知截止日","解约通知状态","续约谈判状态","最近沟通日期","目标合同金额","责任销售","跟进备注"]
rrows = []
for r in CONTRACT_ROWS:
    cid = r[0]; rn = RENEWAL_DATA[cid]
    exp = dt(r[5]); nd = r[9]
    dl = (dt(r[4]) if r[3] == "待签署" else exp) - timedelta(days=(7 if r[3] == "待签署" else nd))
    rrows.append([cid,dl,rn[0],rn[1],dt(rn[2]),float(rn[3]),rn[4],rn[5]])
sheet_table(wb,"续约通知台账",f"{ENTITY} · 续约与通知台账（36份）",rh,rrows,
 [12,14,12,14,14,14,12,44],
 fmts={2:"yyyy-mm-dd",5:"yyyy-mm-dd",6:"#,##0.00"})
ws_notes = wb["续约通知台账"]
for k,n in enumerate(["口径：解约通知截止日=到期日-提前解约通知天数（待签署按拟生效日-7天）；通知状态∈{未发出,已发出,不适用}；谈判状态八值枚举见任务书。","平台能力选项数量/顺序以领取时为准"],5+len(rrows)):
    ws_notes.cell(k,1,n).font = NF; ws_notes.merge_cells(start_row=k,start_column=1,end_row=k,end_column=8)
wb.save(os.path.join(ATT,"附件04_续约与通知台账.xlsx"))

# 附件05 风险事件台账
wb = openpyxl.Workbook(); wb.remove(wb.active)
eh = ["事件编号","合同编号","事件类型","事件日期","严重程度","状态","事件说明"]
erows = [[f"EV-{i+1:03d}",e[0],e[1],dt(e[2]),e[3],e[4],e[5]] for i,e in enumerate(EVENT_ROWS)]
sheet_table(wb,"风险事件台账",f"{ENTITY} · 风险事件台账（{len(EVENT_ROWS)}条）",eh,erows,
 [10,10,16,12,10,10,60],
 fmts={4:"yyyy-mm-dd"},
 notes=["口径：有效事件=日期∈[2026-01-01,2026-12-31]且状态≠已撤销；窗口外与已撤销仅作排除证据，不计入风险评分。","平台能力选项数量/顺序以领取时为准"])
wb.save(os.path.join(ATT,"附件05_风险事件台账.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)

# Sheet1 跟踪结论总览
ws = wb.create_sheet("跟踪结论总览")
ws.cell(1,1,f"{ENTITY} · 合同到期季度跟踪结论总览").font = TF; ws.merge_cells("A1:C1")
params = [("基准日（TRACK）",TRACK,"yyyy-mm-dd"),("事件窗口起点",WIN_START,"yyyy-mm-dd"),
          ("高风险阈值",70,INT),("中风险阈值",40,INT),("通知窗口天数",NOTICE_WINDOW,INT)]
for i,(lab,val,fmt) in enumerate(params,3):
    put(ws,i,1,lab,bold=True); put(ws,i,2,val,fmt=fmt)
put(ws,11,1,"指标",bold=True,fill=HDR); put(ws,11,2,"结果",bold=True,fill=HDR); put(ws,11,3,"口径",bold=True,fill=HDR)
M = '合同逐项核验'; ARS='应收逾期测算'; ERS='风险事件复算'; ACT='续约行动清单'; RNY='跟踪说明'
CONTRACT_SNAP = f"'{RNY}'!$A$17:$K$52"; AR_SNAP = f"'{RNY}'!$A$56:$K$91"; RENEWAL_SNAP = f"'{RNY}'!$A$95:$H$130"
# row = 12 + idx；先建指标清单再回填比率行引用
def metric_rows():
    rows = []
    def add(lab,f,exp,fmt,note): rows.append((lab,f,exp,fmt,note))
    add("合同总数",f"=COUNTA('{M}'!$A$4:$A$39)",36,INT,"台账全量36份")
    add("台账状态-待签署",f'=COUNTIF(\'{M}\'!$D$4:$D$39,"待签署")',6,INT,"拟签合同")
    add("台账状态-履行中",f'=COUNTIF(\'{M}\'!$D$4:$D$39,"履行中")',24,INT,"在履约")
    add("台账状态-已到期",f'=COUNTIF(\'{M}\'!$D$4:$D$39,"已到期")',6,INT,"到期未决")
    add("跟踪状态-待签署",f'=COUNTIF(\'{M}\'!$AB$4:$AB$39,"待签署")',6,INT,"")
    add("跟踪状态-履行中",f'=COUNTIF(\'{M}\'!$AB$4:$AB$39,"履行中")',24,INT,"")
    add("跟踪状态-已到期·续约已签",f'=COUNTIF(\'{M}\'!$AB$4:$AB$39,"已到期·续约已签")',1,INT,"")
    add("跟踪状态-已到期·自动续约生效",f'=COUNTIF(\'{M}\'!$AB$4:$AB$39,"已到期·自动续约生效")',1,INT,"")
    add("跟踪状态-已到期·待处置",f'=COUNTIF(\'{M}\'!$AB$4:$AB$39,"已到期·待处置")',4,INT,"")
    add("分桶-已到期",f'=COUNTIF(\'{M}\'!$Z$4:$Z$39,"已到期")',6,INT,"")
    add("分桶-30天内到期",f'=COUNTIF(\'{M}\'!$Z$4:$Z$39,"30天内到期")',5,INT,"")
    add("分桶-31-90天",f'=COUNTIF(\'{M}\'!$Z$4:$Z$39,"31-90天")',6,INT,"")
    add("分桶-91-180天",f'=COUNTIF(\'{M}\'!$Z$4:$Z$39,"91-180天")',6,INT,"")
    add("分桶-181-365天",f'=COUNTIF(\'{M}\'!$Z$4:$Z$39,"181-365天")',6,INT,"")
    add("分桶-365天以上",f'=COUNTIF(\'{M}\'!$Z$4:$Z$39,"365天以上")',7,INT,"")
    add("分桶合计",f"=COUNTA('{M}'!$Z$4:$Z$39)",36,INT,"含已到期桶")
    add("风险-高风险",f'=COUNTIF(\'{M}\'!$AK$4:$AK$39,"高风险")',10,INT,"")
    add("风险-中风险",f'=COUNTIF(\'{M}\'!$AK$4:$AK$39,"中风险")',10,INT,"")
    add("风险-低风险",f'=COUNTIF(\'{M}\'!$AK$4:$AK$39,"低风险")',16,INT,"")
    add("风险等级合计",f"=COUNTA('{M}'!$AK$4:$AK$39)",36,INT,"")
    add("合同敞口合计",f"=SUM('{M}'!$V$4:$V$39)",EXP_TOTAL,NUM2,"敞口=剩余履约+应收余额")
    add("剩余履约合计",f"=SUM('{M}'!$K$4:$K$39)",REMAIN_T,NUM2,"到期前未履约部分")
    add("应收余额合计",f"=SUM('{M}'!$N$4:$N$39)",AR_BAL_T,NUM2,"")
    add("应收逾期合计",f"=SUM('{M}'!$P$4:$P$39)",AR_OVER_T,NUM2,"")
    add("应收总额合计",f"=SUM('{M}'!$L$4:$L$39)",AR_TOT_T,NUM2,"")
    add("已回款合计",f"=SUM('{M}'!$M$4:$M$39)",AR_PAID_T,NUM2,"")
    add("有效风险事件",f"=SUM('"+ERS+"'!$I$5:$I$78)",EV_VALID,INT,"窗口内且未撤销")
    add("重大有效事件",f"=SUM('"+ERS+"'!$J$5:$J$78)",EV_MAJOR,INT,"")
    add("进行中有效事件",f"=SUM('"+ERS+"'!$K$5:$K$78)",EV_OPEN,INT,"")
    add("事件台账总数",f"=COUNTA('"+ERS+"'!$A$5:$A$78)",74,INT,"含排除项")
    add("自动续约生效标记",f"=COUNTIF('{M}'!$AO$4:$AO$39,1)",AUTO_CNT,INT,"条款已自动生效")
    add("通知窗口期合同",f"=COUNTIF('{M}'!$AP$4:$AP$39,1)",NOTICE_WIN_CNT,INT,"距截止0-30天未发出")
    add("已发出解约通知",f"=COUNTIF('{M}'!$AQ$4:$AQ$39,\"已发出\")",NOTICE_SENT_CNT,INT,"")
    add("续约目标金额合计",f"=SUM('{M}'!$AT$4:$AT$39)",TARGET_T,NUM2,"在续/拟签合同目标")
    add("最长逾期天数",f"=MAX('{M}'!$Q$4:$Q$39)",MAX_DAYS,INT,"全台账最长账龄")
    add("回款率",f"=B{12+25}/B{12+24}",AR_PAID_T/AR_TOT_T,PCT6,"已回款/应收总额")
    add("整体逾期率",f"=B{12+23}/B{12+22}",AR_OVER_T/AR_BAL_T,PCT6,"逾期/应收余额")
    add("高风险+中风险占比",f"=(B{12+16}+B{12+17})/B{12}",20/36,PCT6,"需优先处置")
    return rows
mr = metric_rows()
for i,(lab,f,exp,fmt,note) in enumerate(mr):
    r = 12+i
    put(ws,r,1,lab); put(ws,r,2,(f,exp),fmt=fmt); put(ws,r,3,note)
autowidth(ws,[26,18,44]); wrap_all(ws,1)

# Sheet2 应收逾期测算
ws = wb.create_sheet(ARS)
ws.cell(1,1,f"{ENTITY} · 应收敞口与逾期测算").font = TF; ws.merge_cells("A1:O1")
ah2 = ["合同编号","应收总额","已回款总额","应收余额","未到期应收","应收逾期金额","逾期1-30天","逾期31-60天","逾期61-90天","逾期90天以上","最长逾期天数","逾期率","回款率","最高账龄段","未到期占比"]
for j,h in enumerate(ah2,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    r = idx+4; a = m["ar"]
    vals = [
      m["id"],
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,2,FALSE)",a["total"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,3,FALSE)",a["paid"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,4,FALSE)",a["balance"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,5,FALSE)",a["undue"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,6,FALSE)",a["overdue"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,7,FALSE)",a["b1"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,8,FALSE)",a["b2"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,9,FALSE)",a["b3"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,10,FALSE)",a["b4"]),
      (f"=VLOOKUP(A{r},'{RNY}'!$A$56:$K$91,11,FALSE)",a["maxdays"]),
      (f'=IF(D{r}>0,F{r}/MAX(D{r},1),"不适用")',a["overdue"]/a["balance"] if a["balance"]>0 else "不适用"),
      (f'=IF(B{r}>0,C{r}/MAX(B{r},1),"不适用")',a["paid"]/a["total"] if a["total"]>0 else "不适用"),
      (f'=IF(J{r}>0,"90天以上",IF(I{r}>0,"61-90天",IF(H{r}>0,"31-60天",IF(G{r}>0,"1-30天","无逾期"))))',
       "90天以上" if a["b4"]>0 else "61-90天" if a["b3"]>0 else "31-60天" if a["b2"]>0 else "1-30天" if a["b1"]>0 else "无逾期"),
      (f'=IF(D{r}>0,E{r}/MAX(D{r},1),"不适用")',a["undue"]/a["balance"] if a["balance"]>0 else "不适用")]
    fmts=[None,NUM2,NUM2,NUM2,NUM2,NUM2,NUM2,NUM2,NUM2,NUM2,INT,PCT6,PCT6,None,PCT6]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts[j-1])
put(ws,41,1,"合计",bold=True)
for col,exp,fmt in [(2,AR_TOT_T,NUM2),(3,AR_PAID_T,NUM2),(4,AR_BAL_T,NUM2),(5,UNDUE_T,NUM2),(6,AR_OVER_T,NUM2)]:
    L=get_column_letter(col)
    put(ws,41,col,(f"=SUM({L}4:{L}39)",exp),fmt=fmt,bold=True)
put(ws,41,11,("=MAX(K4:K39)",MAX_DAYS),fmt=INT,bold=True)
for col in (7,8,9,10):
    L=get_column_letter(col); key={"G":"b1","H":"b2","I":"b3","J":"b4"}[L]
    e2=float(money(sum(D(m["ar"][key]) for m in MVALUES)))
    put(ws,41,col,(f"=SUM({L}4:{L}39)",e2),fmt=NUM2,bold=True)
# 应收勾稽校验
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,43,j,h,bold=True,fill=HDR)
B1,B2,B3,B4 = (float(money(sum(D(m["ar"][k]) for m in MVALUES))) for k in ("b1","b2","b3","b4"))
ar_checks = [
 ("应收余额勾稽","=D41","=B41-C41",AR_BAL_T,AR_BAL_T,"余额=总额-已回款"),
 ("逾期账龄闭合","=F41","=G41+H41+I41+J41",AR_OVER_T,AR_OVER_T,"逾期合计=四账龄桶之和"),
 ("余额结构闭合","=D41","=E41+F41",AR_BAL_T,AR_BAL_T,"余额=未到期+逾期"),
 ("回款勾稽","=C41+D41","=B41",AR_TOT_T,AR_TOT_T,"已回款+余额=应收总额"),
 ("覆盖合同数","=COUNTA(A4:A39)","=36",36,36,"36份全覆盖"),
]
for i,(name,lf,rf,lv,rv,note) in enumerate(ar_checks,44):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2); put(ws,i,3,(rf,rv),fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[12,14,14,14,14,14,14,14,14,14,12,12,12,12,12]); wrap_all(ws,1)
# === CHUNK10 ===
# Sheet3 风险事件复算
ws = wb.create_sheet("风险事件复算")
ws.cell(1,1,f"{ENTITY} · 风险事件窗口复算").font = TF; ws.merge_cells("A1:L1")
put(ws,3,1,"窗口口径",bold=True); put(ws,3,2,f"{WIN_START.isoformat()}至{TRACK.isoformat()}，首尾日均计入；已撤销不计有效")
for j,h in enumerate(["事件编号","合同编号","事件类型","事件日期","严重程度","状态","事件说明","窗口内","有效计入","重大有效","进行中有效","窗口外标记"],1):
    put(ws,4,j,h,bold=True,fill=HDR)
for i,e in enumerate(EVENT_ROWS):
    r = i+5  # 数据从第5行起（第4行表头）
    cid,typ,ds,sev,st,note = e[0],e[1],e[2],e[3],e[4],e[5]
    eid = f"EV-{i+1:03d}"; d = dt(ds); fl = event_flags(e)
    vals = [eid,cid,typ,d,sev,st,note,
            (f"=IF(AND(D{r}>='跟踪结论总览'!$B$4,D{r}<='跟踪结论总览'!$B$3),1,0)",fl["in_window"]),
            (f'=IF(AND(H{r}=1,F{r}<>"已撤销"),1,0)',fl["valid"]),
            (f'=IF(AND(I{r}=1,E{r}="重大"),1,0)',fl["major"]),
            (f'=IF(AND(I{r}=1,F{r}="进行中"),1,0)',fl["open"]),
            (f"=IF(H{r}=0,1,0)",1-fl["in_window"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt="yyyy-mm-dd" if j==4 else INT if j>=8 else None)
# 按合同汇总（36行）
put(ws,81,1,"按合同汇总",bold=True); ws.merge_cells("A81:F81")
for j,h in enumerate(["合同编号","有效事件数","重大事件数","进行中事件数","逐项核验有效数","一致性"],1): put(ws,82,j,h,bold=True,fill=HDR)
for idx,m in enumerate(MVALUES):
    r = 83+idx; src = idx+4
    vals=[m["id"],
          (f"=COUNTIFS($B$5:$B$78,A{r},$I$5:$I$78,1)",m["valid_events"]),
          (f"=COUNTIFS($B$5:$B$78,A{r},$J$5:$J$78,1)",m["major_events"]),
          (f"=COUNTIFS($B$5:$B$78,A{r},$K$5:$K$78,1)",m["open_events"]),
          (f"='{M}'!AC{src}",m["valid_events"]),
          (f'=IF(B{r}=E{r},"一致","不一致")',"一致")]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j in (2,3,4,5) else None)
# 校验
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,121,j,h,bold=True,fill=HDR)
ev_checks=[
 ("事件台账总数","=COUNTA(A5:A78)",74,74,"74条全量"),
 ("有效计入合计","=SUM(I5:I78)",EV_VALID,EV_VALID,"窗口内且未撤销"),
 ("重大有效合计","=SUM(J5:J78)",EV_MAJOR,EV_MAJOR,"重大单独标记"),
 ("进行中有效合计","=SUM(K5:K78)",EV_OPEN,EV_OPEN,"进行中状态"),
 ("排除合计","=COUNTA(A5:A78)-SUM(I5:I78)",EV_EXCL,EV_EXCL,"窗口外+撤销"),
 ("排除独立复算","=COUNTIF(L5:L78,1)+COUNTIFS(H5:H78,1,F5:F78,\"已撤销\")",EV_EXCL,EV_EXCL,"窗口外9+撤销4"),
]
for i,(name,lf,lv,rv,note) in enumerate(ev_checks,122):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=INT); put(ws,i,3,(rf if False else f"={rv}",rv),fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[10,10,16,12,10,10,60,10,10,10,12,10,10,10,10,10,12,40]); wrap_all(ws,1)
# === CHUNK11 ===
# Sheet4 合同逐项核验（主表，46列）
ws = wb.create_sheet(M)
ws.cell(1,1,f"{ENTITY} · 合同逐项跟踪核验").font = TF; ws.merge_cells("A1:AT1")
mh = ["合同编号","客户名称","客户类型","台账状态","生效日期","到期日期","合同期限月","年度合同金额","信用额度","合同总额","剩余履约金额","应收总额","已回款总额","应收余额","未到期应收","应收逾期金额","最长逾期天数","逾期1-30天","逾期31-60天","逾期61-90天","逾期90天以上","合同敞口","应收逾期率","回款率","剩余天数","到期分桶","关键日剩余","跟踪状态","有效事件数","重大事件数","进行中事件数","D1回款风险","D2客诉风险","D3信用风险","D4到期风险","风险总分","风险等级","续约方式","通知截止日","距截止天数","自动续约生效","通知窗口期","通知状态","谈判状态","最近沟通日期","目标合同金额"]
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
AR_SHEET = f"'{ARS}'!$A$4:$M$39"
TRK = "'跟踪结论总览'"
for idx,m in enumerate(MVALUES):
    r = idx+4; a = m["ar"]
    vals = [
      (m["id"],m["id"],None),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},2,FALSE)",m["customer"],None),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},3,FALSE)",m["ctype"],None),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},4,FALSE)",m["status"],None),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},5,FALSE)",float(to_excel(m["eff"])),"yyyy-mm-dd"),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},6,FALSE)",float(to_excel(m["exp"])),"yyyy-mm-dd"),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},7,FALSE)",m["term_mo"],INT),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},8,FALSE)",m["annual"],NUM2),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},11,FALSE)",m["credit"],NUM2),
      (f"=ROUND(H{r}*G{r}/12,2)",m["total"],NUM2),
      (f"=IF(OR(D{r}=\"待签署\",F{r}<={TRK}!$B$3),0,ROUND(J{r}*(F{r}-{TRK}!$B$3)/(F{r}-E{r}),2))",m["remaining"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},2,FALSE)",a["total"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},3,FALSE)",a["paid"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},4,FALSE)",a["balance"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},5,FALSE)",a["undue"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},6,FALSE)",a["overdue"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},11,FALSE)",a["maxdays"],INT),
      (f"=VLOOKUP(A{r},{AR_SHEET},7,FALSE)",a["b1"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},8,FALSE)",a["b2"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},9,FALSE)",a["b3"],NUM2),
      (f"=VLOOKUP(A{r},{AR_SHEET},10,FALSE)",a["b4"],NUM2),
      (f"=ROUND(K{r}+N{r},2)",m["exposure"],NUM2),
      (f'=IF(N{r}>0,P{r}/MAX(N{r},1),"不适用")',a["overdue"]/a["balance"] if a["balance"]>0 else "不适用",PCT6),
      (f'=IF(L{r}>0,M{r}/MAX(L{r},1),"不适用")',a["paid"]/a["total"] if a["total"]>0 else "不适用",PCT6),
      (f"=F{r}-{TRK}!$B$3",m["x"],INT),
      (f'=IF(Y{r}<0,"已到期",IF(Y{r}<=30,"30天内到期",IF(Y{r}<=90,"31-90天",IF(Y{r}<=180,"91-180天",IF(Y{r}<=365,"181-365天","365天以上")))))',m["bucket"],None),
      (f'=IF(D{r}="待签署",E{r}-{TRK}!$B$3,Y{r})',m["key_days"],INT),
      (f'=IF(D{r}="待签署","待签署",IF(D{r}<>"已到期","履行中",IF(AR{r}="已签新约","已到期·续约已签",IF(AO{r}=1,"已到期·自动续约生效","已到期·待处置"))))',m["track_status"],None),
      (f"=COUNTIFS('风险事件复算'!$B$5:$B$78,A{r},'风险事件复算'!$I$5:$I$78,1)",m["valid_events"],INT),
      (f"=COUNTIFS('风险事件复算'!$B$5:$B$78,A{r},'风险事件复算'!$J$5:$J$78,1)",m["major_events"],INT),
      (f"=COUNTIFS('风险事件复算'!$B$5:$B$78,A{r},'风险事件复算'!$K$5:$K$78,1)",m["open_events"],INT),
      (f'=IF(Q{r}=0,0,IF(Q{r}<=30,5,IF(Q{r}<=60,10,IF(Q{r}<=90,15,IF(Q{r}<=120,20,25)))))',m["d1"],INT),
      (f'=MIN(25,IF(AC{r}=0,0,IF(AC{r}=1,8,IF(AC{r}=2,15,25)))+IF(AD{r}>0,5,0))',m["d2"],INT),
      (f'=IF(N{r}=0,0,IF(N{r}/I{r}>=0.95,25,IF(N{r}/I{r}>=0.85,18,IF(N{r}/I{r}>=0.70,12,IF(N{r}/I{r}>=0.50,5,0)))))',m["d3"],INT),
      (f'=IF(AA{r}>365,0,IF(AA{r}>180,4,IF(AA{r}>90,8,IF(AA{r}>30,14,IF(AA{r}>=0,20,22)))))',m["d4"],INT),
      (f"=AF{r}+AG{r}+AH{r}+AI{r}",m["score"],INT),
      (f"=IF(AJ{r}>={TRK}!$B$5,\"高风险\",IF(AJ{r}>={TRK}!$B$6,\"中风险\",\"低风险\"))",m["level"],None),
      (f"=VLOOKUP(A{r},{CONTRACT_SNAP},9,FALSE)",m["mode"],None),
      (f"=VLOOKUP(A{r},{RENEWAL_SNAP},2,FALSE)",float(to_excel(m["notice_dl"])),"yyyy-mm-dd"),
      (f"=AM{r}-{TRK}!$B$3",m["days_n"],INT),
      (f'=IF(AND(AL{r}="自动续约",AQ{r}="未发出",AN{r}<0),1,0)',m["auto_flag"],INT),
      (f'=IF(AND(OR(AL{r}="自动续约",AL{r}="协商续约"),AQ{r}="未发出",AN{r}>=0,AN{r}<={TRK}!$B$7),1,0)',m["notice_window"],INT),
      (f"=VLOOKUP(A{r},{RENEWAL_SNAP},3,FALSE)",m["notice_status"],None),
      (f"=VLOOKUP(A{r},{RENEWAL_SNAP},4,FALSE)",m["talk"],None),
      (f"=VLOOKUP(A{r},{RENEWAL_SNAP},5,FALSE)",float(to_excel(m["last_contact"])),"yyyy-mm-dd"),
      (f"=VLOOKUP(A{r},{RENEWAL_SNAP},6,FALSE)",m["target"],NUM2)]
    for j,(f,exp,fmt) in enumerate(vals,1):
        put(ws,r,j,(f,exp) if (isinstance(f,str) and f.startswith("=")) else f,fmt=fmt)
# 合计行
put(ws,41,1,"合计",bold=True)
for col,f,exp,fmt in [(10,f"=SUM(J4:J39)",float(money(sum(D(m['total']) for m in MVALUES))),NUM2),
 (11,f"=SUM(K4:K39)",REMAIN_T,NUM2),(12,f"=SUM(L4:L39)",AR_TOT_T,NUM2),(13,f"=SUM(M4:M39)",AR_PAID_T,NUM2),
 (14,f"=SUM(N4:N39)",AR_BAL_T,NUM2),(15,f"=SUM(O4:O39)",UNDUE_T,NUM2),(16,f"=SUM(P4:P39)",AR_OVER_T,NUM2),
 (17,f"=MAX(Q4:Q39)",MAX_DAYS,INT),(18,f"=SUM(R4:R39)",B1,NUM2),(19,f"=SUM(S4:S39)",B2,NUM2),
 (20,f"=SUM(T4:T39)",B3,NUM2),(21,f"=SUM(U4:U39)",B4,NUM2),(22,f"=SUM(V4:V39)",EXP_TOTAL,NUM2),
 (29,f"=SUM(AC4:AC39)",EV_VALID,INT),(30,f"=SUM(AD4:AD39)",EV_MAJOR,INT),(31,f"=SUM(AE4:AE39)",EV_OPEN,INT),
 (46,f"=SUM(AT4:AT39)",TARGET_T,NUM2)]:
    put(ws,41,col,(f,exp),fmt=fmt,bold=True)
# 校验
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,43,j,h,bold=True,fill=HDR)
m_checks=[
 ("敞口闭合","=V41","=K41+N41",EXP_TOTAL,EXP_TOTAL,"敞口=剩余履约+应收余额"),
 ("应收余额结构","=N41","=O41+P41",AR_BAL_T,AR_BAL_T,"余额=未到期+逾期"),
 ("逾期账龄闭合","=P41","=R41+S41+T41+U41",AR_OVER_T,AR_OVER_T,"逾期=四账龄桶之和"),
 ("应收勾稽","=M41+N41","=L41",AR_TOT_T,AR_TOT_T,"已回款+余额=应收总额"),
 ("合同覆盖","=COUNTA(A4:A39)","=36",36,36,"36份全覆盖"),
 ("风险等级闭合",'=COUNTIF(AK4:AK39,"高风险")+COUNTIF(AK4:AK39,"中风险")+COUNTIF(AK4:AK39,"低风险")',"=COUNTA(AK4:AK39)",36,36,"三档合计=36"),
]
for i,(name,lf,rf,lv,rv,note) in enumerate(m_checks,44):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2); put(ws,i,3,(rf,rv),fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[10,26,12,10,12,12,10,14,14,14,14,14,14,14,14,14,10,14,14,14,14,14,12,12,10,12,30,12,10,10,10,8,8,8,8,8,10,12,12,12,10,10,10,12,12,12,14,14]); wrap_all(ws,1)
# === CHUNK12 ===
# Sheet5 续约行动清单
ws = wb.create_sheet(ACT)
ws.cell(1,1,f"{ENTITY} · 续约行动清单").font = TF; ws.merge_cells("A1:V1")
qh = ["合同编号","客户名称","台账状态","跟踪状态","剩余天数","关键日剩余","风险等级","续约方式","通知截止日","距截止天数","自动续约生效","通知窗口期","通知状态","谈判状态","最近沟通日期","目标合同金额","动作类型","动作截止日","主责岗位","优先级","SLA天数","判定依据"]
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
def XL_IF(c,y,n): return f"IF({c},{y},{n})"
QURGE='"催签跟进：确认条款并锁定生效计划"'; QARCH='"新约归档：完成签署归档与履约系统切换"'
QFAST='"加速续约谈判：完成商务条款与审批"'; QURGENT='"紧急续约决策：启动续约谈判或确认终止"'
QAUTOE='"自动续约生效：补签确认文件并更新台账"'; QCLOSE='"终止交接：清收应收、确认终止与资料归档"'
QINTENT='"推进续约意向：输出报价方案与条款"'; QAUTOL='"自动续约锁定：确认续约条款并衔接新合同"'
QPREP='"终止交接准备：解约通知已发出，按期移交"'; QNOTICE='"解约通知窗口：决策是否续约并在截止日前发出通知"'
QASSESS='"启动续约评估：输出续约建议与商务计划"'; QMON='"常规监控：自动续约条款在效，按季复核"'
QROUT='"常规跟进：季度回访与风险观察，纳入下季清单"'; QYEAR='"年度跟踪：远期合同纳入下季清单"'
ACT_EXPR = {
 "催签跟进：确认条款并锁定生效计划":QURGE,"新约归档：完成签署归档与履约系统切换":QARCH,
 "加速续约谈判：完成商务条款与审批":QFAST,"紧急续约决策：启动续约谈判或确认终止":QURGENT,
 "自动续约生效：补签确认文件并更新台账":QAUTOE,"终止交接：清收应收、确认终止与资料归档":QCLOSE,
 "推进续约意向：输出报价方案与条款":QINTENT,"自动续约锁定：确认续约条款并衔接新合同":QAUTOL,
 "终止交接准备：解约通知已发出，按期移交":QPREP,"解约通知窗口：决策是否续约并在截止日前发出通知":QNOTICE,
 "启动续约评估：输出续约建议与商务计划":QASSESS,"常规监控：自动续约条款在效，按季复核":QMON,
 "常规跟进：季度回访与风险观察，纳入下季清单":QROUT,"年度跟踪：远期合同纳入下季清单":QYEAR}
MAPR0 = 44  # 映射表起始行
for idx,m in enumerate(MVALUES):
    r = idx+4; src = idx+4
    e = XL_IF(f'AND(H{r}="协商续约",N{r}="未启动")',QURGENT,QCLOSE)
    e = XL_IF(f"K{r}=1",QAUTOE,e); e = XL_IF(f'N{r}="意向沟通"',QINTENT,e)
    e = XL_IF(f'OR(N{r}="方案报价",N{r}="法务审核")',QFAST,e); e = XL_IF(f'N{r}="已签新约"',QARCH,e)
    exp_branch = e
    f = XL_IF(f'H{r}="自动续约"',QMON,QROUT)
    f = XL_IF(f'AND(H{r}="协商续约",N{r}="未启动")',QASSESS,f); f = XL_IF(f"K{r}=1",QAUTOL,f)
    f = XL_IF(f'N{r}="意向沟通"',QINTENT,f); f = XL_IF(f'OR(N{r}="方案报价",N{r}="法务审核")',QFAST,f)
    f = XL_IF(f'M{r}="已发出"',QPREP,f); f = XL_IF(f"L{r}=1",QNOTICE,f)
    near = f
    far = XL_IF(f"E{r}<=365",QROUT,QYEAR); near = XL_IF(f"E{r}<=90",near,far)
    qf = XL_IF(f'C{r}="已到期"',exp_branch,near); qf = XL_IF(f'C{r}="待签署"',QURGE,qf)
    dl = XL_IF(f"Q{r}={QURGE}",f"'{M}'!E{src}-7",XL_IF(f"Q{r}={QNOTICE}",f"I{r}",f"{TRK}!$B$3+U{r}"))
    if m["action"] == "催签跟进：确认条款并锁定生效计划": dl_exp = float(to_excel(m["eff"]-timedelta(days=7)))
    elif m["action"] == "解约通知窗口：决策是否续约并在截止日前发出通知": dl_exp = float(to_excel(m["notice_dl"]))
    else: dl_exp = float(to_excel(m["act_deadline"]))
    vals=[(f"='{M}'!A{src}",m["id"],None),(f"='{M}'!B{src}",m["customer"],None),(f"='{M}'!D{src}",m["status"],None),
     (f"='{M}'!AB{src}",m["track_status"],None),(f"='{M}'!Y{src}",m["x"],INT),(f"='{M}'!AA{src}",m["key_days"],INT),
     (f"='{M}'!AK{src}",m["level"],None),(f"='{M}'!AL{src}",m["mode"],None),(f"='{M}'!AM{src}",float(to_excel(m["notice_dl"])),"yyyy-mm-dd"),
     (f"='{M}'!AN{src}",m["days_n"],INT),(f"='{M}'!AO{src}",m["auto_flag"],INT),(f"='{M}'!AP{src}",m["notice_window"],INT),
     (f"='{M}'!AQ{src}",m["notice_status"],None),(f"='{M}'!AR{src}",m["talk"],None),(f"='{M}'!AS{src}",float(to_excel(m["last_contact"])),"yyyy-mm-dd"),
     (f"='{M}'!AT{src}",m["target"],NUM2),("="+qf,m["action"],None),("="+dl,dl_exp,"yyyy-mm-dd"),
     (f'=VLOOKUP(Q{r},$A${MAPR0+1}:$D${MAPR0+14},2,FALSE)',m["act_owner"],None),
     (f'=IF(Q{r}={QURGE},IF(F{r}<=14,1,2),VLOOKUP(Q{r},$A${MAPR0+1}:$D${MAPR0+14},3,FALSE))',m["act_pri"],INT),
     (f'=VLOOKUP(Q{r},$A${MAPR0+1}:$D${MAPR0+14},4,FALSE)',m["sla"],INT),
     (m["basis"],m["basis"],None)]
    for j,(ff,exp,fmt) in enumerate(vals,1):
        put(ws,r,j,(ff,exp) if (isinstance(ff,str) and ff.startswith("=")) else ff,fmt=fmt)
# 动作映射表
put(ws,MAPR0-1,1,"动作类型→岗位/SLA映射",bold=True); ws.merge_cells(start_row=MAPR0-1,start_column=1,end_row=MAPR0-1,end_column=4)
for j,h in enumerate(["动作类型","主责岗位","默认优先级","SLA天数"],1): put(ws,MAPR0,j,h,bold=True,fill=HDR)
for i,(a,o,p,s) in enumerate(ACTION_MAP):
    for j,v in enumerate([a,o,p,s],1): put(ws,MAPR0+1+i,j,v,fmt=INT if j in (3,4) else None)
# 动作分布
put(ws,60,1,"动作类型分布",bold=True); ws.merge_cells("A60:D60")
for j,h in enumerate(["动作类型","合同数","占比","主责岗位"],1): put(ws,61,j,h,bold=True,fill=HDR)
act_order=[a for a,_,_,_ in ACTION_MAP]
for i,a in enumerate(act_order):
    r=62+i; cnt=CNT_ACTION.get(a,0)
    put(ws,r,1,a); put(ws,r,2,(f'=COUNTIF($Q$4:$Q$39,A{r})',cnt),fmt=INT); put(ws,r,3,(f'=B{r}/36',cnt/36),fmt=PCT6)
    put(ws,r,4,next(o for aa,o,_,_ in ACTION_MAP if aa==a))
put(ws,77,1,"合计",bold=True); put(ws,77,2,("=SUM(B62:B75)",36),fmt=INT,bold=True); put(ws,77,3,("=SUM(C62:C75)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,26,10,16,10,12,10,12,14,10,12,10,10,12,14,14,34,14,14,10,10,50,16,14,12,12]); wrap_all(ws,1)
# === CHUNK13 ===
# Sheet6 统计勾稽
ws = wb.create_sheet("统计勾稽")
ws.cell(1,1,f"{ENTITY} · 跟踪统计与勾稽校验").font = TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
AUTO_MODE_CNT = sum(1 for r in CONTRACT_ROWS if r[8] == "自动续约")
chk = [
 ("台账状态-待签署",f'=COUNTIF(\'{M}\'!$D$4:$D$39,"待签署")',"=6",6,6,"拟签6份"),
 ("台账状态-履行中",f'=COUNTIF(\'{M}\'!$D$4:$D$39,"履行中")',"=24",24,24,"履约24份"),
 ("台账状态-已到期",f'=COUNTIF(\'{M}\'!$D$4:$D$39,"已到期")',"=6",6,6,"到期6份"),
 ("跟踪状态合计",f"=COUNTA('{M}'!$AB$4:$AB$39)","=36",36,36,"五值闭合"),
 ("到期分桶合计",f"=COUNTA('{M}'!$Z$4:$Z$39)","=36",36,36,"六桶闭合"),
 ("风险等级合计",f"=COUNTA('{M}'!$AK$4:$AK$39)","=36",36,36,"三档闭合"),
 ("高风险数",f'=COUNTIF(\'{M}\'!$AK$4:$AK$39,"高风险")',"=10",10,10,"≥70分"),
 ("敞口勾稽",f"=SUM('{M}'!$V$4:$V$39)",f"=SUM('{M}'!$K$4:$K$39)+SUM('{M}'!$N$4:$N$39)",EXP_TOTAL,EXP_TOTAL,"敞口=剩余+余额"),
 ("应收逾期合计勾稽",f"=SUM('{M}'!$P$4:$P$39)",f"=SUM('{ARS}'!$F$4:$F$39)",AR_OVER_T,AR_OVER_T,"主表=测算表"),
 ("应收余额合计勾稽",f"=SUM('{M}'!$N$4:$N$39)",f"=SUM('{ARS}'!$D$4:$D$39)",AR_BAL_T,AR_BAL_T,"主表=测算表"),
 ("事件有效合计",f"=SUM('风险事件复算'!$I$5:$I$78)",f"=SUM('{M}'!$AC$4:$AC$39)",EV_VALID,EV_VALID,"复算=逐项"),
 ("动作分布合计",f"=COUNTA('"+ACT+"'!$Q$4:$Q$39)","=36",36,36,"36份全覆盖"),
 ("自动续约方式数",f'=COUNTIF(\'{M}\'!$AL$4:$AL$39,"自动续约")',f"=COUNTIF('{RNY}'!$I$17:$I$52,\"自动续约\")",AUTO_MODE_CNT,AUTO_MODE_CNT,"主表=台账快照"),
 ("续约目标金额合计",f"=SUM('{M}'!$AT$4:$AT$39)",f"=SUM('{RNY}'!$F$95:$F$130)",TARGET_T,TARGET_T,"主表=快照"),
]
for i,(name,lf,rf,lv,rv,note) in enumerate(chk,4):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2); put(ws,i,3,(rf,rv),fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2); put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
autowidth(ws,[22,16,16,12,10,40]); wrap_all(ws,1)

# Sheet7 跟踪说明（规则说明 + 四块源数据快照）
ws = wb.create_sheet(RNY)
ws.cell(1,1,f"{ENTITY} · 跟踪说明与源数据快照").font = TF; ws.merge_cells("A1:K1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("口径","36份合同台账：待签署6、履行中24、已到期6；基准日2026-12-31，事件窗口2026-01-01至2026-12-31"),
 ("分桶","剩余天数=到期日-基准日；<0已到期、0-30、31-90、91-180、181-365、>365六桶；待签署按到期日同规则分桶"),
 ("状态","待签署按拟生效日评估紧迫度；已到期细分为续约已签/自动续约生效/待处置"),
 ("风险","四维评分各0-25：D1回款逾期、D2客诉履约、D3信用额度、D4到期续约；≥70高、40-69中、<40低"),
 ("事件","有效事件=窗口内且状态≠已撤销；重大事件单独标记；窗口外与撤销仅作排除证据"),
 ("敞口","合同敞口=剩余履约金额+应收余额；待签署未生效敞口按0计"),
 ("摊销","剩余履约=合同总额×(到期日-基准日)/(到期日-生效日)，按自然日线性摊销"),
 ("续约","解约通知截止日=到期日-提前解约通知天数（待签署按拟生效日-7天）；自动续约过截止未发通知即生效"),
 ("精度","金额Decimal+ROUND_HALF_UP两位；百分比0.000000%；所有勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对")]
for i,(a,b) in enumerate(notes,4): put(ws,i,1,a,bold=True); put(ws,i,2,b)
# 合同台账快照 $A$17:$K$52
ws.cell(15,1,"合同台账快照（附件02只读镜像）").font=TF; ws.merge_cells("A15:K15")
ch_snap=["合同编号","客户名称","客户类型","台账状态","生效日期","到期日期","合同期限月","年度合同金额","续约方式","提前解约通知天数","信用额度"]
for j,h in enumerate(ch_snap,1): put(ws,16,j,h,bold=True,fill=HDR)
for i,r in enumerate(CONTRACT_ROWS):
    rr=17+i
    vals=[r[0],r[1],r[2],r[3],dt(r[4]),dt(r[5]),r[6],float(r[7]),r[8],r[9],float(r[10])]
    fmts={5:"yyyy-mm-dd",6:"yyyy-mm-dd",8:NUM2,11:INT}
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=fmts.get(j))
# 应收账龄快照 $A$56:$K$91
ws.cell(54,1,"应收账龄快照（附件03只读镜像）").font=TF; ws.merge_cells("A54:K54")
ar_snap_h=["合同编号","应收总额","已回款总额","应收余额","未到期应收","应收逾期合计","逾期1-30天","逾期31-60天","逾期61-90天","逾期90天以上","最长逾期天数"]
for j,h in enumerate(ar_snap_h,1): put(ws,55,j,h,bold=True,fill=HDR)
for i,r in enumerate(CONTRACT_ROWS):
    rr=56+i; a=AR_DATA[r[0]]
    vals=[r[0]]+[float(v) for v in a]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=INT if j==11 else NUM2)
# 续约通知快照 $A$95:$H$130
ws.cell(93,1,"续约通知快照（附件04只读镜像）").font=TF; ws.merge_cells("A93:H93")
rn_snap_h=["合同编号","解约通知截止日","解约通知状态","续约谈判状态","最近沟通日期","目标合同金额","责任销售","跟进备注"]
for j,h in enumerate(rn_snap_h,1): put(ws,94,j,h,bold=True,fill=HDR)
for i,r in enumerate(CONTRACT_ROWS):
    rr=95+i; cid=r[0]; rn=RENEWAL_DATA[cid]
    dl=(dt(r[4]) if r[3]=="待签署" else dt(r[5]))-timedelta(days=(7 if r[3]=="待签署" else r[9]))
    vals=[cid,dl,rn[0],rn[1],dt(rn[2]),float(rn[3]),rn[4],rn[5]]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt="yyyy-mm-dd" if j in (2,5) else NUM2 if j==6 else None)
# 风险事件快照 $A$134:$G$207
ws.cell(132,1,"风险事件快照（附件05只读镜像）").font=TF; ws.merge_cells("A132:G132")
ev_snap_h=["事件编号","合同编号","事件类型","事件日期","严重程度","状态","事件说明"]
for j,h in enumerate(ev_snap_h,1): put(ws,133,j,h,bold=True,fill=HDR)
for i,e in enumerate(EVENT_ROWS):
    rr=134+i
    vals=[f"EV-{i+1:03d}",e[0],e[1],dt(e[2]),e[3],e[4],e[5]]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt="yyyy-mm-dd" if j==4 else None)
autowidth(ws,[22,28,16,16,14,14,14,14,14,14,14]); wrap_all(ws,1)
# === CHUNK14 ===
# ---------- save, readback validation ----------
dname = "合同到期季度跟踪报告.xlsx"; dpath = os.path.join(DEL,dname)
formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb,dpath)
wv = openpyxl.load_workbook(dpath,data_only=True); wf = openpyxl.load_workbook(dpath,data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok = (got==exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp))<1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# 逐份复算跟踪状态/等级/动作
det = wv[M]
for idx,m in enumerate(MVALUES,4):
    assert det.cell(idx,28).value == m["track_status"],(idx,det.cell(idx,28).value,m["track_status"])
    assert det.cell(idx,37).value == m["level"],(idx,det.cell(idx,37).value,m["level"])
    assert det.cell(idx,36).value == m["score"],(idx,det.cell(idx,36).value,m["score"])
act_ws = wv[ACT]
for idx,m in enumerate(MVALUES,4):
    assert act_ws.cell(idx,17).value == m["action"],(idx,act_ws.cell(idx,17).value,m["action"])
# 勾稽断言
assert all(wv["统计勾稽"].cell(r,5).value=="通过" for r in range(4,18))
assert all(wv[M].cell(r,5).value=="通过" for r in range(44,50))
assert all(wv[ARS].cell(r,5).value=="通过" for r in range(44,49))
assert all(wv[ERS].cell(r,5).value=="通过" for r in range(122,128))
# XML cache presence
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(dpath) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)

# ---------- stats ----------
ids_text={s:"、".join(m["id"] for m in MVALUES if m["level"]==s) for s in ("高风险","中风险","低风险")}
bid_text={b:"、".join(m["id"] for m in MVALUES if m["bucket"]==b) for b in BUCKETS}
act_ids={a:"、".join(m["id"] for m in MVALUES if m["action"]==a) for a,_,_,_ in ACTION_MAP}
BUCKET_PCT={b:pct6(D(CNT_BUCKET[b])/D(36)) for b in BUCKETS}
LEVEL_PCT={s:pct6(D(CNT_LEVEL[s])/D(36)) for s in ("高风险","中风险","低风险")}
ACTION_PCT={a:pct6(D(CNT_ACTION.get(a,0))/D(36)) for a,_,_,_ in ACTION_MAP}
OVERDUE_RATE = AR_OVER_T/AR_BAL_T if AR_BAL_T else 0
PAYBACK_RATE = AR_PAID_T/AR_TOT_T if AR_TOT_T else 0
stats_core={
 "contract_total":36,"status_counts":dict(CNT_STATUS),"track_status_counts":dict(CNT_TRACK),
 "bucket_counts":{b:CNT_BUCKET[b] for b in BUCKETS},"bucket_ids":bid_text,
 "bucket_pct6":BUCKET_PCT,"level_counts":dict(CNT_LEVEL),"level_ids":ids_text,"level_pct6":LEVEL_PCT,
 "risk_score_min":min(m["score"] for m in MVALUES),"risk_score_max":max(m["score"] for m in MVALUES),
 "risk_score_avg":float(money(D(sum(m["score"] for m in MVALUES))/D(36))),
 "event_total":len(EVENT_ROWS),"event_valid":EV_VALID,"event_major":EV_MAJOR,"event_open":EV_OPEN,
 "event_excluded":EV_EXCL,"event_window_out":EV_WINDOW_OUT,"event_revoked":EV_REVOKED,
 "auto_flag_count":AUTO_CNT,"notice_window_count":NOTICE_WIN_CNT,"notice_sent_count":NOTICE_SENT_CNT,
 "exposure_total":EXP_TOTAL,"remaining_perf_total":REMAIN_T,"ar_total":AR_TOT_T,"ar_paid_total":AR_PAID_T,
 "ar_balance_total":AR_BAL_T,"ar_undue_total":UNDUE_T,"ar_overdue_total":AR_OVER_T,
 "payback_rate":PAYBACK_RATE,"overdue_rate":OVERDUE_RATE,"max_overdue_days":MAX_DAYS,
 "renewal_target_total":TARGET_T,"action_counts":{a:CNT_ACTION.get(a,0) for a,_,_,_ in ACTION_MAP},
 "action_ids":act_ids,"action_pct6":ACTION_PCT,
 "auto_renew_contracts":[m["id"] for m in MVALUES if m["auto_flag"]],
 "notice_window_contracts":[m["id"] for m in MVALUES if m["notice_window"]],
}
CLOSURE_DIFFS={
 "contract_count":sum(CNT_STATUS.values())-36,
 "bucket_count":sum(CNT_BUCKET.values())-36,
 "level_count":sum(CNT_LEVEL.values())-36,
 "action_count":sum(CNT_ACTION.values())-36,
 "event_split":EV_VALID+EV_EXCL-len(EVENT_ROWS),
 "exposure_bridge":float(D(EXP_TOTAL)-D(REMAIN_T)-D(AR_BAL_T)),
 "ar_balance_bridge":float(D(AR_BAL_T)-D(AR_OVER_T)-D(UNDUE_T)),
 "ar_total_bridge":float(D(AR_PAID_T)+D(AR_BAL_T)-D(AR_TOT_T)),
}
assert all(abs(v)<0.005 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS
# ---------- spec / prompt / golden / steps / rubrics ----------
skill_desc="关键客户销售工作流是「海外销售/客户成功」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖大客户销售方案制定、报价商务条款、交付排期、合同签署与回款跟踪的全链路质量门禁。"
roles="客户成功经理、海外销售经理、大客户销售代表、销售运营专员、合同管理员"
ability_options="跟踪客户合同状态 ||| 合同到期分桶与状态判定 ||| 多维风险评分与等级划分 ||| 金额敞口与应收逾期测算 ||| 续约行动清单与自动续约管理"
HIGH_IDS="、".join(m["id"] for m in MVALUES if m["level"]=="高风险")
MID_IDS="、".join(m["id"] for m in MVALUES if m["level"]=="中风险")
EXP_IDS="、".join(m["id"] for m in MVALUES if m["status"]=="已到期")
URG_IDS="、".join(m["id"] for m in MVALUES if m["track_status"]=="已到期·待处置")
AUTO_IDS="、".join(m["id"] for m in MVALUES if m["auto_flag"])
WIN_IDS="、".join(m["id"] for m in MVALUES if m["notice_window"])
OVERDUE_TOP="、".join(sorted([m["id"] for m in MVALUES if m["ar"]["balance"]>0],key=lambda c:-next(m["ar"]["overdue"] for m in MVALUES if m["id"]==c))[:5])
prompt=f"""你是{ENTITY}客户成功经理。2026-12-31为2026Q4合同到期季度例行跟踪基准日，需对36份在履行/待签/已到期合同完成季度跟踪，输出《合同到期季度跟踪报告.xlsx》，供续约排期、回款催收、自动续约确认和下季跟踪清单使用。

现提供：附件01合同跟踪任务书与规则（分桶/状态/评分/续约/统计口径）；附件02合同台账（36份，含生效/到期日、期限、金额、续约方式、解约通知天数、信用额度）；附件03应收账龄台账（应收总额/已回款/余额/未到期/逾期合计/四账龄桶/最长逾期天数）；附件04续约与通知台账（通知截止日、通知状态、谈判状态、最近沟通、目标金额）；附件05风险事件台账（74条，滚动窗口2026-01-01至2026-12-31，已撤销与窗口外排除）。

请完成：①按剩余天数=到期日-基准日将36份合同分入已到期/30天内/31-90/91-180/181-365/365天以上六桶，并判定台账状态与跟踪状态（待签署按拟生效日评估；已到期细分续约已签/自动续约生效/待处置）；②按四维评分D1回款逾期(0-25)/D2客诉履约(0-25)/D3信用额度(0-25)/D4到期续约(0-25)计算风险总分并划分高/中/低三级；③测算合同敞口=剩余履约金额+应收余额，剩余履约按合同总额×剩余天数/合同天数线性摊销；应收逾期按四账龄桶拆分并计算逾期率与回款率；④判定有效风险事件（窗口内且未撤销），汇总有效/重大/进行中事件数；⑤按通知窗口、已发通知、谈判进度、自动续约生效等规则生成续约行动清单，给出动作类型、截止日、主责岗位、优先级、SLA；⑥完成36份覆盖、分桶、状态、风险、敞口、应收、事件、续约金额全链路勾稽。

注意：本题为到期季度例行跟踪，不做异常专项违约预警、不做争议仲裁测算、不做催收方案。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；36份×分桶/状态/风险/敞口/续约各维度必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《合同到期季度跟踪报告》目标结论
（{ENTITY} · 2026Q4合同到期季度例行跟踪 · 基准日2026-12-31）

一、总体结论
36份合同完成跟踪：待签署6、履行中24、已到期6。到期分桶为已到期6、30天内5、31-90天6、91-180天6、181-365天6、365天以上7，合计36。风险等级为高风险10家、中风险10家、低风险16家；高风险名单为{HIGH_IDS}。

二、状态与分桶判定
跟踪状态五值：待签署6、履行中24、已到期·续约已签1（CT-05）、已到期·自动续约生效1（CT-01）、已到期·待处置4（CT-02/CT-03/CT-04/CT-06）。到期分桶按剩余天数唯一判定，待签署合同按拟到期日同规则分桶。

三、风险评分
四维各0-25分，风险总分= D1回款逾期+D2客诉履约+D3信用额度+D4到期续约。高风险10家（{HIGH_IDS}），中风险10家（{MID_IDS}），低风险16家。最长逾期天数132天（CT-02）。

四、敞口与应收逾期
合同敞口合计{EXP_TOTAL:.2f}元=剩余履约{REMAIN_T:.2f}元+应收余额{AR_BAL_T:.2f}元。应收总额{AR_TOT_T:.2f}元、已回款{AR_PAID_T:.2f}元、余额{AR_BAL_T:.2f}元、未到期{UNDUE_T:.2f}元、逾期{AR_OVER_T:.2f}元；逾期率{OVERDUE_RATE*100:.6f}%，回款率{PAYBACK_RATE*100:.6f}%。逾期TOP为{OVERDUE_TOP}。

五、风险事件复算
事件台账74条=有效61+排除13；排除13=窗口外9+已撤销4。有效事件中重大5起、进行中19起。窗口为2026-01-01至2026-12-31，首尾日均计入；CT-36的2025-12-31事件恰在窗口外。

六、续约行动清单
动作分布：{ "、".join(f"{a.split('：')[0]}{CNT_ACTION.get(a,0)}" for a,_,_,_ in ACTION_MAP if CNT_ACTION.get(a,0)>0) }。自动续约生效标记3份（{AUTO_IDS}）；通知窗口期3份（{WIN_IDS}）；已发出解约通知2份（CT-06、CT-10）。续约目标金额合计{TARGET_T:.2f}元。

七、交付要求
交付物须保留36份逐份分桶/状态/四维评分/敞口/应收逾期/事件计数/续约字段；续约行动清单须给出动作类型、截止日、主责岗位、优先级、SLA；统计勾稽表须闭合36份、六桶、五值状态、三档风险、敞口桥接、应收四层勾稽、74条事件、36份动作与续约金额，所有勾稽差为0。"""

steps=[
 "锁定口径：以2026-12-31为基准日，事件窗口2026-01-01至2026-12-31首尾日均计入；分桶/状态/评分/续约规则以附件01为准。",
 "计算剩余天数与分桶：逐份以到期日-基准日得剩余天数，按<0/0-30/31-90/91-180/181-365/>365分六桶；判定台账状态与跟踪状态（已到期细分续约已签/自动续约生效/待处置）。",
 "复算应收与敞口：应收余额=总额-已回款=未到期+逾期=四账龄桶之和；剩余履约=合同总额×剩余天数/合同天数（待签署与已到期按0）；敞口=剩余履约+应收余额；计算逾期率与回款率。",
 "风险评分：D1按最长逾期天数、D2按有效事件数+重大加成、D3按应收余额/信用额度、D4按关键日剩余，合计划分高≥70/中40-69/低<40。",
 "事件复算：逐条判定窗口内与状态，剔除窗口外9条与已撤销4条，汇总有效61条中重大5、进行中19，回写各合同事件计数。",
 "续约行动：按通知窗口(0-30天未发出)/已发出/谈判进度/自动续约生效/台账状态生成动作类型，匹配岗位、优先级、SLA与截止日；自动续约生效与通知窗口分别标记。",
 "编制报告与闭合：输出逐份核验、应收逾期测算、事件复算、续约清单与统计勾稽；复核36份、六桶、五值状态、三档风险、敞口/应收/事件/续约金额勾稽差均为0。",
]

rubrics=[
 ["到期分桶与状态判定完整且口径正确","36份均须完成六桶分桶与跟踪状态判定；已到期6/30天内5/31-90天6/91-180天6/181-365天6/365天以上7，合计36；不得跳过待签署或用合同金额替代剩余天数","到期分桶是续约排期与回款催收的第一顺位依据，边界日决定行动紧迫度","附件01分桶规则、交付物合同逐项核验/统计勾稽","分桶计数6/5/6/6/6/7，合计36，容差±0","允许调整列顺序，但每份合同的剩余天数、桶标签、状态必须可追溯","只给高风险名单不做分桶，或把待签署合同漏出分母——分桶失败"],
 ["跟踪状态五值判定正确","待签署6、履行中24、已到期·续约已签1、已到期·自动续约生效1、已到期·待处置4；已到期细分依次判定已签新约→自动续约生效→待处置","状态决定后续动作分支，已到期合同不能笼统归类","附件04续约台账、交付物合同逐项核验","CT-05已签新约、CT-01自动续约生效、CT-02/03/04/06待处置，容差±0","允许把自动续约生效列为标记列，但跟踪状态必须五值互斥","把已到期6份全部判为待处置，或把自动续约生效漏判——状态错误"],
 ["四维风险评分与等级划分正确","D1回款逾期/D2客诉履约/D3信用额度/D4到期续约各0-25，总分=四维之和；高≥70、中40-69、低<40；高10/中10/低16","风险等级决定优先处置顺序，四维权重不得被单一维度替代","附件01评分规则、交付物合同逐项核验",f"高风险{HIGH_IDS}；最长逾期132天；总分范围与等级边界容差±0","允许增设风险维度说明，但四维分值与阈值不得改变","只按逾期天数排序不做四维评分，或把中风险阈值改成60——评分错误"],
 ["金额敞口与应收逾期测算正确","合同敞口=剩余履约+应收余额；剩余履约=合同总额×剩余天数/合同天数（待签署/已到期按0）；应收余额=总额-已回款=未到期+逾期=四账龄桶之和","敞口是授信占用与续约决策的核心金额，摊销口径决定剩余履约","附件02/03台账、交付物应收逾期测算/合同逐项核验",f"敞口合计{EXP_TOTAL:.2f}元、应收余额{AR_BAL_T:.2f}元、逾期{AR_OVER_T:.2f}元；逾期率{OVERDUE_RATE*100:.6f}%，容差±0.01","允许增加账龄迁移分析，但不得改变摊销公式与勾稽关系","用年度金额直接当敞口、漏算剩余履约或账龄桶不闭合——敞口错误"],
 ["有效风险事件复算正确","74条事件=有效61+排除13；排除=窗口外9+已撤销4；有效中重大5、进行中19；窗口2026-01-01至2026-12-31首尾日均计入","事件计数进入D2客诉履约评分，窗口与撤销口径直接影响风险分","附件05事件台账、交付物风险事件复算","有效61/重大5/进行中19/排除13，容差±0","允许增加事件类型分布，但不得把窗口外或已撤销计入有效","把2025-12-31事件误计入窗口，或把已撤销4条计入有效——事件复算错误"],
 ["续约行动清单判定正确",f"按通知窗口/已发出/谈判进度/自动续约生效/台账状态生成动作；自动续约生效3份（{AUTO_IDS}）、通知窗口期3份（{WIN_IDS}）、已发出2份；动作分布与36份闭合","动作类型决定主责岗位、优先级与SLA，是清单可执行性的核心","附件01续约规则、附件04通知台账、交付物续约行动清单","动作合计36、自动生效3、通知窗口3、已发出2，容差±0","允许调整动作命名，但判定分支顺序与字段必须完整","先按客户类型分配动作而非按规则分支，或漏掉通知窗口判定——清单错误"],
 ["自动续约与通知窗口管理正确","自动续约生效=自动续约+通知截止已过+未发通知；通知窗口=距截止0-30天未发出；截止日=到期日-提前解约通知天数（待签署按拟生效日-7天）","自动续约一旦生效即锁定条款，窗口期是最后决策点，截止日公式必须可复算","附件01/04、交付物合同逐项核验/续约行动清单","自动生效3份、窗口3份、已发出2份；截止日边界CT-17=基准日当日计入窗口，容差±0","允许把已发出通知的合同移出窗口，但不得改变截止日公式","把通知截止日当到期日、或把已发通知合同误判为窗口期——续约管理错误"],
 ["统计闭合、舍入与精度正确","36份×各维度闭合：分桶36、状态36、风险36、动作36；敞口=剩余+余额、应收四层勾稽、事件74=61+13；金额Decimal+ROUND_HALF_UP两位、百分比6位","审计底稿必须可复算，勾稽差和精度直接影响续约与回款决策可信度","附件05统计口径、交付物统计勾稽/各表合计",f"占比与合计如上；敞口{EXP_TOTAL:.2f}、应收余额{AR_BAL_T:.2f}、逾期{AR_OVER_T:.2f}，勾稽差0.00","允许增加更多校验项，但不得改变分母、精度或互斥分类","百分比只留2位、用银行家舍入、类别重叠或勾稽差非零——统计错误"],
 ["逐份跟踪完整性与证据可追溯","36份合同每份均须保留编号、客户、台账状态、生效/到期日、期限、金额、信用额度、续约方式、通知天数共11项台账字段，以及分桶/状态/评分/敞口/事件/续约全链路派生字段","跟踪报告是续约排期与回款催收的执行底稿，逐份字段缺失会导致无法回查","附件02合同台账、交付物合同逐项核验/跟踪说明快照","36份×字段无缺失，台账快照与附件02逐字段一致，容差±0","允许调整列顺序或拆分明细表，但每份合同的源字段与派生字段必须可追溯到附件","只输出汇总指标不保留逐份字段，或台账快照与附件02不一致——追溯失败"],
 ["季度跟踪洞察与续约建议（加分项）",f"提出至少1条基于实算结果的建议，如优先处置10家高风险（{HIGH_IDS}）、3份自动续约生效需补签确认、3份通知窗口期需今日决策、CT-02逾期132天启动法务程序","加分项考察把跟踪底稿转化为续约排期与回款行动的能力","交付物跟踪结论总览、续约行动清单、统计勾稽","建议必须引用具体合同编号、金额、天数或比例，不得为空泛表述","允许其他等价洞察，如按SLA分层推进或将已到期待处置4份纳入下季专项","只复述结论无数据支撑，或建议绕过通知窗口直接续约——不构成加分"],
]

spec={
 "tid":TID,"s2":"关键客户销售工作流","s3":"跟踪客户合同状态","industry":"母婴快消","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"5年以上大客户销售与客户成功经验，主导过母婴快消KA客户的合同台账管理与季度到期跟踪；熟悉到期分桶、四维风险评分、金额敞口与应收账龄测算、自动续约与解约通知窗口管理；能够把36份合同级台账转化为可审计、可复算、可执行的季度跟踪报告。",
 "prompt":prompt,
 "attach_list":"附件01_合同跟踪任务书与规则.xlsx；附件02_合同台账.xlsx；附件03_应收账龄台账.xlsx；附件04_续约与通知台账.xlsx；附件05_风险事件台账.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为合同到期季度跟踪不是单表状态检查。附件01固化分桶边界、五值状态、四维评分、续约规则和统计口径；附件02提供36份合同的生效/到期日、期限、金额、续约方式、解约通知天数与信用额度；附件03提供应收总额/已回款/余额/未到期/逾期/四账龄桶/最长逾期天数；附件04提供通知截止日、通知状态、谈判状态、最近沟通与目标金额；附件05提供74条风险事件、滚动窗口与撤销排除。缺任一附件，分桶、评分、敞口、事件复算或续约判定均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"合同到期季度跟踪报告.xlsx（deliverables/，7个工作表：跟踪结论总览/应收逾期测算/风险事件复算/合同逐项核验/续约行动清单/统计勾稽/跟踪说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含7张工作表：总览给出基准日、阈值与36项指标；应收逾期测算保留36份四账龄桶与勾稽；事件复算保留74条窗口/撤销判定与36份汇总；逐项核验保留36份×46列分桶/状态/评分/敞口/续约字段；续约清单给出动作/截止日/岗位/SLA；统计勾稽闭合全链路；说明表保存四块源数据快照。该底稿是续约排期、回款催收与下季跟踪的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"客户成功经理"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="跟踪客户合同状态 \\|\\|\\| 合同到期分桶与状态判定 \\|\\|\\| 多维风险评分与等级划分 \\|\\|\\| 金额敞口与应收逾期测算 \\|\\|\\| 续约行动清单与自动续约管理"
task_md=f'''---
title: 跟踪客户合同状态 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪客户合同状态 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 母婴快消 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 跟踪客户合同状态 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026Q4合同到期季度例行跟踪。基准日2026-12-31，对象是36份在履行/待签/已到期合同台账（母婴快消KA与经销渠道）。任务链路为到期六桶分桶→跟踪状态判定→四维风险评分→金额敞口与应收逾期测算→有效事件复算→续约行动清单与自动续约管理→统计勾稽闭合。属例行运营跟踪，与同波T7异常专项（违约预警/争议/催收）场景互斥。

## 与同波其他题区隔

- 本题只做**季度例行跟踪与续约清单**，不做单一客户违约预警、不做争议仲裁测算、不做催收方案制定。
- 核心证据是36份合同台账、四维风险评分、金额敞口、应收账龄和74条滚动窗口风险事件。
- 续约结论为14类互斥动作；自动续约生效与通知窗口期是两个独立标记，不并入动作分支。
- 场景锚点为到期季度例行跟踪，不是重大合同谈判、法务审查或单一回款督办。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组三契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 合同：36份；台账状态=待签署{CNT_STATUS["待签署"]}/履行中{CNT_STATUS["履行中"]}/已到期{CNT_STATUS["已到期"]}。
- 分桶：已到期{CNT_BUCKET["已到期"]}/30天内{CNT_BUCKET["30天内到期"]}/31-90{CNT_BUCKET["31-90天"]}/91-180{CNT_BUCKET["91-180天"]}/181-365{CNT_BUCKET["181-365天"]}/365+{CNT_BUCKET["365天以上"]}。
- 风险：高{CNT_LEVEL["高风险"]}/中{CNT_LEVEL["中风险"]}/低{CNT_LEVEL["低风险"]}；最长逾期{MAX_DAYS}天。
- 敞口：{EXP_TOTAL:.2f}元=剩余履约{REMAIN_T:.2f}+应收余额{AR_BAL_T:.2f}；逾期{AR_OVER_T:.2f}元，逾期率{OVERDUE_RATE*100:.6f}%。
- 事件：74条=有效{EV_VALID}+排除{EV_EXCL}（窗口外{EV_WINDOW_OUT}+撤销{EV_REVOKED}）；重大{EV_MAJOR}、进行中{EV_OPEN}。
- 续约：自动生效{AUTO_CNT}、通知窗口{NOTICE_WIN_CNT}、已发出{NOTICE_SENT_CNT}；目标金额{TARGET_T:.2f}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_合同跟踪任务书与规则.xlsx、附件02_合同台账.xlsx、附件03_应收账龄台账.xlsx、附件04_续约与通知台账.xlsx、附件05_风险事件台账.xlsx
- `deliverables/`（1）：合同到期季度跟踪报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 跟踪客户合同状态 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 跟踪客户合同状态

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 跟踪客户合同状态 |
| 场景 | 合同到期季度例行跟踪：36份合同分桶/状态/四维风险/敞口逾期/续约清单 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：跟踪客户合同状态、合同到期分桶与状态判定、多维风险评分与等级划分、金额敞口与应收逾期测算、续约行动清单与自动续约管理。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 基准日：2026-12-31；事件窗口：2026-01-01至2026-12-31。
- 对象：36份合同（待签署6/履行中24/已到期6）、74条风险事件。
- 分桶：剩余天数=到期日-基准日，六桶+待签署按到期日同规则。
- 风险：D1回款逾期/D2客诉履约/D3信用额度/D4到期续约各0-25，≥70高/40-69中/<40低。
- 敞口：剩余履约（总额×剩余天数/合同天数）+应收余额；应收四层勾稽。
- 续约：通知窗口0-30天未发出；自动续约=自动条款+截止已过+未发通知。

## 与同波题目的实质区隔

本题是「跟踪客户合同状态」P1题，属到期季度例行跟踪。同波T7（7509585588010）共用同一meta但为异常专项跟踪（违约预警/争议/催收），场景互斥：本题不做单一违约预警、不做争议仲裁、不做催收方案；T7不做全量季度分桶与续约清单。本题产出14类互斥续约动作与自动续约/通知窗口双标记。

## 关键数字（stats.json实算）

- 分桶：已到期{CNT_BUCKET["已到期"]}/30天内{CNT_BUCKET["30天内到期"]}/31-90{CNT_BUCKET["31-90天"]}/91-180{CNT_BUCKET["91-180天"]}/181-365{CNT_BUCKET["181-365天"]}/365+{CNT_BUCKET["365天以上"]}，合计{sum(CNT_BUCKET.values())}。
- 风险：高{CNT_LEVEL["高风险"]}（{ids_text["高风险"]}）、中{CNT_LEVEL["中风险"]}、低{CNT_LEVEL["低风险"]}。
- 敞口：{EXP_TOTAL:.2f}元；应收余额{AR_BAL_T:.2f}元、逾期{AR_OVER_T:.2f}元、逾期率{OVERDUE_RATE*100:.6f}%。
- 事件：74条=有效{EV_VALID}+排除{EV_EXCL}；重大{EV_MAJOR}、进行中{EV_OPEN}。
- 续约：自动生效{AUTO_CNT}、通知窗口{NOTICE_WIN_CNT}、已发出{NOTICE_SENT_CNT}；目标金额{TARGET_T:.2f}元。
- 勾稽差：{CLOSURE_DIFFS}；公式{formula_count}个、缓存{cached}个、语义最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_合同跟踪任务书与规则.xlsx、附件02_合同台账.xlsx、附件03_应收账龄台账.xlsx、附件04_续约与通知台账.xlsx、附件05_风险事件台账.xlsx
- deliverables/：合同到期季度跟踪报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"track_date":TRACK.isoformat(),"window_start":WIN_START.isoformat(),
 "notice_window_days":NOTICE_WINDOW,"high_risk_threshold":70,"mid_risk_threshold":40,
 "contract_summary":{m["id"]:dict(customer=m["customer"],status=m["status"],track_status=m["track_status"],
   bucket=m["bucket"],x=m["x"],key_days=m["key_days"],score=m["score"],level=m["level"],
   exposure=m["exposure"],ar_overdue=m["ar"]["overdue"],ar_balance=m["ar"]["balance"],
   valid_events=m["valid_events"],major_events=m["major_events"],open_events=m["open_events"],
   auto_flag=m["auto_flag"],notice_window=m["notice_window"],notice_status=m["notice_status"],
   talk=m["talk"],action=m["action"],act_owner=m["act_owner"],priority=m["act_pri"],sla=m["sla"],
   act_deadline=m["act_deadline"].isoformat()) for m in MVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":[]})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits
stats["brand_scan_hits"]=brand_hits
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)

print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,
 "stats":"tmp/stats.json","levels":stats["level_counts"],"buckets":stats["bucket_counts"],
 "events":[EV_VALID,EV_MAJOR,EV_OPEN,EV_EXCL],"exposure_total":EXP_TOTAL,"ar_overdue_total":AR_OVER_T,
 "action_counts":stats["action_counts"]},ensure_ascii=False))






