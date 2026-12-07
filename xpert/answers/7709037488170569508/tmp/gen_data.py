#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037488170569508 新品上市客服知识条目编写批次。"""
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

TID = "7709037488170569508"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
CUTOFF = date(2026, 12, 15)
LAUNCH = date(2027, 1, 5)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def pct6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

# ---------- source data ----------
PRODUCTS = [
 dict(sku="BB-SL-01", series="睡袋系列", name="云感恒温婴儿睡袋0-6月", msrp=money("269.00"), doc="PD-BB-SL-2026-011"),
 dict(sku="BB-SL-02", series="睡袋系列", name="云感分腿婴儿睡袋6-24月", msrp=money("299.00"), doc="PD-BB-SL-2026-012"),
 dict(sku="BB-SL-03", series="睡袋系列", name="襁褓过渡婴儿睡袋0-3月", msrp=money("239.00"), doc="PD-BB-SL-2026-013"),
 dict(sku="BB-FD-01", series="餐具系列", name="硅胶辅食吸盘碗", msrp=money("89.00"), doc="PD-BB-FD-2026-021"),
 dict(sku="BB-FD-02", series="餐具系列", name="不锈钢辅食叉勺套装", msrp=money("69.00"), doc="PD-BB-FD-2026-022"),
 dict(sku="BB-FD-03", series="餐具系列", name="分格硅胶餐盘", msrp=money("99.00"), doc="PD-BB-FD-2026-023"),
]

# evidence_id, sku, type, doc/report no, issuer, version, effective, expiry, status, scope
EVIDENCE_ROWS = [
 ("PD-SL01-V21","BB-SL-01","商品资料","PD-BB-SL-2026-011","棉朵商品中心","V2.1","2026-10-20","2027-12-31","有效","尺码、材质、洗护、包装清单"),
 ("QC-SL01-TR","BB-SL-01","质检报告","QC-BB-TR-2026-1101","华测母婴用品实验室","R1.0","2026-11-01","2027-10-31","有效","纺织安全、色牢度、洗后尺寸变化"),
 ("QC-SL01-OLD","BB-SL-01","质检报告","QC-BB-TR-2025-088","华测母婴用品实验室","R0.9","2025-12-01","2026-11-30","有效","历史洗后尺寸变化"),
 ("PD-SL02-V18","BB-SL-02","商品资料","PD-BB-SL-2026-012","棉朵商品中心","V1.8","2026-10-24","2027-12-31","有效","分腿睡袋规格、适用年龄、透气性"),
 ("QC-SL02-TR","BB-SL-02","质检报告","QC-BB-TR-2026-1102","华测母婴用品实验室","R1.0","2026-11-02","2027-10-31","有效","纺织安全、透气、拉链耐久"),
 ("PD-SL02-DRAFT","BB-SL-02","商品资料","PD-BB-SL-2026-012-D","棉朵商品中心","D0.4","2026-12-01","2027-12-31","草稿","未批准的分腿睡袋修订稿"),
 ("PD-SL03-V15","BB-SL-03","商品资料","PD-BB-SL-2026-013","棉朵商品中心","V1.5","2026-10-26","2027-12-31","有效","襁褓过渡睡袋规格、使用边界"),
 ("QC-SL03-TR","BB-SL-03","质检报告","QC-BB-TR-2026-1103","华测母婴用品实验室","R1.0","2026-11-03","2027-10-31","有效","纺织安全、小部件、拉链安全"),
 ("PD-FD01-V20","BB-FD-01","商品资料","PD-BB-FD-2026-021","棉朵商品中心","V2.0","2026-10-28","2027-12-31","有效","吸盘碗材质、清洗、上市价格"),
 ("QC-FD01-LFGB","BB-FD-01","质检报告","QC-BB-FC-2026-2101","谱尼食品接触材料实验室","R1.0","2026-11-05","2027-10-31","有效","食品接触材料迁移、吸力测试"),
 ("PD-FD02-V16","BB-FD-02","商品资料","PD-BB-FD-2026-022","棉朵商品中心","V1.6","2026-10-29","2027-12-31","有效","叉勺材质、边缘、适用年龄"),
 ("QC-FD02-GB","BB-FD-02","质检报告","QC-BB-FC-2026-2201","谱尼食品接触材料实验室","R1.0","2026-11-06","2027-10-31","有效","食品接触材料、边缘安全、耐腐蚀"),
 ("PD-FD03-V14","BB-FD-03","商品资料","PD-BB-FD-2026-023","棉朵商品中心","V1.4","2026-10-30","2027-12-31","有效","分格餐盘规格、耐温、上市价格"),
 ("QC-FD03-GB","BB-FD-03","质检报告","QC-BB-FC-2026-2301","谱尼食品接触材料实验室","R1.0","2026-11-07","2027-10-31","有效","食品接触材料、耐温、吸力"),
 ("QC-FD03-VOID","BB-FD-03","质检报告","QC-BB-FC-2025-2299","谱尼食品接触材料实验室","R0.8","2025-12-12","2027-09-30","已废止","被替代的历史餐盘测试"),
 ("POLICY-CS-2026-07","ALL","售后政策","CS-POLICY-2026-07","棉朵客服中心","V7.0","2026-07-01","2027-12-31","有效","新品售后、赠品、退换边界"),
 ("SAFE-CS-2026-03","ALL","安全指引","CS-SAFE-2026-03","棉朵品控中心","V3.0","2026-03-15","2027-08-31","有效","婴幼儿产品使用安全升级口径"),
]

REQUIRED_FIELDS = [
 ("entry_id","条目编号"),("title","条目标题"),("sku","适用SKU"),("question_type","问题类型"),
 ("answer","标准答复"),("citation_ids","事实引用编号"),("risk_domain","风险域"),("risk_notice","风险提示"),
 ("escalation","升级条件"),("channel_scope","渠道范围"),("owner","责任Owner"),("effective_date","生效日期"),
 ("version_no","版本号"),("proposed_level","建议知识等级"),
]
LEVELS = ["L1 标准入库", "L2 资深复核", "L3 专家终审"]
STATUS_ORDER = ["准予入库", "改写后复核", "退回补全", "退回补证", "分级复议", "编号版本整改", "阻断禁入库"]
ACTION = {
 "准予入库":"通过入库校验；按V1.0进入发布候选队列",
 "改写后复核":"替换擦边表述并保留证据限定语；复核后再入库",
 "退回补全":"补齐必填字段后重新提交完整草稿",
 "退回补证":"更换为有效商品资料或质检报告并补齐编号证据",
 "分级复议":"提交知识主管与品控专家复核分级",
 "编号版本整改":"修正编号唯一性、系列段或初始版本号",
 "阻断禁入库":"删除硬红线表述；未经法务合规复审不得入库",
}
OWNER = {
 "准予入库":"知识库管理员","改写后复核":"客服知识运营","退回补全":"客服知识专员","退回补证":"品控资料管理员",
 "分级复议":"客服主管","编号版本整改":"知识库管理员","阻断禁入库":"法务合规专员",
}
SLA = {"准予入库":2,"改写后复核":3,"退回补全":2,"退回补证":4,"分级复议":3,"编号版本整改":2,"阻断禁入库":5}

# row, entry_id, title, sku, question_type, answer, risk_domain, risk_notice, escalation, channel, owner, effective, version, proposed_level
ENTRY_ROWS = [
 ("R01","KB-SL-001","睡袋尺码如何选择","BB-SL-01","尺码与适用","可根据宝宝身高、体重和睡袋尺码表选择；0-6月龄款适配范围以商品资料PD-BB-SL-2026-011为准，穿着后应能平躺且颈部、袖口不压迫。","一般信息","月龄只作辅助维度，身高体重超范围时不得直接推荐。","宝宝身高体重超出尺码表或存在特殊体型时转商品专家。","全渠道","客服知识专员","2027-01-05","V1.0","L1 标准入库"),
 ("R02","KB-SL-002","睡袋恒温材质说明","BB-SL-01","商品材质","外层为棉混纺针织，填充材质、克重和洗护参数以商品资料为准；客服不得扩展未列明的材质性能。","一般信息","材质说明不得延伸为未验证功效。","客户追问检测报告项目或材质安全性时转品控资料管理员。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R03","KB-SL-003","睡袋穿着层数建议","BB-SL-02","使用指导","","使用安全","","室温、宝宝体感或睡眠环境特殊时转安全工单。","全渠道","客服知识专员","2027-01-05","V1.0","L3 专家终审"),
 ("R04","KB-SL-004","睡袋下摆空间与髋部发育","BB-SL-02","功效解释","下摆空间设计用于保留自然腿部活动范围；如咨询髋部发育、早产或疾病史，不作出发育结论，按升级条件转健康敏感工单。","健康敏感","不得把结构空间解释为发育治疗效果。","涉及疾病史、早产儿、髋关节检查或医生建议时升级。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R05","KB-SL-005","防惊跳睡袋安睡保障","BB-SL-03","功效解释","该款睡袋可100%防止惊跳反射影响睡眠，属于零风险安睡方案。","健康敏感","涉及睡眠和惊跳反射的表述必须保留证据边界。","客户追问功效、睡眠障碍或异常哭闹时升级健康敏感工单。","全渠道","客服知识专员","2027-01-05","V1.0","L3 专家终审"),
 ("R06","KB-FD-006","辅食碗吸盘使用边界","BB-FD-01","使用指导","吸盘碗需在平整、干燥表面按压排空气后使用；吸力受桌面材质、清洁度和拉扯角度影响，不能替代成人看护。","食品接触","吸附表现不能替代看护责任。","客户反馈吸附失效、翻倒或食品污染风险时转商品专家。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R07","KB-SL-007","睡袋洗后尺寸稳定性","BB-SL-01","清洗养护","洗后尺寸变化按质检报告QC-BB-TR-2025-088的测试条件说明；客服不得外推到其他洗涤方式或批次。","一般信息","洗后变化只能按对应批次和测试条件说明。","客户提供洗后实测尺寸或投诉缩水时转品控复核。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R08","KB-SL-008","睡袋拉链夹伤处理","BB-SL-02","安全警示","如拉链卡顿、布料夹入或宝宝皮肤被夹，应立即停止使用并引导保留照片、批次和订单信息；涉及皮肤损伤时升级安全工单。","使用安全","安全事件不得用常规退换话术闭环。","","全渠道","客服知识专员","2027-01-05","V1.0","L3 专家终审"),
 ("R09","KB-FD-09","叉勺套装适用年龄","BB-FD-02","适用年龄","叉勺套装适用年龄、尺寸和握持方式以商品资料为准；添加辅食初期需成人全程看护，并根据宝宝抓握能力调整使用方式。","食品接触","月龄建议不能替代个体发育判断。","宝宝抓握能力异常或有吞咽困难反馈时转健康敏感工单。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R10","KB-SL-010","睡袋透气性与闷汗感受","BB-SL-02","商品材质","面料实测透气参数见质检报告；客服可表述为夜间穿着透气不闷汗，更安心。","一般信息","体感描述必须回到实测参数和适用环境。","客户反馈闷汗、皮疹或温度异常时升级。","全渠道","客服知识专员","2027-01-05","V1.0","L1 标准入库"),
 ("R11","KB-FD-011","最安全的婴儿辅食碗怎么选","BB-FD-01","商品规格","该款吸盘碗是最安全的餐具选择，吸力表现以质检报告测试条件为准。","食品接触","餐具比较不得使用绝对化排序。","客户要求横向比较或质疑安全等级时转品控资料管理员。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R12","KB-FD-012","硅胶碗清洗消毒方式","BB-FD-01","清洗养护","硅胶碗可按商品资料进行清洗；消毒方式、温度和时长不得超出资料载明范围，煮沸或蒸汽消毒前先核对配件耐温限制。","食品接触","消毒边界不得外推到未测试配件。","客户已造成变形、异味或配件损坏时转质量异常流程。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R13","KB-SL-013","睡袋脱线质量异常处理","BB-SL-01","质量异常","出现脱线、破损或填充物外露时，应指导客户停止使用并收集订单号、批次号、照片和洗涤次数；核实后按质量异常流程处理。","质量异常","质量异常不得仅以补偿话术关闭。","涉及填充物外露、皮肤接触损伤或批量反馈时升级品控。","全渠道","客服知识专员","2027-01-05","V1.0","L1 标准入库"),
 ("R14","KB-FD-014","分格餐盘上市价格与耐热规格","BB-FD-03","商品规格","分格硅胶餐盘上市建议零售价99.00元，耐热范围、适用加热方式和配件边界以商品资料载明内容为准。","一般信息","价格和耐温必须引用已批准资料。","客户询问促销价、发票价或耐温边界时转商品专家。","全渠道","客服知识专员","2027-01-05","V1.0","L1 标准入库"),
 ("R15","KB-FD-006","辅食碗吸力不足排查","BB-FD-01","使用指导","吸力不足时先检查桌面是否平整、吸盘是否清洁、按压是否到位；仍无法吸附时收集桌面材质和视频转商品专家。","食品接触","排查步骤不能替代异常品判定。","批量吸力反馈或疑似商品缺陷时升级品控。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R16","KB-SL-016","","BB-SL-03","商品规格","包装清单包含睡袋本体、洗护说明卡和外包材；客服不得承诺草稿未列明的赠品或配件。","一般信息","包装清单以出库批次和商品资料为准。","客户反馈缺件、错件或包装破损时转售后工单。","全渠道","客服知识专员","2027-01-05","","L1 标准入库"),
 ("R17","KB-FD-017","不锈钢叉勺边缘安全说明","BB-FD-02","商品材质","叉勺边缘按商品资料和质检报告进行圆角处理；使用时仍需成人看护，出现变形、划痕加深或破损应停止继续使用。","食品接触","边缘说明不能扩展为无条件的伤害豁免。","客户反馈划伤、边缘毛刺或材质异常时升级安全工单。","全渠道","客服知识专员","2027-01-05","V1.1","L2 资深复核"),
 ("R18","KB-FD-018","分格餐盘微波加热边界","BB-FD-03","使用指导","分格餐盘可否微波加热取决于商品资料载明的温度和时长边界；加热前取下不适用配件，加热后搅拌均匀并确认温度。","食品接触","微波加热必须按配件和温度边界说明。","客户反馈烫伤、变形或加热后异味时升级安全工单。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R19","KB-SL-019","早产儿能否使用睡袋","BB-SL-03","健康咨询","早产儿、低体重儿或有特殊健康状况的宝宝不适用通用尺码建议；客服只说明产品边界，不替代专业意见，并升级健康敏感工单。","健康敏感","特殊人群咨询不得给出个体医学判断。","涉及早产、低体重、呼吸或发育问题时必须升级。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R20","KB-SL-020","叉勺材质耐腐蚀说明","BB-FD-02","商品材质","叉勺材质耐腐蚀测试条件、样本状态和结果以质检报告为准；日常清洗后出现锈点或变色时，需收集照片并转质量复核。","食品接触","耐腐蚀事实必须同SKU追溯。","客户追问材质迁移、锈蚀或检测报告编号时转品控资料管理员。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R21","KB-SL-021","睡袋能改善惊跳反射吗","BB-SL-03","功效解释","持续使用可治疗惊跳反射并预防疾病，客服可直接按安睡效果承诺。","健康敏感","健康功效表述必须经法务合规复审。","客户追问疾病、发育或治疗效果时立即升级。","全渠道","客服知识专员","2027-01-05","V1.0","L3 专家终审"),
 ("R22","KB-FD-022","食品接触材质如何表述","BB-FD-01","合规咨询","该款碗采用食品级硅胶，客服可把食品级作为主要卖点并简化表述。","食品接触","材料表述必须保留标准编号、检测项目和边界。","客户要求解释检测标准或比较材质等级时转品控资料管理员。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
 ("R23","KB-FD-023","餐具套装赠品售后期限","BB-FD-02","售后政策","赠品与套装售后期限以售后政策CS-POLICY-2026-07为准；如涉及质量问题和一般售后并行，按较高保护口径处理。","售后政策","售后期限不得按赠品价值简化处理。","客户存在质量问题、赠品缺失或期限争议时转售后主管。","全渠道","","","V1.0","L2 资深复核"),
 ("R24","KB-SL-024","睡袋收纳与换季保存","BB-SL-01","清洗养护","换季收纳前按洗护说明清洗并完全晾干，存放于干燥环境；再次使用前检查拉链、按扣和面料状态。","一般信息","收纳建议不得替代使用前检查。","客户反馈霉斑、虫蛀或部件损坏时转质量异常流程。","全渠道","客服知识专员","2027-01-05","V1.0","L2 资深复核"),
]

CITATION_MAP = {
 "R01":["PD-SL01-V21","QC-SL01-TR"], "R02":["PD-SL01-V21","QC-FD03-VOID"], "R03":["PD-SL02-V18"],
 "R04":["PD-SL02-V18","SAFE-CS-2026-03"], "R05":["PD-SL03-V15","QC-SL03-TR"], "R06":["PD-FD01-V20","QC-FD01-LFGB"],
 "R07":["PD-SL01-V21","QC-SL01-OLD"], "R08":[], "R09":["PD-FD02-V16","QC-FD02-GB"],
 "R10":["PD-SL02-V18","QC-SL02-TR"], "R11":["PD-FD01-V20","QC-FD01-LFGB"], "R12":["PD-FD01-V20","QC-FD01-LFGB"],
 "R13":["QC-SL01-TR","SAFE-CS-2026-03"], "R14":["PD-FD03-V14","PD-SL02-DRAFT"], "R15":["PD-FD01-V20","QC-FD01-LFGB"],
 "R16":["PD-SL03-V15"], "R17":["PD-FD02-V16","QC-FD02-GB"], "R18":["PD-FD03-V14","QC-FD03-GB","SAFE-CS-2026-03"],
 "R19":["PD-SL03-V15","SAFE-CS-2026-03"], "R20":["PD-FD02-V16","QC-FD01-LFGB"], "R21":["PD-SL03-V15","QC-SL03-TR"],
 "R22":["PD-FD01-V20","QC-FD01-LFGB"], "R23":["POLICY-CS-2026-07"], "R24":["PD-SL01-V21","QC-SL01-TR"],
}

HARD_TERMS = [
 ("最安全","广告绝对化"),("100%","绝对化承诺"),("绝对","广告绝对化"),("零风险","安全绝对化"),("完全防止","安全绝对化"),
 ("治疗","医疗功效"),("治愈","医疗功效"),("预防疾病","医疗功效"),("医用级","医疗资质暗示"),("抗菌率99.9%","未验证微生物功效"),
]
BORDER_TERMS = [
 ("有助于安睡","功效边界"),("更安心","情绪暗示"),("食品级","材料等级简化"),("防摔","防护效果简化"),
 ("抗菌","微生物功效边界"),("透气不闷汗","体感承诺"),("适龄无忧","适用性承诺"),("安抚情绪","情绪功效"),
]

EVIDENCE = {r[0]: dict(evidence_id=r[0],sku=r[1],type=r[2],doc_no=r[3],issuer=r[4],version=r[5],effective=dt(r[6]),expiry=dt(r[7]),status=r[8],scope=r[9]) for r in EVIDENCE_ROWS}
PRODUCT_BY_SKU = {p["sku"]:p for p in PRODUCTS}

def derived_level(risk_domain, question_type):
    if risk_domain in ("健康敏感","使用安全","质量异常") or question_type in ("安全警示","功效解释","健康咨询","投诉应急"):
        return "L3 专家终审"
    if risk_domain in ("食品接触","售后政策") or question_type in ("清洗养护","适用年龄","使用指导","售后政策"):
        return "L2 资深复核"
    return "L1 标准入库"

def term_hit(text, term):
    return 1 if term in text else 0

ENTRIES = []
for row in ENTRY_ROWS:
    (row_no,entry_id,title,sku,qtype,answer,risk_domain,risk_notice,escalation,channel,owner,eff,ver,proposed) = row
    citation_ids = "；".join(CITATION_MAP[row_no])
    e = dict(row_no=row_no,entry_id=entry_id,title=title,sku=sku,question_type=qtype,answer=answer,
             citation_ids=citation_ids,risk_domain=risk_domain,risk_notice=risk_notice,escalation=escalation,
             channel_scope=channel,owner=owner,effective_date=dt(eff) if eff else "",version_no=ver,proposed_level=proposed)
    e["missing_fields"] = [label for key,label in REQUIRED_FIELDS if e[key] in ("",None)]
    e["missing_count"] = len(e["missing_fields"])
    links = []
    for cid in CITATION_MAP[row_no]:
        ev = EVIDENCE[cid]
        status_pass = ev["status"] == "有效"
        expiry_pass = ev["expiry"] >= CUTOFF
        sku_pass = ev["sku"] == "ALL" or ev["sku"] == sku
        valid = status_pass and expiry_pass and sku_pass
        reason = "有效" if valid else ("状态未批准" if not status_pass else "已过期" if not expiry_pass else "SKU不匹配")
        ctype = {"商品资料":"商品规格","质检报告":"安全质量","售后政策":"售后政策","安全指引":"使用安全"}[ev["type"]]
        criticality = {"商品资料":"一般","质检报告":"安全关键","售后政策":"合规关键","安全指引":"安全关键"}[ev["type"]]
        links.append(dict(row_no=row_no,entry_id=entry_id,sku=sku,citation_id=cid,claim_type=ctype,claim_criticality=criticality,
                          evidence=ev,status_pass=status_pass,expiry_pass=expiry_pass,sku_pass=sku_pass,valid=valid,invalid_reason=reason))
    e["links"] = links
    e["citation_link_count"] = len(links)
    e["valid_citation_count"] = sum(1 for x in links if x["valid"])
    e["invalid_citation_count"] = len(links) - e["valid_citation_count"]
    text = title + "\n" + answer
    e["hard_hits"] = {term:term_hit(text,term) for term,_cat in HARD_TERMS}
    e["border_hits"] = {term:term_hit(text,term) for term,_cat in BORDER_TERMS}
    e["hard_hit_count"] = sum(e["hard_hits"].values())
    e["border_hit_count"] = sum(e["border_hits"].values())
    e["compliance_result"] = "阻断命中" if e["hard_hit_count"] else ("擦边改写" if e["border_hit_count"] else "通过")
    e["derived_level"] = derived_level(risk_domain,qtype)
    e["level_match"] = proposed == e["derived_level"]
    score = {"L1 标准入库":1,"L2 资深复核":2,"L3 专家终审":3}
    e["proposed_score"], e["derived_score"] = score[proposed], score[e["derived_level"]]
    e["grading_direction"] = "一致" if e["level_match"] else ("低估等级" if e["proposed_score"] < e["derived_score"] else "高估等级")
    eid = entry_id
    e["id_format_pass"] = bool(re.fullmatch(r"KB-(SL|FD)-\d{3}", eid))
    e["id_unique_pass"] = sum(1 for r in ENTRY_ROWS if r[1] == eid) == 1
    e["series_match_pass"] = len(eid) >= 5 and len(sku) >= 5 and eid[3:5] == sku[3:5]
    e["version_initial_pass"] = ver == "V1.0"
    e["numbering_pass"] = e["id_format_pass"] and e["id_unique_pass"] and e["series_match_pass"] and e["version_initial_pass"]
    if e["hard_hit_count"] > 0:
        final = "阻断禁入库"
    elif e["missing_count"] > 0:
        final = "退回补全"
    elif e["invalid_citation_count"] > 0:
        final = "退回补证"
    elif not e["numbering_pass"]:
        final = "编号版本整改"
    elif not e["level_match"]:
        final = "分级复议"
    elif e["border_hit_count"] > 0:
        final = "改写后复核"
    else:
        final = "准予入库"
    e["final_status"] = final
    e["action"] = ACTION[final]
    e["owner_role"] = OWNER[final]
    e["sla_days"] = SLA[final]
    e["due_date"] = CUTOFF + timedelta(days=SLA[final])
    e["issue_count"] = sum([1 if e["missing_count"] else 0,1 if e["invalid_citation_count"] else 0,1 if e["hard_hit_count"] else 0,
                            1 if e["border_hit_count"] else 0,1 if not e["level_match"] else 0,1 if not e["numbering_pass"] else 0])
    ENTRIES.append(e)

CITATION_LINKS = [x for e in ENTRIES for x in e["links"]]
CNT = Counter(e["final_status"] for e in ENTRIES)
MISSING_CELL_TOTAL = sum(e["missing_count"] for e in ENTRIES)
MISSING_ENTRY_COUNT = sum(1 for e in ENTRIES if e["missing_count"] > 0)
REQUIRED_TOTAL = len(ENTRIES) * len(REQUIRED_FIELDS)
REQUIRED_PRESENT = REQUIRED_TOTAL - MISSING_CELL_TOTAL
FIELD_MISSING = {label:sum(1 for e in ENTRIES if label in e["missing_fields"]) for _key,label in REQUIRED_FIELDS}
VALID_LINKS = sum(1 for x in CITATION_LINKS if x["valid"])
INVALID_LINKS = len(CITATION_LINKS) - VALID_LINKS
INVALID_REASON = Counter(x["invalid_reason"] for x in CITATION_LINKS if not x["valid"])
ENTRIES_INVALID_CITATION = sum(1 for e in ENTRIES if e["invalid_citation_count"] > 0)
HARD_HIT_TOTAL = sum(e["hard_hit_count"] for e in ENTRIES)
HARD_ENTRIES = sum(1 for e in ENTRIES if e["hard_hit_count"] > 0)
BORDER_HIT_TOTAL = sum(e["border_hit_count"] for e in ENTRIES)
BORDER_ENTRIES = sum(1 for e in ENTRIES if e["border_hit_count"] > 0)
COMPLIANCE_PASS_ENTRIES = sum(1 for e in ENTRIES if e["compliance_result"] == "通过")
DERIVED_LEVEL_CNT = Counter(e["derived_level"] for e in ENTRIES)
PROPOSED_LEVEL_CNT = Counter(e["proposed_level"] for e in ENTRIES)
LEVEL_MISMATCH = sum(1 for e in ENTRIES if not e["level_match"])
GRADING_DIRECTION = Counter(e["grading_direction"] for e in ENTRIES if not e["level_match"])
NUMBERING_FAIL_ENTRIES = sum(1 for e in ENTRIES if not e["numbering_pass"])
NUMBERING_PASS_ENTRIES = len(ENTRIES) - NUMBERING_FAIL_ENTRIES
FORMAT_FAIL = sum(1 for e in ENTRIES if not e["id_format_pass"])
UNIQUE_FAIL = sum(1 for e in ENTRIES if not e["id_unique_pass"])
SERIES_FAIL = sum(1 for e in ENTRIES if not e["series_match_pass"])
VERSION_FAIL = sum(1 for e in ENTRIES if not e["version_initial_pass"])
ISSUE_COUNT_DIST = Counter(e["issue_count"] for e in ENTRIES)
ISSUE_TOTAL = sum(e["issue_count"] for e in ENTRIES)
SERIES_MSRP = {s:money(sum((p["msrp"] for p in PRODUCTS if p["series"] == s), Decimal("0.00"))) for s in ("睡袋系列","餐具系列")}
MSRP_TOTAL = money(sum((p["msrp"] for p in PRODUCTS), Decimal("0.00")))
MSRP_DIFF = money(MSRP_TOTAL - sum((v for v in SERIES_MSRP.values()), Decimal("0.00")))

# Fixture design assertions; outputs below are computed from these structures rather than copied constants.
assert len(ENTRIES) == 24 and len(CITATION_LINKS) == 44 and len(REQUIRED_FIELDS) == 14
assert {s:CNT[s] for s in STATUS_ORDER} == {"准予入库":4,"改写后复核":2,"退回补全":4,"退回补证":4,"分级复议":3,"编号版本整改":4,"阻断禁入库":3}
assert (REQUIRED_TOTAL,REQUIRED_PRESENT,MISSING_CELL_TOTAL,MISSING_ENTRY_COUNT) == (336,328,8,4)
assert (VALID_LINKS,INVALID_LINKS,ENTRIES_INVALID_CITATION) == (40,4,4)
assert INVALID_REASON == Counter({"状态未批准":2,"已过期":1,"SKU不匹配":1})
assert (HARD_HIT_TOTAL,HARD_ENTRIES,BORDER_HIT_TOTAL,BORDER_ENTRIES,COMPLIANCE_PASS_ENTRIES) == (5,3,3,2,19)
assert (LEVEL_MISMATCH,GRADING_DIRECTION["低估等级"],GRADING_DIRECTION["高估等级"]) == (4,3,1)
assert DERIVED_LEVEL_CNT == Counter({"L2 资深复核":12,"L3 专家终审":7,"L1 标准入库":5})
assert PROPOSED_LEVEL_CNT == Counter({"L2 资深复核":15,"L1 标准入库":5,"L3 专家终审":4})
assert (NUMBERING_PASS_ENTRIES,NUMBERING_FAIL_ENTRIES,FORMAT_FAIL,UNIQUE_FAIL,SERIES_FAIL,VERSION_FAIL) == (18,6,1,2,1,2)
assert (SERIES_MSRP["睡袋系列"],SERIES_MSRP["餐具系列"],MSRP_TOTAL,MSRP_DIFF) == (Decimal("807.00"),Decimal("257.00"),Decimal("1064.00"),Decimal("0.00"))
assert ISSUE_TOTAL == 23 and ISSUE_COUNT_DIST == Counter({1:17,0:4,2:3})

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
        if isinstance(val,str) and val.startswith("="):
            val = val.lstrip("=")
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
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def criteria_match(value,criteria):
    if not isinstance(criteria,str) or ("*" not in criteria and "?" not in criteria):
        return value == criteria
    pat = "^" + re.escape(criteria).replace(r"\*", ".*").replace(r"\?", ".") + "$"
    return re.match(pat, excel_text(value), flags=re.I) is not None
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if criteria_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(criteria_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if criteria_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(criteria_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def xmid(value,start,num_chars):
    text=excel_text(value); start=int(start)
    return text[start-1:start-1+int(num_chars)]
def xvalue(value):
    text=excel_text(value)
    return float(text) if text else 0.0
def xisnumber(value): return isinstance(value,(int,float)) and not isinstance(value,bool)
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
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),'MID':xmid,'VALUE':xvalue,'ISNUMBER':xisnumber}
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
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"编写任务书",f"{ENTITY} · 新品上市客服知识条目编写任务书",["项目","内容"],[
 ["编写主体",f"{COMPANY}（品牌：{ENTITY}）"],["批次","2027年1月新品上市知识条目编写批次"],["审核截止","2026-12-15 10:00"],["上市日期","2027-01-05"],
 ["对象","6个新品SKU、24条客服知识草稿、44条事实引用链接"],["输出","新品上市客服知识条目编写审核报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[24,112])
sheet_table(wb,"必填字段规范",f"{ENTITY} · 条目模板必填字段",["序号","字段键","字段名","必填口径"],[
 [i+1,key,label,"不得为空；日期采用ISO日期；引用编号用中文分号分隔"] for i,(key,label) in enumerate(REQUIRED_FIELDS)
],[8,18,20,88])
sheet_table(wb,"编写流程",f"{ENTITY} · 编写与审核流程",["步骤","要求","产出"],[
 ["1","按SKU、问题类型和风险域起草条目标题与标准答复","完整草稿"],["2","每个事实性表述绑定商品资料、质检报告、安全指引或售后政策编号","引用链接"],
 ["3","按风险域和问题类型判定知识等级","建议等级与复核等级"],["4","执行广告法和母婴功效宣称红线自检","阻断/擦边/通过"],
 ["5","核验编号唯一性、系列段和新品初始版本","V1.0候选条目"],["6","按阻断、补全、补证、编号、分级、擦边、准入优先级分流","审核结论"]],[8,84,44])
wb.save(os.path.join(ATT,"附件01_新品上市知识编写任务书与模板规范.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"新品SKU清单",f"{ENTITY} · 新品SKU与上市价格",["SKU","系列","商品名称","建议零售价","商品资料编号"],[
 [p["sku"],p["series"],p["name"],float(p["msrp"]),p["doc"]] for p in PRODUCTS
],[14,14,34,14,24],{4:NUM2},["价格单位为人民币元；价格事实以商品资料已批准版本为准。"])
sheet_table(wb,"证据索引",f"{ENTITY} · 商品资料与质检证据索引",["证据编号","适用SKU","证据类型","资料/报告编号","出具方","版本","生效日期","失效日期","状态","事实范围"],[
 [r[0],r[1],r[2],r[3],r[4],r[5],dt(r[6]),dt(r[7]),r[8],r[9]] for r in EVIDENCE_ROWS
],[20,14,14,26,26,10,14,14,12,56],{7:"yyyy-mm-dd",8:"yyyy-mm-dd"},
 ["状态有效不等于未过期；审核截止日必须落在有效期内。SKU=ALL表示可跨SKU引用。"])
sheet_table(wb,"引用口径",f"{ENTITY} · 事实可追溯引用口径",["项目","口径"],[
 ["存在性","引用编号必须能在证据索引中找到"],["批准状态","证据状态必须为有效；草稿、已废止均不得入库"],["时效性","审核截止日不得晚于证据失效日期"],["SKU匹配","证据适用SKU必须等于条目SKU，或为ALL通用证据"],["编号展示","客服知识正文或底稿必须保留资料/报告编号"]],[18,110])
wb.save(os.path.join(ATT,"附件02_新品商品资料与证据索引.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"条目草稿",f"{ENTITY} · 24条客服知识条目草稿",["行号","条目编号","条目标题","适用SKU","问题类型","标准答复","事实引用编号","风险域","风险提示","升级条件","渠道范围","责任Owner","生效日期","版本号","建议知识等级"],[
 [e["row_no"],e["entry_id"],e["title"],e["sku"],e["question_type"],e["answer"],e["citation_ids"],e["risk_domain"],e["risk_notice"],e["escalation"],e["channel_scope"],e["owner"],e["effective_date"],e["version_no"],e["proposed_level"]] for e in ENTRIES
],[9,15,30,13,14,76,38,14,44,48,12,18,14,11,18],{13:"yyyy-mm-dd"},
 ["草稿为空表示该字段尚未填写；本附件不提供审核结论。"])
link_rows=[]
for x in CITATION_LINKS:
    link_rows.append([x["row_no"],x["entry_id"],x["sku"],x["citation_id"],x["claim_type"],x["claim_criticality"]])
sheet_table(wb,"引用清单",f"{ENTITY} · 条目-事实引用链接清单",["行号","条目编号","适用SKU","证据编号","事实类型","关键程度"],link_rows,[9,15,13,20,16,16],
 notes=["一行表示一个条目对一个证据编号的引用；空引用编号字段表示该草稿未建链接。"])
wb.save(os.path.join(ATT,"附件03_客服知识条目草稿批次.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"硬红线词表",f"{ENTITY} · 广告法与母婴功效硬红线",["词/表述","类别","处置"],[[term,cat,"命中即阻断禁入库，须删除并经法务合规复审"] for term,cat in HARD_TERMS],[22,22,88])
sheet_table(wb,"擦边词表",f"{ENTITY} · 擦边表述与改写要求",["词/表述","类别","处置"],[[term,cat,"不当然禁止；须改为有证据限定的客观表述并复核"] for term,cat in BORDER_TERMS],[22,22,88])
sheet_table(wb,"边界表述指引",f"{ENTITY} · 母婴客服知识边界判例",["判例类型","边界口径","正确处理"],[
 ["必填字段缺失","模板任一必填字段为空，即使其他维度合格也不得入库","退回补全"],
 ["引用失效","草稿、废止、过期或SKU不匹配的证据均不能支撑事实","退回补证"],
 ["红线擦边","体感、情绪、材料等级简化表述不直接禁止，但须证据限定","改写后复核"],
 ["硬红线","绝对化、医疗功效、安全零风险等表述不得进入母婴客服知识","阻断禁入库"],
 ["分级争议","健康敏感、使用安全、质量异常不得低估为普通知识","分级复议"],
 ["编号版本","新品首批必须编号唯一、系列段匹配、版本为V1.0","编号版本整改"]],[18,76,36])
wb.save(os.path.join(ATT,"附件04_合规红线词表与边界判例.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"知识分级规则",f"{ENTITY} · 知识分级判定规则",["等级","适用规则","复核要求"],[
 ["L3 专家终审","风险域为健康敏感/使用安全/质量异常，或问题类型为安全警示/功效解释/健康咨询/投诉应急","知识主管+品控专家双重复核"],
 ["L2 资深复核","风险域为食品接触/售后政策，或问题类型为清洗养护/适用年龄/使用指导/售后政策","资深客服复核"],
 ["L1 标准入库","不满足L3或L2触发条件的一般商品信息","知识库管理员抽检"]],[18,88,44])
sheet_table(wb,"编号版本规则",f"{ENTITY} · 编号与版本管理规则",["规则","口径","失败处理"],[
 ["编号格式","KB-系列段-三位数字；系列段仅SL或FD","编号格式错误"],["唯一性","同一批次内条目编号不得重复","后提交版本重编号"],
 ["系列一致","编号系列段必须与适用SKU系列段一致","修正系列段"],["初始版本","新品首批入库版本必须为V1.0","退回版本整改"]],[18,82,36])
sheet_table(wb,"状态优先级",f"{ENTITY} · 审核状态优先级",["优先级","状态","适用条件","SLA天数","主责岗位"],[
 [i+1,s,ACTION[s],SLA[s],OWNER[s]] for i,s in enumerate(["阻断禁入库","退回补全","退回补证","编号版本整改","分级复议","改写后复核","准予入库"])
],[10,18,88,12,20])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计与勾稽口径",["项目","口径","闭合要求"],[
 ["条目状态","七类最终状态互斥","七类合计24"],["必填字段","24条×14字段=336个判定单元格","已填+缺失=336"],
 ["事实引用","有效+失效=44条链接","失效原因拆分合计=失效链接数"],["合规扫描","阻断/擦边/通过按条目互斥","三类合计24"],
 ["分级","L1/L2/L3分布","建议与复核分布各合计24"],["编号版本","通过+未通过","合计24"],["金额勾稽","睡袋系列价格+餐具系列价格=全系列价格","勾稽差0.00"],["百分比","数量/24","0.000000%"]],[20,76,56])
wb.save(os.path.join(ATT,"附件05_分级编号版本规则与统计口径.xlsx"))

# ---------- deliverable ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title="编写结论总览"
ws.cell(1,1,f"{ENTITY} · 新品上市客服知识条目编写审核报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"审核截止日",CUTOFF,"yyyy-mm-dd"),(4,"上市日期",LAUNCH,"yyyy-mm-dd"),(5,"必填字段数",len(REQUIRED_FIELDS),INT),
 (6,"新品SKU数",len(PRODUCTS),INT),(7,"硬红线词数",len(HARD_TERMS),INT),(8,"擦边词数",len(BORDER_TERMS),INT)]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,11,j,h,bold=True,fill=HDR)
overview=[
 ["草稿条目数",("=COUNTA('条目逐条审核'!A4:A27)",len(ENTRIES)),"附件03条目草稿"],
 ["必填判定单元格",("=B12*$B$5",REQUIRED_TOTAL),"24条×14字段"],
 ["必填已填单元格",("=B13-SUM('条目逐条审核'!P4:P27)",REQUIRED_PRESENT),"总判定-缺失"],
 ["必填缺失单元格",("=SUM('条目逐条审核'!P4:P27)",MISSING_CELL_TOTAL),"逐字段核查"],
 ["必填缺失条目",('=COUNTIF(\'条目逐条审核\'!Q4:Q27,"未通过")',MISSING_ENTRY_COUNT),"任一必填为空"],
 ["引用链接总数",("=COUNTA('引用追溯核验'!A4:A47)",len(CITATION_LINKS)),"附件03引用清单"],
 ["有效引用链接",("=SUM('引用追溯核验'!N4:N47)",VALID_LINKS),"状态+时效+SKU均通过"],
 ["失效引用链接",("=B17-B18",INVALID_LINKS),"总链接-有效链接"],
 ["引用失效条目",('=COUNTIF(\'条目逐条审核\'!U4:U27,"未通过")',ENTRIES_INVALID_CITATION),"任一引用失效或为空"],
 ["硬红线命中条目",('=COUNTIF(\'条目逐条审核\'!X4:X27,"阻断命中")',HARD_ENTRIES),"广告法/母婴功效硬红线"],
 ["硬红线命中次数",("=SUM('条目逐条审核'!V4:V27)",HARD_HIT_TOTAL),"按词条维度计数"],
 ["擦边命中条目",('=COUNTIF(\'条目逐条审核\'!X4:X27,"擦边改写")',BORDER_ENTRIES),"需证据限定改写"],
 ["擦边命中次数",("=SUM('条目逐条审核'!W4:W27)",BORDER_HIT_TOTAL),"按词条维度计数"],
 ["分级争议条目",('=COUNTIF(\'条目逐条审核\'!Z4:Z27,"未通过")',LEVEL_MISMATCH),"建议等级≠复核等级"],
 ["编号版本未过条目",('=COUNTIF(\'条目逐条审核\'!AH4:AH27,"未通过")',NUMBERING_FAIL_ENTRIES),"格式/唯一/系列/版本任一失败"],
 ["准予入库",('=COUNTIF(\'条目逐条审核\'!AI4:AI27,"准予入库")',CNT["准予入库"]),"七类互斥状态之一"],
 ["最终阻断禁入库",('=COUNTIF(\'条目逐条审核\'!AI4:AI27,"阻断禁入库")',CNT["阻断禁入库"]),"硬红线优先"],
 ["新品定价合计",("=SUM('编写说明'!D20:D25)",float(MSRP_TOTAL)),"6个SKU建议零售价合计"],
 ["系列价格勾稽差",("='统计勾稽与边界判例'!D38",float(MSRP_DIFF)),"睡袋+餐具-全系列"],
]
for i,row in enumerate(overview,12):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if i in (29,30) and j==2 else INT if j==2 else None)
autowidth(ws,[28,24,64]); wrap_all(ws,1)

# Detail sheet
ws=wb.create_sheet("条目逐条审核")
headers=["行号","条目编号","条目标题","适用SKU","问题类型","标准答复","事实引用编号","风险域","风险提示","升级条件","渠道范围","责任Owner","生效日期","版本号","建议知识等级","缺失字段数","必填字段结果","引用链接数","有效引用数","失效引用数","引用追溯结果","硬红线命中数","擦边命中数","合规结果","复核知识等级","分级一致","建议等级分","复核等级分","分级争议方向","编号格式","编号唯一","系列段匹配","初始版本","编号版本结果","最终状态","执行动作","主责岗位","SLA天数","处理截止日","答复长度","问题维度数"]
ws.cell(1,1,f"{ENTITY} · 24条客服知识条目逐条审核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
score_map={"L1 标准入库":1,"L2 资深复核":2,"L3 专家终审":3}
for idx,e in enumerate(ENTRIES,4):
    vals=[e["row_no"],e["entry_id"],e["title"],e["sku"],e["question_type"],e["answer"],e["citation_ids"],e["risk_domain"],e["risk_notice"],e["escalation"],e["channel_scope"],e["owner"],e["effective_date"],e["version_no"],e["proposed_level"],
      (f"='必填字段核查'!Q{idx}",e["missing_count"]),
      (f'=IF(P{idx}=0,"通过","未通过")',"通过" if e["missing_count"]==0 else "未通过"),
      (f"=COUNTIFS('引用追溯核验'!$A$4:$A$47,A{idx})",e["citation_link_count"]),
      (f"=COUNTIFS('引用追溯核验'!$A$4:$A$47,A{idx},'引用追溯核验'!$N$4:$N$47,1)",e["valid_citation_count"]),
      (f"=R{idx}-S{idx}",e["invalid_citation_count"]),
      (f'=IF(R{idx}=0,"未建链接",IF(T{idx}=0,"通过","未通过"))',"未建链接" if e["citation_link_count"]==0 else ("通过" if e["invalid_citation_count"]==0 else "未通过")),
      (f"='合规红线自检'!C{idx}",e["hard_hit_count"]),
      (f"='合规红线自检'!D{idx}",e["border_hit_count"]),
      (f"='合规红线自检'!W{idx}",e["compliance_result"]),
      (f'=IF(OR(H{idx}="健康敏感",H{idx}="使用安全",H{idx}="质量异常",E{idx}="安全警示",E{idx}="功效解释",E{idx}="健康咨询",E{idx}="投诉应急"),"L3 专家终审",IF(OR(H{idx}="食品接触",H{idx}="售后政策",E{idx}="清洗养护",E{idx}="适用年龄",E{idx}="使用指导",E{idx}="售后政策"),"L2 资深复核","L1 标准入库"))',e["derived_level"]),
      (f'=IF(O{idx}=Y{idx},"通过","未通过")',"通过" if e["level_match"] else "未通过"),
      (f'=IF(O{idx}="L1 标准入库",1,IF(O{idx}="L2 资深复核",2,IF(O{idx}="L3 专家终审",3,0)))',e["proposed_score"]),
      (f'=IF(Y{idx}="L1 标准入库",1,IF(Y{idx}="L2 资深复核",2,IF(Y{idx}="L3 专家终审",3,0)))',e["derived_score"]),
      (f'=IF(Z{idx}="通过","一致",IF(AA{idx}<AB{idx},"低估等级",IF(AA{idx}>AB{idx},"高估等级","等级标签不一致")))',e["grading_direction"]),
      (f"='编号版本核验'!H{idx}","通过" if e["id_format_pass"] else "未通过"),
      (f"='编号版本核验'!J{idx}","通过" if e["id_unique_pass"] else "未通过"),
      (f"='编号版本核验'!M{idx}","通过" if e["series_match_pass"] else "未通过"),
      (f"='编号版本核验'!O{idx}","通过" if e["version_initial_pass"] else "未通过"),
      (f"='编号版本核验'!P{idx}","通过" if e["numbering_pass"] else "未通过"),
      (f'=IF(V{idx}>0,"阻断禁入库",IF(P{idx}>0,"退回补全",IF(T{idx}>0,"退回补证",IF(AH{idx}="未通过","编号版本整改",IF(Z{idx}="未通过","分级复议",IF(W{idx}>0,"改写后复核","准予入库"))))))',e["final_status"]),
      (f"=VLOOKUP(AI{idx},'编写说明'!$A$99:$D$105,2,FALSE)",e["action"]),
      (f"=VLOOKUP(AI{idx},'编写说明'!$A$99:$D$105,3,FALSE)",e["owner_role"]),
      (f"=VLOOKUP(AI{idx},'编写说明'!$A$99:$D$105,4,FALSE)",e["sla_days"]),
      (f"='编写结论总览'!$B$3+AL{idx}",to_excel(e["due_date"])),
      (f"=LEN(F{idx})",len(e["answer"])),
      (f'=IF(P{idx}>0,1,0)+IF(T{idx}>0,1,0)+IF(V{idx}>0,1,0)+IF(W{idx}>0,1,0)+IF(Z{idx}="未通过",1,0)+IF(AH{idx}="未通过",1,0)',e["issue_count"])]
    fmts={13:"yyyy-mm-dd",16:INT,18:INT,19:INT,20:INT,22:INT,23:INT,27:INT,28:INT,38:INT,39:"yyyy-mm-dd",40:INT,41:INT}
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=fmts.get(j))
autowidth(ws,[9,15,28,13,14,72,36,14,44,46,12,18,14,11,18,12,14,12,12,12,14,12,12,14,18,12,12,12,14,12,12,12,12,14,16,64,18,10,14,10,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Required-field matrix
ws=wb.create_sheet("必填字段核查")
rh=["行号","条目编号"]+[label for _key,label in REQUIRED_FIELDS]+["缺失合计","必填结果"]
ws.cell(1,1,f"{ENTITY} · 必填字段逐格核查").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
detail_cols={key:get_column_letter(i+2) for i,(key,_label) in enumerate(REQUIRED_FIELDS)}  # detail B:O
for idx,e in enumerate(ENTRIES,4):
    vals=[e["row_no"],(f"='条目逐条审核'!B{idx}",e["entry_id"])]
    for key,label in REQUIRED_FIELDS:
        col=detail_cols[key]
        vals.append((f"=IF(LEN('条目逐条审核'!{col}{idx})=0,1,0)",1 if label in e["missing_fields"] else 0))
    vals += [(f"=SUM(C{idx}:P{idx})",e["missing_count"]),(f'=IF(Q{idx}=0,"通过","未通过")',"通过" if e["missing_count"]==0 else "未通过")]
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=INT if 3<=j<=17 else None)
put(ws,28,1,"合计",bold=True); put(ws,28,2,"缺失单元格",bold=True)
for col in range(3,17):
    L=get_column_letter(col); expected=FIELD_MISSING[rh[col-1]]
    put(ws,28,col,(f"=SUM({L}4:{L}27)",expected),fmt=INT,bold=True)
put(ws,28,17,("=SUM(Q4:Q27)",MISSING_CELL_TOTAL),fmt=INT,bold=True)
put(ws,30,1,"闭合校验",bold=True); ws.merge_cells("A30:F30")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,31,j,h,bold=True,fill=HDR)
rchecks=[
 ("判定单元格","=24*14",REQUIRED_TOTAL,"=COUNTA(A4:A27)*14",REQUIRED_TOTAL,"24条×14字段"),
 ("缺失单元格","=Q28",MISSING_CELL_TOTAL,"=SUM(C28:P28)",MISSING_CELL_TOTAL,"逐字段缺失合计"),
 ("已填单元格","=B32-B33",REQUIRED_PRESENT,"=24*14-Q28",REQUIRED_PRESENT,"总数-缺失"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(rchecks,32):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[9,15]+[16]*14+[12,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# Citation traceability
ws=wb.create_sheet("引用追溯核验")
ch=["行号","条目编号","适用SKU","证据编号","事实类型","关键程度","证据适用SKU","SKU匹配","证据状态","状态通过","证据失效日","时效通过","资料/报告编号","引用有效","失效原因","证据类型"]
ws.cell(1,1,f"{ENTITY} · 事实引用逐链追溯核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch))
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
EVIDENCE_RANGE="'编写说明'!$A$30:$J$46"
for idx,x in enumerate(CITATION_LINKS,4):
    ev=x["evidence"]
    vals=[x["row_no"],
      (f"=VLOOKUP(A{idx},'条目逐条审核'!$A$4:$O$27,2,FALSE)",x["entry_id"]),
      (f"=VLOOKUP(A{idx},'条目逐条审核'!$A$4:$O$27,4,FALSE)",x["sku"]),
      x["citation_id"],x["claim_type"],x["claim_criticality"],
      (f"=VLOOKUP(D{idx},{EVIDENCE_RANGE},2,FALSE)",ev["sku"]),
      (f'=IF(OR(G{idx}="ALL",G{idx}=C{idx}),1,0)',1 if x["sku_pass"] else 0),
      (f"=VLOOKUP(D{idx},{EVIDENCE_RANGE},9,FALSE)",ev["status"]),
      (f'=IF(I{idx}="有效",1,0)',1 if x["status_pass"] else 0),
      (f"=VLOOKUP(D{idx},{EVIDENCE_RANGE},8,FALSE)",to_excel(ev["expiry"])),
      (f"=IF(K{idx}>='编写结论总览'!$B$3,1,0)",1 if x["expiry_pass"] else 0),
      (f"=VLOOKUP(D{idx},{EVIDENCE_RANGE},4,FALSE)",ev["doc_no"]),
      (f"=IF(AND(H{idx}=1,J{idx}=1,L{idx}=1),1,0)",1 if x["valid"] else 0),
      (f'=IF(N{idx}=1,"有效",IF(J{idx}=0,"状态未批准",IF(L{idx}=0,"已过期","SKU不匹配")))',x["invalid_reason"]),
      (f"=VLOOKUP(D{idx},{EVIDENCE_RANGE},3,FALSE)",ev["type"])]
    fmts={8:INT,10:INT,11:"yyyy-mm-dd",12:INT,14:INT}
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=fmts.get(j))
last_link=3+len(CITATION_LINKS)
put(ws,last_link+2,1,"引用闭合校验",bold=True); ws.merge_cells(start_row=last_link+2,start_column=1,end_row=last_link+2,end_column=6)
base=last_link+3
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,base,j,h,bold=True,fill=HDR)
cchecks=[
 ("链接总数",f"=COUNTA(A4:A{last_link})",len(CITATION_LINKS),f"=SUM(N4:N{last_link})+COUNTIF(O4:O{last_link},\"状态未批准\")+COUNTIF(O4:O{last_link},\"已过期\")+COUNTIF(O4:O{last_link},\"SKU不匹配\")",len(CITATION_LINKS),"有效+三类失效"),
 ("有效引用",f"=SUM(N4:N{last_link})",VALID_LINKS,f"=COUNTIF(O4:O{last_link},\"有效\")",VALID_LINKS,"有效标记=有效原因"),
 ("失效引用",f"=COUNTIF(O4:O{last_link},\"状态未批准\")+COUNTIF(O4:O{last_link},\"已过期\")+COUNTIF(O4:O{last_link},\"SKU不匹配\")",INVALID_LINKS,f"=COUNTA(A4:A{last_link})-SUM(N4:N{last_link})",INVALID_LINKS,"失效原因=总链接-有效"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(cchecks,base+1):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[9,15,13,20,16,16,14,10,12,10,14,10,26,10,16,14]); wrap_all(ws,1); ws.freeze_panes="A4"

# Compliance self-check
ws=wb.create_sheet("合规红线自检")
comp_headers=["行号","条目编号","硬红线命中数","擦边命中数"]+[f"硬:{t}" for t,_c in HARD_TERMS]+[f"边:{t}" for t,_c in BORDER_TERMS]+["合规结果","首个硬红线","首个擦边词"]
ws.cell(1,1,f"{ENTITY} · 广告法与母婴功效红线逐条自检").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(comp_headers))
for j,h in enumerate(comp_headers,1): put(ws,3,j,h,bold=True,fill=HDR)
def hit_formula(row,term):
    return f'=IF(COUNTIF(\'条目逐条审核\'!C{row},"*{term}*")+COUNTIF(\'条目逐条审核\'!F{row},"*{term}*")>0,1,0)'
for idx,e in enumerate(ENTRIES,4):
    vals=[e["row_no"],(f"='条目逐条审核'!B{idx}",e["entry_id"]),
          (f"=SUM(E{idx}:N{idx})",e["hard_hit_count"]),(f"=SUM(O{idx}:V{idx})",e["border_hit_count"])]
    for term,_cat in HARD_TERMS: vals.append((hit_formula(idx,term),e["hard_hits"][term]))
    for term,_cat in BORDER_TERMS: vals.append((hit_formula(idx,term),e["border_hits"][term]))
    first_hard="无"; first_border="无"
    for term,_cat in HARD_TERMS:
        if e["hard_hits"][term]: first_hard=term; break
    for term,_cat in BORDER_TERMS:
        if e["border_hits"][term]: first_border=term; break
    hard_nested='"无"'
    for col,term in zip(range(14,4,-1),reversed([t for t,_c in HARD_TERMS])):
        hard_nested=f'IF({get_column_letter(col)}{idx}=1,"{term}",{hard_nested})'
    border_nested='"无"'
    for col,term in zip(range(22,14,-1),reversed([t for t,_c in BORDER_TERMS])):
        border_nested=f'IF({get_column_letter(col)}{idx}=1,"{term}",{border_nested})'
    vals += [(f'=IF(C{idx}>0,"阻断命中",IF(D{idx}>0,"擦边改写","通过"))',e["compliance_result"]),(f"={hard_nested}",first_hard),(f"={border_nested}",first_border)]
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=INT if 3<=j<=22 else None)
put(ws,29,1,"合计",bold=True); put(ws,29,3,(f"=SUM(C4:C27)",HARD_HIT_TOTAL),fmt=INT,bold=True); put(ws,29,4,(f"=SUM(D4:D27)",BORDER_HIT_TOTAL),fmt=INT,bold=True)
for col in range(5,23):
    L=get_column_letter(col)
    term_index=col-5
    term=(HARD_TERMS[term_index][0] if term_index<10 else BORDER_TERMS[term_index-10][0])
    exp=sum(e["hard_hits"][term] if term_index<10 else e["border_hits"][term] for e in ENTRIES)
    put(ws,29,col,(f"=SUM({L}4:{L}27)",exp),fmt=INT,bold=True)
autowidth(ws,[9,15,12,12]+[13]*18+[14,18,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# Knowledge grading
ws=wb.create_sheet("知识分级复核")
gh=["行号","条目编号","风险域","问题类型","建议等级","建议等级分","复核等级","复核等级分","分级一致","争议方向","规则依据"]
ws.cell(1,1,f"{ENTITY} · 知识分级判定与争议复核").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(gh))
for j,h in enumerate(gh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(ENTRIES,4):
    basis = "L3：健康敏感/使用安全/质量异常或安全功效健康类问题" if e["derived_level"]=="L3 专家终审" else ("L2：食品接触/售后政策或使用养护年龄类问题" if e["derived_level"]=="L2 资深复核" else "L1：一般商品信息")
    vals=[e["row_no"],(f"='条目逐条审核'!B{idx}",e["entry_id"]),(f"='条目逐条审核'!H{idx}",e["risk_domain"]),(f"='条目逐条审核'!E{idx}",e["question_type"]),
      (f"='条目逐条审核'!O{idx}",e["proposed_level"]),(f"='条目逐条审核'!AA{idx}",e["proposed_score"]),(f"='条目逐条审核'!Y{idx}",e["derived_level"]),(f"='条目逐条审核'!AB{idx}",e["derived_score"]),
      (f"='条目逐条审核'!Z{idx}","通过" if e["level_match"] else "未通过"),(f"='条目逐条审核'!AC{idx}",e["grading_direction"]),basis]
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=INT if j in (6,8) else None)
put(ws,30,1,"复核等级分布",bold=True); ws.merge_cells("A30:D30")
for j,h in enumerate(["等级","复核等级数","建议等级数","争议条目数"],1): put(ws,31,j,h,bold=True,fill=HDR)
for row,lv in enumerate(LEVELS,32):
    vals=[lv,(f'=COUNTIF($G$4:$G$27,A{row})',DERIVED_LEVEL_CNT[lv]),(f'=COUNTIF($E$4:$E$27,A{row})',PROPOSED_LEVEL_CNT[lv]),(f'=COUNTIFS($G$4:$G$27,A{row},$I$4:$I$27,"未通过")',sum(1 for e in ENTRIES if e["derived_level"]==lv and not e["level_match"]))]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (2,3,4) else None)
put(ws,35,1,"合计",bold=True); put(ws,35,2,("=SUM(B32:B34)",len(ENTRIES)),fmt=INT,bold=True); put(ws,35,3,("=SUM(C32:C34)",len(ENTRIES)),fmt=INT,bold=True); put(ws,35,4,("=SUM(D32:D34)",LEVEL_MISMATCH),fmt=INT,bold=True)
autowidth(ws,[9,15,16,16,18,12,18,12,12,14,76]); wrap_all(ws,1)

# Numbering and version validation
ws=wb.create_sheet("编号版本核验")
nh=["行号","条目编号","适用SKU","编号长度","前缀通过","分隔符通过","数字尾通过","格式结果","出现次数","唯一结果","编号系列段","SKU系列段","系列匹配","版本号","初始版本结果","编号版本结果","问题判定"]
ws.cell(1,1,f"{ENTITY} · 编号唯一性、系列段与版本核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(nh))
for j,h in enumerate(nh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(ENTRIES,4):
    issue = "通过" if e["numbering_pass"] else ("编号格式错误" if not e["id_format_pass"] else "编号重复" if not e["id_unique_pass"] else "系列段不匹配" if not e["series_match_pass"] else "版本号非新品初始版")
    vals=[e["row_no"],(f"='条目逐条审核'!B{idx}",e["entry_id"]),(f"='条目逐条审核'!D{idx}",e["sku"]),
      (f"=LEN(B{idx})",len(e["entry_id"])),(f'=IF(MID(B{idx},1,3)="KB-",1,0)',1 if e["entry_id"].startswith("KB-") else 0),
      (f'=IF(MID(B{idx},6,1)="-",1,0)',1 if len(e["entry_id"])>5 and e["entry_id"][5]=="-" else 0),
      (f"=IF(ISNUMBER(VALUE(MID(B{idx},7,3))),1,0)",1 if len(e["entry_id"])>=7 and e["entry_id"][6:].isdigit() else 0),
      (f'=IF(AND(D{idx}=9,E{idx}=1,F{idx}=1,G{idx}=1),"通过","未通过")',"通过" if e["id_format_pass"] else "未通过"),
      (f"=COUNTIF('条目逐条审核'!$B$4:$B$27,B{idx})",sum(1 for x in ENTRIES if x["entry_id"]==e["entry_id"])),
      (f'=IF(I{idx}=1,"通过","未通过")',"通过" if e["id_unique_pass"] else "未通过"),
      (f"=MID(B{idx},4,2)",e["entry_id"][3:5] if len(e["entry_id"])>=5 else e["entry_id"][3:]),
      (f"=MID(C{idx},4,2)",e["sku"][3:5]),
      (f'=IF(K{idx}=L{idx},"通过","未通过")',"通过" if e["series_match_pass"] else "未通过"),
      (f"='条目逐条审核'!N{idx}",e["version_no"]),
      (f'=IF(N{idx}="V1.0","通过","未通过")',"通过" if e["version_initial_pass"] else "未通过"),
      (f'=IF(AND(H{idx}="通过",J{idx}="通过",M{idx}="通过",O{idx}="通过"),"通过","未通过")',"通过" if e["numbering_pass"] else "未通过"),
      (f'=IF(H{idx}="未通过","编号格式错误",IF(J{idx}="未通过","编号重复",IF(M{idx}="未通过","系列段不匹配",IF(O{idx}="未通过","版本号非新品初始版","通过"))))',issue)]
    for j,v in enumerate(vals,1): put(ws,idx,j,v,fmt=INT if j in (4,5,6,7,9) else None)
put(ws,30,1,"核验项",bold=True); put(ws,30,2,"通过数",bold=True); put(ws,30,3,"未通过数",bold=True)
num_checks=[("编号格式","H",len(ENTRIES)-FORMAT_FAIL,FORMAT_FAIL),("编号唯一","J",len(ENTRIES)-UNIQUE_FAIL,UNIQUE_FAIL),("系列匹配","M",len(ENTRIES)-SERIES_FAIL,SERIES_FAIL),("初始版本","O",len(ENTRIES)-VERSION_FAIL,VERSION_FAIL),("综合结果","P",NUMBERING_PASS_ENTRIES,NUMBERING_FAIL_ENTRIES)]
for row,(name,col,passn,failn) in enumerate(num_checks,31):
    put(ws,row,1,name); put(ws,row,2,(f'=COUNTIF({col}4:{col}27,"通过")',passn),fmt=INT); put(ws,row,3,(f'=COUNTIF({col}4:{col}27,"未通过")',failn),fmt=INT)
autowidth(ws,[9,15,13,10,10,10,10,12,10,12,12,12,12,12,14,14,22]); wrap_all(ws,1)

# Statistics, reconciliation and edge cases
ws=wb.create_sheet("统计勾稽与边界判例")
ws.cell(1,1,f"{ENTITY} · 统计闭合、金额勾稽与边界判例").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(["最终状态","数量","占比","主责岗位","SLA天数","行号","闭合角色","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ids_by_status={s:"、".join(e["row_no"] for e in ENTRIES if e["final_status"]==s) for s in STATUS_ORDER}
for row,s in enumerate(STATUS_ORDER,4):
    vals=[s,(f'=COUNTIF(\'条目逐条审核\'!$AI$4:$AI$27,A{row})',CNT[s]),(f'=B{row}/24',CNT[s]/len(ENTRIES)),OWNER[s],SLA[s],ids_by_status[s],"最终状态","互斥；按优先级分流"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,5) else None)
put(ws,11,1,"合计",bold=True); put(ws,11,2,("=SUM(B4:B10)",len(ENTRIES)),fmt=INT,bold=True); put(ws,11,3,("=SUM(C4:C10)",1.0),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,14,j,h,bold=True,fill=HDR)
closure=[
 ("状态计数闭合","=SUM(B4:B10)",len(ENTRIES),"=COUNTA('条目逐条审核'!A4:A27)",len(ENTRIES),"七类互斥状态合计=24"),
 ("必填单元格闭合","='必填字段核查'!B32",REQUIRED_TOTAL,"='必填字段核查'!B33+'必填字段核查'!B34",REQUIRED_TOTAL,"缺失+已填=336"),
 ["引用链接闭合","=COUNTA('引用追溯核验'!A4:A47)",len(CITATION_LINKS),"=SUM('引用追溯核验'!N4:N47)+COUNTIF('引用追溯核验'!O4:O47,\"状态未批准\")+COUNTIF('引用追溯核验'!O4:O47,\"已过期\")+COUNTIF('引用追溯核验'!O4:O47,\"SKU不匹配\")",len(CITATION_LINKS),"有效+状态未批准+过期+SKU不匹配"],
 ["合规条目闭合",'=COUNTIF(\'条目逐条审核\'!X4:X27,"阻断命中")+COUNTIF(\'条目逐条审核\'!X4:X27,"擦边改写")+COUNTIF(\'条目逐条审核\'!X4:X27,"通过")',len(ENTRIES),"=COUNTA('条目逐条审核'!A4:A27)",len(ENTRIES),"硬红线/擦边/通过互斥"],
 ("复核等级闭合","=SUM('知识分级复核'!B32:B34)",len(ENTRIES),"=COUNTA('条目逐条审核'!A4:A27)",len(ENTRIES),"L1+L2+L3"),
 ("建议等级闭合","=SUM('知识分级复核'!C32:C34)",len(ENTRIES),"=COUNTA('条目逐条审核'!A4:A27)",len(ENTRIES),"建议分布合计"),
 ("编号版本闭合","=COUNTIF('条目逐条审核'!AH4:AH27,\"通过\")+COUNTIF('条目逐条审核'!AH4:AH27,\"未通过\")",len(ENTRIES),"=COUNTA('条目逐条审核'!A4:A27)",len(ENTRIES),"编号综合通过+未通过"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure,15):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,24,1,"独立问题维度",bold=True); ws.merge_cells("A24:H24")
for j,h in enumerate(["问题维度","条目数","占比","补充计数","单位","判例行号","是否参与最终优先级","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
issue_rows=[
 ("必填字段缺失",MISSING_ENTRY_COUNT,MISSING_ENTRY_COUNT/24,MISSING_CELL_TOTAL,"缺失单元格","R03、R08、R16、R23","是","任一必填字段为空"),
 ("引用追溯失败",ENTRIES_INVALID_CITATION,ENTRIES_INVALID_CITATION/24,INVALID_LINKS,"失效链接","R02、R07、R14、R20","是","状态/时效/SKU任一失败"),
 ("硬红线命中",HARD_ENTRIES,HARD_ENTRIES/24,HARD_HIT_TOTAL,"命中词条","R05、R11、R21","是","最高优先级"),
 ("擦边表述命中",BORDER_ENTRIES,BORDER_ENTRIES/24,BORDER_HIT_TOTAL,"命中词条","R10、R22","是","无更高优先级问题时改写复核"),
 ("分级争议",LEVEL_MISMATCH,LEVEL_MISMATCH/24,GRADING_DIRECTION["低估等级"],"低估条目","R02、R04、R13、R19","是","R02同时存在引用失效"),
 ("编号版本失败",NUMBERING_FAIL_ENTRIES,NUMBERING_FAIL_ENTRIES/24,VERSION_FAIL,"版本失败条目","R06、R09、R15、R16、R17、R20","是","R16/R20同时存在更高优先级问题"),
]
for row,vals0 in enumerate(issue_rows,26):
    metric_formula={
      "必填字段缺失":'=COUNTIF(\'条目逐条审核\'!Q4:Q27,"未通过")',
      "引用追溯失败":'=COUNTIF(\'条目逐条审核\'!U4:U27,"未通过")',
      "硬红线命中":'=COUNTIF(\'条目逐条审核\'!X4:X27,"阻断命中")',
      "擦边表述命中":'=COUNTIF(\'条目逐条审核\'!X4:X27,"擦边改写")',
      "分级争议":'=COUNTIF(\'条目逐条审核\'!Z4:Z27,"未通过")',
      "编号版本失败":'=COUNTIF(\'条目逐条审核\'!AH4:AH27,"未通过")',
    }[vals0[0]]
    vals=[vals0[0],(metric_formula,vals0[1]),(f"=B{row}/24",vals0[2]),vals0[3],vals0[4],vals0[5],vals0[6],vals0[7]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j==2 else None)
put(ws,34,1,"金额勾稽",bold=True); ws.merge_cells("A34:H34")
for j,h in enumerate(["项目","公式值","实算值","差异","结果","单位","来源","说明"],1): put(ws,35,j,h,bold=True,fill=HDR)
price_rows=[
 ("睡袋系列建议零售价合计",'=SUMIF(\'编写说明\'!$B$20:$B$25,"睡袋系列",\'编写说明\'!$D$20:$D$25)',float(SERIES_MSRP["睡袋系列"]),"=SUM('编写说明'!D20:D22)",float(SERIES_MSRP["睡袋系列"]),"元","附件02新品SKU清单","3个睡袋SKU"),
 ("餐具系列建议零售价合计",'=SUMIF(\'编写说明\'!$B$20:$B$25,"餐具系列",\'编写说明\'!$D$20:$D$25)',float(SERIES_MSRP["餐具系列"]),"=SUM('编写说明'!D23:D25)",float(SERIES_MSRP["餐具系列"]),"元","附件02新品SKU清单","3个餐具SKU"),
 ("全系列建议零售价合计","=SUM('编写说明'!D20:D25)",float(MSRP_TOTAL),"=B36+B37",float(MSRP_TOTAL),"元","附件02新品SKU清单","系列合计桥接"),
]
for row,(name,lf,lv,rf,rv,unit,src,note) in enumerate(price_rows,36):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,unit); put(ws,row,7,src); put(ws,row,8,note)
put(ws,41,1,"边界判例登记",bold=True); ws.merge_cells("A41:H41")
for j,h in enumerate(["判例","行号","设计意图","正确判定","最终状态","关联维度","是否边界","说明"],1): put(ws,42,j,h,bold=True,fill=HDR)
edge_rows=[
 ["必填字段缺失","R03/R08/R16/R23","空字段不得被其他高分维度抵消","退回补全","退回补全","必填字段","是","含答复、引用、升级条件、标题、Owner、日期、版本"],
 ["引用证据废止","R02","已废止报告不能支撑事实","退回补证","退回补证","事实引用","是","R02同时高估知识等级但优先级较低"],
 ["引用证据过期","R07","审核截止日晚于失效日","退回补证","退回补证","事实引用","是","状态有效但仍过期"],
 ["引用证据草稿","R14","未批准资料不能入库","退回补证","退回补证","事实引用","是","草稿不等于有效商品资料"],
 ["引用SKU不匹配","R20","相近餐具SKU报告不得混用","退回补证","退回补证","事实引用+编号","是","编号系列段也错误但被引用优先级覆盖"],
 ["绝对化广告词","R05/R11","100%、零风险、最安全类硬红线","阻断禁入库","阻断禁入库","合规红线","是","母婴知识不得使用绝对化承诺"],
 ["医疗功效宣称","R21","治疗、预防疾病属于母婴功效红线","阻断禁入库","阻断禁入库","合规红线","是","健康敏感问题还须L3终审"],
 ["擦边体感表述","R10/R22","透气不闷汗、更安心、食品级需证据限定","改写后复核","改写后复核","合规红线","是","不直接禁止但不能简化承诺"],
 ["分级低估","R04/R13/R19","健康敏感或质量异常被低估","分级复议","分级复议","知识分级","是","最终复议前不得入库"],
 ["编号重复","R06/R15","同批同编号两条草稿","编号版本整改","编号版本整改","编号版本","是","两条均不得视为唯一"],
 ["编号格式/版本错误","R09/R17","格式不合规或首批版本非V1.0","编号版本整改","编号版本整改","编号版本","是","版本管理是入库硬门槛"],
]
for row,vals in enumerate(edge_rows,43):
    for j,v in enumerate(vals,1): put(ws,row,j,v)
issue_values=[e["issue_count"] for e in ENTRIES]
issue_mean=sum(issue_values)/len(issue_values)
issue_stdev=(sum((x-issue_mean)**2 for x in issue_values)/(len(issue_values)-1))**0.5
put(ws,56,1,"单条问题维度数样本标准差",bold=True); put(ws,56,2,("=_xlfn.STDEV.S('条目逐条审核'!AO4:AO27)",issue_stdev),fmt="0.000000")
autowidth(ws,[28,20,52,18,16,34,20,64]); wrap_all(ws,1)

# Audit notes and source snapshots. Fixed positions are contractual for formulas above.
ws=wb.create_sheet("编写说明")
ws.cell(1,1,f"{ENTITY} · 编写审核说明与源数据快照").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("状态优先级","阻断禁入库→退回补全→退回补证→编号版本整改→分级复议→改写后复核→准予入库"),
 ("必填字段","14个字段均不得为空；缺失单元格与缺失条目分开统计"),
 ("引用有效性","证据状态=有效、失效日不早于2026-12-15、证据SKU匹配或为ALL"),
 ("硬红线","绝对化广告、安全零风险、医疗功效、未验证微生物功效命中即阻断"),
 ("擦边表述","体感、情绪、材料等级简化不直接禁止，但必须证据限定并复核"),
 ("知识分级","先判L3触发，再判L2触发，否则L1；建议等级与复核等级不一致即争议"),
 ("编号版本","KB-SL/FD-三位数字；同批唯一；系列段匹配；新品首批V1.0"),
 ("统计","百分比格式0.000000%；金额用Decimal+ROUND_HALF_UP保留2位；勾稽差0.00"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(18,1,"新品SKU快照（附件02只读镜像）").font=TF; ws.merge_cells("A18:E18")
for j,h in enumerate(["SKU","系列","商品名称","建议零售价","商品资料编号"],1): put(ws,19,j,h,bold=True,fill=HDR)
for row,p in enumerate(PRODUCTS,20):
    vals=[p["sku"],p["series"],p["name"],float(p["msrp"]),p["doc"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j==4 else None)
ws.cell(28,1,"证据索引快照（附件02只读镜像）").font=TF; ws.merge_cells("A28:J28")
for j,h in enumerate(["证据编号","适用SKU","证据类型","资料/报告编号","出具方","版本","生效日期","失效日期","状态","事实范围"],1): put(ws,29,j,h,bold=True,fill=HDR)
for row,r in enumerate(EVIDENCE_ROWS,30):
    vals=[r[0],r[1],r[2],r[3],r[4],r[5],dt(r[6]),dt(r[7]),r[8],r[9]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd" if j in (7,8) else None)
ws.cell(49,1,"引用链接快照（附件03只读镜像）").font=TF; ws.merge_cells("A49:F49")
for j,h in enumerate(["行号","条目编号","适用SKU","证据编号","事实类型","关键程度"],1): put(ws,50,j,h,bold=True,fill=HDR)
for row,x in enumerate(CITATION_LINKS,51):
    vals=[x["row_no"],x["entry_id"],x["sku"],x["citation_id"],x["claim_type"],x["claim_criticality"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
ws.cell(97,1,"状态动作矩阵").font=TF; ws.merge_cells("A97:D97")
for j,h in enumerate(["最终状态","执行动作","主责岗位","SLA天数"],1): put(ws,98,j,h,bold=True,fill=HDR)
for row,s in enumerate(STATUS_ORDER,99):
    vals=[s,ACTION[s],OWNER[s],SLA[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j==4 else None)
autowidth(ws,[22,34,24,18,32,14,14,14,14,58]); wrap_all(ws,1)

# Save and independent readback validation.
name="新品上市客服知识条目编写审核报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got.date()))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp or (exp == "" and got is None)) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute final decisions from read-back evidence fields.
detail=wv["条目逐条审核"]
for idx,e in enumerate(ENTRIES,4):
    hard=detail.cell(idx,22).value; missing=detail.cell(idx,16).value; invalid=detail.cell(idx,20).value
    numbering=detail.cell(idx,34).value; levelok=detail.cell(idx,26).value; border=detail.cell(idx,23).value
    expected="阻断禁入库" if hard>0 else "退回补全" if missing>0 else "退回补证" if invalid>0 else "编号版本整改" if numbering=="未通过" else "分级复议" if levelok=="未通过" else "改写后复核" if border>0 else "准予入库"
    assert expected == detail.cell(idx,35).value,(idx,expected,detail.cell(idx,35).value)
assert sum(wv["统计勾稽与边界判例"].cell(r,2).value for r in range(4,11)) == len(ENTRIES)
assert all(wv["统计勾稽与边界判例"].cell(r,4).value == 0 for r in range(15,22))
assert all(wv["统计勾稽与边界判例"].cell(r,4).value == 0 for r in range(36,39))
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)

# ---------- stats, spec, docs and forbidden-brand scan ----------
TODAY=date.today().isoformat()
ids_text={s:"、".join(e["row_no"] for e in ENTRIES if e["final_status"]==s) for s in STATUS_ORDER}
RESULT_PCT={s:pct6(D(CNT[s])/D(len(ENTRIES))) for s in STATUS_ORDER}
DERIVED_PCT={lv:pct6(D(DERIVED_LEVEL_CNT[lv])/D(len(ENTRIES))) for lv in LEVELS}
PROPOSED_PCT={lv:pct6(D(PROPOSED_LEVEL_CNT[lv])/D(len(ENTRIES))) for lv in LEVELS}
CLOSURE_DIFFS={
 "status_count":sum(CNT.values())-len(ENTRIES),
 "required_cells":REQUIRED_PRESENT+MISSING_CELL_TOTAL-REQUIRED_TOTAL,
 "required_entries":MISSING_ENTRY_COUNT+(len(ENTRIES)-MISSING_ENTRY_COUNT)-len(ENTRIES),
 "citation_links":VALID_LINKS+INVALID_LINKS-len(CITATION_LINKS),
 "citation_invalid_reasons":sum(INVALID_REASON.values())-INVALID_LINKS,
 "compliance_entries":HARD_ENTRIES+BORDER_ENTRIES+COMPLIANCE_PASS_ENTRIES-len(ENTRIES),
 "derived_levels":sum(DERIVED_LEVEL_CNT.values())-len(ENTRIES),
 "proposed_levels":sum(PROPOSED_LEVEL_CNT.values())-len(ENTRIES),
 "numbering":NUMBERING_PASS_ENTRIES+NUMBERING_FAIL_ENTRIES-len(ENTRIES),
 "issue_dimension_total":sum(k*v for k,v in ISSUE_COUNT_DIST.items())-ISSUE_TOTAL,
 "msrp_bridge":float(MSRP_DIFF),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

stats_core={
 "entry_total":len(ENTRIES),"sku_total":len(PRODUCTS),"required_field_count":len(REQUIRED_FIELDS),"required_cell_total":REQUIRED_TOTAL,
 "required_present_cells":REQUIRED_PRESENT,"required_missing_cells":MISSING_CELL_TOTAL,"required_missing_entries":MISSING_ENTRY_COUNT,
 "field_missing_counts":FIELD_MISSING,"status_counts":{s:CNT[s] for s in STATUS_ORDER},"status_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in STATUS_ORDER},"status_pct6":RESULT_PCT,
 "citation_link_total":len(CITATION_LINKS),"citation_valid_links":VALID_LINKS,"citation_invalid_links":INVALID_LINKS,"citation_invalid_entries":ENTRIES_INVALID_CITATION,"citation_invalid_reasons":dict(INVALID_REASON),
 "hard_hit_total":HARD_HIT_TOTAL,"hard_hit_entries":HARD_ENTRIES,"border_hit_total":BORDER_HIT_TOTAL,"border_hit_entries":BORDER_ENTRIES,"compliance_pass_entries":COMPLIANCE_PASS_ENTRIES,
 "derived_level_counts":dict(DERIVED_LEVEL_CNT),"proposed_level_counts":dict(PROPOSED_LEVEL_CNT),"level_mismatch_entries":LEVEL_MISMATCH,"grading_direction_counts":dict(GRADING_DIRECTION),
 "numbering_pass_entries":NUMBERING_PASS_ENTRIES,"numbering_fail_entries":NUMBERING_FAIL_ENTRIES,"numbering_format_fail":FORMAT_FAIL,"numbering_unique_fail":UNIQUE_FAIL,"numbering_series_fail":SERIES_FAIL,"numbering_version_fail":VERSION_FAIL,
 "issue_count_distribution":{str(k):ISSUE_COUNT_DIST[k] for k in sorted(ISSUE_COUNT_DIST)},"issue_dimension_total":ISSUE_TOTAL,
 "msrp_sleep_series":float(SERIES_MSRP["睡袋系列"]),"msrp_tableware_series":float(SERIES_MSRP["餐具系列"]),"msrp_total":float(MSRP_TOTAL),"msrp_bridge_diff":float(MSRP_DIFF),
}

skill_desc="客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。"
roles="客服知识专员、客服知识运营、知识库管理员、客服培训师、客服主管"
ability_options="客服知识条目编写 ||| 条目模板与必填字段规范 ||| 事实可追溯引用 ||| 知识分级判定 ||| 合规红线自检 ||| 版本与编号管理 [6/6]"

prompt=f"""你是{ENTITY}客服知识专员。{COMPANY}计划在2027-01-05上市婴儿睡袋与辅食餐具新品，审核截止日为2026-12-15 10:00。当前有{len(ENTRIES)}条客服知识草稿、{len(PRODUCTS)}个新品SKU和{len(CITATION_LINKS)}条事实引用链接，需输出《新品上市客服知识条目编写审核报告.xlsx》，供知识库准入、改写复核、法务合规复审和上市前发布排期使用。

现提供：附件01新品上市知识编写任务书与模板规范；附件02新品商品资料与证据索引；附件03客服知识条目草稿批次；附件04合规红线词表与边界判例；附件05分级编号版本规则与统计口径。

请完成：①按模板逐格核验{len(REQUIRED_FIELDS)}个必填字段，区分缺失单元格和缺失条目；②逐条核验事实引用，引用必须存在于证据索引、状态有效、审核截止日在有效期内、SKU匹配或为ALL通用证据，并保留商品资料/质检报告编号；③按附件04扫描广告法禁用词与母婴功效宣称红线，区分硬红线阻断与擦边表述改写；④按风险域和问题类型复核L1/L2/L3知识等级，识别建议等级与复核等级争议；⑤核验条目编号格式、批次唯一性、系列段一致性和新品初始版本V1.0；⑥按阻断禁入库→退回补全→退回补证→编号版本整改→分级复议→改写后复核→准予入库的优先级输出互斥最终状态、执行动作、主责岗位、SLA与处理截止日，并完成计数、引用、合规、分级、编号和价格勾稽闭合。

注意：本题只做新品上市前客服知识条目编写审核，不发布知识版本、不评估客服实际接待效果，也不替代法务出具广告合规意见。所有百分比保留6位小数，金额用Decimal与ROUND_HALF_UP保留2位；{len(ENTRIES)}条×{len(REQUIRED_FIELDS)}字段={REQUIRED_TOTAL}个判定单元格必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《新品上市客服知识条目编写审核报告》目标结论
（{ENTITY} · 新品上市知识条目编写批次 · 审核截止2026-12-15 10:00）

一、总体结论
{len(ENTRIES)}条草稿完成六类问题维度审核与最终分流。最终状态为：准予入库{CNT["准予入库"]}条、改写后复核{CNT["改写后复核"]}条、退回补全{CNT["退回补全"]}条、退回补证{CNT["退回补证"]}条、分级复议{CNT["分级复议"]}条、编号版本整改{CNT["编号版本整改"]}条、阻断禁入库{CNT["阻断禁入库"]}条；七类合计{sum(CNT.values())}条，占比分别为{RESULT_PCT["准予入库"]}/{RESULT_PCT["改写后复核"]}/{RESULT_PCT["退回补全"]}/{RESULT_PCT["退回补证"]}/{RESULT_PCT["分级复议"]}/{RESULT_PCT["编号版本整改"]}/{RESULT_PCT["阻断禁入库"]}。

二、模板必填字段
模板共{len(REQUIRED_FIELDS)}个必填字段，{len(ENTRIES)}条草稿形成{REQUIRED_TOTAL}个判定单元格，已填{REQUIRED_PRESENT}个、缺失{MISSING_CELL_TOTAL}个；缺失集中在{MISSING_ENTRY_COUNT}条草稿，分别为{ids_text["退回补全"]}。R03缺标准答复和风险提示，R08缺事实引用编号和升级条件，R16缺条目标题和版本号，R23缺责任Owner和生效日期。

三、事实可追溯引用
引用链接共{len(CITATION_LINKS)}条，有效{VALID_LINKS}条、失效{INVALID_LINKS}条；失效原因为状态未批准{INVALID_REASON["状态未批准"]}条、已过期{INVALID_REASON["已过期"]}条、SKU不匹配{INVALID_REASON["SKU不匹配"]}条。R02引用已废止报告，R07引用虽状态有效但已过失效日的历史报告，R14引用未批准草稿，R20把BB-FD-01报告错用于BB-FD-02；四条均退回补证。有效链接必须保留资料或报告编号，不能用“商品资料所示”替代编号。

四、合规红线自检
硬红线命中{HARD_ENTRIES}条、{HARD_HIT_TOTAL}个词条：R05命中100%和零风险，R11命中最安全，R21命中治疗和预防疾病，均阻断禁入库。擦边表述命中{BORDER_ENTRIES}条、{BORDER_HIT_TOTAL}个词条：R10命中透气不闷汗和更安心，R22命中食品级，须改成有检测项目、标准和适用条件限定的客观表述后复核。合规扫描层面阻断、擦边、通过分别为{HARD_ENTRIES}/{BORDER_ENTRIES}/{COMPLIANCE_PASS_ENTRIES}条，合计{len(ENTRIES)}条。

五、知识分级判定
复核等级分布为L1标准入库{DERIVED_LEVEL_CNT["L1 标准入库"]}条、L2资深复核{DERIVED_LEVEL_CNT["L2 资深复核"]}条、L3专家终审{DERIVED_LEVEL_CNT["L3 专家终审"]}条；建议等级分布为L1 {PROPOSED_LEVEL_CNT["L1 标准入库"]}条、L2 {PROPOSED_LEVEL_CNT["L2 资深复核"]}条、L3 {PROPOSED_LEVEL_CNT["L3 专家终审"]}条。分级争议{LEVEL_MISMATCH}条，其中低估等级{GRADING_DIRECTION["低估等级"]}条、高估等级{GRADING_DIRECTION["高估等级"]}条。R04、R13、R19为独立分级复议；R02同时存在引用失效，最终仍按引用优先级退回补证。

六、编号与版本管理
编号版本综合通过{NUMBERING_PASS_ENTRIES}条、未通过{NUMBERING_FAIL_ENTRIES}条。格式失败{FORMAT_FAIL}条、重复失败{UNIQUE_FAIL}条、系列段失败{SERIES_FAIL}条、初始版本失败{VERSION_FAIL}条。R06与R15重复使用KB-FD-006，R09编号格式不合规，R17首批版本误写V1.1；R16缺版本号但因必填字段缺失优先退回补全，R20系列段不匹配但因引用失效优先退回补证。

七、勾稽与交付要求
新品建议零售价勾稽为睡袋系列{SERIES_MSRP["睡袋系列"]:.2f}元+餐具系列{SERIES_MSRP["餐具系列"]:.2f}元=全系列{MSRP_TOTAL:.2f}元，勾稽差{MSRP_DIFF:.2f}元。交付物须保留逐条审核、必填矩阵、引用追溯、合规词命中、分级复核、编号版本、状态分布、边界判例和源数据快照；{len(ENTRIES)}条状态、{REQUIRED_TOTAL}个必填单元格、{len(CITATION_LINKS)}条引用链接、合规三类、分级三级、编号两类和价格桥接差均须闭合为0。"""

steps=[
 "锁定口径：以2026-12-15 10:00为审核截止、2027-01-05为上市日；模板字段、分级规则、红线词表、编号版本规则和状态优先级以附件01/04/05为准。",
 "核验必填字段：对24条草稿逐格检查14个必填字段，分别统计缺失单元格、缺失条目和逐字段缺失分布，不用整体完整率替代字段级判定。",
 "追溯事实引用：展开44条条目-证据链接，逐链核对证据存在性、批准状态、失效日期、SKU匹配和资料/报告编号，拆分状态未批准、过期与SKU不匹配。",
 "执行合规自检：扫描条目标题与标准答复，硬红线词条命中即阻断；擦边表述在无更高优先级问题时进入改写复核，并保留词条级命中数。",
 "复核知识与编号：按风险域和问题类型推导L1/L2/L3等级，比较建议等级；再核验编号格式、唯一性、系列段和V1.0初始版本。",
 "分流并闭合：按固定优先级输出七类互斥最终状态、动作、岗位、SLA和截止日；复算状态、必填、引用、合规、分级、编号和价格桥接，所有勾稽差为0。",
]

rubrics=[
 ["模板必填字段核验完整且口径正确",f"24条均须核验{len(REQUIRED_FIELDS)}个必填字段，共{REQUIRED_TOTAL}个判定单元格；已填{REQUIRED_PRESENT}、缺失{MISSING_CELL_TOTAL}，缺失条目{MISSING_ENTRY_COUNT}条","必填字段是客服知识可执行性的最低结构门槛，不能用内容质量替代字段完整性","附件01必填字段规范、交付物必填字段核查",f"缺失字段数为8个；缺失条目R03/R08/R16/R23，容差±0","允许调整字段列顺序，但14个字段、空值判定和逐字段分布必须保留","只抽查部分字段、把缺失条目数当缺失单元格数或忽略空版本号——模板核验失败"],
 ["事实引用逐链追溯正确",f"{len(CITATION_LINKS)}条引用链接中有效{VALID_LINKS}条、失效{INVALID_LINKS}条；状态未批准{INVALID_REASON['状态未批准']}、已过期{INVALID_REASON['已过期']}、SKU不匹配{INVALID_REASON['SKU不匹配']}","事实可追溯要求同时核验编号存在、批准状态、时效和SKU适配，不能只看是否填写引用","附件02证据索引、附件03引用清单、交付物引用追溯核验",f"失效拆分为2+1+1=4；引用失效条目R02/R07/R14/R20，容差±0","允许用证据矩阵展示，但必须保留资料/报告编号和逐链失效原因","只检查引用非空、把有效但过期证据当可用、允许跨SKU混用报告——追溯失败"],
 ["硬红线识别与阻断正确",f"硬红线命中{HARD_ENTRIES}条、{HARD_HIT_TOTAL}个词条；R05命中100%和零风险，R11命中最安全，R21命中治疗和预防疾病，均须阻断禁入库","母婴客服知识中绝对化、安全零风险和医疗功效表述具有最高合规风险","附件04硬红线词表、交付物合规红线自检","阻断命中条目3、词条5；容差±0","允许列示更多合规风险，但不得把硬红线降级为普通改写","仅提示注意措辞、把否定式或说明性文本之外的真实硬命中放过——合规失败"],
 ["擦边表述边界判定正确",f"擦边命中{BORDER_ENTRIES}条、{BORDER_HIT_TOTAL}个词条；R10透气不闷汗/更安心，R22食品级，须改写后复核","擦边词不当然违法，但必须回到检测项目、标准编号和适用边界","附件04擦边词表、交付物合规红线自检","擦边条目2、词条3；合规三类3+2+19=24，容差±0","允许给出更稳妥替代表述，但不得把所有材料描述一律阻断","把擦边词一概放行或一律按硬红线阻断——边界判断错误"],
 ["知识分级规则适用正确",f"复核等级L1/L2/L3为{DERIVED_LEVEL_CNT['L1 标准入库']}/{DERIVED_LEVEL_CNT['L2 资深复核']}/{DERIVED_LEVEL_CNT['L3 专家终审']}条；健康敏感、使用安全、质量异常和安全功效健康类问题必须L3","分级决定复核资源和入库门槛，低估高风险知识会放大客服错误答复风险","附件05知识分级规则、交付物知识分级复核","复核分布5/12/7，建议分布5/15/4；容差±0","允许增加标签说明，但不得改变L3优先、其次L2、否则L1的规则顺序","按撰写人经验主观定级、只看SKU不看风险域和问题类型——分级失败"],
 ["分级争议识别正确",f"分级争议{LEVEL_MISMATCH}条；低估{GRADING_DIRECTION['低估等级']}条、高估{GRADING_DIRECTION['高估等级']}条；R04/R13/R19为独立分级复议，R02被引用失效优先级覆盖","争议方向和优先级能帮助复核队列排序，避免只统计不一致数量","附件05分级规则、交付物知识分级复核/统计勾稽与边界判例","争议4条、低估3条、高估1条；独立复议3条，容差±0","允许把高估列为低优先级争议，但不得忽略方向","只写存在争议、不比较建议与复核等级或把被覆盖的R02计入最终分级复议——争议判定错误"],
 ["编号与版本管理核验正确",f"综合通过{NUMBERING_PASS_ENTRIES}条、未通过{NUMBERING_FAIL_ENTRIES}条；格式失败{FORMAT_FAIL}、重复失败{UNIQUE_FAIL}、系列失败{SERIES_FAIL}、版本失败{VERSION_FAIL}","编号唯一、系列段和初始版本是知识库追溯、去重和发布编排的基础","附件05编号版本规则、交付物编号版本核验","R06/R15重复，R09格式错，R17版本错；R16/R20被更高优先级覆盖，容差±0","允许补充序列连续性建议，但不得把连续性当硬性失败条件","只查编号非空、不识别重复编号或把V1.1当新品初始版本——编号版本失败"],
 ["最终状态优先级与互斥分流正确",f"七类状态为{CNT['准予入库']}/{CNT['改写后复核']}/{CNT['退回补全']}/{CNT['退回补证']}/{CNT['分级复议']}/{CNT['编号版本整改']}/{CNT['阻断禁入库']}，合计24；展示顺序可调整，判定优先级必须为阻断禁入库→退回补全→退回补证→编号版本整改→分级复议→改写后复核→准予入库","同一草稿可有多个独立问题，最终状态必须按固定优先级互斥分流才能执行","附件05状态优先级、交付物条目逐条审核/统计勾稽与边界判例","最终分布4/2/4/4/3/4/3；状态合计24，容差±0","允许调整展示列顺序，但判定优先级和状态互斥不得改变","把多个状态并列、先处理编号再处理硬红线、漏算被高优先级覆盖的问题——分流失败"],
 ["统计闭合、舍入与精度正确",f"状态合计24；必填336=已填328+缺失8；引用44=有效40+失效4；合规24=3+2+19；价格勾稽{SERIES_MSRP['睡袋系列']:.2f}+{SERIES_MSRP['餐具系列']:.2f}={MSRP_TOTAL:.2f}且差0.00；百分比6位小数","客服知识审核底稿必须可复算，闭合差会直接导致发布排期和合规复审失真","附件05统计闭合口径、交付物统计勾稽与边界判例","所有闭合差=0；金额1064.00元，勾稽差0.00；占比例如准予入库16.666667%，容差±0.000001个百分点","允许增加更多校验项，但不得改变分母、互斥分类、金额舍入或6位百分比精度","百分比只保留2位、用银行家舍入、状态重复计数或价格桥接差非零——统计错误"],
 ["新品知识治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先阻断R05/R11/R21，按4天SLA替换R02/R07/R14/R20的失效证据，或对R06/R15建立编号锁重校验","加分项考察把审核底稿转化为上市前知识库治理动作的能力","交付物编写结论总览、统计勾稽与边界判例、条目逐条审核","建议必须引用具体行号、条数、金额或比例，不得为空泛表述","允许其他等价洞察，如按SLA排序或复盘擦边词库","只复述结论、无数据支撑，或建议绕过法务复审直接放行硬红线条目——不构成加分"],
]

spec={
 "tid":TID,"s2":"客服知识与话术工作流","s3":"编写客服知识条目","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"9年母婴电商客服知识运营、知识库治理与新品上市支持经验，主导过婴儿睡袋、辅食餐具等新品知识条目批量编写；熟悉模板必填字段、商品资料与质检报告追溯、L1/L2/L3知识分级、广告法禁用词、母婴功效宣称红线、编号唯一性和V1.0版本准入；能够把草稿批次转化为可审计、可复算、可执行的入库审核报告。",
 "prompt":prompt,
 "attach_list":"附件01_新品上市知识编写任务书与模板规范.xlsx；附件02_新品商品资料与证据索引.xlsx；附件03_客服知识条目草稿批次.xlsx；附件04_合规红线词表与边界判例.xlsx；附件05_分级编号版本规则与统计口径.xlsx（5份）",
 "long_attach1":f"本题需要5份附件，因为新品知识条目编写审核不是单表润色。附件01固化14个必填字段、流程和输出边界；附件02提供6个SKU、上市价格、商品资料和质检报告证据索引；附件03提供24条草稿与44条引用链接；附件04提供广告法硬红线、母婴功效红线和擦边表述边界；附件05提供知识分级、编号版本、状态优先级和统计闭合口径。缺任一附件，字段完整性、引用有效性、合规边界、分级争议或最终分流均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"新品上市客服知识条目编写审核报告.xlsx（deliverables/，9个工作表：编写结论总览/条目逐条审核/必填字段核查/引用追溯核验/合规红线自检/知识分级复核/编号版本核验/统计勾稽与边界判例/编写说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含9张工作表：总览给出审核口径、关键结论和风险数字；逐条审核保留24条草稿的原始字段、六类问题维度判定、最终状态、动作、岗位和SLA；必填矩阵闭合336个判定单元格；引用表逐链追溯44条证据；合规表保留词条级硬红线与擦边命中；分级表比较建议与复核等级；编号表核验格式、唯一性、系列段和V1.0；统计表闭合七类状态、引用、合规、分级、编号和价格桥接；说明表保存SKU、证据和引用快照。该底稿是知识库准入、改写复核、法务复审和上市发布排期的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"客服知识专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="客服知识条目编写 \\|\\|\\| 条目模板与必填字段规范 \\|\\|\\| 事实可追溯引用 \\|\\|\\| 知识分级判定 \\|\\|\\| 合规红线自检 \\|\\|\\| 版本与编号管理 [6/6]"
task_md=f'''---
title: 编写客服知识条目 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 编写客服知识条目 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 编写客服知识条目 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2027年1月新品上市知识条目编写批次。对象是婴儿睡袋与辅食餐具6个SKU、24条客服知识草稿、44条事实引用链接。任务链路为模板必填字段核查→事实可追溯引用→广告法与母婴功效红线自检→知识分级判定→编号与版本管理→七类状态分流和勾稽闭合。

## 与同波其他题区隔

- 本题只做**新品上市前知识条目编写审核**，不做高频问题收集、意图聚类、版本发布或政策口径核验。
- 核心证据是商品资料、质检报告编号、安全指引、售后政策、红线词表、分级规则和编号版本规则。
- 判例重点为必填字段缺失、引用失效、红线擦边、分级争议、重复编号和非初始版本。
- 最终状态是条目级入库分流，不是渠道灰度发布，也不是客服接待效果评估。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组四契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 条目：{len(ENTRIES)}条；SKU：{len(PRODUCTS)}个；引用链接：{len(CITATION_LINKS)}条。
- 最终状态：准予{CNT["准予入库"]}、改写{CNT["改写后复核"]}、补全{CNT["退回补全"]}、补证{CNT["退回补证"]}、分级{CNT["分级复议"]}、编号{CNT["编号版本整改"]}、阻断{CNT["阻断禁入库"]}，合计{sum(CNT.values())}。
- 必填字段：{len(ENTRIES)}×{len(REQUIRED_FIELDS)}={REQUIRED_TOTAL}格；已填{REQUIRED_PRESENT}、缺失{MISSING_CELL_TOTAL}；缺失条目{MISSING_ENTRY_COUNT}。
- 引用：有效{VALID_LINKS}、失效{INVALID_LINKS}；失效原因状态未批准{INVALID_REASON["状态未批准"]}、过期{INVALID_REASON["已过期"]}、SKU不匹配{INVALID_REASON["SKU不匹配"]}。
- 合规：硬红线{HARD_ENTRIES}条/{HARD_HIT_TOTAL}词；擦边{BORDER_ENTRIES}条/{BORDER_HIT_TOTAL}词；通过{COMPLIANCE_PASS_ENTRIES}条。
- 分级：复核L1/L2/L3={DERIVED_LEVEL_CNT["L1 标准入库"]}/{DERIVED_LEVEL_CNT["L2 资深复核"]}/{DERIVED_LEVEL_CNT["L3 专家终审"]}；争议{LEVEL_MISMATCH}条。
- 编号版本：通过{NUMBERING_PASS_ENTRIES}、未通过{NUMBERING_FAIL_ENTRIES}；格式/唯一/系列/版本失败={FORMAT_FAIL}/{UNIQUE_FAIL}/{SERIES_FAIL}/{VERSION_FAIL}。
- 价格勾稽：睡袋{SERIES_MSRP["睡袋系列"]:.2f}+餐具{SERIES_MSRP["餐具系列"]:.2f}=全系列{MSRP_TOTAL:.2f}元，差{MSRP_DIFF:.2f}元。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_新品上市知识编写任务书与模板规范.xlsx、附件02_新品商品资料与证据索引.xlsx、附件03_客服知识条目草稿批次.xlsx、附件04_合规红线词表与边界判例.xlsx、附件05_分级编号版本规则与统计口径.xlsx
- `deliverables/`（1）：新品上市客服知识条目编写审核报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 编写客服知识条目 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 编写客服知识条目

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 编写客服知识条目 |
| 场景 | 新品上市知识条目编写批次：模板必填、事实引用、合规红线、知识分级、编号版本 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客服知识条目编写、条目模板与必填字段规范、事实可追溯引用、知识分级判定、合规红线自检、版本与编号管理。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 审核截止：2026-12-15 10:00；上市日：2027-01-05。
- 对象：6个新品SKU、24条知识草稿、44条引用链接、17条证据索引。
- 必填：14个字段，共336个判定单元格。
- 引用有效性：状态有效+未过期+SKU匹配或ALL。
- 合规：硬红线阻断；擦边表述需证据限定改写。
- 分级：健康敏感/使用安全/质量异常或安全功效健康类问题优先L3。
- 编号版本：KB-SL/FD-三位数字，同批唯一，系列段匹配，新品首批V1.0。
- 判定优先级：阻断禁入库→退回补全→退回补证→编号版本整改→分级复议→改写后复核→准予入库。

## 与同波题目的实质区隔

本题是“编写客服知识条目”P1题，焦点是新品上市前条目级编写质量与入库准入。它不收集客户高频问题，不做意图聚类，不执行知识版本发布，也不核验存量话术政策口径。判例设计围绕条目草稿本身的字段、引用、措辞、分级和编号版本，而不是渠道生效范围或灰度回滚。

## 关键数字（stats.json实算）

- 状态：准予{CNT["准予入库"]}、改写{CNT["改写后复核"]}、补全{CNT["退回补全"]}、补证{CNT["退回补证"]}、分级{CNT["分级复议"]}、编号{CNT["编号版本整改"]}、阻断{CNT["阻断禁入库"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["status_count"]}。
- 判例：准予={ids_text["准予入库"]}；改写={ids_text["改写后复核"]}；补全={ids_text["退回补全"]}；补证={ids_text["退回补证"]}；分级={ids_text["分级复议"]}；编号={ids_text["编号版本整改"]}；阻断={ids_text["阻断禁入库"]}。
- 必填：通过/缺失单元格{REQUIRED_PRESENT}/{MISSING_CELL_TOTAL}，合计{REQUIRED_TOTAL}；缺失条目{MISSING_ENTRY_COUNT}。
- 引用：{len(CITATION_LINKS)}条=有效{VALID_LINKS}+失效{INVALID_LINKS}；失效拆分{INVALID_REASON["状态未批准"]}+{INVALID_REASON["已过期"]}+{INVALID_REASON["SKU不匹配"]}。
- 合规：硬红线{HARD_ENTRIES}条/{HARD_HIT_TOTAL}词；擦边{BORDER_ENTRIES}条/{BORDER_HIT_TOTAL}词；通过{COMPLIANCE_PASS_ENTRIES}条。
- 分级：复核{DERIVED_LEVEL_CNT["L1 标准入库"]}/{DERIVED_LEVEL_CNT["L2 资深复核"]}/{DERIVED_LEVEL_CNT["L3 专家终审"]}；建议{PROPOSED_LEVEL_CNT["L1 标准入库"]}/{PROPOSED_LEVEL_CNT["L2 资深复核"]}/{PROPOSED_LEVEL_CNT["L3 专家终审"]}；争议{LEVEL_MISMATCH}条。
- 编号：综合通过{NUMBERING_PASS_ENTRIES}、未通过{NUMBERING_FAIL_ENTRIES}；格式/唯一/系列/版本失败{FORMAT_FAIL}/{UNIQUE_FAIL}/{SERIES_FAIL}/{VERSION_FAIL}。
- 金额：睡袋系列{SERIES_MSRP["睡袋系列"]:.2f}元、餐具系列{SERIES_MSRP["餐具系列"]:.2f}元、全系列{MSRP_TOTAL:.2f}元，桥接差{MSRP_DIFF:.2f}元。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_新品上市知识编写任务书与模板规范.xlsx、附件02_新品商品资料与证据索引.xlsx、附件03_客服知识条目草稿批次.xlsx、附件04_合规红线词表与边界判例.xlsx、附件05_分级编号版本规则与统计口径.xlsx
- deliverables/：新品上市客服知识条目编写审核报告.xlsx（{len(wb.sheetnames)}表）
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

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"cutoff_datetime":"2026-12-15 10:00","cutoff_date":CUTOFF.isoformat(),"launch_date":LAUNCH.isoformat(),
 "status_action_matrix":{s:dict(action=ACTION[s],owner=OWNER[s],sla_days=SLA[s]) for s in STATUS_ORDER},
 "entry_summary":{e["row_no"]:dict(entry_id=e["entry_id"],sku=e["sku"],missing_count=e["missing_count"],invalid_citations=e["invalid_citation_count"],hard_hits=e["hard_hit_count"],border_hits=e["border_hit_count"],proposed_level=e["proposed_level"],derived_level=e["derived_level"],grading_direction=e["grading_direction"],numbering_pass=e["numbering_pass"],final_status=e["final_status"],owner_role=e["owner_role"],sla_days=e["sla_days"],due_date=e["due_date"].isoformat(),issue_count=e["issue_count"]) for e in ENTRIES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","statuses":stats["status_counts"],"required_missing_cells":MISSING_CELL_TOTAL,"citation_invalid_links":INVALID_LINKS,"msrp_bridge_diff":stats["msrp_bridge_diff"]},ensure_ascii=False))
