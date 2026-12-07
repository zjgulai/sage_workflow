#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057577931116342 · 供应商准入工作流/核验供应商合规资质（美国市场）
场景：棉朵BloomBaby 批次 ONB-2026-03「美国市场合规资质专项核验」，
12家×6品类供应商的美国市场法规符合性核验（CPSIA/CPC/ASTM F963/FCC/FDA/MoCRA/Prop65）。
基准日 2025-12-15，交付期下限 2026-06-30。产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算。
"""
import json, os, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = datetime.date(2025, 12, 15)
DELIVERY_FLOOR = '2026-06-30'
REPORT_MAX_MONTHS = 12      # 美国测试报告有效期（月）
EVIDENCE_MAX_MONTHS = 24    # 声明/证书类证据时效（月）

def d(s): return datetime.date.fromisoformat(s)
def months_between(d1, d2):
    return (d2.year - d1.year) * 12 + (d2.month - d1.month) - (1 if d2.day < d1.day else 0)

# ============ 品类→适用核验项矩阵 ============
ITEMS = {
 'US-01': ('CPSIA儿童产品证书CPC','CPC证书（16 CFR 1110）+CPSC认可实验室测试报告齐备','硬性','法规符合性'),
 'US-02': ('ASTM F963玩具安全','ASTM F963全项测试（含小零件/磁铁/追踪标签）+儿童产品标签','硬性','法规符合性'),
 'US-03': ('FCC Part 15电磁兼容','FCC SDoC（Supplier Declaration of Conformity）报告基准日有效','硬性','法规符合性'),
 'US-04': ('FDA食品接触符合性','21 CFR 175-178 regulation符合性或有效FCN编号+迁移量/提取物检测','硬性','法规符合性'),
 'US-05': ('CPSIA有害物质限量','总铅≤100ppm+邻苯二甲酸盐限值测试报告+追踪标签','硬性','有害物质'),
 'US-06': ('化妆品MoCRA备案','Facility Registration+Product Listing确认编号（MoCRA 2022）','硬性','法规符合性'),
 'US-07': ('证据有效性补正','测试报告≤12个月或注明持续有效；实验室CPSC/ILAC-MRA认可；覆盖型号与申报SKU一致；确认编号在途→补正','补正','时效预警'),
 'US-08': ('CPSC召回与SaferProducts记录','近3年无CPSC召回/SaferProducts.gov高风险报告（附件05查询为准）','硬性','市场监管'),
 'US-09': ('标签合规补正','英文标签+追踪标签（批次号+生产日期+厂商）+适用警示语（choking hazard/年龄分级）','补正','标签合规'),
 'US-10': ('加州65号提案Prop65','列名物质检测报告，无超MADL物质或已按法规加Prop65警示','硬性','法规符合性'),
}
APPLICABLE = {
 'BF-150':  ['US-01','US-04','US-05','US-08','US-09','US-10'],
 'NB-DB01': ['US-01','US-05','US-08','US-09','US-10'],
 'TK-100':  ['US-01','US-02','US-05','US-08','US-09','US-10'],
 'FM-02':   ['US-01','US-03','US-04','US-05','US-08','US-09','US-10'],
 'BS-300':  ['US-01','US-05','US-06','US-08','US-09','US-10'],
 'SC-250':  ['US-01','US-04','US-05','US-08','US-09','US-10'],
}
HARD_ITEMS = ['US-01','US-02','US-03','US-04','US-05','US-06','US-08','US-10']
SOFT_ITEMS = ['US-07','US-09']

# ============ 12家供应商申报 ============
# items: dict us -> dict(cert,no,issuer,date,valid,model,lab_status,status,note)
S = []
def sup(code,name,cat,sku,prov,items): S.append(dict(code=code,name=name,cat=cat,sku=sku,prov=prov,items=items))
def it(cert,no,issuer,date,valid='—',model='—',lab='—',status='有效',note=''):
    return dict(cert=cert,no=no,issuer=issuer,date=date,valid=valid,model=model,lab=lab,status=status,note=note)

# ---- US-01 BF-150 合规 ----
sup('US-01','恒温奶瓶实业有限公司','BF-150','BF-150','浙江省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-3301','CPSC认可实验室SGS','2025-05-10','—','BF-150全系','ILAC-MRA有效','有效',''),
 'US-04':it('FDA食品接触FCN+21 CFR 177检测','FCN-1842+FC-2025-0901','FDA备案+华测检测','2025-06-15','—','—','CNAS有效','有效','FCN编号有效'),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0445','SGS CPSC认可实验室','2025-04-20','—','BF-150全系','ILAC-MRA有效','有效','总铅38ppm<100ppm'),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回；以附件05官方查询为准'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-01','供应商设计部','2025-08-01','—','—','—','有效','英文标签+追踪标签（批次/日期/厂商）+choking hazard警示'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0210','SGS检测','2025-05-30','—','BF-150全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-02 NB-DB01 不合规（US-01缺CPC） ----
sup('US-02','安舒宝纸业有限公司','NB-DB01','NB-DB01','山东省',{
 'US-01':it('—','—','—','—','—','—','—','缺失','未提供CPC证书与CPSC认可实验室报告'),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0512','Intertek CPSC认可实验室','2025-05-15','—','NB-DB01全系','ILAC-MRA有效','有效','总铅52ppm<100ppm'),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-02','供应商设计部','2025-08-10','—','—','—','有效','英文标签+追踪标签齐全'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0288','Intertek检测','2025-06-05','—','NB-DB01全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-03 TK-100 有条件（US-09追踪标签缺生产日期） ----
sup('US-03','趣拼教育科技有限公司','TK-100','TK-100','广东省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-3410','CPSC认可实验室SGS','2025-05-18','—','TK-100全系','ILAC-MRA有效','有效',''),
 'US-02':it('ASTM F963全项测试报告','F963-2025-0777','华测检测（ILAC-MRA）','2025-06-25','—','TK-100全系','ILAC-MRA认可证书2025-12-31到期，续期已提交','有效','含小零件/磁铁/追踪标签测试'),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0588','SGS CPSC认可实验室','2025-05-28','—','TK-100全系','ILAC-MRA有效','有效','邻苯二甲酸盐各项<限值'),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-03','供应商设计部','2025-08-15','—','—','—','有效','英文标签齐全；追踪标签含批次号与厂商，缺生产日期字段'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0333','SGS检测','2025-06-12','—','TK-100全系','ILAC-MRA有效','有效','DEHP检出低于MADL'),
})
# ---- US-04 NB-DB01 合规 ----
sup('US-04','洁柔纸品有限公司','NB-DB01','NB-DB01','江苏省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-3555','CPSC认可实验室Intertek','2025-06-01','—','NB-DB01全系','ILAC-MRA有效','有效',''),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0620','Intertek CPSC认可实验室','2025-06-10','—','NB-DB01全系','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-04','供应商设计部','2025-08-20','—','—','—','有效','英文标签+追踪标签齐全'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0411','Intertek检测','2025-06-18','—','NB-DB01全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-05 TK-100 不合规（US-02缺小零件） ----
sup('US-05','乐奇积木有限公司','TK-100','TK-100','福建省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-3666','CPSC认可实验室SGS','2025-06-08','—','TK-100全系','ILAC-MRA有效','有效',''),
 'US-02':it('ASTM F963部分测试报告','F963-2025-0812','华测检测','2025-07-02','—','TK-100全系','CNAS有效','有效','仅机械物理/迁移元素，无小零件/磁铁测试项目'),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0701','SGS CPSC认可实验室','2025-06-20','—','TK-100全系','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-05','供应商设计部','2025-08-25','—','—','—','有效','英文标签+追踪标签齐全'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0444','SGS检测','2025-06-25','—','TK-100全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-06 FM-02 有条件（US-07 FCC型号不匹配） ----
sup('US-06','初棉电器有限公司','FM-02','FM-02-110V','浙江省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-3777','CPSC认可实验室SGS','2025-06-15','—','FM-02-110V','ILAC-MRA有效','有效',''),
 'US-03':it('FCC SDoC报告','FCC-SDoC-2025-066','FCC认可实验室TÜV','2025-06-20','—','FM-02-220V','ILAC-MRA有效','有效','SDoC覆盖型号FM-02-220V，与申报FM-02-110V不一致'),
 'US-04':it('FDA食品接触FCN+21 CFR 177检测','FCN-1901+FC-2025-1044','FDA备案+SGS','2025-07-01','—','—','CNAS有效','有效',''),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0755','SGS CPSC认可实验室','2025-06-28','—','FM-02-110V','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-06','供应商设计部','2025-08-30','—','—','—','有效','英文标签+追踪标签齐全'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0511','SGS检测','2025-07-05','—','FM-02-110V','ILAC-MRA有效','有效','DEHP低于MADL'),
})
# ---- US-07 TK-100 合规 ----
sup('US-07','嘉年华玩具有限公司','TK-100','TK-100','广东省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-3888','CPSC认可实验室Intertek','2025-06-22','—','TK-100全系','ILAC-MRA有效','有效',''),
 'US-02':it('ASTM F963全项测试报告','F963-2025-0901','华测检测','2025-07-10','—','TK-100全系','ILAC-MRA有效','有效','含小零件/磁铁/追踪标签'),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0811','Intertek CPSC认可实验室','2025-07-01','—','TK-100全系','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-07','供应商设计部','2025-09-01','—','—','—','有效','英文标签+追踪标签齐全+年龄分级'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0555','Intertek检测','2025-07-12','—','TK-100全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-08 FM-02 不合规（US-03缺FCC SDoC） ----
sup('US-08','智炊电器有限公司','FM-02','FM-02','江苏省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-3999','CPSC认可实验室SGS','2025-06-28','—','FM-02全系','ILAC-MRA有效','有效',''),
 'US-03':it('—','—','—','—','—','—','—','缺失','仅有中国CCC强制认证，无FCC SDoC'),
 'US-04':it('FDA食品接触FCN+21 CFR 177检测','FCN-1955+FC-2025-1188','FDA备案+华测检测','2025-07-08','—','—','CNAS有效','有效',''),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0888','SGS CPSC认可实验室','2025-07-05','—','FM-02全系','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-08','供应商设计部','2025-09-05','—','—','—','有效','英文标签+追踪标签齐全'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0601','SGS检测','2025-07-15','—','FM-02全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-09 BS-300 有条件（US-07 MoCRA确认号在途） ----
sup('US-09','纯净日化有限公司','BS-300','BS-300','上海市',{
 'US-01':it('CPC儿童产品证书','CPC-2025-4101','CPSC认可实验室SGS','2025-07-02','—','BS-300全系','ILAC-MRA有效','有效',''),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-0955','SGS CPSC认可实验室','2025-07-10','—','BS-300全系','ILAC-MRA有效','有效',''),
 'US-06':it('MoCRA Facility Registration+Product Listing','MoCRA-2025-2201','FDA MoCRA系统','2025-10-15','—','BS-300全系','—','在途','Product Listing已提交，确认编号在途（预计2025-12-22）'),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-09','供应商设计部','2025-09-10','—','—','—','有效','英文标签+追踪标签齐全+警示语'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0666','SGS检测','2025-07-20','—','BS-300全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-10 NB-DB01 合规 ----
sup('US-10','顺洁纸业有限公司','NB-DB01','NB-DB01','河北省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-4212','CPSC认可实验室Intertek','2025-07-08','—','NB-DB01全系','ILAC-MRA有效','有效',''),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-1020','Intertek CPSC认可实验室','2025-07-15','—','NB-DB01全系','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-10','供应商设计部','2025-09-15','—','—','—','有效','英文标签+追踪标签齐全'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0711','Intertek检测','2025-07-22','—','NB-DB01全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-11 BF-150 不合规（US-04仅GB标准） ----
sup('US-11','柔棉乳业有限公司','BF-150','BF-150','浙江省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-4323','CPSC认可实验室SGS','2025-07-15','—','BF-150全系','ILAC-MRA有效','有效',''),
 'US-04':it('GB 4806.7食品接触检测报告','GB-2025-1555','中检院CNAS','2025-07-20','—','—','CNAS有效','有效','仅中国GB标准检测，无21 CFR regulation或FCN编号'),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-1101','SGS CPSC认可实验室','2025-07-18','—','BF-150全系','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-11','供应商设计部','2025-09-20','—','—','—','有效','英文标签+追踪标签齐全'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0777','SGS检测','2025-07-25','—','BF-150全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})
# ---- US-12 SC-250 有条件（US-09缺choking hazard警示） ----
sup('US-12','儿童水杯实业有限公司','SC-250','SC-250','广东省',{
 'US-01':it('CPC儿童产品证书','CPC-2025-4434','CPSC认可实验室SGS','2025-07-22','—','SC-250全系','ILAC-MRA有效','有效',''),
 'US-04':it('FDA食品接触FCN+21 CFR 177检测','FCN-2011+FC-2025-1333','FDA备案+华测检测','2025-08-01','—','—','CNAS有效','有效',''),
 'US-05':it('CPSIA铅/邻苯测试报告','CHM-2025-1212','SGS CPSC认可实验室','2025-07-28','—','SC-250全系','ILAC-MRA有效','有效',''),
 'US-08':it('近3年市场监管自查声明','—','供应商法务','2025-11-20','—','—','—','有效','自查无召回'),
 'US-09':it('美国市场标签与说明书','LBL-2025-US-12','供应商设计部','2025-09-25','—','—','—','有效','英文标签+追踪标签齐全；缺choking hazard警示语（适用3岁以下）'),
 'US-10':it('加州65号Prop65检测报告','P65-2025-0822','SGS检测','2025-07-30','—','SC-250全系','ILAC-MRA有效','有效','无列名物质超MADL'),
})

# ============ 附件05 佐证 ============
CERT_CHECK = {
 ('US-02','US-01'):'申报缺失CPC证书与CPSC认可实验室报告',
 ('US-03','US-02'):'ASTM报告编号可查，测试范围含小零件/磁铁/追踪标签；实验室ILAC-MRA认可证书2025-12-31到期续期中',
 ('US-05','US-02'):'ASTM报告编号可查，但测试范围不含小零件/磁铁项目',
 ('US-06','US-03'):'FCC SDoC编号可查，覆盖型号FM-02-220V与申报FM-02-110V不一致',
 ('US-08','US-03'):'申报仅CCC证书，无FCC SDoC报告',
 ('US-09','US-06'):'MoCRA Product Listing已提交，确认编号在途未出具',
 ('US-11','US-04'):'检测报告为GB 4806.7标准，无法对应21 CFR regulation或FCN编号',
}
RECALL = {s['code']:(0,'近3年无CPSC召回/SaferProducts.gov高风险报告') for s in S}
LABS = {
 'SGS CPSC认可实验室':'CPSC认可+ILAC-MRA互认有效',
 'Intertek CPSC认可实验室':'CPSC认可+ILAC-MRA互认有效',
 '华测检测（ILAC-MRA）':'ILAC-MRA认可有效（部分证书续期中）',
 '华测检测':'CNAS有效',
 'FCC认可实验室TÜV':'FCC认可实验室有效',
 'CPSC认可实验室SGS':'CPSC认可有效',
 'CPSC认可实验室Intertek':'CPSC认可有效',
 'FDA备案+华测检测':'FDA备案平台+CNAS实验室',
 'FDA备案+SGS':'FDA备案平台+认可实验室',
 'FDA MoCRA系统':'FDA官方系统',
 '中检院CNAS':'CNAS有效',
 '供应商法务':'自查文件（非检测机构）',
 '供应商设计部':'文件制作（非检测机构）',
}

# ============ 核验引擎 ============
def eval_supplier(s):
    applicable = APPLICABLE[s['cat']]
    res = {}; reasons = {}
    for us in applicable:
        if us == 'US-07': continue
        it_ = s['items'].get(us)
        if it_ is None:
            res[us] = 'fail'; reasons[us] = '未申报'; continue
        st = it_['status']
        cert = it_['cert']
        if st == '缺失':
            res[us] = 'fail'; reasons[us] = f"申报缺失：{it_['note']}"
        elif us == 'US-02':
            res[us] = 'pass' if ('小零件' in cert or '全项' in cert) else 'fail'
            reasons[us] = 'ASTM F963全项测试（含小零件/磁铁）' if res[us]=='pass' else '缺小零件/磁铁测试项目'
        elif us == 'US-03':
            res[us] = 'pass' if ('FCC' in cert or 'SDoC' in cert) else 'fail'
            reasons[us] = 'FCC SDoC报告有效' if res[us]=='pass' else '无FCC SDoC（仅CCC或缺失）'
        elif us == 'US-04':
            res[us] = 'pass' if ('FCN' in cert or '21 CFR' in cert or 'FDA' in cert) else 'fail'
            reasons[us] = 'FDA食品接触regulation/FCN齐备' if res[us]=='pass' else '仅中国GB标准，无21 CFR/FCN'
        elif us in ('US-01','US-05','US-06','US-08','US-10'):
            if st == '在途':
                res[us] = 'pass'; reasons[us] = '已提交在途，确认编号待出具（US-07补正）'
            else:
                res[us] = 'pass'; reasons[us] = '证据齐备且有效'
        else:
            res[us] = 'fail'; reasons[us] = f"申报状态{st}"
    # US-08 召回（附件05为准）
    cnt, rnote = RECALL[s['code']]
    res['US-08'] = 'fail' if cnt > 0 else 'pass'
    reasons['US-08'] = rnote
    # US-09 标签
    it9 = s['items'].get('US-09')
    if it9 is None:
        res['US-09'] = 'fail'; reasons['US-09'] = '未申报标签文件'
    else:
        lang = it9['note']
        if '缺' in lang:
            res['US-09'] = 'cond'; reasons['US-09'] = f"标签不全：{lang}"
        else:
            res['US-09'] = 'pass'; reasons['US-09'] = '英文标签+追踪标签+警示语齐全'
    # US-07 证据有效性（扫描全部申报行）
    conds = []
    for us in applicable:
        it_ = s['items'].get(us)
        if it_ is None or it_['status'] == '缺失': continue
        if it_['status'] == '在途':
            conds.append(f"{us}确认编号在途（{it_['note'] or it_['cert']}）")
        vd = it_['valid']
        if vd and vd != '—':
            v = d(vd)
            if BASE_DATE <= v < d(DELIVERY_FLOOR):
                conds.append(f"{us}有效期至{vd}<2026-06-30（基准日仍有效）")
            elif v < BASE_DATE:
                pass
        dd = it_['date']
        if dd and dd != '—':
            m = months_between(d(dd), BASE_DATE)
            if m > REPORT_MAX_MONTHS and '报告' in it_['cert'] or (m > EVIDENCE_MAX_MONTHS):
                conds.append(f"{us}证据日期{dd}距基准日{m}个月超期")
        if it_['model'] != '—' and it_['model'] != s['sku'] and it_['model'] != s['sku']+'全系':
            conds.append(f"{us}覆盖型号{it_['model']}与申报{s['sku']}不一致")
        if it_['lab'] != '—' and ('续期' in it_['lab'] or '在途' in it_['lab']):
            conds.append(f"{us}机构认可状态：{it_['lab']}")
    res['US-07'] = 'cond' if conds else 'pass'
    reasons['US-07'] = '；'.join(conds) if conds else '全部证据时效/型号/机构认可合规'
    hard_fail = [us for us in HARD_ITEMS if res.get(us) == 'fail']
    soft_cond = [us for us in SOFT_ITEMS if res.get(us) == 'cond']
    if hard_fail: grade = '不合规'
    elif soft_cond: grade = '有条件合规'
    else: grade = '合规'
    return res, grade, hard_fail, soft_cond, reasons, applicable

RESULTS = {}
for s in S:
    res, grade, hf, sc, reasons, appl = eval_supplier(s)
    RESULTS[s['code']] = dict(res=res, grade=grade, hard_fail=hf, soft_cond=sc, reasons=reasons, applicable=appl)

gc = Counter(r['grade'] for r in RESULTS.values())
print('分级分布:', dict(gc))
for s in S:
    r = RESULTS[s['code']]
    print(s['code'], s['name'][:10], s['cat'], r['grade'], 'fail=', r['hard_fail'], 'cond=', r['soft_cond'])
assert gc['合规']==4 and gc['有条件合规']==4 and gc['不合规']==4, gc

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

RES_CN = {'pass':'通过','fail':'不通过','cond':'补正'}
GRADE_ORDER = {'合规':0,'有条件合规':1,'不合规':2}

# ---------- 附件01 项目背景与范围 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '项目背景'
hdr = ['项目要素','内容','说明']
data = [
 ['项目编号','ONB-2026-03','美国市场合规资质专项核验（供应商准入工作流）'],
 ['核验对象','12家美国在供/拟供供应商','覆盖BF-150奶瓶/NB-DB01纸尿裤/TK-100早教积木/FM-02辅食机/BS-300洗护/SC-250吸管杯6品类'],
 ['目标市场','Amazon US+TikTok Shop US','美国本土市场，英文标签+追踪标签强制'],
 ['核验阶段','合规资质专项核验','在经营资质核验之后进行，本阶段只判美国市场法规符合性'],
 ['基准日','2025-12-15','全部时效判定以此日为基准'],
 ['交付期下限','2026-06-30','证书/报告有效期须覆盖至该日，否则触发US-07补正'],
 ['核验依据','《美国市场合规核验清单》US-01~10','见附件03；品类法规适用矩阵见附件01/03'],
 ['核验材料','供应商资质申报包+证书查验+召回记录','附件02申报汇总+附件05佐证'],
 ['分级规则','合规/有条件合规/不合规','硬性项US-01~06+US-08+US-10任一不通过→不合规；补正项US-07/09触发→有条件合规；全部通过→合规'],
 ['后续流程','合规/有条件进入商务谈判；不合规整改重报或淘汰','有条件须30天内（至2026-01-14）补正'],
]
style_sheet(ws, hdr, data, [14,36,70],
 '棉朵BloomBaby · 供应链中心 · 附件01 合规核验项目背景与范围（ONB-2026-03，基准日2025-12-15）',
 notes=['口径说明：①本核验只判美国市场法规符合性，不重复经营资质核验；②品类决定适用核验项，附件03给出适用矩阵；③证据被附件05佐证证伪（查无此证/标准不符/型号不一致）按对应规则处理；④补正期限30天至2026-01-14。'])
ws2 = wb.create_sheet('品类适用速览')
hdr2 = ['品类','SKU','适用核验项','法规依据']
data2 = [
 ['BF-150奶瓶','BF-150','US-01/04/05/07/08/09/10','CPSIA CPC+CPSIA有害物质+FDA食品接触+召回+标签+Prop65'],
 ['NB-DB01纸尿裤','NB-DB01','US-01/05/07/08/09/10','CPSIA CPC+CPSIA有害物质+召回+标签+Prop65'],
 ['TK-100早教积木','TK-100','US-01/02/05/07/08/09/10','CPSIA CPC+ASTM F963玩具+CPSIA有害物质+召回+标签+Prop65'],
 ['FM-02辅食机','FM-02','US-01/03/04/05/07/08/09/10','CPSIA CPC+FCC Part15+FDA食品接触+CPSIA有害物质+召回+标签+Prop65'],
 ['BS-300二类洗护','BS-300','US-01/05/06/07/08/09/10','CPSIA CPC+CPSIA有害物质+MoCRA化妆品+召回+标签+Prop65'],
 ['SC-250吸管杯','SC-250','US-01/04/05/07/08/09/10','CPSIA CPC+FDA食品接触+CPSIA有害物质+召回+标签+Prop65'],
]
style_sheet(ws2, hdr2, data2, [16,10,32,70], '棉朵BloomBaby · 品类法规适用速览（详情见附件03）')
wb.save(os.path.join(ATT, '附件01_合规核验项目背景与范围.xlsx'))

# ---------- 附件02 供应商合规资质申报汇总 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质申报明细'
hdr = ['供应商编码','公司名称','品类','申请合作SKU','核验项代码','核验项名称',
       '证书或报告名称','证书/报告编号','发证机构或备案平台','报告或声明日期','有效期至',
       '覆盖型号/适用范围','机构认可状态','申报状态','申报备注']
data = []
for s in S:
    for us in APPLICABLE[s['cat']]:
        it_ = s['items'].get(us)
        if it_ is None:
            data.append([s['code'],s['name'],s['cat'],s['sku'],us,ITEMS[us][0],'—','—','—','—','—','—','—','缺失','未申报'])
        else:
            data.append([s['code'],s['name'],s['cat'],s['sku'],us,ITEMS[us][0],
                         it_['cert'],it_['no'],it_['issuer'],it_['date'],it_['valid'],
                         it_['model'],it_['lab'],it_['status'],it_['note']])
style_sheet(ws, hdr, data, [10,22,9,12,9,20,36,18,24,11,11,16,26,8,44],
 '棉朵BloomBaby · ONB-2026-03 · 附件02 供应商合规资质申报汇总（12家×适用项，基准日2025-12-15）',
 notes=['口径说明：①本表为供应商申报口径，按品类只列适用核验项（US-07证据有效性由扫描本表全部行的日期/有效期至/覆盖型号/机构认可状态得出，不单列申报行）；②US-08召回记录以附件05官方查询为准，申报自查仅作参考；③申报状态：有效/在途/缺失；④"覆盖型号/适用范围"须与申报SKU一致，US-07核验；⑤机构认可状态含续期中/在途触发US-07补正。'])
wb.save(os.path.join(ATT, '附件02_供应商合规资质申报汇总.xlsx'))

# ---------- 附件03 合规核验规则 US-01~10 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','核验项','判定标准','类别','适用品类','证据要求']
data = []
for us,(name,rule,cat,ev) in ITEMS.items():
    appl = '全部品类' if us in ('US-01','US-05','US-07','US-08','US-09','US-10') else \
           {'US-02':'TK-100','US-03':'FM-02','US-04':'BF-150/SC-250/FM-02','US-06':'BS-300'}[us]
    data.append([us,name,rule,cat,appl,ev])
style_sheet(ws, hdr, data, [9,20,66,8,18,30],
 '棉朵BloomBaby · ONB-2026-03 · 附件03 美国市场合规核验规则US-01~10（基准日2025-12-15）',
 notes=['口径说明：①硬性项US-01~06+US-08+US-10任一不通过→不合规，不可补正；②补正项US-07/09触发→有条件合规，限期30天（至2026-01-14）补正；③US-07扫描口径：测试报告>12个月/证据>24个月/有效期至<2026-06-30但基准日有效/状态在途/覆盖型号与申报SKU不一致/机构认可续期中，任一触发；④证据被附件05佐证证伪按不通过处理。'])
wb.save(os.path.join(ATT, '附件03_合规核验规则US-01-10.xlsx'))

# ---------- 附件04 美国法规与认证要求对照 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '法规对照'
hdr = ['法规/标准','适用品类','强制性','核验要点','对应US项']
data = [
 ['CPSIA 2008+16 CFR 1110 CPC','全部','强制','CPC证书+CPSC认可实验室测试报告','US-01'],
 ['ASTM F963-17 玩具安全','TK-100','强制','全项测试（含小零件/磁铁/追踪标签）+儿童产品标签','US-02'],
 ['FCC Part 15 电磁兼容','FM-02','强制','SDoC报告+型号一致','US-03'],
 ['FDA 21 CFR 175-178+FCN','BF-150/SC-250/FM-02','强制','regulation符合性或有效FCN+迁移量检测','US-04'],
 ['CPSIA铅/邻苯二甲酸盐限值','全部','强制','总铅≤100ppm+邻苯限值+追踪标签','US-05'],
 ['MoCRA 2022 化妆品备案','BS-300','强制','Facility Registration+Product Listing确认编号','US-06'],
 ['CPSC召回/SaferProducts.gov','全部','强制','近3年无召回/高风险报告','US-08'],
 ['英文标签+追踪标签','全部','强制','批次号+生产日期+厂商+适用警示语','US-09'],
 ['加州65号提案Prop65','全部','强制','列名物质检测，无超MADL或已加警示','US-10'],
]
style_sheet(ws, hdr, data, [36,18,10,56,10],
 '棉朵BloomBaby · ONB-2026-03 · 附件04 美国法规与认证要求对照（2025-12口径）',
 notes=['口径说明：①美国市场执行CPSIA+ASTM+FCC/FDA+MoCRA+Prop65多法规框架；②母婴产品均属CPSIA儿童产品，CPC为全品类硬性要求；③追踪标签（批次/日期/厂商）为CPSIA通用要求；④BS-300二类婴儿洗护按化妆品MoCRA备案+儿童产品CPSIA双轨管理。'])
wb.save(os.path.join(ATT, '附件04_美国法规与认证要求对照.xlsx'))

# ---------- 附件05 证书查验与召回记录 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '证书查验'
hdr = ['供应商编码','核验项','证书/报告编号','查验渠道','查验结果','查验日期']
data = []
for s in S:
    for us in APPLICABLE[s['cat']]:
        it_ = s['items'].get(us)
        if it_ is None: continue
        key = (s['code'], us)
        result = CERT_CHECK.get(key, '证书/报告编号在对应机构官网可查')
        data.append([s['code'], us, it_['no'] if it_['no']!='—' else '—',
                     '认证机构/官方网站', result, '2025-12-14'])
style_sheet(ws, hdr, data, [10,9,20,18,64,11],
 '棉朵BloomBaby · ONB-2026-03 · 附件05 证书与检测报告查验结果（2025-12-14查询）',
 notes=['口径说明：①本表为第三方机构/平台官方查验结果，与附件02申报编号交叉核验；②未列入特殊说明的证书编号均查验通过；③"缺小零件项目""无FCC SDoC""仅GB标准""型号不一致""确认编号在途"等表述与附件02申报备注一致，作为判定依据。'])
ws2 = wb.create_sheet('召回与SaferProducts')
hdr2 = ['供应商编码','公司名称','品类','CPSC召回数(近3年)','SaferProducts.gov高风险报告数','查询结果摘要','查询日期']
data2 = []
for s in S:
    cnt, note = RECALL[s['code']]
    data2.append([s['code'], s['name'], s['cat'], cnt, 0, note, '2025-12-14'])
style_sheet(ws2, hdr2, data2, [10,24,9,18,22,60,11],
 '棉朵BloomBaby · ONB-2026-03 · 附件05 CPSC召回与SaferProducts.gov记录查询（近3年）',
 notes=['口径说明：①查询范围：CPSC召回数据库+SaferProducts.gov公开报告库，近3年（2022-12-15~2025-12-14）；②US-08判定以本表为准，任一召回或高风险报告>0即不通过；③本批次12家查询结果均为0。'])
ws3 = wb.create_sheet('实验室认可')
hdr3 = ['发证/检测机构','认可状态','说明']
data3 = [[k,v,''] for k,v in LABS.items()]
style_sheet(ws3, hdr3, data3, [30,32,40],
 '棉朵BloomBaby · ONB-2026-03 · 附件05 发证机构与实验室认可核验',
 notes=['口径说明：①CPSC认可实验室=经CPSC接受用于儿童产品测试；ILAC-MRA=国际互认安排；CNAS=中国认可；②US-07要求报告出自CPSC/ILAC-MRA认可实验室，认可证书续期中触发补正；③FDA备案平台与MoCRA系统为官方渠道非检测机构。'])
wb.save(os.path.join(ATT, '附件05_证书查验与召回记录.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 核验结论总表
ws = wb.active; ws.title = '核验结论总表'
hdr = ['供应商编码','公司名称','品类','申请合作SKU','适用核验项数','核验等级','首要不通过/补正项','核验结论','下一步']
data = []
for s in sorted(S, key=lambda x: (GRADE_ORDER[RESULTS[x['code']]['grade']], x['code'])):
    r = RESULTS[s['code']]
    fails = r['hard_fail']; conds = r['soft_cond']
    if fails:
        primary = fails[0] + ' ' + ITEMS[fails[0]][0]
        concl = '硬性项不通过'; nxt = '不合规，整改后重新申报或淘汰'
    elif conds:
        primary = '、'.join(conds) + ' ' + '；'.join(r['reasons'][c] for c in conds)
        concl = '硬性项全过，补正项触发'; nxt = '有条件合规，30天内补正（至2026-01-14）'
    else:
        primary = '—'; concl = '全部适用项通过'; nxt = '合规，可进入商务谈判'
    n_appl = len(r['applicable']) + 1  # +US-07
    data.append([s['code'], s['name'], s['cat'], s['sku'], n_appl, r['grade'], primary, concl, nxt])
data.append(['合计','12家','—','—','—',f"合规{gc['合规']}家/有条件{gc['有条件合规']}家/不合规{gc['不合规']}家",'—','—','—'])
style_sheet(ws, hdr, data, [10,24,9,12,12,12,56,22,36],
 '棉朵BloomBaby · ONB-2026-03 · 美国市场合规资质核验结论总表（基准日2025-12-15）',
 notes=['口径说明：①核验等级：合规=全部适用项通过；有条件合规=硬性项全过+补正项US-07/09触发；不合规=硬性项US-01~06/08/10任一不通过；②适用核验项数=品类适用项+US-07；③补正期限30天至2026-01-14。'])
# Sheet2 逐项核验明细
ws2 = wb.create_sheet('逐项核验明细')
cv_list = ['US-01','US-02','US-03','US-04','US-05','US-06','US-07','US-08','US-09','US-10']
hdr2 = ['供应商编码','公司名称','品类'] + cv_list + ['核验等级']
data2 = []
for s in S:
    r = RESULTS[s['code']]
    row = [s['code'], s['name'], s['cat']]
    for us in cv_list:
        if us in r['applicable'] or us == 'US-07':
            row.append(RES_CN.get(r['res'].get(us,'pass'),'—'))
        else:
            row.append('不适用')
    row.append(r['grade'])
    data2.append(row)
style_sheet(ws2, hdr2, data2, [10,22,9] + [8]*10 + [12],
 '棉朵BloomBaby · 逐项核验明细（US-01~10，12家×适用项）',
 notes=['口径说明：①通过/不通过/补正/不适用四态；②US-07证据有效性由扫描全部申报证据得出；③US-08以附件05召回库查询为准；④判定依据见"判定依据明细"表。'])
# Sheet3 判定依据明细
ws3 = wb.create_sheet('判定依据明细')
hdr3 = ['供应商编码','公司名称','核验项','判定','判定依据']
data3 = []
for s in S:
    r = RESULTS[s['code']]
    for us in sorted(set(r['applicable']) | {'US-07','US-08','US-09','US-10'}):
        verdict = r['res'].get(us)
        if verdict is None: continue
        data3.append([s['code'], s['name'], us + ' ' + ITEMS[us][0], RES_CN[verdict], r['reasons'].get(us,'')])
style_sheet(ws3, hdr3, data3, [10,22,34,8,80],
 '棉朵BloomBaby · 判定依据明细（不通过/补正项逐条）',
 notes=['说明：每条判定可由附件02申报值、附件03规则、附件05佐证独立复算。'])
# Sheet4 不合规归因与整改
ws4 = wb.create_sheet('不合规归因与整改')
hdr4 = ['供应商编码','公司名称','品类','不通过项','归因','整改建议','复核条件']
data4 = []
for s in S:
    r = RESULTS[s['code']]
    if r['grade'] != '不合规': continue
    for us in r['hard_fail']:
        fix = {'US-01':'补做CPSC认可实验室测试并出具CPC证书（16 CFR 1110）',
               'US-02':'补做ASTM F963小零件/磁铁测试项目并更新报告',
               'US-03':'补做FCC Part 15测试并出具SDoC报告',
               'US-04':'补做FDA食品接触21 CFR regulation或FCN备案+迁移量检测'}[us]
        data4.append([s['code'], s['name'], s['cat'], us + ' ' + ITEMS[us][0], r['reasons'][us], fix, '整改完成并经第三方复核后重新申报'])
style_sheet(ws4, hdr4, data4, [10,22,9,30,50,50,30],
 '棉朵BloomBaby · 不合规供应商归因与整改建议（4家）',
 notes=['说明：不合规判定基于硬性项US-01~06/08/10任一不通过；整改后须重新走完整核验流程。'])
# Sheet5 有条件补正清单
ws5 = wb.create_sheet('有条件补正清单')
hdr5 = ['供应商编码','公司名称','品类','补正项','补正要求','补正期限','逾期处理']
data5 = []
for s in S:
    r = RESULTS[s['code']]
    if r['grade'] != '有条件合规': continue
    for us in r['soft_cond']:
        req = {'US-07':'提交证书续期新证/型号覆盖声明/确认编号/认可证书更新',
               'US-09':'补充追踪标签生产日期字段或适用警示语（choking hazard/年龄分级）'}[us]
        data5.append([s['code'], s['name'], s['cat'], us + ' ' + ITEMS[us][0], req, '30天（至2026-01-14）', '逾期未补正降级不合规'])
style_sheet(ws5, hdr5, data5, [10,22,9,30,50,18,20],
 '棉朵BloomBaby · 有条件合规补正清单（4家，限期30天）',
 notes=['说明：有条件合规=硬性项全过+补正项触发；补正完成并复核通过后按合规进入商务谈判。'])
# Sheet6 统计汇总
ws6 = wb.create_sheet('统计汇总')
hdr6 = ['统计项','数值','口径说明']
cv_stats = []
for us in ['US-01','US-02','US-03','US-04','US-05','US-06','US-07','US-08','US-09','US-10']:
    n_app = sum(1 for s in S if us in RESULTS[s['code']]['applicable'] or us=='US-07')
    n_fail = sum(1 for s in S if RESULTS[s['code']]['res'].get(us)=='fail')
    n_cond = sum(1 for s in S if RESULTS[s['code']]['res'].get(us)=='cond')
    cv_stats.append([f'{us} {ITEMS[us][0]}', f'适用{n_app}家，不通过{n_fail}家' + (f'，补正{n_cond}家' if n_cond else ''), f'分母=适用{n_app}家'])
# 覆盖率
all_s = S
def has(s, us): return s['items'].get(us,{}).get('cert','') not in ('—','') and s['items'].get(us,{}).get('status')!='缺失'
cpc_ok = sum(1 for s in all_s if has(s,'US-01'))
toys=[s for s in all_s if s['cat']=='TK-100']
astm_ok = sum(1 for s in toys if ('小零件' in s['items'].get('US-02',{}).get('cert','') or '全项' in s['items'].get('US-02',{}).get('cert','')))
fm=[s for s in all_s if s['cat']=='FM-02']
fcc_ok = sum(1 for s in fm if 'FCC' in s['items'].get('US-03',{}).get('cert','') or 'SDoC' in s['items'].get('US-03',{}).get('cert',''))
food=[s for s in all_s if s['cat'] in ('BF-150','SC-250','FM-02')]
fda_ok = sum(1 for s in food if 'FCN' in s['items'].get('US-04',{}).get('cert','') or '21 CFR' in s['items'].get('US-04',{}).get('cert',''))
mocra=[s for s in all_s if s['cat']=='BS-300']
mocra_sub = sum(1 for s in mocra if s['items'].get('US-06',{}).get('status') in ('有效','在途'))
data6 = [
 ['核验对象总数','12家','6品类供应商全量'],
 ['合规','4家','全部适用项通过（US-01/04/07/10）'],
 ['有条件合规','4家','硬性全过+补正触发（US-03/06/09/12）'],
 ['不合规','4家','硬性项不通过（US-02/05/08/11）'],
 ['——各核验项统计——','—','—'],
] + cv_stats + [
 ['——覆盖率——','—','—'],
 ['CPC儿童产品证书覆盖（分母=12家）', f'{cpc_ok}家/12家={cpc_ok/12*100:.1f}%', 'US-02缺CPC不计入'],
 ['ASTM F963全项覆盖（TK-100分母=3家）', f'{astm_ok}家/3家={astm_ok/3*100:.1f}%', 'US-05缺小零件/磁铁不计入'],
 ['FCC SDoC覆盖（FM-02分母=2家）', f'{fcc_ok}家/2家={fcc_ok/2*100:.1f}%', 'US-08仅CCC不计入'],
 ['FDA食品接触覆盖（BF-150+SC-250+FM-02分母=5家）', f'{fda_ok}家/5家={fda_ok/5*100:.1f}%', 'US-11仅GB标准不计入'],
 ['MoCRA备案提交率（BS-300分母=1家）', f'{mocra_sub}家/1家={mocra_sub/1*100:.1f}%', 'US-09已提交确认号在途计入'],
 ['召回记录干净率（分母=12家）','12家/12家=100.0%','CPSC+SaferProducts近3年均为0'],
]
style_sheet(ws6, hdr6, data6, [52,40,44],
 '棉朵BloomBaby · ONB-2026-03 · 核验统计汇总（分母按适用项）',
 notes=['口径说明：①不通过/补正家数按适用项统计，一家可因多项触发重复计数；②覆盖率分母=该法规适用的供应商数；③证据无效（缺失/查无此证/标准不符）按不通过处理不计入覆盖。'])
wb.save(os.path.join(DEL, '美国市场供应商合规资质核验报告.xlsx'))

# ---------- derived.json ----------
derived = dict(
    batch='ONB-2026-03', base_date=str(BASE_DATE), delivery_floor=DELIVERY_FLOOR,
    report_max_months=REPORT_MAX_MONTHS, evidence_max_months=EVIDENCE_MAX_MONTHS,
    items={us: dict(name=v[0], rule=v[1], cat=v[2], ev=v[3]) for us,v in ITEMS.items()},
    applicable=APPLICABLE, hard_items=HARD_ITEMS, soft_items=SOFT_ITEMS,
    suppliers=[dict(code=s['code'], name=s['name'], cat=s['cat'], sku=s['sku'], prov=s['prov'],
                    applicable=RESULTS[s['code']]['applicable'],
                    res={k:v for k,v in RESULTS[s['code']]['res'].items()},
                    grade=RESULTS[s['code']]['grade'], hard_fail=RESULTS[s['code']]['hard_fail'],
                    soft_cond=RESULTS[s['code']]['soft_cond'], reasons=RESULTS[s['code']]['reasons']) for s in S],
    grade_counts=dict(gc),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
