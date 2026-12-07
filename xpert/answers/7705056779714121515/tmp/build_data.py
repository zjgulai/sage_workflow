#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056779714121515 · 供应商准入工作流/核验供应商合规资质（欧盟市场）
场景：棉朵BloomBaby 批次 ONB-2026-02「欧盟市场合规资质专项核验」，
12家×5品类供应商的欧盟市场法规符合性核验（GPSR/REACH/CE/EN71/纺织品/化妆品）。
基准日 2025-12-10，交付期下限 2026-06-30。产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算。
"""
import json, os, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, defaultdict

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = datetime.date(2025, 12, 10)
DELIVERY_FLOOR = '2026-06-30'   # 交付期下限
EVIDENCE_MAX_MONTHS = 24       # 证据时效上限（月）

def d(s): return datetime.date.fromisoformat(s)
def months_between(d1, d2):
    return (d2.year - d1.year) * 12 + (d2.month - d1.month) - (1 if d2.day < d1.day else 0)

# ============ 品类→适用核验项矩阵（附件03/04） ============
ITEMS = {
 'CV-01': ('GPSR欧盟责任人与技术文档','欧盟授权代表(AR)名称/地址/编号可查验','硬性','法规符合性'),
 'CV-02': ('REACH SVHC高关注物质','SVHC声明或检测报告齐备（时效由CV-08另行核验）','硬性','法规符合性'),
 'CV-03': ('食品接触材料法规','EU 1935/2004框架符合性+EU 10/2011塑料迁移量检测（针对接触部件）','硬性','法规符合性'),
 'CV-04': ('CE-LVD+EMC电气安全','CE-LVD 2014/35/EU+EMC 2014/30/EU证书与SDoC齐备，基准日有效','硬性','法规符合性'),
 'CV-05': ('玩具安全EN71系列','EN 71-1/2/3/9测试报告齐备+CE符合性声明','硬性','法规符合性'),
 'CV-06': ('婴幼儿纺织品安全','GB 31701 A类 或 EN 14682+皮肤刺激测试，至少一套完整','硬性','法规符合性'),
 'CV-07': ('化妆品法规EC 1223/2009','CPNP产品信息已提交+ISO 22716报告+微生物限度报告','硬性','法规符合性'),
 'CV-08': ('证据时效补正','扫描全部法规证据：有效期至<2026-06-30但基准日有效/证据日期>24个月/状态在途→补正','补正','时效预警'),
 'CV-09': ('标签与使用说明合规','目标市场语言（德/法/英）标签齐全，警示语与年龄分级标注完整','补正','标签合规'),
 'CV-10': ('召回与市场监管记录','近3年无欧盟RAPEX警报/产品安全召回（附件05查询为准）','硬性','市场监管'),
}
APPLICABLE = {
 'FM-02':  ['CV-01','CV-02','CV-03','CV-04','CV-09','CV-10'],
 'SC-250': ['CV-01','CV-02','CV-03','CV-09','CV-10'],
 'TK-100': ['CV-01','CV-02','CV-05','CV-09','CV-10'],
 'BS-4P':  ['CV-01','CV-02','CV-06','CV-09','CV-10'],
 'BS-300': ['CV-01','CV-02','CV-07','CV-09','CV-10'],
}
HARD_ITEMS = ['CV-01','CV-02','CV-03','CV-04','CV-05','CV-06','CV-07','CV-10']
SOFT_ITEMS = ['CV-08','CV-09']

# ============ 12家供应商申报（附件02 数据源） ============
# sup: code,name,cat,sku,prov
# items: dict cv -> dict(cert,no,issuer,date,valid,status,note)
S = []
def sup(code,name,cat,sku,prov,items): S.append(dict(code=code,name=name,cat=cat,sku=sku,prov=prov,items=items))

def it(cert,no,issuer,date,valid,status,note=''):
    return dict(cert=cert,no=no,issuer=issuer,date=date,valid=valid,status=status,note=note)

# ---- EU-01 FM-02 合规 ----
sup('EU-01','初棉精密电器有限公司','FM-02','FM-02','浙江省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2024-0881','欧盟境内代理机构CertPro','2024-05-20','—','有效','AR编号可官网查验'),
 'CV-02':it('REACH SVHC声明','—','SGS检测','2025-03-15','—','有效','声明日期距基准日21个月'),
 'CV-03':it('EU1935/2004符合性声明+EU10/2011迁移量报告','FC-2025-0312','华测检测CNAS','2025-04-10','—','有效','接触部件PPSU/304SS'),
 'CV-04':it('CE-LVD+EMC证书与SDoC','CE-NB0123-2025-118','公告机构TÜV Rheinland','2025-06-01','2028-05-31','有效','LVD+EMC双指令'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-01','供应商设计部','2025-08-01','—','有效','中/英/德/法四语齐全'),
})
# ---- EU-02 FM-02 有条件（CV-08 CE-LVD临期） ----
sup('EU-02','喂呀智能科技有限公司','FM-02','FM-02','广东省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2024-1204','欧盟境内代理机构EU Rep Ltd','2024-08-11','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','BV检测','2025-05-22','—','有效',''),
 'CV-03':it('EU1935/2004符合性声明+EU10/2011迁移量报告','FC-2025-0477','华测检测CNAS','2025-06-18','—','有效',''),
 'CV-04':it('CE-LVD+EMC证书与SDoC','CE-NB0456-2024-209','公告机构SGS','2024-09-15','2026-03-31','临期','证书2026-03-31到期<2026-06-30，续期已提交'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-02','供应商设计部','2025-07-20','—','有效','四语齐全'),
})
# ---- EU-03 FM-02 不合规（CV-04缺CE-EMC） ----
sup('EU-03','康味电器有限公司','FM-02','FM-02','江苏省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2025-0093','欧盟境内代理机构CEAR','2025-02-14','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','供应商自查+第三方复核','2025-04-30','—','有效',''),
 'CV-03':it('EU1935/2004符合性声明+EU10/2011迁移量报告','FC-2025-0655','华测检测CNAS','2025-05-25','—','有效',''),
 'CV-04':it('CE-LVD证书','CE-NB0788-2025-044','公告机构TÜV','2025-03-10','2027-03-09','有效','仅LVD指令，无EMC 2014/30/EU报告与SDoC'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-03','供应商设计部','2025-09-01','—','有效','四语齐全'),
})
# ---- EU-04 SC-250 合规 ----
sup('EU-04','柔棉婴童用品有限公司','SC-250','SC-250','浙江省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2024-1520','欧盟境内代理机构EU Rep Ltd','2024-10-05','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','SGS检测','2025-06-30','—','有效',''),
 'CV-03':it('EU1935/2004符合性声明+EU10/2011迁移量报告','FC-2025-0788','华测检测CNAS','2025-07-22','—','有效','PCTG材质'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-04','供应商设计部','2025-08-15','—','有效','四语齐全'),
})
# ---- EU-05 SC-250 不合规（CV-03仅中国标准） ----
sup('EU-05','安诺杯业有限公司','SC-250','SC-250','安徽省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2025-0331','欧盟境内代理机构CEAR','2025-03-18','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','SGS检测','2025-08-08','—','有效',''),
 'CV-03':it('GB 4806.6食品接触检测报告','GB-2025-1122','中检院CNAS','2025-05-30','—','有效','仅中国GB标准检测，无EU 10/2011迁移量报告'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-05','供应商设计部','2025-09-10','—','有效','四语齐全'),
})
# ---- EU-06 TK-100 有条件（CV-09标签缺德法） ----
sup('EU-06','智玩积木有限公司','TK-100','TK-100','广东省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2024-2011','欧盟境内代理机构CertPro','2024-12-01','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','SGS检测','2025-07-15','—','有效',''),
 'CV-05':it('EN71-1/2/3/9测试报告（含EN71-9有害物质）+CE符合性声明','TST-2025-0445','华测检测CNAS','2025-06-12','—','有效','四项EN71齐备+DoC'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-06','供应商设计部','2025-08-28','—','有效','语言版本：中文/英文，缺德语/法语'),
})
# ---- EU-07 TK-100 合规 ----
sup('EU-07','乐拼教育科技有限公司','TK-100','TK-100','江苏省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2025-0177','欧盟境内代理机构EU Rep Ltd','2025-01-22','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','BV检测','2025-05-09','—','有效',''),
 'CV-05':it('EN71-1/2/3/9测试报告（含EN71-9有害物质）+CE符合性声明','TST-2025-0512','华测检测CNAS','2025-07-08','—','有效','四项EN71齐备+DoC'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-07','供应商设计部','2025-09-05','—','有效','四语齐全'),
})
# ---- EU-08 TK-100 不合规（CV-05缺EN71-9+无CE声明） ----
sup('EU-08','趣乐积木有限公司','TK-100','TK-100','福建省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2025-0502','欧盟境内代理机构CEAR','2025-04-15','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','SGS检测','2025-09-01','—','有效',''),
 'CV-05':it('EN71-1/2/3测试报告','TST-2025-0601','华测检测CNAS','2025-08-20','—','有效','仅EN71-1/2/3，缺EN71-9有害物质；无CE符合性声明'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-08','供应商设计部','2025-10-01','—','有效','四语齐全'),
})
# ---- EU-09 BS-4P 有条件（CV-08 REACH声明>24月） ----
sup('EU-09','绵贝家纺有限公司','BS-4P','BS-4P','四川省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2024-2508','欧盟境内代理机构EU Rep Ltd','2024-11-20','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','供应商自查','2023-06-01','—','有效','声明日期距基准日30个月>24个月'),
 'CV-06':it('GB31701 A类+EN14682+皮肤刺激报告','TST-2025-0702','中检院CNAS','2025-05-18','—','有效','A类婴幼儿纺织品'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-09','供应商设计部','2025-08-30','—','有效','四语齐全'),
})
# ---- EU-10 BS-4P 合规 ----
sup('EU-10','贝舒床品有限公司','BS-4P','BS-4P','广东省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2025-0444','欧盟境内代理机构CertPro','2025-02-28','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','SGS检测','2025-06-15','—','有效',''),
 'CV-06':it('GB31701 A类+EN14682+皮肤刺激报告','TST-2025-0811','华测检测CNAS','2025-07-30','—','有效','A类婴幼儿纺织品'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-10','供应商设计部','2025-09-18','—','有效','四语齐全'),
})
# ---- EU-11 BS-300 不合规（CV-10 RAPEX警报） ----
sup('EU-11','芳华日化有限公司','BS-300','BS-300','上海市',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2024-3015','欧盟境内代理机构EU Rep Ltd','2024-09-12','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','SGS检测','2025-04-25','—','有效',''),
 'CV-07':it('CPNP备案+ISO22716+微生物限度报告','CPNP-2025-5566','欧盟委员会CTS+华测检测','2025-06-20','—','有效','备案完成'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-11','供应商设计部','2025-08-10','—','有效','四语齐全'),
})
# ---- EU-12 BS-300 有条件（CV-08 CPNP在途） ----
sup('EU-12','康芙个人护理有限公司','BS-300','BS-300','浙江省',{
 'CV-01':it('欧盟授权代表证明','AR-NB-2025-0777','欧盟境内代理机构CEAR','2025-05-20','—','有效',''),
 'CV-02':it('REACH SVHC声明','—','BV检测','2025-07-30','—','有效',''),
 'CV-07':it('CPNP产品信息提交回执+ISO22716+微生物限度报告','CPNP-2025-6011','欧盟委员会CTS+SGS','2025-11-05','—','在途','CPNP确认编号在途，预计2025-12-20出具'),
 'CV-09':it('欧盟语言标签与说明书','LBL-2025-EU-12','供应商设计部','2025-10-12','—','有效','四语齐全'),
})

# ============ 附件05 佐证（查验+召回+实验室） ============
# 证书查验：key=(code,item)->查验结果
CERT_CHECK = {
 ('EU-01','CV-01'):'AR编号在欧盟代理机构官网可查，授权范围含婴幼儿用品',
 ('EU-02','CV-04'):'CE证书编号可查，公告机构TÜV在NANDO有效',
 ('EU-03','CV-04'):'仅LVD证书可查，EMC报告编号在申报中未提供',
 ('EU-05','CV-03'):'检测报告编号可查，但检测标准为GB 4806.6非EU 10/2011',
 ('EU-06','CV-05'):'EN71-1/2/3/9测试报告与CE符合性声明编号均可查（TST-2025-0445）',
 ('EU-08','CV-05'):'EN71-1/2/3报告编号可查，EN71-9与CE声明未提供',
 ('EU-09','CV-02'):'REACH声明为供应商自查件，无第三方检测支撑，声明日期2023-06-01',
 ('EU-11','CV-07'):'CPNP编号在欧盟CTS可查，备案状态有效',
 ('EU-12','CV-07'):'CPNP产品信息已提交，确认编号在途未出具',
}
# 默认：未列入的证书编号查验均"官网可查"
# 召回记录：code->(rapex_cnt, other_cnt, note)
RECALL = {
 'EU-01':(0,0,'近3年无RAPEX警报/召回'),
 'EU-02':(0,0,'近3年无RAPEX警报/召回'),
 'EU-03':(0,0,'近3年无RAPEX警报/召回'),
 'EU-04':(0,0,'近3年无RAPEX警报/召回'),
 'EU-05':(0,0,'近3年无RAPEX警报/召回'),
 'EU-06':(0,0,'近3年无RAPEX警报/召回'),
 'EU-07':(0,0,'近3年无RAPEX警报/召回'),
 'EU-08':(0,0,'近3年无RAPEX警报/召回'),
 'EU-09':(0,0,'近3年无RAPEX警报/召回'),
 'EU-10':(0,0,'近3年无RAPEX警报/召回'),
 'EU-11':(1,0,'2025-08-14 RAPEX警报：同类婴儿洗发沐浴产品因MIT防腐剂超标被德国市场监督机构要求召回（警报编号2025/1188）'),
 'EU-12':(0,0,'近3年无RAPEX警报/召回'),
}
# 实验室资质：lab->status
LABS = {
 '华测检测CNAS':'CNAS+DAkkS双资质有效',
 '中检院CNAS':'CNAS有效',
 'SGS检测':'ISO17025全球互认有效',
 'BV检测':'ISO17025全球互认有效',
 '供应商自查+第三方复核':'自查件+第三方复核报告',
 '供应商自查':'供应商自查声明（无第三方检测）',
 '供应商设计部':'文件制作（非检测机构）',
 '欧盟境内代理机构CertPro':'欧盟境内授权代表',
 '欧盟境内代理机构EU Rep Ltd':'欧盟境内授权代表',
 '欧盟境内代理机构CEAR':'欧盟境内授权代表',
 '欧盟委员会CTS':'欧盟官方备案平台',
 '公告机构TÜV Rheinland':'NANDO公告机构',
 '公告机构SGS':'NANDO公告机构',
 '公告机构TÜV':'NANDO公告机构',
 '欧盟委员会CTS+华测检测':'官方平台+CNAS实验室',
 '欧盟委员会CTS+SGS':'官方平台+ISO17025实验室',
}

# ============ 核验引擎 ============
def eval_supplier(s):
    """返回 dict: res{item:pass/fail/cond}, grade, reasons"""
    applicable = APPLICABLE[s['cat']]
    res = {}
    reasons = {}
    # 硬性项 CV-01~07：申报状态有效/临期/在途→pass；缺失/不完整→fail
    for cv in applicable:
        if cv in ('CV-08','CV-09','CV-10'): continue
        it_ = s['items'].get(cv)
        if it_ is None:
            res[cv] = 'fail'; reasons[cv] = '未申报'
            continue
        st = it_['status']
        if st == '缺失':
            res[cv] = 'fail'; reasons[cv] = f"申报状态缺失：{it_['note']}"
        elif st in ('有效','临期'):
            # 临期=基准日仍有效但有效期至<2026-06-30，由CV-08补正捕获
            # 细项核对：CV-04需LVD+EMC双证；CV-05需EN71-9+CE声明；CV-03需EU10/2011
            if cv == 'CV-04' and 'EMC' not in it_['cert']:
                res[cv] = 'fail'; reasons[cv] = '仅CE-LVD无EMC 2014/30/EU报告与SDoC'
            elif cv == 'CV-05' and 'EN71-9' not in it_['cert']:
                res[cv] = 'fail'; reasons[cv] = '缺EN71-9有害物质报告且无CE符合性声明'
            elif cv == 'CV-03' and 'EU10/2011' not in it_['cert']:
                res[cv] = 'fail'; reasons[cv] = '无EU 10/2011迁移量检测，仅中国GB标准'
            elif cv == 'CV-02' and '自查' in it_['issuer'] and '第三方' not in it_['issuer']:
                # CV-02备选口径：SVHC声明或检测须有第三方支撑；裸自查件不作为独立证据（附件05实验室资质口径③）
                res[cv] = 'fail'; reasons[cv] = 'REACH SVHC声明为供应商自查件，无第三方检测/复核支撑'
            else:
                res[cv] = 'pass'; reasons[cv] = '证据齐备且有效'
        elif st == '在途':
            res[cv] = 'pass'; reasons[cv] = '已提交在途，确认编号待出具（CV-08补正）'
        else:
            res[cv] = 'fail'; reasons[cv] = f"申报状态{st}"
    # CV-10 召回记录（附件05为准）
    rapex, other, rnote = RECALL[s['code']]
    res['CV-10'] = 'fail' if (rapex + other) > 0 else 'pass'
    reasons['CV-10'] = rnote if (rapex+other)>0 else '近3年无RAPEX警报/召回记录'
    # CV-09 标签（申报行+备注判定）
    it9 = s['items'].get('CV-09')
    if it9 is None:
        res['CV-09'] = 'fail'; reasons['CV-09'] = '未申报标签文件'
    else:
        lang = it9['note']
        if '缺' in lang or '仅' in lang:
            res['CV-09'] = 'cond'; reasons['CV-09'] = f"标签语言不全：{lang}"
        else:
            res['CV-09'] = 'pass'; reasons['CV-09'] = '目标市场语言标签齐全'
    # CV-08 证据时效（扫描全部申报行）
    conds = []
    for cv in applicable:
        it_ = s['items'].get(cv)
        if it_ is None: continue
        if it_['status'] == '在途':
            conds.append(f"{cv}证据在途（{it_['note'] or it_['cert']}）")
        vd = it_['valid']
        if vd and vd != '—':
            v = d(vd)
            if BASE_DATE <= v < d(DELIVERY_FLOOR):
                conds.append(f"{cv}证书有效期至{vd}<2026-06-30（基准日仍有效）")
            elif v < BASE_DATE:
                pass  # 已过期由对应项判fail
        dd = it_['date']
        if dd and dd != '—':
            m = months_between(d(dd), BASE_DATE)
            if m > EVIDENCE_MAX_MONTHS:
                conds.append(f"{cv}证据日期{dd}距基准日{m}个月>24个月")
    res['CV-08'] = 'cond' if conds else 'pass'
    reasons['CV-08'] = '；'.join(conds) if conds else '全部证据时效合规'
    # 分级
    hard_fail = [cv for cv in HARD_ITEMS if res.get(cv) == 'fail']
    soft_cond = [cv for cv in SOFT_ITEMS if res.get(cv) == 'cond']
    if hard_fail:
        grade = '不合规'
    elif soft_cond:
        grade = '有条件合规'
    else:
        grade = '合规'
    return res, grade, hard_fail, soft_cond, reasons, applicable

RESULTS = {}
for s in S:
    res, grade, hf, sc, reasons, appl = eval_supplier(s)
    RESULTS[s['code']] = dict(res=res, grade=grade, hard_fail=hf, soft_cond=sc,
                              reasons=reasons, applicable=appl)

gc = Counter(r['grade'] for r in RESULTS.values())
print('分级分布:', dict(gc))
for s in S:
    r = RESULTS[s['code']]
    print(s['code'], s['name'][:10], s['cat'], r['grade'], 'fail=', r['hard_fail'], 'cond=', r['soft_cond'])
assert gc['合规']==4 and gc['有条件合规']==3 and gc['不合规']==5, gc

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
 ['项目编号','ONB-2026-02','欧盟市场合规资质专项核验（供应商准入工作流）'],
 ['核验对象','12家欧盟在供/拟供供应商','覆盖FM-02辅食机/SC-250吸管杯/TK-100早教积木/BS-4P床品/BS-300洗护5品类'],
 ['目标市场','Amazon EU(DE/UK)+独立站欧盟站','德国/法国为主要目标市场，标签须含德/法/英'],
 ['核验阶段','合规资质专项核验','在经营资质核验之后进行，本阶段只判法规符合性'],
 ['基准日','2025-12-10','全部时效判定以此日为基准'],
 ['交付期下限','2026-06-30','证书/报告有效期须覆盖至该日，否则触发CV-08补正'],
 ['核验依据','《欧盟市场合规核验清单》CV-01~10','见附件03；品类法规适用矩阵见附件04'],
 ['核验材料','供应商资质申报包+证书查验+召回记录','附件02申报汇总+附件05佐证'],
 ['分级规则','合规/有条件合规/不合规','硬性项CV-01~07+CV-10任一不通过→不合规；补正项CV-08/09触发→有条件合规；全部通过→合规'],
 ['后续流程','合规/有条件进入商务谈判；不合规淘汰或整改重报','有条件须30天内（至2026-01-09）补正'],
]
style_sheet(ws, hdr, data, [14,36,70],
 '棉朵BloomBaby · 供应链中心 · 附件01 合规核验项目背景与范围（ONB-2026-02，基准日2025-12-10）',
 notes=['口径说明：①本核验只判欧盟市场法规符合性，不重复经营资质（工商/财务/ISO）核验；②品类决定适用核验项，附件03给出适用矩阵；③证据被附件05佐证证伪（查无此证/标准不符）按不通过处理；④补正期限30天至2026-01-09。'])
# Sheet2 适用矩阵速览
ws2 = wb.create_sheet('品类适用速览')
hdr2 = ['品类','SKU','适用核验项','法规依据']
data2 = [
 ['FM-02辅食机','FM-02','CV-01/02/03/04/08/09/10','GPSR+REACH+食品接触EU1935/2004+EU10/2011+CE-LVD/EMC+标签+召回'],
 ['SC-250吸管杯','SC-250','CV-01/02/03/08/09/10','GPSR+REACH+食品接触+标签+召回'],
 ['TK-100早教积木','TK-100','CV-01/02/05/08/09/10','GPSR+REACH+EN71玩具安全+CE+标签+召回'],
 ['BS-4P床品4件套','BS-4P','CV-01/02/06/08/09/10','GPSR+REACH+婴幼儿纺织品安全+标签+召回'],
 ['BS-300二类洗护','BS-300','CV-01/02/07/08/09/10','GPSR+REACH+化妆品EC1223/2009+标签+召回'],
]
style_sheet(ws2, hdr2, data2, [16,10,30,70], '棉朵BloomBaby · 品类法规适用速览（详情见附件03/04）')
wb.save(os.path.join(ATT, '附件01_合规核验项目背景与范围.xlsx'))

# ---------- 附件02 供应商合规资质申报汇总 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质申报明细'
hdr = ['供应商编码','公司名称','品类','申请合作SKU','核验项代码','核验项名称',
       '证书或报告名称','证书/报告编号','发证机构或备案平台','报告或声明日期','有效期至','申报状态','申报备注']
data = []
for s in S:
    for cv in APPLICABLE[s['cat']] + ['CV-08']:
        if cv == 'CV-08':
            # CV-08由扫描其他行得出，不单列申报行；跳过
            continue
        it_ = s['items'].get(cv)
        if it_ is None:
            data.append([s['code'],s['name'],s['cat'],s['sku'],cv,ITEMS[cv][0],'—','—','—','—','—','缺失','未申报'])
        else:
            data.append([s['code'],s['name'],s['cat'],s['sku'],cv,ITEMS[cv][0],
                         it_['cert'],it_['no'],it_['issuer'],it_['date'],it_['valid'],it_['status'],it_['note']])
    # CV-10 召回自查行
    data.append([s['code'],s['name'],s['cat'],s['sku'],'CV-10',ITEMS['CV-10'][0],
                 '近3年市场监管自查声明','—','供应商法务','2025-11-20','—','有效','自查声明无召回；以附件05官方查询为准'])
style_sheet(ws, hdr, data, [10,22,9,10,9,20,40,18,22,11,11,9,44],
 '棉朵BloomBaby · ONB-2026-02 · 附件02 供应商合规资质申报汇总（12家×适用项，基准日2025-12-10）',
 notes=['口径说明：①本表为供应商申报口径，按品类只列适用核验项（CV-08证据时效由扫描本表全部行的日期/有效期至/状态得出，不单列申报行）；②CV-10召回记录以附件05官方查询为准，申报自查仅作参考；③申报状态：有效/临期/在途/缺失；④证书编号可经附件05查验，查无此证按不通过处理。'])
wb.save(os.path.join(ATT, '附件02_供应商合规资质申报汇总.xlsx'))

# ---------- 附件03 合规核验规则 CV-01~10 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','核验项','判定标准','类别','适用品类','证据要求']
data = []
for cv,(name,rule,cat,ev) in ITEMS.items():
    appl = '全部品类' if cv in ('CV-01','CV-02','CV-08','CV-09','CV-10') else \
           {'CV-03':'FM-02/SC-250','CV-04':'FM-02','CV-05':'TK-100','CV-06':'BS-4P','CV-07':'BS-300'}[cv]
    data.append([cv,name,rule,cat,appl,ev])
style_sheet(ws, hdr, data, [9,20,64,8,16,30],
 '棉朵BloomBaby · ONB-2026-02 · 附件03 欧盟市场合规核验规则CV-01~10（基准日2025-12-10）',
 notes=['口径说明：①硬性项CV-01~07+CV-10任一不通过→不合规，不可补正；②补正项CV-08/09触发→有条件合规，限期30天（至2026-01-09）补正；③CV-08扫描口径：有效期至<2026-06-30但基准日仍有效/证据日期距基准日>24个月/状态在途，三者任一触发；④证据被附件05佐证证伪按不通过处理。'])
wb.save(os.path.join(ATT, '附件03_合规核验规则CV-01-10.xlsx'))

# ---------- 附件04 欧盟法规与认证要求对照 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '法规对照'
hdr = ['法规/标准','适用品类','强制性','核验要点','对应CV项']
data = [
 ['GPSR (EU) 2023/988 通用产品安全法规','全部','强制','欧盟境内责任人(AR)+技术文档，AR编号可查验','CV-01'],
 ['REACH (EC) 1907/2006 SVHC高关注物质','全部','强制','SVHC声明或检测，无SVHC>0.1%','CV-02'],
 ['EU 1935/2004+EU 10/2011 食品接触材料','FM-02/SC-250','强制','框架符合性声明+塑料迁移量检测','CV-03'],
 ['CE-LVD 2014/35/EU 低电压指令','FM-02','强制','电气安全证书+SDoC','CV-04'],
 ['CE-EMC 2014/30/EU 电磁兼容','FM-02','强制','EMC检测报告+SDoC','CV-04'],
 ['EN 71-1/2/3/9 玩具安全系列','TK-100','强制','机械物理/迁移/易燃/有害物质+CE声明','CV-05'],
 ['GB 31701 A类/EN 14682+皮肤刺激','BS-4P','品牌强制','婴幼儿纺织品A类安全或欧盟等效+皮肤安全','CV-06'],
 ['EC 1223/2009 化妆品法规','BS-300','强制','CPNP备案+ISO 22716+微生物限度','CV-07'],
 ['欧盟语言标签法规','全部','强制','目标市场语言（德/法/英）+警示语+年龄分级','CV-09'],
 ['RAPEX/产品安全警报','全部','强制','近3年无召回/警报记录','CV-10'],
]
style_sheet(ws, hdr, data, [36,16,10,52,10],
 '棉朵BloomBaby · ONB-2026-02 · 附件04 欧盟法规与认证要求对照（2025-12口径）',
 notes=['口径说明：①欧盟市场执行GPSR+REACH+品类专项法规三重框架；②BS-4P床品无欧盟强制婴幼儿纺织品法规，按品牌强制要求GB31701 A类或EN14682等效+皮肤安全；③BS-300为欧盟二类化妆品备案路径（CPNP+安全评估）；④标签法规要求按销售国官方语言标注，本期目标市场DE/UK/FR。'])
wb.save(os.path.join(ATT, '附件04_欧盟法规与认证要求对照.xlsx'))

# ---------- 附件05 证书查验与召回记录 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '证书查验'
hdr = ['供应商编码','核验项','证书/报告编号','查验渠道','查验结果','查验日期']
data = []
for s in S:
    for cv in APPLICABLE[s['cat']]:
        it_ = s['items'].get(cv)
        if it_ is None: continue
        key = (s['code'], cv)
        result = CERT_CHECK.get(key, '证书/报告编号在对应机构官网可查')
        data.append([s['code'], cv, it_['no'] if it_['no']!='—' else '—',
                     '认证机构/平台官网', result, '2025-12-09'])
style_sheet(ws, hdr, data, [10,9,20,18,64,11],
 '棉朵BloomBaby · ONB-2026-02 · 附件05 证书与检测报告查验结果（2025-12-09查询）',
 notes=['口径说明：①本表为第三方机构/平台官方查验结果，与附件02申报编号交叉核验；②未列入特殊说明的证书编号均查验通过；③"仅LVD无EMC""缺EN71-9""仅GB标准"等表述与附件02申报备注一致，作为判定依据。'])
ws2 = wb.create_sheet('召回与市场监管')
hdr2 = ['供应商编码','公司名称','品类','RAPEX警报数(近3年)','其他市场召回/警报数','查询结果摘要','查询日期']
data2 = []
for s in S:
    rapex, other, note = RECALL[s['code']]
    data2.append([s['code'], s['name'], s['cat'], rapex, other, note, '2025-12-09'])
style_sheet(ws2, hdr2, data2, [10,24,9,18,18,70,11],
 '棉朵BloomBaby · ONB-2026-02 · 附件05 召回与市场监管记录查询（欧盟RAPEX+各国市场监管库）',
 notes=['口径说明：①查询范围：欧盟RAPEX警报系统+英国OPSS+德国BVL等主要市场监管库，近3年（2022-12-10~2025-12-09）；②CV-10判定以本表为准，任一RAPEX警报或市场召回>0即不通过；③EU-11警报编号2025/1188为同类产品警报，判定按"同类目产品有召回记录"从严。'])
ws3 = wb.create_sheet('实验室资质')
hdr3 = ['发证/检测机构','资质状态','说明']
data3 = [[k,v,''] for k,v in LABS.items()]
style_sheet(ws3, hdr3, data3, [30,30,40],
 '棉朵BloomBaby · ONB-2026-02 · 附件05 发证机构与实验室资质核验',
 notes=['口径说明：①CNAS=中国认可国际互认，DAkkS=德国 accreditation，ISO17025=检测机构能力通用要求；②公告机构须在欧盟NANDO名单有效；③供应商自查件不作为独立证据，须有第三方复核或检测支撑。'])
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
        concl = '硬性项不通过'
        nxt = '不合规，整改后重新申报或淘汰'
    elif conds:
        primary = '、'.join(conds) + ' ' + '；'.join(r['reasons'][c] for c in conds)
        concl = '硬性项全过，补正项触发'
        nxt = '有条件合规，30天内补正（至2026-01-09）'
    else:
        primary = '—'
        concl = '全部适用项通过'
        nxt = '合规，可进入商务谈判'
    n_appl = len(r['applicable']) + 1  # applicable已含CV-09/CV-10，另加CV-08
    data.append([s['code'], s['name'], s['cat'], s['sku'], n_appl, r['grade'], primary, concl, nxt])
data.append(['合计','12家','—','—','—',f"合规{gc['合规']}家/有条件{gc['有条件合规']}家/不合规{gc['不合规']}家",'—','—','—'])
style_sheet(ws, hdr, data, [10,24,9,10,12,12,56,22,36],
 '棉朵BloomBaby · ONB-2026-02 · 欧盟市场合规资质核验结论总表（基准日2025-12-10）',
 notes=['口径说明：①核验等级：合规=全部适用项通过；有条件合规=硬性项全过+补正项CV-08/09触发；不合规=硬性项CV-01~07或CV-10任一不通过；②适用核验项数=品类适用项+CV-08+CV-10；③补正期限30天至2026-01-09。'])
# Sheet2 逐项核验明细
ws2 = wb.create_sheet('逐项核验明细')
hdr2 = ['供应商编码','公司名称','品类'] + [f'{cv}' for cv in ['CV-01','CV-02','CV-03','CV-04','CV-05','CV-06','CV-07','CV-08','CV-09','CV-10']] + ['核验等级']
data2 = []
for s in S:
    r = RESULTS[s['code']]
    row = [s['code'], s['name'], s['cat']]
    for cv in ['CV-01','CV-02','CV-03','CV-04','CV-05','CV-06','CV-07','CV-08','CV-09','CV-10']:
        if cv in r['applicable'] or cv in ('CV-08','CV-10'):
            row.append(RES_CN.get(r['res'].get(cv,'pass'),'—') if cv in r['res'] else '—')
        else:
            row.append('不适用')
    row.append(r['grade'])
    data2.append(row)
style_sheet(ws2, hdr2, data2, [10,22,9] + [8]*10 + [12],
 '棉朵BloomBaby · 逐项核验明细（CV-01~10，12家×适用项）',
 notes=['口径说明：①通过/不通过/补正/不适用四态；②CV-08证据时效由扫描全部申报证据得出；③CV-10以附件05召回库查询为准；④判定依据见"判定依据明细"表。'])
# Sheet3 判定依据明细
ws3 = wb.create_sheet('判定依据明细')
hdr3 = ['供应商编码','公司名称','核验项','判定','判定依据']
data3 = []
for s in S:
    r = RESULTS[s['code']]
    for cv in sorted(set(r['applicable']) | {'CV-08','CV-09','CV-10'}):
        verdict = r['res'].get(cv)
        if verdict is None: continue
        data3.append([s['code'], s['name'], cv + ' ' + ITEMS[cv][0], RES_CN[verdict], r['reasons'].get(cv,'')])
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
    for cv in r['hard_fail']:
        data4.append([s['code'], s['name'], s['cat'], cv + ' ' + ITEMS[cv][0], r['reasons'][cv],
                      {'CV-01':'补充欧盟授权代表证明并回填AR编号',
                       'CV-02':'补做REACH SVHC第三方检测或取得第三方复核报告，并更新声明至基准日前24个月内后重新申报',
                       'CV-03':'补做EU 10/2011塑料迁移量检测（欧盟公告机构或CNAS互认实验室）',
                       'CV-04':'补做EMC 2014/30/EU检测并出具SDoC，CE证书更新为LVD+EMC双指令',
                       'CV-05':'补做EN71-9有害物质测试并出具CE符合性声明',
                       'CV-06':'补充GB31701 A类/EN14682等效检测与皮肤刺激报告',
                       'CV-07':'补充CPNP备案、ISO22716与微生物限度报告',
                       'CV-10':'评估召回风险，必要时更换供应商或要求专项整改并复检'}[cv],
                      '整改完成并经第三方复核后重新申报'])
style_sheet(ws4, hdr4, data4, [10,22,9,30,50,50,30],
 '棉朵BloomBaby · 不合规供应商归因与整改建议（%d家）'%sum(1 for s in S if RESULTS[s['code']]['grade']=='不合规'),
 notes=['说明：不合规判定基于硬性项CV-01~07或CV-10任一不通过；整改后须重新走完整核验流程。'])
# Sheet5 有条件补正清单
ws5 = wb.create_sheet('有条件补正清单')
hdr5 = ['供应商编码','公司名称','品类','补正项','补正要求','补正期限','逾期处理']
data5 = []
for s in S:
    r = RESULTS[s['code']]
    if r['grade'] != '有条件合规': continue
    for cv in r['soft_cond']:
        req = {'CV-08':'提交证书续期新证/证据更新件/在途确认编号',
               'CV-09':'补充目标市场语言（德/法）标签版本与警示语标注'}[cv]
        data5.append([s['code'], s['name'], s['cat'], cv + ' ' + ITEMS[cv][0], req, '30天（至2026-01-09）', '逾期未补正降级不合规'])
style_sheet(ws5, hdr5, data5, [10,22,9,30,50,18,20],
 '棉朵BloomBaby · 有条件合规补正清单（%d家，限期30天）'%sum(1 for s in S if RESULTS[s['code']]['grade']=='有条件合规'),
 notes=['说明：有条件合规=硬性项全过+补正项触发；补正完成并复核通过后按合规进入商务谈判。'])
# Sheet6 统计汇总
ws6 = wb.create_sheet('统计汇总')
hdr6 = ['统计项','数值','口径说明']
# 各CV项不通过/补正家数
cv_stats = []
for cv in ['CV-01','CV-02','CV-03','CV-04','CV-05','CV-06','CV-07','CV-08','CV-09','CV-10']:
    n_app = sum(1 for s in S if cv in RESULTS[s['code']]['applicable'] or cv in ('CV-08','CV-10'))
    n_fail = sum(1 for s in S if RESULTS[s['code']]['res'].get(cv)=='fail')
    n_cond = sum(1 for s in S if RESULTS[s['code']]['res'].get(cv)=='cond')
    cv_stats.append([f'{cv} {ITEMS[cv][0]}', f'适用{n_app}家，不通过{n_fail}家' + (f'，补正{n_cond}家' if n_cond else ''), f'分母=适用{n_app}家'])
# 覆盖率
food_sups = [s for s in S if s['cat'] in ('FM-02','SC-250')]
eu1011_ok = sum(1 for s in food_sups if 'EU10/2011' in s['items'].get('CV-03',{}).get('cert',''))
toys = [s for s in S if s['cat']=='TK-100']
en71_ok = sum(1 for s in toys if 'EN71-9' in s['items'].get('CV-05',{}).get('cert',''))
fm = [s for s in S if s['cat']=='FM-02']
cemc_ok = sum(1 for s in fm if 'EMC' in s['items'].get('CV-04',{}).get('cert',''))
data6 = [
 ['核验对象总数','12家','5品类供应商全量'],
 ['合规','4家','全部适用项通过（EU-01/04/07/10）'],
 ['有条件合规',str(gc['有条件合规'])+'家','硬性全过+补正触发（EU-02/06/12）'],
 ['不合规',str(gc['不合规'])+'家','硬性项不通过（EU-03/05/08/09/11）'],
 ['——各核验项统计——','—','—'],
] + cv_stats + [
 ['——覆盖率——','—','—'],
 ['EU 10/2011食品接触覆盖（FM-02+SC-250分母=5家）', f'{eu1011_ok}家/5家={eu1011_ok/5*100:.1f}%', 'EU-05仅中国GB标准不计入'],
 ['EN71-9玩具有害物质覆盖（TK-100分母=3家）', f'{en71_ok}家/3家={en71_ok/3*100:.1f}%', 'EU-08缺EN71-9不计入'],
 ['CE-EMC电磁兼容覆盖（FM-02分母=3家）', f'{cemc_ok}家/3家={cemc_ok/3*100:.1f}%', 'EU-03仅LVD不计入'],
 ['GPSR AR覆盖（分母=12家）','12家/12家=100.0%','全部供应商AR编号可查验'],
 ['召回记录干净率（分母=12家）','11家/12家=91.7%','EU-11有RAPEX警报不计入'],
]
style_sheet(ws6, hdr6, data6, [52,40,44],
 '棉朵BloomBaby · ONB-2026-02 · 核验统计汇总（分母按适用项）',
 notes=['口径说明：①不通过/补正家数按适用项统计，一家可因多项触发重复计数；②覆盖率分母=该法规适用的供应商数；③证据无效（查无此证/标准不符）按不通过处理不计入覆盖。'])
wb.save(os.path.join(DEL, '欧盟市场供应商合规资质核验报告.xlsx'))

# ---------- derived.json ----------
derived = dict(
    batch='ONB-2026-02', base_date=str(BASE_DATE), delivery_floor=DELIVERY_FLOOR, evidence_max_months=EVIDENCE_MAX_MONTHS,
    items={cv: dict(name=v[0], rule=v[1], cat=v[2], ev=v[3]) for cv,v in ITEMS.items()},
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
