#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057045137297152 · 消费者与数据合规工作流/记录数据合规证据
生成：
  attachments/附件01_合规证据线索清单.xlsx（46条）
  attachments/附件02_证据有效性核验规则.xlsx（EV-RULE-001~009+基准表）
  attachments/附件03_个人信息处理活动清单摘录.xlsx（49条，沿用任务1口径）
  attachments/附件04_DSR工单记录.xlsx（24条）
  attachments/附件05_同意与撤回记录样本.xlsx（30条）
  deliverables/数据合规证据台账.xlsx
  tmp/derived.json
基准日：2025-11-01
"""
import json
from pathlib import Path
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057045137297152')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
T1 = Path('/Users/pray/project/xpert/answers/7705056796021395234')
for d in (ATT,DEL,TMP): d.mkdir(parents=True, exist_ok=True)
BASE = date(2025,11,1)

# ================= 附件03：处理活动清单（读任务1交付物） =================
wb1 = openpyxl.load_workbook(T1/'deliverables/个人信息处理活动识别清单.xlsx')
ws1 = wb1['处理活动清单']
ACTS=[]
for r in ws1.iter_rows(min_row=4, values_only=True):
    if r[0] and str(r[0]).startswith('PIA-'):
        ACTS.append(dict(id=r[0], sys=r[2], dept=r[3], subject=r[4], cats=r[5],
                         sens=r[6], purpose=r[7], basis=r[8], recv=r[10],
                         cb=r[11], ret=r[12], risk=r[13], gap=r[14]))
ACT_KEYS = {(a['sys'],a['purpose']) for a in ACTS}
HIGH_RISK = [a for a in ACTS if a['risk']=='高']
print('activities loaded:',len(ACTS),'high-risk:',len(HIGH_RISK))

# ================= 附件02：核验规则 =================
RULES = [
 ('EV-RULE-001','证据类型','证据分10类：同意记录、数据处理协议（DPA）、评估记录（DPIA/PIA）、删除执行记录、数据主体请求（DSR）处理记录、数据泄露事件记录、隐私政策/告知文本版本、培训记录、系统审计日志、授权文件'),
 ('EV-RULE-002','必备要素','同意记录=用户标识+同意类型+同意时间+证据载体+版本；DPA=双方主体+处理范围+签署日期+有效期；评估记录=评估对象+风险判定+结论+评估日期；删除执行记录=删除范围+执行时间+验证方式；DSR记录=请求类型+法定时限+完成时间+处理结果；泄露事件记录=发现时间+影响范围+处置措施+报送记录；政策版本=版本号+生效日期+覆盖范围；培训记录=参与人员+培训日期+内容+签到/完成凭证；审计日志=系统+操作时间+操作人+操作结果；授权文件=授权人+授权范围+授权日期+签署/截图凭证'),
 ('EV-RULE-003','时效规则','同意记录：长期有效至撤回；DPA：合同有效期内（有效期至≥基准日）；评估记录：评估日期起12个月内；培训记录：培训日期起12个月内；政策版本：须为现行生效版本（见基准表）；删除执行记录/DSR记录/泄露事件记录/审计日志：永久有效'),
 ('EV-RULE-004','DSR法定时限','按数据主体地区适用法域时限：欧盟（GDPR）=30个日历日；美国加州（CPRA）=45个日历日；中国（PIPL）=15个工作日；墨西哥（LFPDPPP）=20个工作日；其他地区=30个日历日（公司SLA）；工作日=周一至周五'),
 ('EV-RULE-005','核验结论与优先级','核验结论五档：有效、要素缺失、已过期、引用不符、重复提交。判定优先级：引用不符>重复提交>要素缺失>已过期>有效；"引用不符"=对应系统/处理活动在附件03清单中不存在（含已剔除未登记的目的）；"重复提交"=同一证据（类型+证据名称+签署/形成方）被多部门重复提交，后提交件判重复'),
 ('EV-RULE-006','证据覆盖要求','风险等级=高的处理活动须至少1条"有效"证据覆盖（证据类型限同意记录/DPA/评估记录/授权文件/政策版本，且对应系统+处理活动精确匹配）；风险等级=中/低的活动建议覆盖；覆盖判定仅计"有效"结论证据'),
 ('EV-RULE-007','DSR时效核验口径','完成时间-提交时间≤法定时限→时限内；>法定时限→超期；无完成时间且基准日已超法定时限→超期（未完成）；无完成时间且未超时限→处理中（未到期）；证据附件编号="缺失"的工单单独标记'),
 ('EV-RULE-008','同意记录核验口径','同意记录须满足：用户标识+同意类型+同意时间+证据载体+版本五要素；撤回时间早于同意时间判"时间倒置"异常；证据载体须为法定载体（double opt-in邮件/页面勾选日志/关键词回复截图/Cookie同意横幅日志）；版本须为现行v1.0；同一（用户标识+同意类型+渠道）多条记录仅最新一条有效，其余判重复'),
 ('EV-RULE-009','台账字段与处置建议','台账逐条记录：证据编号/类型/对应活动/要素核验/时效核验/对象核验/重复核验/最终结论/缺陷说明/处置建议；要素缺失→限期5个工作日补齐；已过期→启动更新流程；引用不符→退回提交部门更正；重复提交→合并保留先提交件；DSR超期→纳入整改清单并报告法务负责人'),
]
BASELINE = [
 ('现行隐私政策版本基准','Shopify美国站隐私政策=v3.2（2025-08-15生效）；Shopify欧洲站隐私政策=v2.8（2025-09-01生效）；门店隐私政策（北美3店）=v1.0（2024-12-01生效）；员工个人信息告知书=v1.3（2025-01-10生效）；客服工单处理告知=v1.1（2025-05-15生效）'),
 ('现行同意文本版本','营销订阅与广告受众同意文本=v1.0（2025-03-01生效）'),
 ('证据保管要求','证据文件统一保管于法务部SharePoint/证据库，保留期限不少于对应处理活动留存期限；纸质件扫描归档'),
]

# ================= 附件01：证据线索 46条 =================
# (id, dept, type, ref, name, date, ver_exp, elements_present(list), note)
# elements_present 为 EV-RULE-002 必备要素中实际具备的项
REQ = {
 '同意记录':['用户标识','同意类型','同意时间','证据载体','版本'],
 '数据处理协议（DPA）':['双方主体','处理范围','签署日期','有效期'],
 '评估记录（DPIA/PIA）':['评估对象','风险判定','结论','评估日期'],
 '删除执行记录':['删除范围','执行时间','验证方式'],
 '数据主体请求（DSR）处理记录':['请求类型','法定时限','完成时间','处理结果'],
 '数据泄露事件记录':['发现时间','影响范围','处置措施','报送记录'],
 '隐私政策/告知文本版本':['版本号','生效日期','覆盖范围'],
 '培训记录':['参与人员','培训日期','内容','签到/完成凭证'],
 '系统审计日志':['系统','操作时间','操作人','操作结果'],
 '授权文件':['授权人','授权范围','授权日期','签署/截图凭证'],
}
CLUES = [
 # ---- 有效 28 ----
 ('CL-001','法务部','数据处理协议（DPA）','SYS-01·支付结算','Stripe支付处理协议','2025-03-01','有效期至2027-03-01',['双方主体','处理范围','签署日期','有效期'],''),
 ('CL-002','法务部','数据处理协议（DPA）','SYS-09·营销触达','Klaviyo邮件营销平台DPA','2025-02-15','有效期至2027-02-15',['双方主体','处理范围','签署日期','有效期'],''),
 ('CL-003','法务部','数据处理协议（DPA）','SYS-08·消费者工单处理','Zendesk客服平台DPA','2025-04-01','有效期至2026-12-31',['双方主体','处理范围','签署日期','有效期'],''),
 ('CL-004','品牌营销中心','同意记录','SYS-09·营销触达','邮件订阅double opt-in抽样记录（2025Q3）','2025-09-15','','用户标识；同意类型；同意时间；证据载体；版本','载体=double opt-in确认邮件'),
 ('CL-005','品牌营销中心','同意记录','SYS-10·营销触达','SMS opt-in关键词回复抽样记录（2025Q3）','2025-09-20','','用户标识；同意类型；同意时间；证据载体；版本','载体=关键词回复截图'),
 ('CL-006','品牌营销中心','同意记录','SYS-12·广告受众上传','Meta Custom Audience上传授权抽样记录','2025-08-30','','用户标识；同意类型；同意时间；证据载体；版本','载体=页面勾选日志'),
 ('CL-007','数据中心','评估记录（DPIA/PIA）','SYS-11·网站行为分析','GA4数据处理影响评估','2025-06-20','','评估对象；风险判定；结论；评估日期','结论=低风险，已落实同意横幅'),
 ('CL-008','数据中心','评估记录（DPIA/PIA）','SYS-12·广告受众上传','广告受众上传PIA','2025-07-10','','评估对象；风险判定；结论；评估日期','结论=中风险，限同意用户'),
 ('CL-009','客户服务部','数据主体请求（DSR）处理记录','跨系统','2025Q3删除请求处理批次记录','2025-09-30','','请求类型；法定时限；完成时间；处理结果','含12件删除请求'),
 ('CL-010','客户服务部','数据主体请求（DSR）处理记录','跨系统','2025Q3访问请求处理批次记录','2025-09-28','','请求类型；法定时限；完成时间；处理结果','含9件访问请求'),
 ('CL-011','供应链中心','删除执行记录','SYS-13·订单履约','2024年订单数据到期删除执行记录','2025-10-15','','删除范围；执行时间；验证方式','验证=抽样核查'),
 ('CL-012','品质与法规部','隐私政策/告知文本版本','SYS-17·会员管理','门店隐私政策（北美3店）v1.0','2024-12-01','现行版本v1.0',['版本号','生效日期','覆盖范围'],'覆盖订单履约+会员管理'),
 ('CL-013','品质与法规部','授权文件','SYS-05·达人合作管理','达人合作协议个人信息条款签署台账','2025-03-15','','授权人；授权范围；授权日期；签署/截图凭证','覆盖在签约达人'),
 ('CL-014','人力资源部','培训记录','全员','个人信息保护年度培训（2025-06）','2025-06-10','','参与人员；培训日期；内容；签到/完成凭证','全员112人完成'),
 ('CL-015','财务部','数据处理协议（DPA）','SYS-16·收付款管理','银行收付款数据处理协议','2025-01-10','有效期至2028-01-10',['双方主体','处理范围','签署日期','有效期'],''),
 ('CL-016','海外运营中心','数据处理协议（DPA）','SYS-06·订单履约','Mercado Libre平台数据处理条款','2025-05-20','长期有效（平台协议）',['双方主体','处理范围','签署日期','有效期'],''),
 ('CL-017','海外运营中心','数据处理协议（DPA）','SYS-03·订单履约','Amazon卖家数据处理条款','2025-06-01','长期有效（平台协议）',['双方主体','处理范围','签署日期','有效期'],''),
 ('CL-018','数据中心','系统审计日志','SYS-11·网站行为分析','GA4数据导出审批日志（2025Q3）','2025-10-01','','系统；操作时间；操作人；操作结果','含38条导出审批'),
 ('CL-019','品牌营销中心','同意记录','SYS-01·营销订阅管理','邮件订阅二次确认抽样记录','2025-09-25','','用户标识；同意类型；同意时间；证据载体；版本','载体=页面勾选日志'),
 ('CL-020','品牌营销中心','同意记录','SYS-02·营销订阅管理','欧洲站GDPR订阅同意抽样记录','2025-09-18','','用户标识；同意类型；同意时间；证据载体；版本','载体=double opt-in邮件'),
 ('CL-021','数据中心','评估记录（DPIA/PIA）','SYS-12·广告效果归因','跨境传输评估（EU→US广告归因）','2025-08-05','','评估对象；风险判定；结论；评估日期','结论=可接受，已加密传输'),
 ('CL-022','供应链中心','删除执行记录','SYS-13·订单履约','WMS操作日志超期清理记录','2025-09-30','','删除范围；执行时间；验证方式','验证=日志抽查'),
 ('CL-023','客户服务部','数据主体请求（DSR）处理记录','跨系统','2025Q3更正请求处理批次记录','2025-09-29','','请求类型；法定时限；完成时间；处理结果','含7件更正请求'),
 ('CL-024','品质与法规部','隐私政策/告知文本版本','SYS-01·网站行为分析','Shopify美国站隐私政策v3.2','2025-08-15','现行版本v3.2',['版本号','生效日期','覆盖范围'],'覆盖5项目的'),
 ('CL-025','人力资源部','隐私政策/告知文本版本','SYS-15·招聘管理','员工个人信息告知书v1.3','2025-01-10','现行版本v1.3',['版本号','生效日期','覆盖范围'],'覆盖招聘管理+绩效管理'),
 ('CL-026','品牌营销中心','同意记录','SYS-12·广告受众上传','Google Customer Match上传授权抽样记录','2025-09-10','','用户标识；同意类型；同意时间；证据载体；版本','载体=页面勾选日志'),
 ('CL-027','法务部','数据处理协议（DPA）','SYS-12·广告受众上传','Meta广告平台数据处理条款','2025-04-10','有效期至2027-04-10',['双方主体','处理范围','签署日期','有效期'],''),
 ('CL-028','法务部','数据处理协议（DPA）','SYS-15·薪酬社保','薪酬外包服务DPA','2025-02-20','有效期至2027-02-20',['双方主体','处理范围','签署日期','有效期'],'覆盖工资/社保/银行账号处理'),
 # ---- 要素缺失 9 ----
 ('CL-029','法务部','数据处理协议（DPA）','SYS-10·营销触达','Twilio短信平台协议','2025-05-01','','双方主体；处理范围；签署日期','缺"有效期"要素'),
 ('CL-030','品牌营销中心','同意记录','SYS-09·营销触达','邮件订阅同意记录（2024批次）','2024-11-20','','用户标识；同意类型；同意时间；版本','缺"证据载体"要素'),
 ('CL-031','客户服务部','数据主体请求（DSR）处理记录','跨系统','2025Q2访问请求处理批次记录','2025-07-15','','请求类型；完成时间；处理结果','缺"法定时限"要素'),
 ('CL-032','法务部','数据处理协议（DPA）','SYS-05·订单履约','TikTok Shop平台数据条款','2025-07-01','','处理范围；签署日期；有效期','缺"双方主体"要素（仅平台方）'),
 ('CL-033','客户服务部','删除执行记录','SYS-08·消费者工单处理','2023年工单附件清理记录','2025-08-20','','删除范围；执行时间','缺"验证方式"要素'),
 ('CL-034','品质与法规部','数据泄露事件记录','跨系统','2025-08疑似异常登录事件记录','2025-08-22','','发现时间；影响范围；处置措施','缺"报送记录"要素'),
 ('CL-035','法务部','数据处理协议（DPA）','SYS-02·支付结算','Adyen欧洲支付协议','2025-03-15','有效期至2027-03-15',['双方主体','签署日期','有效期'],'缺"处理范围"要素'),
 ('CL-036','数据中心','评估记录（DPIA/PIA）','SYS-12·广告受众上传','受众上传评估（二期）','2025-09-05','','评估对象；结论；评估日期','缺"风险判定"要素'),
 ('CL-037','品质与法规部','授权文件','SYS-17·会员管理','门店会员服务协议签署台账','2025-06-01','','授权人；授权日期；签署/截图凭证','缺"授权范围"要素'),
 # ---- 已过期 5 ----
 ('CL-038','人力资源部','培训记录','全员','个人信息保护年度培训（2024-06）','2024-06-15','','参与人员；培训日期；内容；签到/完成凭证','培训距基准日>12个月'),
 ('CL-039','数据中心','评估记录（DPIA/PIA）','SYS-01·网站行为分析','Shopify数据处理评估（2023）','2024-03-10','','评估对象；风险判定；结论；评估日期','评估距基准日>12个月'),
 ('CL-040','法务部','数据处理协议（DPA）','SYS-13·订单履约','物流承运商数据处理协议','2024-10-01','有效期至2025-09-30',['双方主体','处理范围','签署日期','有效期'],'有效期已届满未续签'),
 ('CL-041','品质与法规部','隐私政策/告知文本版本','SYS-17·订单履约','门店隐私政策v0.9旧版','2023-11-01','现行版本v1.0',['版本号','生效日期','覆盖范围'],'非现行生效版本'),
 ('CL-042','海外运营中心','评估记录（DPIA/PIA）','SYS-05·达人合作管理','达人合作数据评估','2024-08-01','','评估对象；风险判定；结论；评估日期','评估距基准日>12个月'),
 # ---- 引用不符 2 ----
 ('CL-043','数据中心','评估记录（DPIA/PIA）','SYS-11·经营分析','Looker经营分析去标识化评估','2025-05-15','','评估对象；风险判定；结论；评估日期','引用目的"经营分析"未登记为处理活动（已剔除）'),
 ('CL-044','客户服务部','数据主体请求（DSR）处理记录','SYS-99·不存在系统','异常渠道DSR处理记录','2025-09-20','','请求类型；法定时限；完成时间；处理结果','对应系统SYS-99在附件03清单中不存在'),
 # ---- 重复提交 2 ----
 ('CL-045','品牌营销中心','数据处理协议（DPA）','SYS-09·营销触达','Klaviyo邮件营销平台DPA（副本）','2025-10-05','','双方主体；处理范围；签署日期；有效期','与CL-002同一证据重复提交'),
 ('CL-046','数据中心','数据处理协议（DPA）','SYS-08·消费者工单处理','Zendesk客服平台DPA（副本）','2025-10-08','','双方主体；处理范围；签署日期；有效期','与CL-003同一证据重复提交'),
]

# 判定元素是否齐全
def missing_elems(ctype, elems):
    if isinstance(elems,list): have=set(elems)
    else: have=set(elems.split('；')) if elems else set()
    return [e for e in REQ[ctype] if e not in have]

def is_expired(ctype, date_s, ver_s, name_s=''):
    """返回过期原因或None"""
    if ctype in ('培训记录','评估记录（DPIA/PIA）'):
        y,m,d = map(int,date_s.split('-'))
        if date(y,m,d) < date(2024,11,1): return '距基准日超12个月'
    if ctype=='数据处理协议（DPA）':
        if '有效期至' in ver_s:
            y,m,d = map(int,ver_s.replace('有效期至','').split('-'))
            if date(y,m,d) < BASE: return '有效期已届满'
    if ctype=='隐私政策/告知文本版本':
        import re
        vm=re.search(r'v[\d.]+',name_s) or re.search(r'v[\d.]+',date_s)
        bm=re.search(r'现行版本(v[\d.]+)',ver_s)
        if vm and bm and vm.group(0)!=bm.group(1): return '非现行生效版本'
    return None

def ref_ok(ref):
    if '·' not in ref: return True
    sys_,pur = ref.split('·',1)
    if sys_=='跨系统' or sys_=='全员': return True
    if sys_ not in {a['sys'] for a in ACTS}: return False
    if pur in ('隐私政策','不存在系统'): return True
    if (sys_,pur) not in ACT_KEYS: return False
    return True

clue_verdicts=[]
for cl in CLUES:
    cid,dept,ctype,ref,name,dt,ver,elems,note = cl
    miss = missing_elems(ctype,elems)
    exp = is_expired(ctype,dt,ver,name) if not miss else None
    rok = ref_ok(ref)
    # 重复：名称含"副本"且与先提交件同名
    dup = '副本' in name
    if not rok: verdict='引用不符'
    elif dup: verdict='重复提交'
    elif miss: verdict='要素缺失'
    elif exp: verdict='已过期'
    else: verdict='有效'
    defect = miss[0]+'等要素缺失' if miss else (exp or ('与先提交件重复' if dup else ''))
    clue_verdicts.append(dict(id=cid,dept=dept,type=ctype,ref=ref,name=name,date=dt,ver=ver,
        elems=elems,note=note,miss=miss,exp=exp,rok=rok,dup=dup,verdict=verdict,defect=defect))

from collections import Counter
print('clue verdicts:',Counter(v['verdict'] for v in clue_verdicts))

# ================= 附件04：DSR工单 24条 =================
def add_workdays(d,n):
    while n>0:
        d+=timedelta(days=1)
        if d.weekday()<5: n-=1
    return d
JUR = {'欧盟':'EU','美国加州':'CPRA','中国':'PIPL','墨西哥':'MX','其他':'OTH'}
LIMIT_D = {'EU':30,'CPRA':45,'OTH':30}
LIMIT_W = {'PIPL':15,'MX':20}
DSR = [
 # id, type, region, channel, submit, complete, result, evid, note
 ('DSR-001','删除','欧盟','邮件', '2025-08-15','2025-09-10','已删除并邮件确认','EV-DSR-001',''),
 ('DSR-002','访问','欧盟','邮件', '2025-09-01','2025-10-05','已提供数据副本','EV-DSR-002',''),
 ('DSR-003','更正','欧盟','Zendesk','2025-09-20','2025-10-18','已更正地址信息','EV-DSR-003',''),
 ('DSR-004','删除','欧盟','Shopify','2025-10-10',None,'处理中','EV-DSR-004',''),
 ('DSR-005','撤回同意','欧盟','邮件', '2025-08-28','2025-10-02','已撤回营销订阅','EV-DSR-005',''),
 ('DSR-006','可携带','欧盟','Shopify','2025-09-25',None,'处理中','EV-DSR-006',''),
 ('DSR-007','删除','美国加州','邮件', '2025-08-20','2025-09-30','已删除','EV-DSR-007',''),
 ('DSR-008','访问','美国加州','Zendesk','2025-09-10','2025-10-20','已提供副本','EV-DSR-008',''),
 ('DSR-009','删除','美国加州','Shopify','2025-09-25','2025-11-01','已删除','EV-DSR-009',''),
 ('DSR-010','更正','美国加州','邮件', '2025-10-05',None,'处理中','EV-DSR-010',''),
 ('DSR-011','删除','美国加州','Zendesk','2025-08-05','2025-09-25','已删除','EV-DSR-011',''),
 ('DSR-012','删除','中国','天猫国际','2025-09-10','2025-09-30','已删除','EV-DSR-012',''),
 ('DSR-013','访问','中国','京东国际','2025-09-25','2025-10-20','已提供副本','缺失','证据附件缺失'),
 ('DSR-014','更正','中国','客服邮箱','2025-10-20',None,'处理中','EV-DSR-014',''),
 ('DSR-015','删除','中国','天猫国际','2025-08-18','2025-09-15','已删除','EV-DSR-015',''),
 ('DSR-016','撤回同意','中国','邮件', '2025-10-20','2025-10-28','已撤回','EV-DSR-016',''),
 ('DSR-017','删除','墨西哥','Mercado Libre','2025-09-05','2025-09-29','已删除','EV-DSR-017',''),
 ('DSR-018','访问','墨西哥','Mercado Libre','2025-09-22','2025-10-25','已提供副本','EV-DSR-018',''),
 ('DSR-019','删除','墨西哥','邮件', '2025-10-08',None,'处理中','EV-DSR-019',''),
 ('DSR-020','更正','墨西哥','客服邮箱','2025-08-25','2025-09-19','已更正','EV-DSR-020',''),
 ('DSR-021','删除','其他','独立站','2025-09-15','2025-10-10','已删除','EV-DSR-021',''),
 ('DSR-022','访问','其他','Zendesk','2025-09-28','2025-11-02','已提供副本','缺失','证据附件缺失'),
 ('DSR-023','删除','其他','独立站','2025-10-18',None,'处理中','EV-DSR-023',''),
 ('DSR-024','撤回同意','其他','邮件', '2025-08-30','2025-09-27','已撤回','EV-DSR-024',''),
]
def parse(d): 
    y,m,dd=map(int,d.split('-')); return date(y,m,dd)
dsr_rows=[]
for t in DSR:
    tid,typ,reg,ch,sub,comp,res,evid,note=t
    jur=JUR[reg]; sd=parse(sub)
    if jur in LIMIT_D: dl=sd+timedelta(days=LIMIT_D[jur]); dl_s=dl.isoformat()
    else: dl=add_workdays(sd,LIMIT_W[jur]); dl_s=dl.isoformat()
    if comp:
        cd=parse(comp)
        verdict='时限内' if cd<=dl else '超期'
        used=(cd-sd).days
    else:
        verdict='超期（未完成）' if BASE>dl else '处理中（未到期）'
        used='—'
    evid_flag='缺失' if evid=='缺失' else '齐全'
    dsr_rows.append(dict(id=tid,type=typ,reg=reg,jur=jur,ch=ch,sub=sub,comp=comp or '—',
        limit=dl_s,used=used,verdict=verdict,res=res,evid=evid,evid_flag=evid_flag,note=note))
print('dsr:',Counter(r['verdict'] for r in dsr_rows))

# ================= 附件05：同意记录 30条 =================
# (id, user_hash, channel, ctype, consent_t, withdraw_t, carrier, version, note)
CONSENT = [
 ('CR-001','u_a1f3','独立站','邮件订阅','2025-09-01','','页面勾选日志','v1.0',''),
 ('CR-002','u_b7e2','独立站','邮件订阅','2025-09-05','2025-10-12','页面勾选日志','v1.0',''),
 ('CR-003','u_c9d4','独立站','短信订阅','2025-09-08','','关键词回复截图','v1.0',''),
 ('CR-004','u_d2a8','Shopify美国站','邮件订阅','2025-09-10','','double opt-in邮件','v1.0',''),
 ('CR-005','u_e5f1','Shopify美国站','邮件订阅','2025-09-12','','double opt-in邮件','v1.0',''),
 ('CR-006','u_f8c3','Shopify美国站','广告受众','2025-09-15','','页面勾选日志','v1.0',''),
 ('CR-007','u_g1h6','Shopify欧洲站','邮件订阅','2025-09-18','','double opt-in邮件','v1.0',''),
 ('CR-008','u_h4j9','Shopify欧洲站','分析Cookie','2025-09-20','','Cookie同意横幅日志','v1.0',''),
 ('CR-009','u_j7k2','TikTok Shop US','邮件订阅','2025-09-22','','页面勾选日志','v1.0',''),
 ('CR-010','u_k3l5','TikTok Shop US','广告受众','2025-09-25','','页面勾选日志','v1.0',''),
 ('CR-011','u_l8m1','TikTok Shop UK','邮件订阅','2025-09-28','','页面勾选日志','v1.0',''),
 ('CR-012','u_m2n4','Mercado Libre','邮件订阅','2025-09-30','','页面勾选日志','v1.0',''),
 ('CR-013','u_n6p7','Mercado Libre','短信订阅','2025-10-02','','关键词回复截图','v1.0',''),
 ('CR-014','u_p1q3','门店（北美）','邮件订阅','2025-10-05','','页面勾选日志','v1.0',''),
 ('CR-015','u_q9r2','门店（北美）','会员服务','2025-10-08','','签署凭证扫描件','v1.0',''),
 ('CR-016','u_r4s6','门店（中国）','会员服务','2025-10-10','','签署凭证扫描件','v1.0',''),
 ('CR-017','u_s7t1','独立站','邮件订阅','2025-10-12','','页面勾选日志','v1.0',''),
 ('CR-018','u_t3u8','Shopify美国站','短信订阅','2025-10-15','','关键词回复截图','v1.0',''),
 ('CR-019','u_u6v2','Shopify欧洲站','广告受众','2025-10-18','','页面勾选日志','v1.0',''),
 ('CR-020','u_v9w5','TikTok Shop US','邮件订阅','2025-10-20','','页面勾选日志','v1.0',''),
 ('CR-021','u_w2x7','独立站','分析Cookie','2025-10-22','','Cookie同意横幅日志','v1.0',''),
 ('CR-022','u_x5y1','Shopify美国站','邮件订阅','2025-10-25','','double opt-in邮件','v1.0',''),
 ('CR-023','u_y8z4','Mercado Libre','邮件订阅','2025-10-28','','页面勾选日志','v1.0',''),
 ('CR-024','u_z1a9','门店（北美）','邮件订阅','2025-10-30','','页面勾选日志','v1.0',''),
 # ---- 异常 6 ----
 ('CR-025','u_a4b2','独立站','邮件订阅','2025-09-03','2025-08-20','页面勾选日志','v1.0','撤回时间早于同意时间'),
 ('CR-026','u_b7c5','Shopify美国站','短信订阅','2025-09-11','2025-09-05','关键词回复截图','v1.0','撤回时间早于同意时间'),
 ('CR-027','u_c9d8','独立站','邮件订阅','2025-09-14','','','v1.0','证据载体缺失'),
 ('CR-028','u_d1e4','TikTok Shop UK','广告受众','2025-09-27','','','v1.0','证据载体缺失'),
 ('CR-029','u_e3f7','Shopify欧洲站','邮件订阅','2025-09-29','','double opt-in邮件','v0.9','同意版本旧版（现行v1.0）'),
 ('CR-030','u_a1f3','独立站','邮件订阅','2025-10-03','','页面勾选日志','v1.0','与CR-001同用户同类型同渠道重复记录（取最新）'),
]
VALID_CARRIERS={'double opt-in邮件','页面勾选日志','关键词回复截图','Cookie同意横幅日志','签署凭证扫描件'}
consent_rows=[]
seen={}
for c in CONSENT:
    cid,uh,ch,ct,sdt,wdt,car,ver,note=c
    anomaly=''
    if wdt and wdt<sdt: anomaly='时间倒置'
    elif not car: anomaly='证据载体缺失'
    elif car not in VALID_CARRIERS: anomaly='证据载体非法'
    elif ver!='v1.0': anomaly='版本旧版'
    else:
        key=(uh,ct,ch)
        if key in seen: anomaly='重复记录'
        else: seen[key]=cid
    if anomaly=='重复记录':
        # 保留最新一条：CR-030同意时间10-03 > CR-001的09-01 → CR-030应为有效，CR-001重复？
        pass
    verdict='异常' if anomaly else '有效'
    consent_rows.append(dict(id=cid,user=uh,ch=ch,ct=ct,sdt=sdt,wdt=wdt or '—',car=car or '缺失',
        ver=ver,note=note,anomaly=anomaly,verdict=verdict))
# 处理重复：同一(key)保留同意时间最新者
from collections import defaultdict
keymap=defaultdict(list)
for r in consent_rows:
    if r['verdict']=='有效':
        keymap[(r['user'],r['ct'],r['ch'])].append(r)
for k,rs in keymap.items():
    if len(rs)>1:
        rs.sort(key=lambda r:r['sdt'])
        for r in rs[:-1]:
            r['anomaly']='重复记录（非最新）'; r['verdict']='异常'
print('consent:',Counter(r['verdict'] for r in consent_rows))

# ================= 证据覆盖判定 =================
# 有效证据覆盖的（系统，目的）
cov=set()
for v in clue_verdicts:
    if v['verdict']!='有效': continue
    ref=v['ref']
    if '·' in ref:
        s,p=ref.split('·',1)
        if (s,p) in ACT_KEYS: cov.add((s,p))
    # '跨系统'/'全员'为项目级证据，不计入单项活动覆盖
HIGH_GAPS=[a for a in HIGH_RISK if (a['sys'],a['purpose']) not in cov]
print('high-risk uncovered:',[(a['id'],a['sys'],a['purpose']) for a in HIGH_GAPS])

# ================= 写附件 =================
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows,title,notes=None,widths=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r+=1
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 附件01
wb=openpyxl.Workbook(); ws=wb.active; ws.title='证据线索'
hdr=['证据编号','提交部门','证据类型','对应系统/处理活动','证据名称/描述','形成/签署时间','版本/有效期至','已具备要素（分号分隔）','提交备注','核验状态']
rows=[[c[0],c[1],c[2],c[3],c[4],c[5],c[6],('；'.join(c[7]) if isinstance(c[7],list) else c[7]),c[8],'待核验'] for c in CLUES]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件01 合规证据线索清单（46条，2025年度合规自查，基准日2025-11-01）',
 notes=['口径说明：①各部门/系统于2025-10-31前提交的证据线索，"核验状态"均为待核验；②"已具备要素"为提交方自查列明的必备要素，完整性须按附件02 EV-RULE-002复核；③"对应系统/处理活动"格式为系统编号·处理目的，须与附件03清单匹配；④版本/有效期至用于时效判定。'],
 widths=[10,14,22,24,40,13,20,52,30,9])
wb.save(ATT/'附件01_合规证据线索清单.xlsx')

# 附件02
wb=openpyxl.Workbook(); ws=wb.active; ws.title='核验规则'
hdr=['规则编号','规则名称','规则内容']
rows=[[r[0],r[1],r[2]] for r in RULES]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件02 证据有效性核验规则（EV-RULE-001~009）',
 notes=['口径说明：本规则为证据核验唯一依据；法定时限参照GDPR/CPRA/PIPL/LFPDPPP口径。'],widths=[12,18,120])
ws2=wb.create_sheet('基准表')
hdr2=['基准项','基准内容']
rows2=[[b[0],b[1]] for b in BASELINE]
style_sheet(ws2,hdr2,rows2,'棉朵BloomBaby · 证据核验基准表（基准日2025-11-01）',widths=[20,120])
wb.save(ATT/'附件02_证据有效性核验规则.xlsx')

# 附件03
wb=openpyxl.Workbook(); ws=wb.active; ws.title='处理活动清单'
hdr=['活动编号','业务系统','所属部门','数据主体','涉及个人信息类别','敏感个人信息标记','处理目的','法律依据','跨境传输','留存期限','风险等级','合规缺口']
rows=[[a['id'],a['sys'],a['dept'],a['subject'],a['cats'],a['sens'],a['purpose'],a['basis'],a['cb'],a['ret'],a['risk'],a['gap']] for a in ACTS]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件03 个人信息处理活动清单摘录（49条，2025-11-01版）',
 notes=['口径说明：本清单为2025-11-01完成的个人信息处理活动识别结果（PIA-001~049），作为证据"对应系统/处理活动"匹配与覆盖判定的基准；风险等级与合规缺口沿用识别结论。'],
 widths=[10,12,14,18,40,24,14,10,10,30,9,9])
wb.save(ATT/'附件03_个人信息处理活动清单摘录.xlsx')

# 附件04
wb=openpyxl.Workbook(); ws=wb.active; ws.title='DSR工单'
hdr=['工单号','请求类型','数据主体地区','受理渠道','提交时间','完成时间','法定时限','处理结果','证据附件编号','备注']
rows=[[r['id'],r['type'],r['reg'],r['ch'],r['sub'],r['comp'],r['limit'],r['res'],r['evid'],r['note']] for r in dsr_rows]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件04 数据主体请求（DSR）工单记录（24条，2025-08~10）',
 notes=['口径说明：①法定时限按EV-RULE-004法域口径（欧盟30日历日/加州45日历日/中国PIPL15个工作日/墨西哥20个工作日/其他30日历日）；②"法定时限"列为提交时间+时限的截止日期；③证据附件编号="缺失"表示未附处理凭证。'],
 widths=[10,10,10,14,12,12,12,16,14,16])
wb.save(ATT/'附件04_DSR工单记录.xlsx')

# 附件05
wb=openpyxl.Workbook(); ws=wb.active; ws.title='同意记录'
hdr=['记录ID','用户标识（hash）','渠道','同意类型','同意时间','撤回时间','证据载体','版本','备注']
rows=[[r['id'],r['user'],r['ch'],r['ct'],r['sdt'],r['wdt'],r['car'],r['ver'],r['note']] for r in consent_rows]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 消费者与数据合规工作流 · 附件05 同意与撤回记录样本（30条，2025-09~10）',
 notes=['口径说明：①用户标识为hash脱敏；②证据载体法定值见EV-RULE-008；③同一（用户标识+同意类型+渠道）多条记录仅最新一条有效；④版本现行为v1.0（2025-03-01生效）。'],
 widths=[10,14,16,12,12,12,22,8,40])
wb.save(ATT/'附件05_同意与撤回记录样本.xlsx')

# ================= 交付物 =================
wb=openpyxl.Workbook()
ws=wb.active; ws.title='证据台账'
hdr=['证据编号','证据类型','提交部门','对应系统/处理活动','证据名称','形成时间','要素核验','时效核验','对象核验','重复核验','最终结论','缺陷说明','处置建议']
def advice(v):
    if v['verdict']=='有效': return '归档至证据库'
    if v['verdict']=='要素缺失': return '限期5个工作日补齐缺失要素'
    if v['verdict']=='已过期': return '启动更新/续签流程'
    if v['verdict']=='引用不符': return '退回提交部门更正对应活动'
    if v['verdict']=='重复提交': return '合并保留先提交件（%s）'%('CL-002' if 'CL-045' in v['id'] else 'CL-003')
    return ''
rows=[]
for v in clue_verdicts:
    rows.append([v['id'],v['type'],v['dept'],v['ref'],v['name'],v['date'],
        '缺：'+'、'.join(v['miss']) if v['miss'] else '齐全',
        v['exp'] or '有效期内', '存在' if v['rok'] else '不存在',
        '重复' if v['dup'] else '唯一', v['verdict'], v['defect'], advice(v)])
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 数据合规证据台账（46条线索核验，基准日2025-11-01）',
 notes=['口径说明：①核验结论五档与优先级按EV-RULE-005；②要素核验对照EV-RULE-002必备要素；③时效核验对照EV-RULE-003；④对象核验对照附件03清单；⑤处置建议按EV-RULE-009。'],
 widths=[10,22,13,24,36,12,30,16,10,9,10,26,32])

ws2=wb.create_sheet('有效性统计')
cv=Counter(v['verdict'] for v in clue_verdicts)
tv=Counter(v['type'] for v in clue_verdicts if v['verdict']!='有效')
rows2=[
 ['证据线索总数',len(CLUES),'','EV-RULE-005'],
 ['有效',cv['有效'],f"{cv['有效']}/{len(CLUES)}={cv['有效']/len(CLUES)*100:.1f}%",'EV-RULE-005'],
 ['要素缺失',cv['要素缺失'],f"{cv['要素缺失']}/{len(CLUES)}={cv['要素缺失']/len(CLUES)*100:.1f}%",'EV-RULE-002/005'],
 ['已过期',cv['已过期'],f"{cv['已过期']}/{len(CLUES)}={cv['已过期']/len(CLUES)*100:.1f}%",'EV-RULE-003/005'],
 ['引用不符',cv['引用不符'],f"{cv['引用不符']}/{len(CLUES)}={cv['引用不符']/len(CLUES)*100:.1f}%",'EV-RULE-005'],
 ['重复提交',cv['重复提交'],f"{cv['重复提交']}/{len(CLUES)}={cv['重复提交']/len(CLUES)*100:.1f}%",'EV-RULE-005'],
 ['高风险活动证据覆盖',f"{len(HIGH_RISK)-len(HIGH_GAPS)}/{len(HIGH_RISK)}",f"{(len(HIGH_RISK)-len(HIGH_GAPS))/len(HIGH_RISK)*100:.1f}%（分母=高风险活动9条）",'EV-RULE-006'],
]
for t,c in tv.most_common(): rows2.append([f'缺陷类型分布-{t}',c,'','EV-RULE-002/003/005'])
style_sheet(ws2,['统计项','数值','占比（分母=证据线索46条）','规则依据'],rows2,
 '棉朵BloomBaby · 数据合规证据台账 · 有效性统计（基准日2025-11-01）',widths=[40,12,52,18])

ws3=wb.create_sheet('DSR时效核验')
hdr3=['工单号','请求类型','数据主体地区','法域','受理渠道','提交时间','完成时间','法定时限截止','时效判定','处理结果','证据附件','备注']
rows3=[[r['id'],r['type'],r['reg'],r['jur'],r['ch'],r['sub'],r['comp'],r['limit'],r['verdict'],r['res'],r['evid_flag'],r['note']] for r in dsr_rows]
style_sheet(ws3,hdr3,rows3,'棉朵BloomBaby · DSR工单时效核验（24条，基准日2025-11-01）',
 notes=['口径说明：时效判定按EV-RULE-007；法定时限按EV-RULE-004法域口径；"超期（未完成）"=基准日已超时限仍无完成时间。'],
 widths=[10,10,12,8,14,12,12,12,14,16,10,16])

ws4=wb.create_sheet('同意记录核验')
hdr4=['记录ID','用户标识','渠道','同意类型','同意时间','撤回时间','证据载体','版本','核验结论','异常说明']
rows4=[[r['id'],r['user'],r['ch'],r['ct'],r['sdt'],r['wdt'],r['car'],r['ver'],r['verdict'],r['anomaly'] or r['note']] for r in consent_rows]
style_sheet(ws4,hdr4,rows4,'棉朵BloomBaby · 同意与撤回记录核验（30条，基准日2025-11-01）',
 notes=['口径说明：核验口径按EV-RULE-008；同一（用户+同意类型+渠道）仅最新一条有效；版本现行为v1.0。'],
 widths=[10,14,16,12,12,12,22,8,10,36])

ws5=wb.create_sheet('证据缺口清单')
gap_rows=[]
for a in HIGH_GAPS:
    gap_rows.append([a['id'],a['sys'],a['dept'],a['purpose'],a['risk'],a['basis'],
        '无有效证据覆盖','补充同意记录/DPA/评估记录或政策版本文件'])
dv=Counter(r['verdict'] for r in dsr_rows)
for r in dsr_rows:
    if r['verdict'].startswith('超期'):
        gap_rows.append([r['id'],'跨系统','客户服务部',f"DSR-{r['type']}（{r['reg']}）",'—','—',
            f"{r['verdict']}，证据附件{r['evid_flag']}",'启动DSR整改，补齐处理凭证并报告法务负责人'])
cv_anom=[r for r in consent_rows if r['verdict']=='异常']
for r in cv_anom:
    gap_rows.append([r['id'],'营销系统',r['ch'],f"同意记录-{r['ct']}",'—','—',
        r['anomaly'],'更正记录或重新取得同意'])
for v in clue_verdicts:
    if v['verdict'] in ('要素缺失','已过期','引用不符','重复提交'):
        gap_rows.append([v['id'],v['dept'],v['type'],v['name'][:30],'—','—',
            v['verdict']+('：'+v['defect'] if v['defect'] else ''),advice(v)])
style_sheet(ws5,['编号','系统/部门','类型/目的','说明','风险','依据','缺口/缺陷','处置建议'],gap_rows,
 '棉朵BloomBaby · 证据缺口与缺陷清单（基准日2025-11-01）',
 notes=['口径说明：①高风险活动证据覆盖缺口按EV-RULE-006；②DSR超期与证据缺失按EV-RULE-007；③同意记录异常按EV-RULE-008；④证据线索缺陷按EV-RULE-009。'],
 widths=[10,16,30,34,8,8,44,36])

ws6=wb.create_sheet('口径说明')
rows6=[
 ['1','核验结论','五档：有效/要素缺失/已过期/引用不符/重复提交；优先级引用不符>重复>要素缺失>已过期>有效（EV-RULE-005）'],
 ['2','要素口径','各类型必备要素按EV-RULE-002；提交方自查要素与规则比对，不足即要素缺失'],
 ['3','时效口径','同意记录长期有效；DPA看有效期；评估/培训12个月；政策须现行版；其余永久（EV-RULE-003+基准表）'],
 ['4','对象口径','对应系统/处理活动须在附件03清单中存在；已剔除目的（经营分析等）引用判不符'],
 ['5','覆盖口径','高风险活动须≥1条有效证据精确匹配（系统+目的）；仅计"有效"结论（EV-RULE-006）'],
 ['6','DSR口径','法定时限按法域；工作日=周一至周五；未完成且超期标"超期（未完成）"'],
 ['7','同意口径','五要素+法定载体+现行版本v1.0；同key仅最新有效；撤回早于同意判倒置'],
 ['8','百分比分母','证据有效性占比分母=线索总数46；覆盖率分母=高风险活动9条'],
]
style_sheet(ws6,['序号','口径项','说明'],rows6,'棉朵BloomBaby · 数据合规证据台账 · 口径说明（基准日2025-11-01）',widths=[6,12,110])
wb.save(DEL/'数据合规证据台账.xlsx')

# ================= derived.json =================
derived=dict(
 n_clues=len(CLUES),cv=dict(cv),dsr_total=len(DSR),dsr_verdicts=dict(Counter(r['verdict'] for r in dsr_rows)),
 dsr_overdue=[r['id'] for r in dsr_rows if r['verdict'].startswith('超期')],
 dsr_evid_missing=[r['id'] for r in dsr_rows if r['evid_flag']=='缺失'],
 consent_total=len(CONSENT),consent_verdicts=dict(Counter(r['verdict'] for r in consent_rows)),
 consent_anom=[(r['id'],r['anomaly']) for r in consent_rows if r['verdict']=='异常'],
 high_n=len(HIGH_RISK),high_cov=len(HIGH_RISK)-len(HIGH_GAPS),
 high_gaps=[[a['id'],a['sys'],a['purpose'],a['risk']] for a in HIGH_GAPS],
 clue_defects=[[v['id'],v['type'],v['dept'],v['verdict'],v['defect']] for v in clue_verdicts if v['verdict']!='有效'],
)
json.dump(derived,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('done. deliverable + derived.json')
