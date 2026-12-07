#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037500568227627 生成隐私影响评估（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby「朵圈」母婴社区App拟于2026-01-20上线「瞳盾GuardEye」内容审核AI v2.3
# （第三方供应商杭州视真智能VisionTrue提供模型推理，推理节点AWS新加坡ap-southeast-1），
# 对社区UGC照片做人脸检测/年龄估计/内容风险分类。涉及未成年人照片+面部生物识别特征+
# 自动化决策+跨境传输四重敏感要素，DPO办公室组织上线前PIA（评估基准日2026-01-05）。
# 规则体系PIA-01~08：风险登记→L×I评分→未成年人特别规则→缓解映射→残余计算→三门禁上线判定。
# 自包含：处理活动/字段字典/规则/风险登记册/缓解措施/控制核验/供应商全部内联；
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

BASE_DATE = '2026-01-05'      # PIA评估基准日
LAUNCH_DATE = '2026-01-20'    # 计划上线日（寒假晒娃高峰前）
ZX_LIMIT = '2026-02-04'       # 整改期限=基准日+30天（PIA-08）
BRAND = '棉朵BloomBaby'
FEATURE = '「瞳盾GuardEye」内容审核AI v2.3'

# ============ 附件01 处理活动清单（PA-01~PA-12） ============
# (id, 活动, 目的, 主要数据字段, 涉及主体, 最高敏感级别, 系统/位置, 保留期限, 跨境, 自动化决策, 涉未, 备注)
PAS = [
 ('PA-01','UGC照片上传采集','社区晒娃帖/买家秀照片接收与入库','photo_file,account_id,device_id,ip_addr,upload_time,exif_gps','用户(含未成年人出镜)','敏感-未成年人(面部图像载体)','社区App服务端·阿里云上海','原图至用户删除/账号注销','否','否','是','日均上传8.6万张(2025-12月均值),未成年人面部检出占比预估62%(供应商POC抽样2025-12-20~12-31)'),
 ('PA-02','上传预处理','压缩转码与EXIF元数据剥离(已按M-05启用)','photo_file,exif_gps','用户(含未成年人出镜)','敏感-行踪轨迹(剥离前)','预处理服务·阿里云上海','临时缓存24h','否','否','是','EXIF剥离组件2025-12-28灰度启用'),
 ('PA-03','AI人脸检测','定位照片内人脸区域输出检测框与特征向量','face_bbox,face_vector,photo_hash','用户(含未成年人出镜)','敏感-生物识别特征','AI推理服务·视真新加坡节点','推理结果30天','是','否','是','检测框/特征向量为供应商侧中间产物'),
 ('PA-04','AI年龄估计','估计人脸年龄段0-3/4-13/14-17/18+并打未成年人标识','age_estimate,age_band,is_minor_flag','用户(含未成年人出镜)','敏感-未成年人','AI推理服务·视真新加坡节点','推理结果30天','是','是','是','年龄段决定内容是否进入未成年人保护策略'),
 ('PA-05','AI内容风险分类','识别不当/违规内容输出风险标签','risk_label,photo_hash','用户(含未成年人出镜)','一般','AI推理服务·视真新加坡节点','推理结果30天','是','是','是','标签=正常/低俗/暴力/广告/竞品导流/疑似侵害'),
 ('PA-06','命中样本人工复核','AI命中或低置信样本转人工复核队列','photo_file,face_bbox,risk_label,reviewer_id','用户(含未成年人出镜)+复核员','敏感-未成年人(面部图像载体)','复核工作台·境内','命中样本180天(拟收紧至30天)','否','否','是','复核员境内坐席12人,越权导出风险见R-09'),
 ('PA-07','误判申诉处理','用户/监护人对误判内容或处置发起申诉','appeal_text,account_id,guardian_id','用户+监护人(成人)','一般','客服工单系统·境内','申诉单180天','否','否','否','监护人代未成年人行使权利入口'),
 ('PA-08','模型训练样本回灌','命中样本与人工标注回流训练数据湖迭代模型','photo_file,risk_label,face_vector','用户(含未成年人出镜)','敏感-未成年人(面部图像载体)','训练数据湖·视真境内节点','至模型版本迭代(约90天)','否','否','是','超原目的使用风险见R-06,需单独opt-in授权'),
 ('PA-09','审核结果存库与账号处置','按复核结论执行限流/隐藏/删除/禁言等处置','decision_result,account_id,is_minor_flag','用户(含未成年人出镜)','一般','风控系统·阿里云上海','处置记录1年','否','是','是','自动化决策须可申诉(PIPL24)'),
 ('PA-10','审核日志与审计留存','审核操作日志与审计追踪留存','operator_id,ip_addr,decision_result','内部人员+系统','一般','日志平台·境内','180天','否','否','否','月度访问审计(M-09)输入'),
 ('PA-11','供应商云端推理调用','去标识化照片文件传输至视真新加坡节点推理','photo_file(去标识),photo_hash','用户(含未成年人出镜)','敏感-未成年人(面部图像载体)','视真AWS ap-southeast-1新加坡','供应商侧30天','是','否','是','出境传输未签标准合同风险见R-07'),
 ('PA-12','到期删除与匿名化','各系统到期数据自动删除/匿名化','全部到期字段','系统任务(全量含未成年人)','敏感-未成年人(存量)','各业务系统','—','否','否','是','删除job已灰度(M-08),覆盖原图/推理结果/命中样本'),
]
assert len(PAS) == 12
MINOR_PAS = [p[0] for p in PAS if p[10] == '是']
assert MINOR_PAS == ['PA-01','PA-02','PA-03','PA-04','PA-05','PA-06','PA-08','PA-09','PA-11','PA-12'], MINOR_PAS

# ============ 附件02 字段字典与敏感性分级（20字段） ============
# (字段, 说明, 类型, 敏感性分级, 依据, 可去标识, 涉及活动)
FIELDS = [
 ('photo_file','原始照片文件(含面部图像)','文件','敏感-未成年人','PIPL28敏感个人信息+31未成年人面部图像载体','否(可脱敏降级)','PA-01/02/06/08/11'),
 ('face_bbox','人脸检测框坐标','结构体','敏感-生物识别','PIPL28生物识别特征','部分','PA-03/06'),
 ('face_vector','人脸特征向量(推理中间产物)','向量','敏感-生物识别','PIPL28生物识别特征','部分','PA-03/04/08'),
 ('photo_hash','照片内容指纹','字符串','一般','—','是','PA-03/05/11'),
 ('age_estimate','年龄估计值(岁)','数值','敏感-未成年人','PIPL31未成年人个人信息','部分','PA-04'),
 ('age_band','年龄段标签(0-3/4-13/14-17/18+)','枚举','敏感-未成年人','PIPL31+14周岁以下分界','部分','PA-04'),
 ('is_minor_flag','未成年人标识','布尔','敏感-未成年人','PIPL31','部分','PA-04/09/10'),
 ('risk_label','内容风险分类标签','枚举','一般','—','是','PA-05/06/08'),
 ('account_id','账号ID','字符串','一般','—','是','PA-01/07/09'),
 ('guardian_id','监护人身份ID','字符串','一般','—','是','PA-07/同意链路'),
 ('guardian_rel','监护关系声明','枚举','一般','—','是','同意链路'),
 ('consent_token','单独同意凭证','字符串','一般','PIPL29单独同意存证','是','同意链路'),
 ('device_id','设备标识','字符串','一般','—','是','PA-01'),
 ('ip_addr','IP地址','字符串','一般','—','是','PA-01/10'),
 ('exif_gps','EXIF定位元数据','结构体','敏感-行踪轨迹','PIPL28行踪轨迹','是(剥离)','PA-01/02'),
 ('upload_time','上传时间戳','时间','一般','—','是','PA-01'),
 ('appeal_text','申诉内容','文本','一般','—','部分','PA-07'),
 ('reviewer_id','复核员工号','字符串','一般','—','是','PA-06'),
 ('decision_result','处置决定记录','枚举','一般','—','是','PA-09/10'),
 ('model_version','模型版本号','字符串','一般','—','是','PA-03/04/05'),
]
assert len(FIELDS) == 20
SENS_MINOR = [f[0] for f in FIELDS if '未成年人' in f[3]]
SENS_BIO = [f[0] for f in FIELDS if '生物识别' in f[3]]
SENS_TRACK = [f[0] for f in FIELDS if '行踪' in f[3]]
assert SENS_MINOR == ['photo_file','age_estimate','age_band','is_minor_flag']
assert SENS_BIO == ['face_bbox','face_vector']
assert SENS_TRACK == ['exif_gps']

# ============ 附件03 PIA评估规则（PIA-01~08） ============
RULES = [
 ('PIA-01','评估范围与对象','评估对象=「瞳盾GuardEye」内容审核AI v2.3上线涉及的全部处理活动(附件01 PA-01~PA-12)；评估基准日2026-01-05；计划上线日2026-01-20；评估人=DPO办公室隐私评估专员，复核=DPO+法务合规','范围外：社区文字/评论审核、账号注册流程、电商交易数据'),
 ('PIA-02','风险登记口径','以本表「风险登记册」预登记风险项R-01~R-10为评估全集，逐项判定关联处理活动与涉未成年人标记，不得漏评；登记册外新增风险须附来源依据并编号续列','登记册由安全评审会2025-12-29预登记'),
 ('PIA-03','风险评分公式','固有风险分=可能性L(1~5)×影响I(1~5)；等级：低≤5/中6~11/高12~19/极高≥20','分值为整数乘积,不做四舍五入'),
 ('PIA-04','可能性评分口径','L由安全评审会按暴露面/发生频率预置(登记册列值)，评估人不得改判,仅可在备注说明分歧','口径:1极少/2较少/3可能/4较可能/5几乎必然'),
 ('PIA-05','影响评分口径','I由登记册预置；特别校准规则:①涉未成年人个人信息的风险项I不得低于4(登记册已按此校准);②涉生物识别特征且未获单独同意的风险项I=5','口径:1轻微/2一般/3较重/4严重/5极重;校准优先于评审初值'),
 ('PIA-06','缓解措施映射','缓解措施表M-01~M-10逐项对应风险项;残余L=max(1,L-ΔL)、残余I=max(1,I-ΔI);残余分=残余L×残余I,等级同PIA-03;残余分口径=全部既定措施落地后的残余风险,未落地措施对应整改项(PIA-08)','每项措施仅按其声明维度削减,不叠加'),
 ('PIA-07','上线判定三门禁','①全部风险残余等级≤中(残余分≤11);②涉未成年人风险项残余不得为高/极高;③监护同意链路核验项(附件04 CK-01~CK-04)全部状态=已实施/通过。三门禁全过→可上线;任一未过→有条件上线并按PIA-08出具整改项','门禁按序判定,结论取最低通过级'),
 ('PIA-08','整改项与复核','有条件上线须逐项列整改项(措施/责任方/完成期限),期限≤评估基准日+30天(2026-02-04)且不晚于计划上线日2026-01-20;整改完成经DPO+法务合规复核通过后方可上线','整改项编号ZX-起,与措施编号一一对应'),
]

# ============ 附件03 风险登记册（R-01~R-10，L/I为安全评审会预置） ============
# (id, 风险描述, 关联活动, 涉未, L, I, 风险说明)
RISKS = [
 ('R-01','未成年人面部特征收集未获监护人单独同意即进入AI处理','PA-01/PA-03/PA-04','是',4,5,'涉生物识别特征且未单独同意,影响分按PIA-05②=5;上传链路尚无监护核验拦截'),
 ('R-02','年龄估计漏判致未成年人内容未获特殊保护策略覆盖','PA-04/PA-05','是',3,4,'年龄段误判(14-17判为18+)会使保护策略失效'),
 ('R-03','自动化误判致成人UGC误删/账号误处置且无人工复核兜底','PA-05/PA-09','否',4,3,'仅影响成人内容,非未成年人风险项'),
 ('R-04','照片传输与边缘缓存环节泄露','PA-01/PA-02/PA-11','是',2,4,'CDN边缘缓存若未禁用将驻留原图副本'),
 ('R-05','EXIF/GPS元数据残留泄露家庭住址等行踪信息','PA-01/PA-02','是',3,4,'晒娃照片常含家庭/幼儿园定位'),
 ('R-06','命中样本回灌训练数据湖超原目的使用','PA-06/PA-08','是',4,4,'目的变更须重新取得授权,含儿童照片样本'),
 ('R-07','跨境传输至新加坡推理节点未签出境标准合同即上线','PA-11','是',3,4,'PIPL38出境机制未落地,DPA已签但标准合同谈判中'),
 ('R-08','命中样本保留期180天超出审核必要期限','PA-06/PA-10','是',3,4,'审核复核必要期限评估为30天,超出部分缺保留依据'),
 ('R-09','人工复核员越权导出未成年人照片','PA-06','是',2,4,'复核工作台当前允许本地下载'),
 ('R-10','未成年人标签被推荐/广告系统二次利用形成画像','PA-04/PA-09','是',2,5,'is_minor_flag若流入推荐域将构成未成年人画像,影响按5校准'),
]
assert len(RISKS) == 10

def grade(score):
    return '极高' if score >= 20 else ('高' if score >= 12 else ('中' if score >= 6 else '低'))

# ============ 附件03 缓解措施表（M-01~M-10） ============
# (id, 措施, 状态, 覆盖风险, ΔL, ΔI, 责任方, 完成期限)
MITS = [
 ('M-01','上传端识别未成年人人脸后强制监护人单独同意+监护人身份核验(实名+监护关系声明)','待落地','R-01',3,0,'产品负责人+法务合规','2026-01-15'),
 ('M-02','未成年人判定结果100%人工复核+误判样本回扫校正','已实施','R-02',2,0,'审核运营负责人','已实施(联调验证2025-12-30)'),
 ('M-03','高风险处置双人复核+申诉通道48h响应(自动化决策人工介入兜底)','已实施','R-03',2,0,'审核运营负责人','已实施(2025-11-20)'),
 ('M-04','传输TLS1.3加密+CDN边缘缓存禁用照片类+临时文件24h清理','已实施','R-04',1,0,'基础架构负责人','已实施(2025-12-10)'),
 ('M-05','EXIF/GPS元数据上传前置剥离(预处理组件强制)','已实施','R-05',2,0,'客户端负责人','已实施(灰度2025-12-28)'),
 ('M-06','训练回灌单独opt-in授权(不同意不影响使用)+回灌前去标识化','待落地','R-06',2,1,'数据团队负责人','2026-01-18'),
 ('M-07','签署个人信息出境标准合同(SCC)+传输最小化(去标识化照片+哈希,剔除账号/设备标识)','待落地','R-07',1,1,'法务合规+采购负责人','2026-01-15'),
 ('M-08','命中样本保留期收紧至30天+到期自动删除job(原图/推理结果/样本全量覆盖)','已实施','R-08',2,0,'数据团队负责人','已实施(删除job灰度2025-12-31)'),
 ('M-09','复核工作台禁用导出+操作水印+访问审计月检','已实施','R-09',1,0,'安全负责人','已实施(2025-12-15)'),
 ('M-10','未成年人标签用途隔离(推荐/广告系统标签域黑名单+标签域内加密存储)','已实施','R-10',0,2,'推荐系统负责人+安全负责人','已实施(联调验证2025-12-30)'),
]
assert len(MITS) == 10
MIT_OF = {m[3]: m for m in MITS}
assert set(MIT_OF) == {r[0] for r in RISKS}, '每个风险须且只须一项缓解措施'

# ============ 计算：固有分/级 → 残余分/级 ============
results = OrderedDict()
for rid, desc, acts, minor, L, I, note in RISKS:
    m = MIT_OF[rid]
    rL = max(1, L - m[4]); rI = max(1, I - m[5])
    results[rid] = dict(desc=desc, acts=acts, minor=minor, L=L, I=I,
                        score=L * I, g=grade(L * I),
                        mid=m[0], mstatus=m[2], dL=m[4], dI=m[5],
                        rL=rL, rI=rI, rscore=rL * rI, rg=grade(rL * rI),
                        owner=m[6], deadline=m[7], mdesc=m[1], note=note)

exp = {  # 期望值硬断言（与 spec/stats 唯一事实源对齐）
 'R-01': (20, '极高', 5, '低'), 'R-02': (12, '高', 4, '低'), 'R-03': (12, '高', 6, '中'),
 'R-04': (8, '中', 4, '低'), 'R-05': (12, '高', 4, '低'), 'R-06': (16, '高', 6, '中'),
 'R-07': (12, '高', 6, '中'), 'R-08': (12, '高', 4, '低'), 'R-09': (8, '中', 4, '低'),
 'R-10': (10, '中', 6, '中')}
for rid, (s, g, rs, rg) in exp.items():
    r = results[rid]
    assert (r['score'], r['g'], r['rscore'], r['rg']) == (s, g, rs, rg), (rid, r)

inh = [results[r]['g'] for r in results]
res = [results[r]['rg'] for r in results]
assert inh.count('极高') == 1 and inh.count('高') == 6 and inh.count('中') == 3 and inh.count('低') == 0
assert res.count('低') == 6 and res.count('中') == 4 and res.count('高') == 0 and res.count('极高') == 0
assert max(results[r]['rscore'] for r in results) == 6

# 上线三门禁（PIA-07）
gate1 = all(results[r]['rscore'] <= 11 for r in results)                       # True
gate2 = all(results[r]['rg'] in ('低', '中') for r in results if results[r]['minor'] == '是')  # True

# ============ 附件04 现有控制 EX-01~08 + 监护同意链路核验 CK-01~04 ============
CONTROLS = [
 ('EX-01','隐私政策更新(含AI审核与未成年人条款专章)','已实施','法务合规','2025-12-22','覆盖R-01告知义务,不替代单独同意'),
 ('EX-02','社区用户协议与未成年人模式(14周岁以下强制青少年模式)','已实施','产品负责人','2025-09-30','既有控制'),
 ('EX-03','全链路TLS1.3传输加密','已实施','基础架构','2025-11-20','对应M-04一部分'),
 ('EX-04','复核工作台RBAC最小权限','已实施','安全负责人','2025-12-15','对应M-09权限基座'),
 ('EX-05','UGC默认仅关注可见(未成年人内容默认私密)','已实施','产品负责人','2025-10-15','既有控制'),
 ('EX-06','EXIF/GPS前置剥离组件','已实施','客户端负责人','2025-12-28灰度','即M-05'),
 ('EX-07','审核员未成年人保护专项培训','已实施','审核运营','2025-12-18','覆盖复核操作规范'),
 ('EX-08','到期自动删除job(命中样本30天)','已实施','数据团队','2025-12-31灰度','即M-08'),
]
# (id, 核验项, 状态, 判定, 关联措施, 备注)
CHECKS = [
 ('CK-01','上传端识别未成年人人脸→强制监护人身份核验(实名+监护关系声明)','待落地(随版本上线)','未通过','M-01','功能开发完成,待上线联调验证'),
 ('CK-02','监护人单独同意弹窗(未成年人照片处理单独勾选,不与平台协议捆绑)','已设计待上线','未通过','M-01','弹窗样式法务已审,未发布'),
 ('CK-03','同意记录存证(consent_token可回溯查询)','已实施','通过','—','同意服务已上线'),
 ('CK-04','监护同意撤回通道(撤回后停止处理并删除已采照片)','已实施','通过','—','撤回链路回归通过2025-12-20'),
]
gate3 = all(c[3] == '通过' for c in CHECKS)   # False: CK-01/CK-02未通过
assert gate1 and gate2 and not gate3

# ============ 整改项 ZX-01~03（PIA-08，=未落地措施） ============
ZXS = [
 ('ZX-01','M-01 监护人单独同意链路+身份核验上线并联调验证(对应CK-01/CK-02复核通过)','产品负责人+法务合规','2026-01-15','R-01残余风险以M-01落地为前提,上线前置条件'),
 ('ZX-02','M-06 训练回灌opt-in授权页发布(不同意不影响功能使用)','数据团队负责人','2026-01-18','R-06残余风险以M-06落地为前提'),
 ('ZX-03','M-07 个人信息出境标准合同(SCC)签署完成并归档','法务合规+采购负责人','2026-01-15','R-07残余风险以M-07落地为前提'),
]

# ============ 附件05 供应商与跨境传输清单 ============
VENDORS = [
 ('视真智能(VisionTrue)','模型推理服务供应商','人脸检测/年龄估计/内容风险分类推理','AWS ap-southeast-1 新加坡','去标识化照片文件+photo_hash(剔除account_id/device_id)','供应商侧30天','DPA已签2025-10-15;出境标准合同SCC谈判中(M-07/ZX-03)','LabelPro标注分包(仅合成数据与成人样本,未成年人样本外包已禁用)'),
 ('阿里云','主存储与业务数据库','原图/字段/日志存储','境内(上海/杭州)','全部业务数据','按PA保留期','DPA已签2025-03-01','无'),
 ('Cloudflare','CDN边缘网络','静态资源加速','全球节点','照片类已禁用缓存(M-04)','不缓存','DPA已签2025-06-12','无'),
]
conclusion = '有条件上线'

print('涉未活动', len(MINOR_PAS), MINOR_PAS)
print('敏感字段: 未成年人%d+生物识别%d+行踪%d = %d' % (len(SENS_MINOR), len(SENS_BIO), len(SENS_TRACK), len(SENS_MINOR)+len(SENS_BIO)+len(SENS_TRACK)))
print('%-6s %-40s %s %s %s %s %s %s' % ('ID', '风险', 'L', 'I', '分/级', '措施', '残余', '级'))
for rid, r in results.items():
    print('%-6s %-40s %d %d %2d/%-3s %-5s %d×%d=%2d %s' % (rid, r['desc'][:20], r['L'], r['I'], r['score'], r['g'], r['mid'], r['rL'], r['rI'], r['rscore'], r['rg']))
print('门禁: ①残余max=%d≤11→%s ②涉未残余≤中→%s ③CK通过%d/4→%s | 结论=%s' % (
    max(r['rscore'] for r in results.values()), gate1, gate2, sum(c[3]=='通过' for c in CHECKS), gate3, conclusion))

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '处理活动清单'
write_title(ws, f'{BRAND} · 附件01 {FEATURE}处理活动清单（评估基准日{BASE_DATE}，计划上线日{LAUNCH_DATE}）', 12)
ws.append([])
hdr = ['处理活动ID','处理活动','处理目的','主要数据字段','涉及主体','最高敏感级别','系统/位置','保留期限','是否跨境','是否自动化决策','涉未成年人','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for p in PAS:
    ws.append(list(p))
autowidth(ws, [9, 16, 30, 34, 20, 22, 24, 18, 8, 12, 10, 44])
wrap_all(ws, ws.max_row - len(PAS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('评估对象', f'{FEATURE}：朵圈母婴社区UGC照片审核，供应商杭州视真智能(VisionTrue)提供模型推理，推理节点AWS新加坡ap-southeast-1；功能=人脸检测(PA-03)+年龄估计(PA-04)+内容风险分类(PA-05)，命中样本进人工复核(PA-06)'),
 ('涉未口径', '「涉未成年人=是」表示该活动处理的数据含未成年人个人信息(照片出镜未成年人或字段关于未成年人)；本题涉未活动10项：' + '/'.join(MINOR_PAS)),
 ('数据规模', '社区日均UGC照片上传约8.6万张(2025-12月均值)；供应商POC抽样(2025-12-20~12-31)预估未成年人面部检出占比62%；为量级参考，不进入风险评分计算'),
 ('跨境口径', 'PA-03/04/05推理调用与PA-11传输视为出境处理(PIPL38)；供应商仅接收去标识化照片+哈希'),
]: ws2.append([a, b])
autowidth(ws2, [12, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_未成年人照片审核AI处理活动清单.xlsx')); print('att01 done')

# ============ 附件02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '字段字典'
write_title(ws, f'{BRAND} · 附件02 数据字段字典与敏感性分级（{FEATURE}，口径{BASE_DATE}）', 7)
ws.append([])
hdr = ['字段名','字段说明','数据类型','敏感性分级','分级依据','可去标识化','涉及处理活动']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for f in FIELDS: ws.append(list(f))
autowidth(ws, [14, 30, 10, 18, 40, 12, 22])
wrap_all(ws, ws.max_row - len(FIELDS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('分级口径', '敏感个人信息三级标注：敏感-未成年人(PIPL31不满十四周岁未成年人个人信息，需监护人同意+专门处理规则)/敏感-生物识别(PIPL28生物识别特征，需特定目的+充分必要性+严格保护+单独同意)/敏感-行踪轨迹(PIPL28)；其余为一般'),
 ('敏感字段计数', '敏感字段共7个：未成年人4(photo_file/age_estimate/age_band/is_minor_flag)+生物识别2(face_bbox/face_vector)+行踪轨迹1(exif_gps)'),
 ('去标识口径', '「可去标识化」指该字段可按PIA-06措施要求剥离/哈希化；photo_file整体不可去标识为一般字段,仅可脱敏降级(人脸打码后降级为一般)'),
]: ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_数据字段字典与敏感性分级.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, f'{BRAND} · 附件03 PIA评估规则（PIA-01~08，{BASE_DATE}版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 18, 100, 40]); wrap_all(ws, ws.max_row - len(RULES) + 1)

ws = wb.create_sheet('风险登记册')
write_title(ws, '风险登记册（安全评审会2025-12-29预登记，L/I为预置参数，评估人不得改判）', 8)
ws.append([])
hdr = ['风险ID','风险描述','关联处理活动','涉未成年人','可能性L','影响I','评分口径','风险说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RISKS:
    ws.append([r[0], r[1], r[2], r[3], r[4], r[5], '分=L×I; 级:低≤5/中6~11/高12~19/极高≥20', r[6]])
autowidth(ws, [8, 44, 16, 10, 8, 8, 30, 46]); wrap_all(ws, ws.max_row - len(RISKS) + 1)

ws = wb.create_sheet('缓解措施表')
write_title(ws, '缓解措施表 M-01~M-10（每项仅按声明维度削减:残余L=max(1,L-ΔL),残余I=max(1,I-ΔI)）', 8)
ws.append([])
hdr = ['措施ID','缓解措施','状态','覆盖风险','ΔL','ΔI','责任方','完成期限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MITS: ws.append(list(m))
autowidth(ws, [8, 60, 10, 9, 6, 6, 22, 26]); wrap_all(ws, ws.max_row - len(MITS) + 1)
wb.save(os.path.join(ATT, '附件03_PIA评估规则与风险登记册.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '现有控制'
write_title(ws, f'{BRAND} · 附件04 现有控制措施基线（口径{BASE_DATE}）', 6)
ws.append([])
hdr = ['控制ID','控制措施','状态','责任方','生效/验证时间','说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CONTROLS: ws.append(list(c))
autowidth(ws, [8, 50, 10, 16, 16, 40]); wrap_all(ws, ws.max_row - len(CONTROLS) + 1)

ws = wb.create_sheet('监护同意链路核验')
write_title(ws, '监护同意链路核验项 CK-01~CK-04（PIA-07门禁③输入：须全部判定=通过）', 6)
ws.append([])
hdr = ['核验项ID','核验内容','状态','判定','关联措施','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHECKS: ws.append(list(c))
autowidth(ws, [9, 56, 18, 8, 10, 34]); wrap_all(ws, ws.max_row - len(CHECKS) + 1)

ws = wb.create_sheet('评估KPI')
ws.append(['项目', '内容']); style_header(ws, 1, 2)
for a, b in [
 ('评估基准日', BASE_DATE + '（DPO办公室组织，安全评审会2025-12-29预登记风险与L/I参数）'),
 ('计划上线日', LAUNCH_DATE + '（寒假晒娃高峰前窗口）'),
 ('整改期限', ZX_LIMIT + '前（评估基准日+30天）且不晚于计划上线日'),
 ('报告提交', '评估结论与整改项2026-01-08评审会前提交DPO+法务合规复核'),
]: ws.append([a, b])
autowidth(ws, [14, 100]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_现有控制与监护同意链路核验.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商与跨境'
write_title(ws, f'{BRAND} · 附件05 供应商与跨境传输清单（口径{BASE_DATE}）', 8)
ws.append([])
hdr = ['供应商','角色','处理内容','节点位置','传输/处理数据','供应商侧保留','合同与出境机制状态','分包商情况']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for v in VENDORS: ws.append(list(v))
autowidth(ws, [20, 18, 34, 22, 36, 14, 44, 40]); wrap_all(ws, ws.max_row - len(VENDORS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('出境口径', 'PA-11向新加坡节点传输去标识化照片+哈希属个人信息出境(PIPL38)，出境机制=签订标准合同(SCC)；当前DPA已签但SCC未完成签署,对应风险R-07与措施M-07/整改项ZX-03'),
 ('最小化口径', '出境传输已剔除account_id/device_id/account级标识,仅照片文件+photo_hash；供应商侧保留30天且不得转售/共享'),
 ('分包口径', 'LabelPro标注分包商仅处理合成数据与成人样本;未成年人样本外包标注已于2025-12-15禁用'),
]: ws2.append([a, b])
autowidth(ws2, [12, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_供应商与跨境传输清单.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估概况'
write_title(ws, f'{BRAND} · {FEATURE}上线隐私影响评估报告（评估基准日{BASE_DATE} · 计划上线日{LAUNCH_DATE} · 依据附件03 PIA-01~08）', 2)
ws.append([])
rows = [
 ('评估对象', f'{FEATURE}：朵圈母婴社区UGC照片人脸检测+年龄估计+内容风险分类（供应商视真智能VisionTrue，推理节点AWS新加坡）'),
 ('处理活动范围', '附件01 PA-01~PA-12共12项，其中涉未成年人活动10项（PA-07申诉为监护人代行、PA-10为内部操作日志除外）'),
 ('敏感字段', '附件02共20字段，敏感字段7个：未成年人4（photo_file/age_estimate/age_band/is_minor_flag）、生物识别2（face_bbox/face_vector）、行踪轨迹1（exif_gps）'),
 ('四重敏感要素', '①未成年人个人信息（PIPL31监护人单独同意+专门规则）②生物识别特征（PIPL28/29敏感信息单独同意）③自动化决策（PIPL24透明+人工介入+可申诉）④个人信息出境（PIPL38标准合同）'),
 ('风险总览', '登记风险10项：固有=极高1/高6/中3/低0；按M-01~M-10映射后残余=低6/中4/高0/极高0（最高残余6分）'),
 ('上线结论', '有条件上线：门禁①残余全≤中（max=6≤11）通过、门禁②涉未9项残余≤中通过、门禁③监护同意链路核验仅2/4通过未过——须完成整改项ZX-01/ZX-02/ZX-03且CK-01/CK-02复核通过后方可于2026-01-20上线'),
]
for a, b in rows: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('风险识别与评分底稿')
hdr = ['风险ID','风险描述','关联活动','涉未','L','I','固有分','固有级','措施','残余L','残余I','残余分','残余级','措施状态']
ws.append(hdr); style_header(ws, 1, len(hdr))
for rid, r in results.items():
    ws.append([rid, r['desc'], r['acts'], r['minor'], r['L'], r['I'], r['score'], r['g'],
               r['mid'], r['rL'], r['rI'], r['rscore'], r['rg'], r['mstatus']])
ws.append(['合计','固有：极高1/高6/中3/低0；残余：低6/中4/高0/极高0；涉未风险9项（R-03为成人向）','','','','','','','','','','','',''])
autowidth(ws, [8, 46, 16, 6, 5, 5, 7, 7, 7, 7, 7, 7, 7, 24]); wrap_all(ws, 2)

ws = wb.create_sheet('未成年人特别评估')
hdr = ['评估维度','评估内容','结论/依据']
ws.append(hdr); style_header(ws, 1, len(hdr))
minor_risks = [rid for rid, r in results.items() if r['minor'] == '是']
for a, b, c in [
 ('涉未处理活动', '10项：' + '/'.join(MINOR_PAS) + '（PA-01~06采集处理主链路、PA-08训练回灌、PA-09处置、PA-11出境、PA-12删除）', '附件01涉未标记列'),
 ('涉未敏感字段', '未成年人4个（photo_file/age_estimate/age_band/is_minor_flag）+生物识别2个（face_bbox/face_vector，儿童面部特征兼具两类敏感属性）', '附件02敏感性分级'),
 ('监护同意核验', 'CK-01/CK-02未通过（待上线）、CK-03/CK-04通过 → 同意链路未闭环', '附件04核验表；PIPL31不满十四周岁须监护人同意'),
 ('涉未风险项', '9项涉未：R-01(极高20)/R-02(高12)/R-04(中8)/R-05(高12)/R-06(高16)/R-07(高12)/R-08(高12)/R-09(中8)/R-10(中10)；残余全部≤中（最高6）', '附件03登记册+PIA-05校准：涉未I≥4、生物识别未单独同意I=5'),
 ('法域条款映射', 'PIPL28/29敏感信息单独同意、PIPL31未成年人专门规则与监护人同意、PIPL24自动化决策人工介入与申诉、PIPL38出境标准合同；EU用户叠加GDPR8(<16监护人同意)/9(生物特征)/22(自动化决策)', '附件03规则+附件05出境清单'),
 ('专项结论', '涉未风险固有加权集中于同意缺失（R-01=20极高）；M-01落地后残余降至5（低）；同意链路闭环前不得开启未成年人人脸识别', 'PIA-07门禁②③'),
]: ws.append([a, b, c])
autowidth(ws, [16, 80, 44]); wrap_all(ws, 2)

ws = wb.create_sheet('缓解措施与整改清单')
hdr = ['措施ID','措施','状态','覆盖风险','削减','残余分/级','责任方','期限']
ws.append(hdr); style_header(ws, 1, len(hdr))
for m in MITS:
    rid = m[3]; r = results[rid]
    cut = 'L-%d' % m[4] if m[5] == 0 else ('I-%d' % m[5] if m[4] == 0 else 'L-%d/I-%d' % (m[4], m[5]))
    ws.append([m[0], m[1], m[2], rid, cut, f"{r['rscore']}/{r['rg']}", m[6], m[7]])
ws.append([])
ws.append(['整改项', '内容', '责任方', '期限', '关联', '', '', ''])
style_header(ws, ws.max_row, 8)
for z in ZXS: ws.append([z[0], z[1], z[2], z[3], z[4], '', '', ''])
autowidth(ws, [8, 62, 10, 9, 10, 10, 24, 26]); wrap_all(ws, 2)

ws = wb.create_sheet('上线判定与口径说明')
hdr = ['门禁','判定条件','判定结果','结论']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b, c, d in [
 ('门禁①','全部风险残余等级≤中（残余分≤11）','10项残余最大=6（R-03/06/07/10）≤11','通过'),
 ('门禁②','涉未成年人风险项残余不得为高/极高','涉未9项残余=低5/中4（最高6）','通过'),
 ('门禁③','监护同意链路核验CK-01~04全部通过','CK-01/CK-02未通过（待上线）、CK-03/CK-04通过：2/4','未通过'),
 ('结论', '三门禁全过→可上线；任一未过→有条件上线（PIA-07）', '门禁③未过 → 有条件上线：ZX-01/ZX-02/ZX-03整改落地且CK-01/CK-02复核通过后，方可于2026-01-20上线；整改期限2026-02-04前且不晚于上线日，复核=DPO+法务合规', '有条件上线'),
]: ws.append([a, b, c, d])
ws.append([])
ws.append(['口径说明', 'L/I为安全评审会预置参数（PIA-04/05评估人不改判）；固有分=L×I、残余L/I=max(1,原值-削减)、残余分=残余L×残余I；等级低≤5/中6~11/高12~19/极高≥20；残余分口径=全部既定措施落地后的残余，未落地措施对应整改项；全部数字可由附件01~05按PIA-01~08独立复算', '', ''])
autowidth(ws, [8, 52, 70, 12]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '未成年人照片审核AI上线隐私影响评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('base_date', BASE_DATE), ('launch_date', LAUNCH_DATE), ('zx_limit', ZX_LIMIT),
 ('pa_n', len(PAS)), ('minor_pa_n', len(MINOR_PAS)), ('minor_pas', MINOR_PAS),
 ('field_n', len(FIELDS)),
 ('sens', OrderedDict([('minor', SENS_MINOR), ('bio', SENS_BIO), ('track', SENS_TRACK), ('total', 7)])),
 ('risk_n', len(results)),
 ('inherent', OrderedDict([('极高', 1), ('高', 6), ('中', 3), ('低', 0)])),
 ('residual', OrderedDict([('低', 6), ('中', 4), ('高', 0), ('极高', 0)])),
 ('minor_risk_n', len(minor_risks)),
 ('scores', {rid: [r['score'], r['g'], r['rscore'], r['rg'], r['mid']] for rid, r in results.items()}),
 ('gates', OrderedDict([('gate1', '通过'), ('gate2', '通过'), ('gate3', '未通过(CK2/4)'), ('conclusion', conclusion)])),
 ('zx_n', len(ZXS)),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
