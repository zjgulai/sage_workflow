#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037458020765481 识别目标市场监管要求（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，国际合规团队评估东盟双市场同步进入——
#   新加坡（HSA主管化妆品/健康补充剂/医疗器械，食品归SFA，一般消费品归Enterprise Singapore）
#   泰国（Thai FDA一元化主管食品/化妆品/医疗器械/食品补充剂）。
# 规则体系：SG-01~08（附件02）+ TH-01~08（附件03）+ 宣称映射R-01~R-06（附件04）+ 时限费用参数（附件05）。
# 与同s3姊妹题差异化：T2=沙特SFDA+SASO准入全景识别（海湾体系）；T3=美国FDA+CPSC+CPSIA（联邦+州双层）；
#   本题=东盟双市场对照（新加坡多机关分工 vs 泰国一元化FDA），核心产出为差异化对照矩阵。
# 自包含：SKU档案/双市场规则/宣称映射/参数表全部内联；样式助手复用 tmp/package_template/xlsx_common.py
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
RECTIFY_DAYS = 20          # 宣称整改前置（工作日，与注册/通知资料准备并行）
DNAME = '东盟双市场（新加坡HSA+泰国FDA）监管要求差异化对照矩阵'

# ============ 附件01 拟进入SKU清单与产品档案（SKU-01~SKU-20） ============
# (sku, 品名, 类目, 新加坡监管类目键, 泰国监管类目键, 宣称标记, 备注)
SKUS = [
 ('SKU-01','棉柔云感纸尿裤NB码','婴儿纸尿裤','一般消费品','一般消费品','','年度抽检合格'),
 ('SKU-02','柔薄透气拉拉裤XL码','婴儿纸尿裤','一般消费品','一般消费品','',''),
 ('SKU-03','柔芯环腰纸尿裤L码','婴儿纸尿裤','一般消费品','一般消费品','',''),
 ('SKU-04','婴儿隔尿垫防水款','婴儿寝居','一般消费品','一般消费品','',''),
 ('SKU-05','婴儿保湿面霜50g','婴童护肤','化妆品','化妆品','',''),
 ('SKU-06','婴儿洗发沐浴露二合一300ml','婴童洗护','化妆品','化妆品','',''),
 ('SKU-07','婴儿抚触按摩油100ml','婴童护肤','化妆品','化妆品','',''),
 ('SKU-08','儿童物理防晒霜SPF30 PA+++50g','婴童防晒','化妆品','化妆品','R-02','SPF防晒宣称，须附SPF测试报告'),
 ('SKU-09','婴儿氧化锌护臀膏40g','婴童护肤','化妆品','化妆品','R-01','现标签宣称"治疗尿布疹"，须宣称整改'),
 ('SKU-10','儿童可吞咽牙膏草莓味60g','婴童口腔护理','化妆品','化妆品','',''),
 ('SKU-11','婴幼儿高铁米粉原味225g','婴儿辅食','食品','食品','',''),
 ('SKU-12','婴幼儿营养米饼','婴儿辅食','食品','食品','',''),
 ('SKU-13','婴儿辅食果泥3口味','婴儿辅食','食品','食品','',''),
 ('SKU-14','跨境婴儿液态配方奶6瓶装','婴配食品（跨境）','食品','食品','R-04','详情页宣称"可替代母乳"，须宣称整改'),
 ('SKU-15','婴幼儿维生素D3滴剂400IU','营养补充剂','营养补充剂','营养补充剂','',''),
 ('SKU-16','儿童益生菌粉1.5g×30条','营养补充剂','营养补充剂','营养补充剂','',''),
 ('SKU-17','婴儿退热贴物理降温12贴','健康护理器械','医疗器械-A','医疗器械-1','','低风险：SG Class A / TH Class 1'),
 ('SKU-18','电子体温计（额温式）','健康护理器械','医疗器械-B','医疗器械-2','','SG Class B / TH Class 2'),
 ('SKU-19','电动吸鼻器','健康护理器械','医疗器械-A','医疗器械-1','','低风险：SG Class A / TH Class 1'),
 ('SKU-20','母乳储存袋120ml×50片','喂养用品','食品接触','食品接触','','食品接触材料'),
]
assert len(SKUS) == 20
CAT_N = OrderedDict()
for s in SKUS: CAT_N.setdefault(s[3] if s[3] == s[4] else s[3], s)  # 占位
CATS = OrderedDict()
for s in SKUS:
    CATS[s[3]] = CATS.get(s[3], 0) + 1
assert CATS == {'一般消费品': 4, '化妆品': 6, '食品': 4, '营养补充剂': 2, '医疗器械-A': 2, '医疗器械-B': 1, '食品接触': 1}

# ============ 附件02/03 双市场路径参数 ============
# SG: key -> (动作类型, 监管归属与路径, 时限工作日, 费用SGD, 本地责任主体, 标签语言)
SG = {
 '一般消费品': ('免办','一般消费品安全义务（CPSR，Enterprise Singapore口径）',0,0,'否','英文'),
 '化妆品':     ('产品通知','HSA化妆品通知（ASEAN化妆品指令ACD，上市前通知）',5,380,'是（新加坡本地责任人）','英文'),
 '食品':       ('免办','SFA食品：产品免注册（企业级进口商许可单列）',0,0,'企业级（SFA持牌进口商）','英文'),
 '营养补充剂': ('免办','HSA健康补充剂：无上市前审批（经销商安全质量自律）',0,0,'经销商义务','英文'),
 '医疗器械-A': ('免办','HSA医疗器械Class A免注册（经销商持牌义务）',0,0,'经销商持牌','英文'),
 '医疗器械-B': ('产品注册','HSA医疗器械Class B注册（SDR评估路径）',60,3200,'是（本地注册人）','英文'),
 '食品接触':   ('免办','SFA食品接触材料安全义务（无产品注册）',0,0,'否','英文'),
}
# TH: key -> (动作类型, 监管归属与路径, 时限工作日, 费用THB, 本地责任主体, 标签语言)
TH = {
 '一般消费品': ('免办','一般产品：TISI自愿性标准，无FDA产品级动作',0,0,'否','泰文强制（如有功能标注）'),
 '化妆品':     ('产品通知','泰FDA化妆品通知+泰文标签审核',10,1500,'是（泰国境内持证人）','泰文强制'),
 '食品':       ('产品注册','泰FDA食品注册（取得食品注册号）+GMP/进口商许可',30,3000,'是（泰国境内持证人）','泰文强制'),
 '营养补充剂': ('产品注册','泰FDA食品补充剂注册（强制取得注册号）',45,8000,'是（泰国境内持证人）','泰文强制'),
 '医疗器械-1': ('产品通知','泰FDA医疗器械Class 1列名通知',20,5000,'是（泰国境内持证人）','泰文强制'),
 '医疗器械-2': ('产品通知','泰FDA医疗器械Class 2通知',45,25000,'是（泰国境内持证人）','泰文强制'),
 '食品接触':   ('免办','MOPH No.92食品接触材料符合性（无产品注册）',0,0,'否','泰文强制（如有标注）'),
}
# 企业级前置（一次性，不并入产品级合计）
ENTERPRISE = [
 ('新加坡', 'SFA食品进口商牌照', '覆盖SKU-11~14', 15, 'SGD 195'),
 ('泰国', '泰FDA进口商许可', '覆盖食品/补充剂/器械/化妆品全部产品级动作项', 20, 'THB 2,000'),
]

def sg_row(s):
    return (s[0], s[1], s[2]) + SG[s[3]]
def th_row(s):
    return (s[0], s[1], s[2]) + TH[s[4]]

# ============ 附件04 宣称映射 ============
CLAIMS = [
 ('R-01','疗效宣称','宣称"治疗湿疹/尿布疹/红臀"等疗效','双市场超出化妆品范围：不整改则转入药品通道（SG=HSA治疗性产品注册/TH=泰FDA药品注册，周期>180工作日，本题边界外）；整改删除疗效宣称后按化妆品原路径准入','整改（前置）'),
 ('R-02','防晒宣称','SPF/PA防晒宣称','双市场仍属化妆品：SG=SPF测试报告入PIF备查；TH=随通知提交SPF测试报告；不阻塞准入','附加资料'),
 ('R-03','抗菌/消毒宣称','"抗菌/抑菌/消毒"宣称','双市场超出化妆品范围：SG转消毒/药品口径、TH转药品或危险物质口径；出现即按R-01同型前置整改','整改（前置）'),
 ('R-04','母乳替代宣称','"可替代母乳/等同母乳"宣称','双市场禁止：违反婴配食品标签与宣称规范（SG=SFA婴配规范/TH=FDA婴配宣称禁令），须删除宣称方可提交准入','整改（前置）'),
 ('R-05','限用成分超限','美白成分或防晒剂超ACD/泰FDA限值','双市场：通知驳回风险，须配方调整后准入','整改（前置）'),
 ('R-06','营养功能宣称','婴幼儿食品营养/功能宣称','双市场：须符合食品宣称规范（SG=SFA食品宣称要求/TH=泰FDA食品宣称规范），不合规须改标','附加资料/整改'),
]
CLAIM_HITS = [('SKU-08','R-02','SPF测试报告（SG入PIF备查/TH随通知提交），不阻塞准入'),
              ('SKU-09','R-01','前置宣称整改20个工作日：删除"治疗尿布疹"宣称后按化妆品准入'),
              ('SKU-14','R-04','前置宣称整改20个工作日：删除"可替代母乳"宣称后按食品路径准入')]
PRE = {s for s, r, _ in CLAIM_HITS if r in ('R-01', 'R-03', 'R-04', 'R-05')}
EXTRA = {s for s, r, _ in CLAIM_HITS if r in ('R-02', 'R-06')}
assert PRE == {'SKU-09', 'SKU-14'} and EXTRA == {'SKU-08'}

# ============ 计算：双市场动作分布 / 费用 / 时限 / 对照 ============
sg_act = OrderedDict((s[0], SG[s[3]][0]) for s in SKUS)
th_act = OrderedDict((s[0], TH[s[4]][0]) for s in SKUS)
def cnt(d):
    c = OrderedDict([('免办', 0), ('产品通知', 0), ('产品注册', 0)])
    for v in d.values(): c[v] += 1
    return c
sg_c, th_c = cnt(sg_act), cnt(th_act)
assert sg_c == {'免办': 13, '产品通知': 6, '产品注册': 1}, sg_c
assert th_c == {'免办': 5, '产品通知': 9, '产品注册': 6}, th_c
sg_pl = sg_c['产品通知'] + sg_c['产品注册']     # 7
th_pl = th_c['产品通知'] + th_c['产品注册']     # 15
assert (sg_pl, th_pl) == (7, 15)

same = [s[0] for s in SKUS if sg_act[s[0]] == th_act[s[0]]]
diff = [s[0] for s in SKUS if sg_act[s[0]] != th_act[s[0]]]
assert len(same) == 11 and len(diff) == 9, (same, diff)
assert sorted(diff) == ['SKU-11','SKU-12','SKU-13','SKU-14','SKU-15','SKU-16','SKU-17','SKU-18','SKU-19']

sg_fee = sum(SG[s[3]][3] for s in SKUS)      # SGD 5,480
th_fee = sum(TH[s[4]][3] for s in SKUS)      # THB 72,000
assert sg_fee == 5480 and th_fee == 72000, (sg_fee, th_fee)
sg_days = {s[0]: SG[s[3]][2] for s in SKUS}
th_days = {s[0]: TH[s[4]][2] for s in SKUS}
ready = {s[0]: (RECTIFY_DAYS if s[0] in PRE else 0) + max(sg_days[s[0]], th_days[s[0]]) for s in SKUS}
assert max(sg_days.values()) == 60 and max(th_days.values()) == 45
assert ready['SKU-18'] == 60 and ready['SKU-14'] == 50 and ready['SKU-09'] == 30
critical = max(ready, key=lambda k: ready[k])
assert critical == 'SKU-18' and ready[critical] == 60

sg_resp = [s[0] for s in SKUS if sg_act[s[0]] != '免办']          # 7
th_resp = [s[0] for s in SKUS if th_act[s[0]] != '免办']          # 15
th_thai = [s[0] for s in SKUS if th_act[s[0]] != '免办']          # 泰文强制覆盖15项
assert len(sg_resp) == 7 and len(th_resp) == 15

# 对照矩阵维度（12维度：实质差异8 + 同型异构1 + 趋同3）
DIMS = [
 ('监管架构','HSA（化妆品/健康补充剂/器械）+SFA（食品/食品接触）+Enterprise SG（一般消费品）多机关分工','Thai FDA一元化主管食品/化妆品/器械/补充剂','实质差异','全部20项'),
 ('一般消费品准入','免办：CPSR一般安全义务','免办：TISI自愿性标准','趋同','SKU-01~04'),
 ('化妆品准入','HSA通知5工作日/英文标签/SPF报告入PIF备查','FDA通知10工作日+泰文标签审核+SPF随案提交','同型异构','SKU-05~10'),
 ('食品准入','SFA企业级进口许可、产品免注册','产品注册号强制+GMP要求','实质差异','SKU-11~14'),
 ('营养补充剂准入','无上市前审批（经销商自律）','强制产品注册','实质差异（最大差异项）','SKU-15/16'),
 ('医疗器械准入','风险分级：Class A免办/Class B注册','全类须列名/通知+境内持证人','实质差异','SKU-17~19'),
 ('食品接触材料','SFA安全义务、无产品注册','MOPH No.92符合性、无产品注册','趋同','SKU-20'),
 ('标签语言','英文即可','泰文强制（覆盖产品级动作项15项）','实质差异','TH侧15项'),
 ('本地责任主体','产品级动作项须本地责任人/注册人（7项）','全部产品级动作项须境内持证人（15项）','实质差异','SG 7项 vs TH 15项'),
 ('宣称红线','疗效宣称→药品通道；"可替代母乳"禁止（SFA婴配规范）','疗效宣称→药品通道；"可替代母乳"禁止（FDA婴配宣称禁令）','趋同','前置整改SKU-09/14'),
 ('准入时限量级','通知5日/注册60日','通知10~45日/注册30~45日','实质差异','SG最长60 vs TH最长45'),
 ('费用量级','产品级合计SGD 5,480','产品级合计THB 72,000','实质差异','双币种分列不并算'),
]
dim_diff = sum(1 for d in DIMS if '实质差异' in d[3])
dim_iso = sum(1 for d in DIMS if d[3] == '同型异构')
dim_same = sum(1 for d in DIMS if d[3] == '趋同')
assert (len(DIMS), dim_diff, dim_iso, dim_same) == (12, 8, 1, 3), (len(DIMS), dim_diff, dim_iso, dim_same)

print('SG动作分布', dict(sg_c), '产品级', sg_pl, '费用SGD', sg_fee)
print('TH动作分布', dict(th_c), '产品级', th_pl, '费用THB', th_fee)
print('同型', len(same), '异型', len(diff), '最长路径', critical, ready[critical], '工作日')
print('宣称命中', len(CLAIM_HITS), '前置整改', sorted(PRE), '维度', len(DIMS), dim_diff, dim_iso, dim_same)

SKU_OF = {s[0]: s for s in SKUS}
PRE_TXT = {'SKU-09': '宣称整改20日（R-01疗效宣称）', 'SKU-14': '宣称整改20日（R-04母乳替代宣称）',
           'SKU-08': '附加SPF测试报告（R-02）'}

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '拟进入SKU档案'
write_title(ws, f'{BRAND} · 附件01 拟进入SKU清单与产品档案（东盟双市场进入评估，SKU-01~SKU-20）', 8)
ws.append([])
hdr = ['SKU编号','品名','类目','新加坡监管类目键','泰国监管类目键','宣称风险标记','宣称处置','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5] or '—', PRE_TXT.get(s[0], '—'), s[6]])
autowidth(ws, [9, 28, 15, 14, 14, 10, 34, 34]); wrap_all(ws, ws.max_row - len(SKUS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('评估口径','东盟双市场同步进入评估：新加坡（附件02 SG-01~08）与泰国（附件03 TH-01~08）逐SKU分别判定准入口径'),
 ('类目分布','一般消费品4项（SKU-01~04）、化妆品6项（SKU-05~10）、食品4项（SKU-11~14）、营养补充剂2项（SKU-15/16）、健康护理器械3项（SKU-17~19）、食品接触1项（SKU-20）'),
 ('监管类目键','新加坡/泰国监管类目键为判定索引：同一SKU双市场键可不同（如SKU-17：SG=医疗器械-A/TH=医疗器械-1），须分别按附件02/03套算'),
 ('宣称标记','宣称风险标记索引附件04 R-01~R-06：本期命中3项（SKU-08←R-02、SKU-09←R-01、SKU-14←R-04），其中2项须前置宣称整改'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_拟进入SKU清单与产品档案.xlsx')); print('att01 done')

# ============ 附件02 新加坡规则 ============
SG_RULES = [
 ('SG-01','监管架构','新加坡多机关分工：HSA主管化妆品/健康补充剂/医疗器械/药品；SFA主管食品与食品接触材料；Enterprise Singapore（CPSR）主管一般消费品安全义务','机关归属错误会错配申报通道'),
 ('SG-02','一般消费品','纸尿裤/寝居等一般消费品无产品级准入，受《消费者保护（安全要求）条例》一般安全义务约束','SKU-01~04适用'),
 ('SG-03','化妆品','HSA化妆品通知：按ASEAN化妆品指令（ACD）上市前通知，通知生效即可上市；须提供产品信息文件PIF备查；须新加坡本地责任人；英文标签','SKU-05~10适用；通知有效期1年须续期'),
 ('SG-04','食品','食品归SFA：产品免注册，企业级须持SFA食品进口商牌照（15个工作日/SGD 195一次性），婴配食品须符合SFA婴配标签与成分规范','SKU-11~14适用；企业级许可单列不并入产品级'),
 ('SG-05','营养补充剂','健康补充剂无上市前审批/通知义务，经销商对安全质量负自律责任，不得宣称治疗疾病','SKU-15/16适用；与泰国强制注册为最大差异'),
 ('SG-06','宣称红线','疗效宣称超出化妆品/补充剂范围，转入HSA治疗性产品注册（周期>180工作日）；"可替代母乳"宣称违反SFA婴配规范禁止','宣称整改前置后方可按原路径准入'),
 ('SG-07','本地责任主体','仅产品级动作项要求本地责任主体：化妆品=本地责任人、器械Class B=本地注册人、食品=持牌进口商（企业级）；免办项无产品级责任人要求','覆盖SKU-05~10/18共7项'),
 ('SG-08','器械分级','医疗器械风险分级：Class A免注册（经销商持牌义务）、Class B经SDR路径注册（60工作日/SGD 3,200）','SKU-17/19=Class A免办、SKU-18=Class B注册'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '新加坡准入规则'
write_title(ws, f'{BRAND} · 附件02 新加坡监管体系准入规则（SG-01~08）', 4)
ws.append([])
hdr = ['规则编号','规则名称','判定条件/口径','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in SG_RULES: ws.append(list(r))
autowidth(ws, [9, 14, 90, 40]); wrap_all(ws, ws.max_row - len(SG_RULES) + 1)
ws2 = wb.create_sheet('机关分工')
ws2.append(['机关','管辖范围','本题涉及SKU']); style_header(ws2, 1, 3)
for a, b, c in [
 ('HSA（卫生科学局）','化妆品通知、健康补充剂自律、医疗器械分级注册、治疗性产品注册','SKU-05~10（化妆品）、SKU-15/16（补充剂）、SKU-17~19（器械）'),
 ('SFA（新加坡食品局）','食品进口商许可、婴配食品规范、食品接触材料安全','SKU-11~14（食品）、SKU-20（食品接触）'),
 ('Enterprise Singapore','一般消费品安全义务（CPSR）','SKU-01~04（纸尿裤/寝居）'),
]: ws2.append([a, b, c])
autowidth(ws2, [22, 60, 52]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_新加坡监管体系准入规则.xlsx')); print('att02 done')

# ============ 附件03 泰国规则 ============
TH_RULES = [
 ('TH-01','监管架构','泰国Thai FDA一元化主管：食品/食品补充剂/化妆品/医疗器械均属FDA监管，隶属公共卫生部MOPH','一元化口径：全部产品级动作同一机关'),
 ('TH-02','一般产品','纸尿裤/寝居等一般产品无FDA产品级动作，适用TISI自愿性标准','SKU-01~04适用'),
 ('TH-03','化妆品','泰FDA化妆品通知：上市前通知+泰文标签审核（10个工作日/THB 1,500），须泰国境内持证人；防晒宣称随案提交SPF测试报告','SKU-05~10适用；通知有效期3年'),
 ('TH-04','食品','食品产品注册强制：取得食品注册号（30个工作日/THB 3,000），须GMP合规+进口商许可+泰文标签','SKU-11~14适用'),
 ('TH-05','食品补充剂','食品补充剂强制产品注册（45个工作日/THB 8,000），取得注册号方可进口销售','SKU-15/16适用；与新加坡免审批为最大差异'),
 ('TH-06','宣称红线','疗效宣称转入药品注册通道（>180工作日）；"可替代母乳"宣称违反FDA婴配宣称禁令','宣称整改前置后方可按原路径准入'),
 ('TH-07','本地责任主体','全部产品级动作项（通知/注册）须泰国境内持证人，进口商须持FDA进口许可（20个工作日/THB 2,000，企业级）','覆盖产品级动作项15项'),
 ('TH-08','器械分级','医疗器械全类须动作：Class 1列名通知（20日/THB 5,000）、Class 2通知（45日/THB 25,000）','SKU-17/19=Class 1、SKU-18=Class 2'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '泰国FDA准入规则'
write_title(ws, f'{BRAND} · 附件03 泰国FDA监管体系准入规则（TH-01~08）', 4)
ws.append([])
hdr = ['规则编号','规则名称','判定条件/口径','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in TH_RULES: ws.append(list(r))
autowidth(ws, [9, 14, 92, 40]); wrap_all(ws, ws.max_row - len(TH_RULES) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('一元化监管','泰国食品/化妆品/器械/补充剂同属Thai FDA，与新加坡多机关分工为矩阵首列差异维度'),
 ('产品级动作合计','通知9项（化妆品6+器械3）+注册6项（食品4+补充剂2）=15项，免办5项（一般消费品4+食品接触1）'),
 ('泰文标签','泰文标签强制覆盖全部产品级动作项15项；免办项如有功能标注亦须泰文'),
 ('企业级前置','FDA进口商许可20个工作日/THB 2,000一次性办理，覆盖全部产品级动作项，单列不并入产品级合计'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_泰国FDA准入规则.xlsx')); print('att03 done')

# ============ 附件04 宣称映射 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '宣称风险规则'
write_title(ws, f'{BRAND} · 附件04 宣称与成分风险判定映射（R-01~R-06，双市场同口径）', 5)
ws.append([])
hdr = ['规则编号','宣称/成分类型','判定特征','双市场处置口径','处置类型']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in CLAIMS: ws.append(list(r))
autowidth(ws, [9, 16, 34, 90, 14]); wrap_all(ws, ws.max_row - len(CLAIMS) + 1)
ws = wb.create_sheet('SKU触发映射')
write_title(ws, '本期宣称命中3项：前置整改2项（SKU-09/SKU-14）+附加资料1项（SKU-08）', 5)
ws.append([])
hdr = ['SKU编号','品名','命中规则','处置要求']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s, r, req in CLAIM_HITS:
    ws.append([s, SKU_OF[s][1], r, req])
autowidth(ws, [9, 30, 10, 70]); wrap_all(ws, ws.max_row - len(CLAIM_HITS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('整改前置口径',f'处置类型=整改（前置）的宣称：双市场均须先删除违规宣称再按原路径提交，整改期{RECTIFY_DAYS}个工作日，与注册/通知资料准备并行、不增关键路径'),
 ('药品通道边界','疗效宣称（R-01）不整改则双市场转入药品注册通道（SG=HSA治疗性产品/TH=FDA药品，周期>180工作日、费用另估），为本题边界外情形，矩阵中只标注不展开'),
 ('宣称红线趋同','"可替代母乳"宣称双市场均禁止（SG=SFA婴配规范/TH=FDA婴配宣称禁令），为对照矩阵趋同维度'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_宣称与成分风险判定映射.xlsx')); print('att04 done')

# ============ 附件05 参数表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '产品级参数'
write_title(ws, f'{BRAND} · 附件05 准入时限与费用参数表（产品级路径，双币种分列）', 7)
ws.append([])
hdr = ['市场','监管类目键','准入动作','时限（工作日）','费用（本币）','本地责任主体','标签语言']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k, v in SG.items():
    ws.append(['新加坡', k, v[0] + '｜' + v[1], v[2], f'SGD {v[3]:,}' if v[3] else 'SGD 0', v[4], v[5]])
for k, v in TH.items():
    ws.append(['泰国', k, v[0] + '｜' + v[1], v[2], f'THB {v[3]:,}' if v[3] else 'THB 0', v[4], v[5]])
autowidth(ws, [8, 13, 56, 13, 12, 22, 16]); wrap_all(ws, ws.max_row - len(SG) - len(TH) + 1)
ws = wb.create_sheet('企业级前置')
ws.append(['市场','项目','覆盖范围','时限（工作日）','费用']); style_header(ws, 1, 5)
for r in ENTERPRISE: ws.append(list(r))
autowidth(ws, [8, 22, 56, 14, 12]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项','内容']); style_header(ws2, 1, 2)
for a, b in [
 ('产品级合计',f'新加坡产品级费用合计SGD {sg_fee:,}=化妆品6×380+Class B注册1×3,200；泰国产品级费用合计THB {th_fee:,}=化妆品6×1,500+食品4×3,000+补充剂2×8,000+器械5,000+25,000+5,000'),
 ('币种口径','SGD与THB双币种分列、不得并算为单一数字；如需统一视图可另附汇率折算参考但不替代本币合计'),
 ('企业级单列','SFA进口牌照（15日/SGD 195）与TH进口商许可（20日/THB 2,000）为一次性企业级前置，覆盖对应SKU组，不并入产品级合计'),
 ('宣称整改',f'前置宣称整改统一{RECTIFY_DAYS}个工作日（标签改版+复核），与产品级动作并行推进'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_准入时限与费用参数表.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '矩阵概况'
write_title(ws, f'{BRAND} · {DNAME}（依据附件02 SG-01~08 / 附件03 TH-01~08 / 附件04 R-01~R-06 / 附件05）', 2)
ws.append([])
for a, b in [
 ('判定口径','拟进入全集=附件01 SKU-01~20共20项，按双市场监管类目键逐SKU分别判定；宣称前置整改与附加资料先按附件04扫描'),
 ('SKU类目分布','一般消费品4（SKU-01~04）/化妆品6（SKU-05~10）/食品4（SKU-11~14）/营养补充剂2（SKU-15/16）/健康护理器械3（SKU-17~19）/食品接触1（SKU-20）'),
 ('宣称结论','命中3项：SKU-09←R-01疗效宣称、SKU-14←R-04母乳替代宣称须前置整改20个工作日（删除宣称后按原路径准入，不转药品通道）；SKU-08←R-02防晒宣称仅附加SPF测试报告不阻塞'),
 ('新加坡动作分布','产品级7项=通知6（化妆品）+注册1（SKU-18 Class B器械）；免办13项=一般消费品4+食品4（SFA企业级）+补充剂2（自律）+Class A器械2+食品接触1'),
 ('泰国动作分布','产品级15项=通知9（化妆品6+器械3）+注册6（食品4+补充剂2）；免办5项=一般消费品4+食品接触1'),
 ('关键差异结论',f'产品级动作SG {sg_pl}项 vs TH {th_pl}项（TH多8项=食品4+补充剂2+Class1器械2）；SKU级同型11/异型9；维度级实质差异8+同型异构1+趋同3；最大差异=食品与补充剂"SG免注册vsTH强制注册"'),
 ('费用与关键路径',f'产品级费用SGD {sg_fee:,} vs THB {th_fee:,}（双币种分列）；全量齐备最长路径=60个工作日（SKU-18，SG Class B注册为唯一SG慢于TH的SKU）；宣称整改20日并行不增关键路径'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 122]); wrap_all(ws, 3)

ws = wb.create_sheet('新加坡准入明细')
hdr = ['SKU编号','品名','类目','监管归属与路径','准入动作','产品级时限（工作日）','费用（SGD）','本地责任主体','标签语言','宣称前置']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in SKUS:
    ws.append([s[0], s[1], s[2], SG[s[3]][1], sg_act[s[0]], sg_days[s[0]], SG[s[3]][3], SG[s[3]][4], SG[s[3]][5], PRE_TXT.get(s[0], '—')])
ws.append(['合计', f'产品级动作{sg_pl}项（通知{sg_c["产品通知"]}+注册{sg_c["产品注册"]}）；免办{sg_c["免办"]}项；产品级费用合计SGD {sg_fee:,}；企业级SFA进口牌照SGD 195单列', '', '', '', '', '', '', '', ''])
autowidth(ws, [9, 28, 15, 44, 10, 15, 10, 20, 10, 30]); wrap_all(ws, 2)

ws = wb.create_sheet('泰国FDA准入明细')
hdr = ['SKU编号','品名','类目','监管归属与路径','准入动作','产品级时限（工作日）','费用（THB）','本地责任主体','标签语言','宣称前置']
ws.append(hdr); style_header(ws, 1, len(hdr))
for s in SKUS:
    ws.append([s[0], s[1], s[2], TH[s[4]][1], th_act[s[0]], th_days[s[0]], TH[s[4]][3], TH[s[4]][4], TH[s[4]][5], PRE_TXT.get(s[0], '—')])
ws.append(['合计', f'产品级动作{th_pl}项（通知{th_c["产品通知"]}+注册{th_c["产品注册"]}）；免办{th_c["免办"]}项；产品级费用合计THB {th_fee:,}；企业级进口商许可THB 2,000单列', '', '', '', '', '', '', '', ''])
autowidth(ws, [9, 28, 15, 44, 10, 15, 10, 20, 14, 30]); wrap_all(ws, 2)

ws = wb.create_sheet('差异化对照矩阵')
write_title(ws, f'差异化对照矩阵：12维度=实质差异{dim_diff}+同型异构{dim_iso}+趋同{dim_same}（SKU级动作同型{len(same)}项/异型{len(diff)}项）', 5)
ws.append([])
hdr = ['对照维度','新加坡口径','泰国口径','差异定性','涉及SKU']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DIMS: ws.append(list(d))
autowidth(ws, [16, 52, 52, 18, 20]); wrap_all(ws, ws.max_row - len(DIMS) + 1)

ws = wb.create_sheet('口径与复算说明')
hdr = ['说明项','内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('规则引用','新加坡端按附件02 SG-01~08判定；泰国端按附件03 TH-01~08判定；宣称处置按附件04 R-01~R-06；时限费用按附件05参数'),
 ('复算口径','全集20项=SG免办13+通知6+注册1=TH免办5+通知9+注册6；产品级SG 7 vs TH 15；同型11/异型9；费用SGD 5,480/THB 72,000；齐备60个工作日；维度8+1+3=12'),
 ('币种口径','SGD与THB双币种分列不并算；企业级许可（SFA牌照SGD 195/TH许可THB 2,000）单列不并入产品级合计'),
 ('药品通道边界','疗效宣称不整改则转药品注册通道（>180工作日，费用另估），本题只标注不展开；SKU-09/14按整改后原路径计'),
 ('机关分工边界','新加坡端食品归SFA、一般消费品归Enterprise Singapore，仅化妆品/补充剂/器械归HSA；泰国端一元化FDA；矩阵中机关归属按实际分工标注'),
 ('复核链','市场准入专员生成矩阵→国际合规负责人初审→法务复核→纳入东盟市场进入立项材料；宣称整改项（SKU-09/14）随整改证据回填复核'),
]: ws.append([a, b])
autowidth(ws, [16, 122]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, f'{DNAME}.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('sku_n', len(SKUS)),
 ('categories', OrderedDict([('一般消费品', 4), ('化妆品', 6), ('食品', 4), ('营养补充剂', 2), ('医疗器械', 3), ('食品接触', 1)])),
 ('claims', OrderedDict([('hits', OrderedDict((s, r) for s, r, _ in CLAIM_HITS)),
                         ('precondition', sorted(PRE)), ('extra_doc', sorted(EXTRA)),
                         ('rectify_days', RECTIFY_DAYS)])),
 ('singapore', OrderedDict([('actions', sg_c), ('product_level', sg_pl), ('fee_sgd', sg_fee),
                            ('max_days', max(sg_days.values())), ('register_skus', [s for s in sg_act if sg_act[s] == '产品注册']),
                            ('responsible_n', len(sg_resp)), ('label', '英文')])),
 ('thailand', OrderedDict([('actions', th_c), ('product_level', th_pl), ('fee_thb', th_fee),
                           ('max_days', max(th_days.values())), ('responsible_n', len(th_resp)),
                           ('thai_label_n', len(th_thai))])),
 ('compare', OrderedDict([('same_action', same), ('diff_action', diff),
                          ('product_level_diff', th_pl - sg_pl)])),
 ('dimensions', OrderedDict([('total', len(DIMS)), ('material_diff', dim_diff),
                             ('same_shape_diff_detail', dim_iso), ('convergent', dim_same)])),
 ('critical_path', OrderedDict([('sku', critical), ('days', ready[critical]),
                                ('note', 'SKU-18：SG Class B注册60>TH Class2通知45，唯一SG端慢于TH；SKU-14=50/SKU-09=30；整改20日并行')])),
 ('enterprise', OrderedDict([('sg_sfa_license', 'SGD 195/15日'), ('th_fda_importer', 'THB 2,000/20日')])),
 ('closure', 'SG免办13+通知6+注册1=TH免办5+通知9+注册6=20；产品级SG7vsTH15；维度8+1+3=12'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
