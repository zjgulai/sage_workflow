#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056625967255331 · 商家入驻与开店工作流/创建商家账户
场景：朵芽母婴跨境平台 Dooya 商家运营组，2025-11-01 双11启动日。
10月批次17家商家入驻审批通过，按AC-01~08批量创建商家账户与店铺，
判定前置条件、分配账户/店铺编号、生成管理员账号与默认子账号、处理店铺重名。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
from wave33_common import style_sheet, save_wb, usd
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PLATFORM = '朵芽母婴跨境平台 Dooya'
ASOF = '2025-11-01'
BATCH_DAY = '2025-11-01'
ACTIVATE_DEADLINE = '2025-11-04 23:59'   # 创建后72小时

# ============ 附件01 入驻审批通过商家清单 ============
# (code,name,cat,type,approve_date,deposit_status,qual_status,shop_name)
# type: 旗舰店/专营店/自营店； deposit: 已到账/部分到账/豁免(自营)； qual: 通过/待复核
MERCHANTS = [
 ('M-1101','优哺屋 Youbu','喂养用品','专营店','2025-10-08','已到账','通过','优哺屋母婴旗舰店'),
 ('M-1102','奶星人 Naixing','喂养用品','专营店','2025-10-09','已到账','通过','奶星人喂养专营店'),
 ('M-1103','安坐宝 Anzuo','安全座椅','旗舰店','2025-10-10','已到账','通过','安坐宝儿童安全座椅旗舰店'),
 ('M-1104','安睡窝 Anyi','床品家居','专营店','2025-10-11','已到账','通过','安睡窝床品家居店'),
 ('M-1105','云朵家居 Yunduo','床品家居','专营店','2025-10-12','已到账','通过','云朵家居旗舰店'),
 ('M-1106','泡泡小象 Paopao','婴儿洗护','专营店','2025-10-13','已到账','通过','泡泡小象洗护店'),
 ('M-1107','植护宝宝 Zhiho','婴儿洗护','专营店','2025-10-14','已到账','通过','植护宝宝个人护理店'),
 ('M-1108','辅食小馆 Fushi','辅食营养','专营店','2025-10-15','已到账','通过','辅食小馆健康辅食店'),
 ('M-1109','谷宝宝谷 Gubao','辅食营养','专营店','2025-10-16','已到账','通过','谷宝宝谷辅食专营'),
 ('M-1110','小果衣裳 Guoyi','童装服饰','旗舰店','2025-10-17','已到账','通过','小果衣裳童装旗舰店'),
 ('M-1111','童栖 Tongqi','童装服饰','专营店','2025-10-18','已到账','通过','童栖童装旗舰店'),
 ('M-1112','孕贝研究所 Yunbei','孕产用品','专营店','2025-10-19','已到账','通过','孕贝研究所孕产店'),
 ('M-1113','妈咪仓库 Mammy','孕产用品','专营店','2025-10-20','部分到账','通过','妈咪仓库孕产用品店'),
 ('M-1114','收纳研究所 Shouna','家居收纳','专营店','2025-10-21','已到账','通过','收纳研究所整理收纳店'),
 ('M-1115','遛娃神器 Louwa','出行大件','旗舰店','2025-10-22','已到账','待复核','遛娃神器母婴出行店'),
 ('M-1116','全家福母婴 Quanjia','母婴综合','专营店','2025-10-23','已到账','通过','全家福母婴一站式店'),
 ('M-1117','朵芽自营仓 Dooya','全品类自营','自营店','2025-10-24','豁免','通过','朵芽自营旗舰店'),
]
M = {m[0]: m for m in MERCHANTS}

# ============ 附件04 资料完整性核验（8项必填，旗舰店加品牌授权书） ============
# items: 营业执照/法人身份证明/对公账户证明/类目资质证照/店铺装修素材/退货地址/品牌授权书(旗舰店)
DOC_ITEMS = ['营业执照','法人身份证明','对公账户证明','类目资质证照','店铺装修素材','退货地址']
DOC_STATUS = {  # '齐全' or 缺项列表；默认齐全
 'M-1116': ['店铺装修素材','退货地址'],
}
def doc_missing(code, mtype):
    miss = list(DOC_STATUS.get(code, []))
    if mtype == '旗舰店' and BRAND_AUTH.get(code) == '审核中':
        miss.append('品牌授权书')
    return miss
# 品牌授权书状态（旗舰店必填）
BRAND_AUTH = {'M-1103':'已提供','M-1110':'已提供','M-1115':'审核中'}

# ============ 在售店铺名录（附件05 sheet2，重名判定基准） ============
EXISTING_SHOPS = [
 '棉朵官方旗舰','棉朵BloomBaby海外旗舰','乐哆母婴 LEDE','小棉花家族','贝安萌 Beiameng',
 '优孕孕 Youyun','安睡窝旗舰店','云朵家居旗舰店','童栖童装旗舰店','童栖童装旗舰店-童装',
 '萌萌玩具屋','暖阳家居专营','宝贝出行馆','安途车品专营','蜜芽喂养馆','星辰玩具工厂店',
 '小象服饰店','乐孕母婴馆','童趣家品汇','云朵家居旗舰','朵芽海外专营','婴芽日用旗舰店',
 '辅食小馆旗舰店','谷宝宝谷官方店','优哺屋旗舰店','安坐宝旗舰店','孕贝研究所旗舰店',
 '收纳研究所旗舰店','全家福母婴旗舰店','泡泡小象旗舰店','植护宝宝旗舰店','遛娃神器旗舰店',
]
EXIST = set(EXISTING_SHOPS)

def shop_name_final(m):
    """AC-07：拟用名与在售店铺重名→追加'-'+类目简称；仍重名→追加'-2'递增"""
    name, cat = m[7], m[2]
    if name not in EXIST:
        return name, '无冲突'
    cat_short = cat[:2]  # 类目简称=类目前两字
    cand = f'{name}-{cat_short}'
    if cand not in EXIST:
        return cand, f'重名→加"-{cat_short}"后缀'
    i = 2
    while f'{cand}-{i}' in EXIST:
        i += 1
    return f'{cand}-{i}', f'重名→加"-{cat_short}"仍重名→序号-{i}'

# ============ 创建判定（AC-06） ============
SUB_ROLES = {'旗舰店':['运营专员','客服专员','财务专员','仓储专员'],
             '专营店':['运营专员','客服专员','财务专员'],
             '自营店':['运营专员','财务专员']}

def judge(m):
    code,name,cat,typ,adate,dep,qual,shop = m
    reasons = []
    miss = doc_missing(code, typ)
    if miss: reasons.append('资料缺项：'+'、'.join(miss))
    if dep == '部分到账': reasons.append('保证金未足额到账（部分到账）')
    if qual != '通过': reasons.append(f'类目资质核验={qual}')
    return reasons  # 空=可创建

created, deferred = [], []
for m in MERCHANTS:
    reasons = judge(m)
    if reasons:
        deferred.append((m, reasons))
    else:
        created.append(m)

# 编号分配：按审批通过日期升序（同日按商家编码），仅可创建商家连续编号
created.sort(key=lambda m:(m[4], m[0]))
seq = 0
CREATED = []
for m in created:
    seq += 1
    m_acct = f'DY-ACCT-{seq:06d}'; m_shop = f'DY-SHOP-{seq:06d}'
    admin = f"admin_{m[0].lower().replace('-','')}"
    pwd = f'Dooya@{m[0].split("-")[1]}!'
    shop_final, rename_note = shop_name_final(m)
    n_sub = len(SUB_ROLES[m[3]])
    CREATED.append({'m':m,'acct':m_acct,'shop_no':m_shop,'admin':admin,'pwd':pwd,
                    'shop':shop_final,'rename':rename_note,'n_sub':n_sub,
                    'sub_roles':'、'.join(SUB_ROLES[m[3]])})
created = CREATED  # 统一为dict列表
# deferred 也补齐元组长度便于统一输出
deferred_rows = []
for m, reasons in deferred:
    deferred_rows.append([m[0],m[1],m[3],m[4],'；'.join(reasons)])

N_CREATED = len(created); N_DEFER = len(deferred)
N_SUB = sum(c['n_sub'] for c in created)
TYPE_CNT = {}
for c in created: TYPE_CNT[c['m'][3]] = TYPE_CNT.get(c['m'][3],0)+1
RENAMED = [(c['m'][0],c['m'][1],c['m'][7],c['shop'],c['rename']) for c in created if c['rename']!='无冲突']

# ============ derived.json ============
derived = dict(
    n_total=len(MERCHANTS), n_created=N_CREATED, n_deferred=N_DEFER,
    n_sub_total=N_SUB, type_cnt=TYPE_CNT,
    created=[{'code':c['m'][0],'name':c['m'][1],'cat':c['m'][2],'type':c['m'][3],'adate':c['m'][4],
              'acct':c['acct'],'shop_no':c['shop_no'],'admin':c['admin'],'pwd':c['pwd'],
              'shop':c['shop'],'rename':c['rename'],'n_sub':c['n_sub'],'sub_roles':c['sub_roles']} for c in created],
    deferred=deferred_rows, renamed=RENAMED,
    activate_deadline=ACTIVATE_DEADLINE,
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 入驻审批通过商家清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批通过商家清单'
hdr = ['商家编码','商家名称','主营类目','商家类型','入驻审批通过日期','保证金到账状态','类目资质核验','拟用店铺名']
data = [[m[0],m[1],m[2],m[3],m[4],m[5],m[6],m[7]] for m in MERCHANTS]
style_sheet(ws, hdr, data, [10,20,11,9,15,12,11,22],
 f'{PLATFORM} · 附件01 10月批次入驻审批通过商家清单（{len(MERCHANTS)}家，基准日{ASOF}）',
 notes=['口径说明：①商家类型：旗舰店/专营店/自营店（自营店为平台自营仓，保证金豁免）；②保证金到账状态：已到账/部分到账/豁免；③类目资质核验：资质审核组出具的结论（通过/待复核）；④拟用店铺名为商家申请时填写，重名处理见AC-07。'])
wb.save(os.path.join(ATT,'附件01_入驻审批通过商家清单.xlsx'))

# ============ 附件02 账户创建规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '账户创建规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['AC-01','商家账户编号','商家账户编号=DY-ACCT-6位流水号；店铺编号=DY-SHOP-6位流水号；均按入驻审批通过日期升序（同日按商家编码升序）在本批次可创建商家中连续编号，暂缓商家不占号','编号在创建时一次性分配，格式固定不可改'],
 ['AC-02','管理员账号','每店1个管理员账号=admin_＋商家编码小写去连字符（如M-1101→admin_m1101）；初始临时密码=Dooya@＋编码数字部分＋!（如M-1101→Dooya@1101!）；首次登录强制改密','临时密码仅本次批量创建使用，创建后48小时未登录自动失效需重置'],
 ['AC-03','店铺管理员角色','店铺管理员初始角色=店长，拥有本店全部经营权限；子账号权限矩阵见附件03','店长不可删除，至少保留1个'],
 ['AC-04','默认子账号配置','旗舰店默认4个子账号：运营专员/客服专员/财务专员/仓储专员；专营店默认3个：运营专员/客服专员/财务专员；自营店默认2个：运营专员/财务专员','子账号由店长在后台自行开通，系统按类型预置角色模板'],
 ['AC-05','账户激活时限','账户创建后72小时内商家须完成激活=首次登录改密+复核上传类目资质；逾期未激活账户冻结并转人工跟进','本批次创建日=2025-11-01，激活截止=2025-11-04 23:59'],
 ['AC-06','创建前置条件','满足全部条件方可创建：①资料完整性核验=齐全（附件04）；②保证金到账状态=已到账（自营店豁免）；③类目资质核验=通过；任一不满足→暂缓创建并列明原因','暂缓商家不占用账户/店铺编号，前置条件补齐后并入下一批次'],
 ['AC-07','店铺命名唯一','拟用店铺名与平台在售店铺重名（附件05名录）时，自动追加"-"+类目简称（类目前两字）后缀；若仍重名则追加序号-2/-3递增直至唯一','命名唯一性在店铺开通时校验，在售店铺名录实时更新'],
 ['AC-08','批量上限','单批次账户创建≤20家；超过20家按审批通过日期分批，先到期批次优先','本批次17家≤20家，一次性创建'],
]
style_sheet(ws, hdr, rules, [10,18,95,50],
 f'{PLATFORM} · 附件02 账户创建规则 AC-01~08',
 notes=['说明：①本规则集为账户创建唯一口径依据；②编号/账号/密码均为系统生成，人工不得修改；③暂缓≠驳回，前置条件补齐后可重新提交。'])
wb.save(os.path.join(ATT,'附件02_账户创建规则.xlsx'))

# ============ 附件03 角色权限矩阵 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '角色权限矩阵'
hdr = ['角色','商品管理','订单管理','营销推广','财务结算','客服管理','数据看板','店铺装修','子账号管理']
data = [
 ['店长','审批','审批','审批','审批','审批','查看','操作','操作'],
 ['运营专员','操作','查看','操作','无','无','查看','操作','无'],
 ['客服专员','无','查看','无','无','操作','查看','无','无'],
 ['财务专员','无','查看','无','操作','无','查看','无','无'],
 ['仓储专员','查看','查看','无','无','无','查看','无','无'],
]
style_sheet(ws, hdr, data, [10,11,11,11,11,11,11,11,12],
 f'{PLATFORM} · 附件03 店铺角色权限矩阵',
 notes=['口径说明：①权限等级：无/查看/操作/审批；②店长=店铺管理员，拥有全部权限含审批；③子账号角色由店长分配，默认模板见AC-04；④本矩阵为开店默认配置，后续权限调整走权限配置流程。'])
wb.save(os.path.join(ATT,'附件03_角色权限矩阵.xlsx'))

# ============ 附件04 资料完整性核验表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '资料完整性核验'
hdr = ['商家编码','商家名称','商家类型'] + DOC_ITEMS + ['品牌授权书(旗舰店)'] + ['缺项明细','核验结论']
data = []
for m in MERCHANTS:
    miss = doc_missing(m[0], m[3])
    row = [m[0],m[1],m[3]]
    for it in DOC_ITEMS:
        row.append('缺' if it in miss else '已交')
    if m[3]=='旗舰店':
        row.append(BRAND_AUTH.get(m[0],'已提供'))
    else:
        row.append('不适用')
    concl = '齐全' if not miss else '缺项：'+'、'.join(miss)
    row += ['、'.join(miss) if miss else '—', concl]
    data.append(row)
style_sheet(ws, hdr, data, [10,20,9,10,11,12,12,12,12,14,22,14],
 f'{PLATFORM} · 附件04 商家资料完整性核验表（{len(MERCHANTS)}家，基准日{ASOF}）',
 notes=['口径说明：①必填项=营业执照/法人身份证明/对公账户证明/类目资质证照/店铺装修素材/退货地址，旗舰店加品牌授权书；②核验结论=齐全/缺项明细；③资料完整性仅核材料是否提交，资质内容审核结论见附件01类目资质核验列；④M-1115品牌授权书审核中按缺项处理。'])
wb.save(os.path.join(ATT,'附件04_资料完整性核验表.xlsx'))

# ============ 附件05 开通字段模板与店铺名录 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '开通字段模板'
hdr = ['字段名','字段说明','生成规则','示例']
data = [
 ['商家账户编号','商家在平台的唯一账户ID','DY-ACCT-6位流水（AC-01）','DY-ACCT-000001'],
 ['店铺编号','店铺在平台的唯一ID','DY-SHOP-6位流水（AC-01）','DY-SHOP-000001'],
 ['管理员账号','店铺管理员登录账号','admin_＋商家编码小写去连字符（AC-02）','admin_m1101'],
 ['初始临时密码','首次登录密码','Dooya@＋编码数字＋!（AC-02），48h未登录失效','Dooya@1101!'],
 ['店铺名称','买家端展示名','拟用名过AC-07唯一性校验','云朵家居旗舰店-床品'],
 ['默认子账号','按商家类型预置','旗舰4/专营3/自营2（AC-04）','运营专员/客服专员/财务专员/仓储专员'],
 ['激活截止','账户激活时限','创建后72小时（AC-05）','2025-11-04 23:59'],
]
style_sheet(ws, hdr, data, [14,26,50,40],
 f'{PLATFORM} · 附件05 账户开通字段模板',
 notes=['口径说明：①本表为账户创建输出字段规范；②编号/账号/密码由系统生成不可改；③店铺名称示例为重命名结果示例。'])
ws2 = wb.create_sheet('在售店铺名录')
hdr2 = ['序号','在售店铺名','商家类型','主营类目','开店日期']
data2 = []
shop_types = (['旗舰店']*8 + ['专营店']*14 + ['旗舰店']*10)[:len(EXISTING_SHOPS)]
shop_cats = (['快消','快消','快消','快消','孕产','孕产','家居','家居','服饰','服饰',
              '玩具','家居','出行','喂养','喂养','洗护','洗护','辅食','辅食','座椅',
              '收纳','综合','洗护','服饰','喂养','座椅','孕产','收纳','综合','洗护','出行','大件']*2)[:len(EXISTING_SHOPS)]
from datetime import date, timedelta
base_d = date(2024,3,1)
for i,nm in enumerate(EXISTING_SHOPS,1):
    data2.append([i,nm,shop_types[i-1],shop_cats[i-1],(base_d+timedelta(days=i*37)).isoformat()])
style_sheet(ws2, hdr2, data2, [6,30,9,9,12],
 f'{PLATFORM} · 附件05 在售店铺名录（{len(EXISTING_SHOPS)}家，AC-07重名校验基准）',
 notes=['口径说明：①本名录为店铺命名唯一性校验基准，实时更新；②重名判定=拟用店铺名与本名录完全一致；③含平台自营与第三方商家店铺。'])
wb.save(os.path.join(ATT,'附件05_账户开通字段与店铺名录.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '账户创建清单'
hdr = ['商家账户编号','店铺编号','商家编码','商家名称','商家类型','管理员账号','初始临时密码','默认子账号数','子账号角色','店铺名称(最终)','激活截止','状态']
data = [[c['acct'],c['shop_no'],c['m'][0],c['m'][1],c['m'][3],c['admin'],c['pwd'],c['n_sub'],c['sub_roles'],c['shop'],ACTIVATE_DEADLINE,'已创建待激活'] for c in created]
style_sheet(ws, hdr, data, [15,14,10,18,9,18,16,10,30,26,18,12],
 f'{PLATFORM} · 2025-11-01批次商家账户创建清单（{N_CREATED}家）',
 notes=[f'口径：编号/账号/密码按AC-01~03生成；子账号按AC-04默认配置；店铺名经AC-07唯一性校验；激活截止{ACTIVATE_DEADLINE}（AC-05）。'])
ws2 = wb.create_sheet('暂缓创建清单')
hdr2 = ['商家编码','商家名称','商家类型','审批通过日期','暂缓原因','补齐后处理']
data2 = [[r[0],r[1],r[2],r[3],r[4],'前置条件补齐后并入下一批次创建（不占用本批次编号）'] for r in deferred_rows]
style_sheet(ws2, hdr2, data2, [10,20,9,15,50,44],
 f'暂缓创建清单（{N_DEFER}家，AC-06前置条件未满足）',
 notes=['口径：暂缓≠驳回；保证金未足额/类目资质待复核/资料缺项三类原因，补齐后重新提交。'])
ws3 = wb.create_sheet('重命名记录')
hdr3 = ['商家编码','商家名称','拟用店铺名','最终店铺名','处理规则']
data3 = [[r[0],r[1],r[2],r[3],r[4]] for r in RENAMED]
style_sheet(ws3, hdr3, data3, [10,20,24,26,40],
 f'店铺重命名记录（{len(RENAMED)}家，AC-07）',
 notes=['口径：拟用名与在售店铺名录重名时自动追加类目简称后缀，仍重名追加序号。'])
ws4 = wb.create_sheet('口径说明')
hdr4 = ['项目','口径']
data4 = [
 ['批次','2025-10月入驻审批通过17家，创建日2025-11-01'],
 ['创建判定','AC-06三前置：资料齐全+保证金到账(自营豁免)+类目资质通过'],
 ['编号规则','DY-ACCT/DY-SHOP-6位流水，按审批日期升序连续编号，暂缓不占号'],
 ['账号密码','admin_＋编码小写；Dooya@＋数字＋!；48h未登录失效'],
 ['子账号','旗舰4(运营/客服/财务/仓储)/专营3(运营/客服/财务)/自营2(运营/财务)'],
 ['激活时限','72小时，截止2025-11-04 23:59，逾期冻结转人工'],
 ['店铺命名','重名→+类目简称→仍重名→序号-2递增（AC-07）'],
 ['批量上限','单批次≤20家，本批17家一次性创建（AC-08）'],
]
style_sheet(ws4, hdr4, data4, [14,110], '口径说明')
wb.save(os.path.join(DEL,'商家账户创建批次单.xlsx'))

# 打印核对
print('total:', len(MERCHANTS), 'created:', N_CREATED, 'deferred:', N_DEFER, 'sub_total:', N_SUB)
print('type_cnt:', TYPE_CNT)
print('renamed:', RENAMED)
print('deferred:')
for r in deferred_rows: print(' ', r)
for c in created:
    print(' ', c['acct'], c['shop_no'], c['m'][0], c['m'][1], c['m'][3], c['admin'], c['pwd'], 'subs='+str(c['n_sub']), c['shop'], '|', c['rename'])
