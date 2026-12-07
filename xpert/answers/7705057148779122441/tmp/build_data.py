#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057148779122441 · 商家入驻与开店工作流/收集商家入驻资料
场景：朵芽母婴跨境平台 Dooya 商家入驻组，2025-11-03，双11大促启动日11-08前，
首批20家招商目标商家进入入驻资料收集核验。按RN-01~08规则对每家商家12项应提交
材料执行完整度核算与判定，输出《首批入驻商家资料收集核验表》。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave33'))
from wave33_common import style_sheet, save_wb
import openpyxl

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PLATFORM = '朵芽母婴跨境平台 Dooya'
ASOF = '2025-11-03'
DEADLINE_OPEN = '2025-11-08'          # 大促启动日/开店日
EFFECTIVE_NEED = '2026-02-05'         # RN-05：证照有效期须覆盖开店日+90天
PATCH_DEADLINE = '2025-11-07'         # RN-06：限期补件截止（开店前1天）

# ============ 附件02 类目资质矩阵 ============
# cat_code -> (cat_name, B1名称, B2名称)
CAT_B = {
 'CAT-02': ('喂养用品',   '食品接触材料检测报告',        '生产许可证或OEM代工协议'),
 'CAT-03': ('辅食营养',   '食品经营许可证（SC许可）',     '产品备案与检测报告'),
 'CAT-04': ('婴儿洗护',   '化妆品生产许可证/备案凭证',    '产品备案凭证'),
 'CAT-05': ('床品家居',   '面料成分检测报告',            'GB31701婴幼儿纺织品安全检测报告'),
 'CAT-06': ('出行大件',   'CCC强制性产品认证',           '结构强度检测报告'),
 'CAT-07': ('安全座椅',   'CCC强制性产品认证',           '座椅结构检测报告'),
 'CAT-09': ('童装服饰',   'GB31701检测报告',             '成分标识合规声明'),
 'CAT-10': ('孕产用品',   '产品安全检测报告',            '医疗器械备案凭证或普通消费品声明'),
 'CAT-11': ('家居收纳',   '材质安全检测报告',            '稳定性测试报告'),
 'CAT-12': ('母婴综合',   '主营类目资质声明',            '类目产品检测报告'),
}

# 材料目录（A/C类固定；B类名称按类目映射）
# code, 大类, 名称(A/C固定名), 是否关键, 证照类(Y/N), 有效期口径
MAT_BASE = [
 ('A1','主体资质','营业执照',               '是','Y','长期有效'),
 ('A2','主体资质','法人身份证',             '是','Y','身份证有效期'),
 ('A3','主体资质','法人手机号实名核验',      '否','N','—'),
 ('A4','主体资质','对公账户证明',           '否','N','—'),
 ('A5','主体资质','经营场所证明',           '否','Y','租赁/产权有效期'),
 ('A6','主体资质','商标注册证或品牌授权书',  '否','Y','注册有效期'),
 ('C1','经营信息','店铺名称与类目确认',      '否','N','—'),
 ('C2','经营信息','仓储地址与物流模板',      '否','N','—'),
 ('C3','经营信息','退货地址与售后政策',      '否','N','—'),
 ('C4','结算信息','收款账户与税务信息',      '否','N','—'),
]
KEY_CODES = {'A1','A2','B1','B2'}
LICENSE_CODES = {'A1','A2','A5','A6','B1','B2'}   # 证照类（RN-05适用）

# ============ 商家池（20家，招商首批目标子集） ============
# (mid, name, cat, mtype, app_status, gmv_m, submit_batch)
MCH = [
 ('AP-2025-001','优哺屋 Youbu','CAT-02','企业','已通过待激活',46000,'2025-10-30'),
 ('AP-2025-002','奶星人 Naixing','CAT-02','企业','合同待签',42000,'2025-10-31'),
 ('AP-2025-003','哺恩家 Boun','CAT-02','企业','保证金待缴',38000,'2025-10-30'),
 ('AP-2025-007','辅食小馆 Fushi','CAT-03','企业','已通过待激活',40000,'2025-10-28'),
 ('AP-2025-008','谷宝宝谷 Gubao','CAT-03','企业','合同待签',34000,'2025-10-30'),
 ('AP-2025-009','米小窝 Mixiaowo','CAT-03','个体工商户','保证金待缴',28000,'2025-10-31'),
 ('AP-2025-012','泡泡小象 Paopao','CAT-04','企业','已通过待激活',22000,'2025-10-29'),
 ('AP-2025-013','植护宝宝 Zhiho','CAT-04','企业','合同待签',20000,'2025-10-31'),
 ('AP-2025-014','婴肌研究所 Yingji','CAT-04','企业','保证金待缴',18000,'2025-10-30'),
 ('AP-2025-015','柔护屋 Rouhu','CAT-04','个体工商户','已通过待激活',16000,'2025-10-30'),
 ('AP-2025-017','安睡窝 Anyi','CAT-05','企业','已通过待激活',30000,'2025-10-28'),
 ('AP-2025-018','云朵家居 Yunduo','CAT-05','企业','合同待签',28000,'2025-10-31'),
 ('AP-2025-022','遛娃神器 Louwa','CAT-06','企业','保证金待缴',65000,'2025-10-31'),
 ('AP-2025-025','安坐宝 Anzuo','CAT-07','企业','已通过待激活',55000,'2025-10-28'),
 ('AP-2025-026','童行座椅 Tongxing','CAT-07','企业','合同待签',48000,'2025-10-31'),
 ('AP-2025-029','小果衣裳 Guoyi','CAT-09','个体工商户','已通过待激活',26000,'2025-10-29'),
 ('AP-2025-033','孕贝研究所 Yunbei','CAT-10','企业','已通过待激活',22000,'2025-10-29'),
 ('AP-2025-034','妈咪仓库 Mammy','CAT-10','企业','合同待签',18000,'2025-10-30'),
 ('AP-2025-038','收纳研究所 Shouna','CAT-11','个体工商户','已通过待激活',18000,'2025-10-30'),
 ('AP-2025-043','全家福母婴 Quanjia','CAT-12','企业','已通过待激活',14000,'2025-10-31'),
]
MINFO = {m[0]: m for m in MCH}
assert len(MCH) == 20

# fails: mid -> {code: (status, note)}   status ∈ 缺失/待补正/已过期
FAILS = {
 'AP-2025-002': {'C1':('缺失','店铺名称未确认'), 'C3':('缺失','退货地址未提供')},
 'AP-2025-003': {'B1':('缺失','食品接触材料检测报告未提交')},
 'AP-2025-008': {'A1':('待补正','营业执照年检章缺失，需补正')},
 'AP-2025-009': {},   # B2 有效期不足，由 RN-05 视同待补正
 'AP-2025-013': {'A5':('待补正','经营场所证明为手写收据，需正式租赁合同'), 'A6':('缺失','无注册商标且未提交无注册商标声明')},
 'AP-2025-014': {'A2':('已过期','法人身份证已过有效期，需换发'), 'B1':('缺失','化妆品备案凭证未提交')},
 'AP-2025-017': {'C2':('缺失','仓储地址未提供'), 'C4':('待补正','收款账户户名与营业执照不一致')},
 'AP-2025-018': {'C1':('缺失',''), 'C2':('缺失',''), 'C3':('缺失',''), 'C4':('缺失','')},
 'AP-2025-022': {},   # 全部已提交待核验，见 PENDS
 'AP-2025-026': {},   # A2 有效期不足，由 RN-05 视同待补正
 'AP-2025-034': {'C3':('缺失','')},
 'AP-2025-038': {},   # 见 PENDS
 'AP-2025-043': {'B1':('缺失',''), 'B2':('待补正','检测报告未含最新国标号'), 'C1':('缺失',''), 'C2':('缺失','')},
}
# pends: mid -> [codes] 状态=已提交待核验
PENDS = {
 'AP-2025-001': ['C4'],
 'AP-2025-012': ['C2'],
 'AP-2025-015': ['C1','C2','C3'],
 'AP-2025-022': ['A4','C1','C2'],
 'AP-2025-029': ['C4'],
 'AP-2025-034': ['C4'],
 'AP-2025-038': ['A3','A4','C4'],
}
# 有效期覆盖不足（RN-05）：(mid, code) -> 有效期至（<2026-02-05，台账状态仍为已核验通过）
EXPIRY_EDGE = {
 ('AP-2025-009','B2'): '2026-01-10',   # 产品备案与检测报告 有效期不足
 ('AP-2025-026','A2'): '2026-01-20',   # 法人身份证 有效期不足
}

# 默认证照类有效期
DEF_EXP = {'A1':'长期有效','A2':'2030-06-15','A5':'2026-08-31','A6':'2035-08-15','B1':'2027-03-31','B2':'2027-03-31'}
SUBMIT_DATES = ['2025-10-27','2025-10-28','2025-10-29','2025-10-30','2025-10-31','2025-11-01','2025-11-02','2025-11-03']

def mat_rows(mid):
    """返回该商家12项材料明细行 [(code,name,cat,key,lic,status,submit,expiry,note)]"""
    m = MINFO[mid]; cat = m[2]; ctype = CAT_B[cat]
    rows = []
    fails = FAILS.get(mid, {}); pends = PENDS.get(mid, [])
    # A类+固定C类
    for code, grp, name, key, lic, exp_rule in MAT_BASE:
        if code in fails:
            st, note = fails[code]
        elif code in pends:
            st, note = '已提交待核验', '已提交，待入驻组核验'
        else:
            st, note = '已核验通过', ''
        if code == 'A4' and m[3] == '个体工商户':
            name = '个人收款账户及税务信息声明'
        exp = DEF_EXP.get(code, '—') if lic == 'Y' else '—'
        if (mid, code) in EXPIRY_EDGE:
            exp = EXPIRY_EDGE[(mid, code)]
        sub = '—' if st == '缺失' else SUBMIT_DATES[(hash(mid + code) % len(SUBMIT_DATES))]
        rows.append([code, name, grp, key, lic, st, sub, exp, note])
    # B类（2项，名称按类目）
    for i, bcode in enumerate(('B1', 'B2')):
        name = ctype[1 + i]
        if bcode in fails:
            st, note = fails[bcode]
        elif bcode in pends:
            st, note = '已提交待核验', '已提交，待入驻组核验'
        else:
            st, note = '已核验通过', ''
        exp = EXPIRY_EDGE.get((mid, bcode), DEF_EXP[bcode])
        sub = '—' if st == '缺失' else SUBMIT_DATES[(hash(mid + bcode) % len(SUBMIT_DATES))]
        rows.append([bcode, name, '类目资质', '是', 'Y', st, sub, exp, note])
    # 排序：A,B,C
    order = {'A':0,'B':1,'C':2}
    rows.sort(key=lambda r: (order[r[0][0]], r[0]))
    return rows

def adj_status(mid, code, st, exp):
    """RN-05：证照类有效期至<2026-02-05 视同待补正"""
    if code in LICENSE_CODES and st == '已核验通过' and exp not in ('—', '长期有效') and exp < EFFECTIVE_NEED:
        return '待补正（有效期不足）'
    return st

def verdict(mid):
    rows = mat_rows(mid)
    n_req = len(rows)  # 12
    adj = [(r[0], adj_status(mid, r[0], r[5], r[7])) for r in rows]
    n_pass = sum(1 for _, s in adj if s == '已核验通过')
    comp = round(n_pass / n_req * 100, 1)
    key_states = {c: s for c, s in adj if c in KEY_CODES}
    key_bad = any(s in ('缺失', '待补正', '已过期', '待补正（有效期不足）') for s in key_states.values())
    any_fail = any(s in ('缺失', '待补正', '已过期', '待补正（有效期不足）') for _, s in adj)
    if key_bad or comp < 70:
        v = '退回补件'
    elif not any_fail and comp >= 90:
        v = '可提交审核'
    else:
        v = '限期补件'
    # 缺失/未通过清单
    issues = [(c, s) for c, s in adj if s != '已核验通过']
    return dict(mid=mid, n_req=n_req, n_pass=n_pass, comp=comp, verdict=v,
                issues=issues, key_states=key_states)

RESULTS = {m[0]: verdict(m[0]) for m in MCH}
DIST = {}
for r in RESULTS.values(): DIST[r['verdict']] = DIST.get(r['verdict'], 0) + 1

# ============ derived.json ============
derived = dict(
    n_mch=len(MCH), n_items_per=12, dist=DIST,
    results=[dict(mid=k, name=MINFO[k][1], cat=MINFO[k][2], cat_name=CAT_B[MINFO[k][2]][0],
                  mtype=MINFO[k][3], app_status=MINFO[k][4], gmv_m=MINFO[k][5],
                  n_req=v['n_req'], n_pass=v['n_pass'], comp=v['comp'], verdict=v['verdict'],
                  issues=[{'code': c, 'status': s} for c, s in v['issues']]) for k, v in RESULTS.items()],
    material_rows={m[0]: mat_rows(m[0]) for m in MCH},
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

# ============ 附件01 入驻资料清单与要求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '材料目录'
hdr = ['材料编号','材料大类','材料名称','是否关键材料','证照类','有效期口径','替代/补充说明']
data = [list(r) for r in MAT_BASE] + [
 ['B1','类目资质','类目资质材料1（名称见附件02类目矩阵）','是','Y','检测报告/许可有效期','按主营类目确定具体名称'],
 ['B2','类目资质','类目资质材料2（名称见附件02类目矩阵）','是','Y','检测报告/许可有效期','按主营类目确定具体名称'],
]
notes_extra = {
 'A4': '个体工商户可用"个人收款账户及税务信息声明"替代对公账户证明（RN-07）',
 'A6': '无注册商标的商家须提交"无注册商标声明"，视同通过',
 'B1': 'B1/B2具体材料名称按附件02类目资质矩阵执行',
 'B2': 'B1/B2具体材料名称按附件02类目资质矩阵执行',
}
data = [[r[0], r[1], r[2], r[3], r[4], r[5], notes_extra.get(r[0], '')] for r in data]
style_sheet(ws, hdr, data, [9,10,34,12,9,18,52],
 f'{PLATFORM} · 附件01 商家入驻资料清单（{len(data)}项）',
 notes=['口径说明：①关键材料=A1营业执照/A2法人身份证/B1类目资质1/B2类目资质2，缺失或未通过直接退回补件（RN-04）；②证照类材料有效期要求见附件04 RN-05；③应提交材料数=主体资质6项+类目资质2项+经营结算4项=12项（RN-01）。'])
wb.save(os.path.join(ATT, '附件01_商家入驻资料清单.xlsx'))

# ============ 附件02 类目资质矩阵 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '类目资质矩阵'
hdr = ['招商类目编码','类目名称','B1类目资质材料','B2类目资质材料','资质监管口径']
data = []
for code, (name, b1, b2) in CAT_B.items():
    note = '食品类目须SC许可' if code in ('CAT-02','CAT-03') else ('座椅/大件须CCC认证' if code in ('CAT-06','CAT-07') else '按类目执行')
    data.append([code, name, b1, b2, note])
style_sheet(ws, hdr, data, [12,12,32,36,26],
 f'{PLATFORM} · 附件02 类目资质要求矩阵（{len(data)}个招商类目）',
 notes=['口径说明：①每家商家按主营类目（招商类目编码）确定B1/B2两项类目资质材料；②母婴综合类目按主营子类目就高执行，本矩阵取综合类目最低要求。'])
wb.save(os.path.join(ATT, '附件02_类目资质矩阵.xlsx'))

# ============ 附件03 商家信息 + 材料明细 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '商家信息'
hdr = ['申请编号','商家名称','主营类目','类目名称','商家类型','申请状态','预计月GMV(USD)','资料提交批次']
data = [[m[0], m[1], m[2], CAT_B[m[2]][0], m[3], m[4], m[5], m[6]] for m in MCH]
style_sheet(ws, hdr, data, [12,18,10,10,12,12,15,14],
 f'{PLATFORM} · 附件03 首批入驻商家信息（{len(MCH)}家，基准日{ASOF}）',
 notes=['口径说明：①申请编号沿用招商申请池编号（AP-2025系列）；②申请状态为招商阶段状态，入驻组以本表+材料明细为准；③商家类型：企业=须对公账户证明，个体工商户=可用个人收款账户及税务信息声明替代（RN-07）。'])
ws2 = wb.create_sheet('材料提交明细')
hdr2 = ['申请编号','商家名称','材料编号','材料名称','材料大类','是否关键材料','提交状态','提交日期','有效期至','核验备注']
data2 = []
for m in MCH:
    for r in mat_rows(m[0]):
        data2.append([m[0], m[1], r[0], r[1], r[2], r[3], r[5], r[6], r[7], r[8]])
style_sheet(ws2, hdr2, data2, [12,16,9,32,10,12,14,12,12,34],
 f'{PLATFORM} · 附件03 材料提交明细（{len(MCH)}家×12项={len(data2)}行）',
 notes=['口径说明：①提交状态：已核验通过=唯一计入完整度的状态；已提交待核验=已收待核不计入；缺失=未提交；待补正=核验驳回待补件；已过期=证照超过有效期；②有效期至仅证照类材料填写，"—"=无有效期或长期有效；③有效期不足的判定按附件04 RN-05执行，台账状态未按RN-05预调整。'])
wb.save(os.path.join(ATT, '附件03_商家信息与材料明细.xlsx'))

# ============ 附件04 核验规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['RN-01','应提交材料','每家商家应提交材料=主体资质6项（A1~A6）+类目资质2项（B1/B2，名称按附件02矩阵）+经营结算4项（C1~C4）=12项','类目资质材料名称以商家主营类目对应矩阵行为准'],
 ['RN-02','状态口径','已核验通过=唯一计入完整度的状态；已提交待核验=已收待核不计入完整度；缺失=未提交；待补正=核验驳回待商家补件；已过期=证照超过有效期','同一材料只计一个状态'],
 ['RN-03','完整度','完整度=已核验通过材料数÷应提交材料数×100%（保留1位小数，分母=应提交材料数12）','有效期视同调整见RN-05'],
 ['RN-04','判定规则','按优先级：①任一关键材料（A1/A2/B1/B2）状态∈{缺失,待补正,已过期,待补正（有效期不足）}→退回补件；②完整度<70%→退回补件；③关键材料全部已核验通过且完整度≥90%且无材料处于{缺失,待补正,已过期,待补正（有效期不足）}→可提交审核；④其余→限期补件','限期补件含关键材料待核验、非关键材料缺口、完整度70%~90%情形'],
 ['RN-05','证照有效期','证照类材料（A1/A2/A5/A6/B1/B2）有效期至须≥2026-02-05（开店日2025-11-08+90天）；台账状态为已核验通过但有效期至<2026-02-05的，视同待补正（有效期不足）参与RN-04判定','"长期有效"与"—"不视为不足'],
 ['RN-06','补件时限','限期补件截止=2025-11-07（开店前1天）；退回补件商家重新提交全部材料后重新核验；已提交待核验材料由入驻组在判定前完成核验','逾期未补件商家顺延至下一入驻批次'],
 ['RN-07','个体工商户替代','个体工商户A4材料可用"个人收款账户及税务信息声明"替代对公账户证明，视同满足RN-01应提交要求','材料明细中A4名称已按商家类型显示'],
 ['RN-08','统计口径','家数/材料数为整数；完整度保留1位小数并标注分母=应提交材料数；判定结果三档：可提交审核/限期补件/退回补件','同一商家多项缺失合并列示，不重复计家数'],
]
style_sheet(ws, hdr, rules, [10,16,95,50],
 f'{PLATFORM} · 附件04 入驻资料核验规则 RN-01~08',
 notes=[f'说明：①本规则集为资料收集核验唯一口径依据；②开店日={DEADLINE_OPEN}，证照有效期覆盖要求=开店日+90天={EFFECTIVE_NEED}；③补件截止={PATCH_DEADLINE}。'])
wb.save(os.path.join(ATT, '附件04_入驻资料核验规则.xlsx'))

# ============ 附件05 批次与节点计划 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '节点计划'
hdr = ['节点','日期','事项','责任方','SLA/说明']
data = [
 ['N1','2025-10-28~11-02','首批20家商家入驻资料集中提交','商家/招商组','材料明细见附件03'],
 ['N2','2025-11-03','入驻组执行材料核验与完整度判定（本任务基准日）','入驻运营组','按RN-01~08执行'],
 ['N3','2025-11-04','可提交审核商家材料提交平台审核；限期补件通知发出','入驻运营组','通知含缺失材料清单'],
 ['N4','2025-11-07','限期补件截止；逾期未补件顺延下一批次','商家/入驻组','RN-06'],
 ['N5','2025-11-08','双11大促启动日；资料齐全商家开店','平台/商家','流量扶持窗口11-08~11-21'],
 ['N6','2025-11-11','顺延批次商家补件复审与开店','入驻运营组','第二批次'],
]
style_sheet(ws, hdr, data, [8,20,52,14,40],
 f'{PLATFORM} · 附件05 首批入驻批次节点计划',
 notes=['口径说明：①本计划为首批20家招商目标商家的入驻排期；②大促流量扶持仅覆盖11-08按期开店商家，顺延商家扶持期相应顺延。'])
wb.save(os.path.join(ATT, '附件05_入驻批次节点计划.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '资料核验总表'
hdr = ['申请编号','商家名称','主营类目','商家类型','应提交材料数','已核验通过数','完整度(%)','未通过/未收材料','判定结果','补件截止日']
data = []
for r in derived['results']:
    iss = '、'.join(f"{i['code']}({i['status']})" for i in r['issues']) or '—'
    dl = PATCH_DEADLINE if r['verdict'] == '限期补件' else ('—' if r['verdict'] == '可提交审核' else '重新提交后5个工作日内复审')
    data.append([r['mid'], r['name'], r['cat'], r['mtype'], r['n_req'], r['n_pass'],
                 f"{r['comp']:.1f}", iss, r['verdict'], dl])
style_sheet(ws, hdr, data, [12,18,10,12,14,14,10,44,12,20],
 f'{PLATFORM} · 首批入驻商家资料收集核验总表（基准日{ASOF}，开店日{DEADLINE_OPEN}）',
 notes=[f'口径：应提交=12项（RN-01）；已核验通过按RN-02/RN-05调整后计数；完整度=通过数÷12（RN-03）；判定按RN-04；补件截止按RN-06。判定分布：可提交审核{DIST.get("可提交审核",0)}家/限期补件{DIST.get("限期补件",0)}家/退回补件{DIST.get("退回补件",0)}家。'])
ws2 = wb.create_sheet('缺失材料明细')
hdr2 = ['申请编号','商家名称','材料编号','材料名称','材料状态','是否关键材料','处理要求']
data2 = []
name_map = {}
for m in MCH:
    for r in mat_rows(m[0]):
        name_map[(m[0], r[0])] = r[1]
        name_map[(m[0], r[0], 'key')] = r[3]
for r in derived['results']:
    for it in r['issues']:
        key = name_map.get((r['mid'], it['code'], 'key'), '')
        req = '重新提交该项材料' if it['status'] in ('缺失',) else ('按核验意见补正' if '待补正' in it['status'] else '更新证照')
        data2.append([r['mid'], r['name'], it['code'], name_map[(r['mid'], it['code'])], it['status'], key, req])
style_sheet(ws2, hdr2, data2, [12,16,9,34,16,12,24],
 '缺失与未通过材料明细（仅列示未通过/未收材料）',
 notes=['口径：材料状态含RN-05视同调整（待补正（有效期不足））；关键材料缺口直接导致退回补件（RN-04①）。'])
ws3 = wb.create_sheet('判定分布统计')
hdr3 = ['判定结果','商家数','占比(%)','分母','说明']
data3 = [
 ['可提交审核', DIST.get('可提交审核', 0), round(DIST.get('可提交审核', 0)/20*100, 1), '20家', '关键材料全过且完整度≥90%且无失败项，可提交平台审核'],
 ['限期补件', DIST.get('限期补件', 0), round(DIST.get('限期补件', 0)/20*100, 1), '20家', '完整度70%~90%或存在非关键材料缺口，截止2025-11-07补件'],
 ['退回补件', DIST.get('退回补件', 0), round(DIST.get('退回补件', 0)/20*100, 1), '20家', '关键材料未通过或完整度<70%，重新提交全部材料'],
 ['合计', 20, 100.0, '20家', '—'],
]
style_sheet(ws3, hdr3, data3, [14,10,10,8,80], '判定分布统计')
ws4 = wb.create_sheet('口径说明')
hdr4 = ['项目','口径']
data4 = [
 ['数据基准','2025-11-03；开店日2025-11-08；补件截止2025-11-07'],
 ['应提交材料','主体资质6项+类目资质2项+经营结算4项=12项（RN-01）'],
 ['完整度','已核验通过数÷12×100%，保留1位小数，RN-05视同调整后计数（RN-02/03/05）'],
 ['判定','关键材料失败或完整度<70%→退回补件；关键全过+完整度≥90%+无失败项→可提交审核；其余→限期补件（RN-04）'],
 ['有效期','证照类有效期至须≥2026-02-05，不足视同待补正（RN-05）'],
 ['统计','家数整数；占比分母=20家；百分比保留1位小数（RN-08）'],
]
style_sheet(ws4, hdr4, data4, [14,110], '口径说明')
wb.save(os.path.join(DEL, '首批入驻商家资料收集核验表.xlsx'))

# ============ 打印核对 ============
print('mch:', len(MCH), 'dist:', DIST)
for r in derived['results']:
    print(f"  {r['mid']} {r['name']} {r['cat']} pass={r['n_pass']}/12 comp={r['comp']}% -> {r['verdict']} issues={[(i['code'],i['status']) for i in r['issues']]}")
print('issue_rows:', sum(len(r['issues']) for r in derived['results']))
