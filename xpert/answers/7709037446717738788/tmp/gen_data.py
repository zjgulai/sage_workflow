#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446717738788 核验商家主体资质（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby平台招商入驻审核组风控合规专员，基准日2025-12-05，
# 12月入驻批次14家商家已通过类目资质初审，进入主体资质穿透核验环节：
# ①营业执照真伪（USCC第18位校验码+登记信息一致性）+ ②股权结构穿透（UBO≥25%直接与间接合并计算）
# + ③失信/经营异常/严重违法名单比对 + ④关联风险（平台清退黑名单/同批次一实控人一主体），
# 规则EV-01~08自成体系，全部数字可由附件复算。
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = '2025-12-05'   # 核验基准日
BATCH = '2025-12月入驻批次'
DEADLINE = '2025-12-08'    # 结论出具截止（双12开店窗口前）

# ============ 1. 统一社会信用代码（USCC）校验（附件02表2口径，GB 32100-2015） ============
CHARSET = '0123456789ABCDEFGHJKLMNPQRTUWXY'   # 31字符集（不含I/O/S/V/Z）
W17 = [1, 3, 9, 27, 19, 26, 16, 17, 20, 29, 25, 13, 8, 24, 10, 30, 28]

def uscc_check(prefix17):
    s = sum(CHARSET.index(c) * W17[i] for i, c in enumerate(prefix17))
    return CHARSET[(31 - s % 31) % 31]

def uscc_full(prefix17):
    return prefix17 + uscc_check(prefix17)

def uscc_valid(u):
    return len(u) == 18 and all(c in CHARSET for c in u) and u[17] == uscc_check(u[:17])

# ============ 2. 商家主体申报数据（附件01）与官方登记底档（附件02表1） ============
# (编号, 店铺名, 主体名称, USCC前17位, 法定代表人, 注册资本申报(万元), 注册资本官方(万元), 成立日期, 官方登记状态, 注销日期, 城市)
MERCHANTS = [
 ('M-3001', '蓓安母婴旗舰店',   '杭州蓓安母婴用品有限公司',   '91330106MA27X8K3H', '王某鹏', 1000, 1000, '2019-03-12', '存续',   None,         '杭州'),
 ('M-3002', '柔星童装专营店',   '深圳柔星童装有限公司',       '91440300MA5F2TR8M', '林某',   500,  500,  '2020-06-18', '存续',   None,         '深圳'),
 ('M-3003', '禾苗辅食专营店',   '上海禾苗辅食有限公司',       '91310115MB3W9EY2K', '刘某',   500,  300,  '2018-09-05', '存续',   None,         '上海'),
 ('M-3004', '布谷鸟玩具专营店', '东莞布谷鸟玩具制造有限公司', '91441900MC7H4P5TR', '黄某',   800,  800,  '2017-11-23', '存续',   None,         '东莞'),
 ('M-3005', '稚芽母婴专营店',   '广州稚芽母婴连锁有限公司',   '91440101MD2X9C4T6', '徐某',   2000, 2000, '2016-05-30', '已注销', '2025-10-20', '广州'),
 ('M-3006', '糖豆婴品专营店',   '宁波糖豆婴品有限公司',       '91330201ME8K5W2E9', '王某杰', 300,  300,  '2021-01-15', '存续',   None,         '宁波'),
 ('M-3007', '萌芽洗护专营店',   '苏州萌芽洗护用品有限公司',   '91320594MF3B7N6M4', '高某',   600,  600,  '2019-08-08', '存续',   None,         '苏州'),
 ('M-3008', '星朵婴品专营店',   '义乌星朵婴儿用品有限公司',   '91330782MG5T9R2W8', '李某',   200,  200,  '2022-04-01', '存续',   None,         '义乌'),
 ('M-3009', '悦贝寝居专营店',   '南通悦贝寝居有限公司',       '91320600MH4D6E8Y3', '蒋某',   1200, 1200, '2015-12-10', '存续',   None,         '南通'),
 ('M-3010', '初乳时光专营店',   '青岛初乳时光食品有限公司',   '91370200MJ9H5M7B2', '于某',   400,  400,  '2020-02-28', '存续',   None,         '青岛'),
 ('M-3011', '小满母婴专营店',   '成都小满母婴用品有限公司',   '91510100MK6T8K3D5', '罗某',   150,  150,  '2023-07-19', '存续',   None,         '成都'),
 ('M-3012', '棉柔坊专营店',     '佛山棉柔坊日用品有限公司',   '91440600ML2Y9W4H7', '梁某',   350,  350,  '2018-04-25', '存续',   None,         '佛山'),
 ('M-3013', '巧手贝贝专营店',   '泉州巧手贝贝婴童用品有限公司', '91350500MM8M3T6K9', '王某鹏', 900,  900,  '2021-10-11', '存续',   None,         '泉州'),
 ('M-3014', '云杉母婴专营店',   '长沙云杉母婴用品有限公司',   '91430100MN7K2W9P5', '欧阳某', 450,  450,  '2019-12-02', '存续',   None,         '长沙'),
]
M = {m[0]: m for m in MERCHANTS}

# 自然人证件号（脱敏），UBO比对以证件号为准
PID = {
 '王某鹏': '3505**********1234', '陈某': '3301**********0842', '赵某': '3301**********1135',
 '林某': '4403**********2201', '周某': '4403**********3312', '钱某': '4403**********4415',
 '何某': '4403**********5520', '郑某': '4403**********6628', '孔某': '4403**********7731',
 '曹某': '4403**********8837', '刘某': '3101**********5501', '吴某': '3101**********5502',
 '黄某': '4419**********7701', '单某': '4419**********7702', '徐某': '4401**********9901',
 '王某杰': '3302**********4477', '马某': '3302**********4478', '高某': '3205**********6101',
 '顾某': '3205**********6102', '李某': '3307**********8201', '张某': '3307**********8202',
 '蒋某': '3206**********3301', '孙某': '3206**********3302', '禹某': '3206**********3303',
 '于某': '3702**********1201', '罗某': '5101**********7401', '梁某': '4406**********2601',
 '唐某': '4406**********2602', '龚某': '3505**********8801', '欧阳某': '4301**********4501',
 '冯某': '4301**********4502',
}

# 申报USCC：13家为合法代码；M-3004申报证照第18位校验码错误（疑似伪造变造），官方底档为正确代码
USCC_DECL = {m[0]: uscc_full(m[3]) for m in MERCHANTS}
USCC_OFF = dict(USCC_DECL)
_bad_idx = (CHARSET.index(uscc_check(M['M-3004'][3])) + 7) % len(CHARSET)
USCC_DECL['M-3004'] = M['M-3004'][3] + CHARSET[_bad_idx]
assert not uscc_valid(USCC_DECL['M-3004']) and USCC_DECL['M-3004'] != USCC_OFF['M-3004']
for m in MERCHANTS:
    if m[0] != 'M-3004':
        assert uscc_valid(USCC_DECL[m[0]]) and USCC_DECL[m[0]] == USCC_OFF[m[0]]

# ============ 3. 股权结构（附件03）：直接股东 + 法人股东上层结构 + 申报UBO ============
SHARE = {
 'M-3001': [('王某鹏', 'N', 65), ('杭州云贝投资有限公司', 'C', 35)],
 'M-3002': [('林某', 'N', 35), ('周某', 'N', 25), ('钱某', 'N', 8), ('何某', 'N', 8), ('郑某', 'N', 8), ('孔某', 'N', 8), ('曹某', 'N', 8)],
 'M-3003': [('刘某', 'N', 70), ('吴某', 'N', 30)],
 'M-3004': [('黄某', 'N', 80), ('单某', 'N', 20)],
 'M-3005': [('徐某', 'N', 60), ('广州穗发商贸有限公司', 'C', 40)],
 'M-3006': [('王某杰', 'N', 90), ('马某', 'N', 10)],
 'M-3007': [('高某', 'N', 55), ('苏州科净科技有限公司', 'C', 45)],
 'M-3008': [('李某', 'N', 30), ('义乌恒通贸易有限公司', 'C', 70)],
 'M-3009': [('蒋某', 'N', 40), ('南通锦绣控股有限公司', 'C', 60)],
 'M-3010': [('于某', 'N', 100)],
 'M-3011': [('罗某', 'N', 20), ('成都天府实业有限公司', 'C', 80)],
 'M-3012': [('梁某', 'N', 50), ('唐某', 'N', 50)],
 'M-3013': [('王某鹏', 'N', 55), ('泉州刺桐投资有限公司', 'C', 45)],
 'M-3014': [('欧阳某', 'N', 70), ('冯某', 'N', 30)],
}
# 法人股东上层股东名册；None=商家未申报（披露缺失，无法穿透）
CORP = {
 '杭州云贝投资有限公司': [('陈某', 'N', 70), ('赵某', 'N', 30)],
 '广州穗发商贸有限公司': [('徐某', 'N', 100)],
 '苏州科净科技有限公司': [('高某', 'N', 60), ('顾某', 'N', 40)],
 '义乌恒通贸易有限公司': [('张某', 'N', 100)],
 '南通锦绣控股有限公司': [('孙某', 'N', 90), ('禹某', 'N', 10)],
 '成都天府实业有限公司': None,
 '泉州刺桐投资有限公司': [('王某鹏', 'N', 80), ('龚某', 'N', 20)],
}
DECLARED_UBO = {
 'M-3001': ['王某鹏'],
 'M-3002': ['林某', '周某'],
 'M-3003': ['刘某', '吴某'],
 'M-3004': ['黄某'],
 'M-3005': ['徐某'],
 'M-3006': ['王某杰'],
 'M-3007': ['高某'],
 'M-3008': ['李某'],
 'M-3009': ['蒋某', '孙某'],
 'M-3010': ['于某'],
 'M-3011': ['罗某'],
 'M-3012': ['梁某', '唐某'],
 'M-3013': ['王某鹏'],
 'M-3014': ['欧阳某', '冯某'],
}
UBO_MIN = 25.0   # EV-05 受益所有人阈值（直接+间接合并≥25%）

def penetrate(m):
    """逐层穿透至自然人并合并计算持股%。返回(UBO{姓名:合并持股}, 穿透完整?, 未披露法人股东[], 全部自然人合并持股{姓名:%})"""
    agg, missing = {}, []

    def walk(holders, factor):
        for name, typ, pct in holders:
            eff = factor * pct / 100.0
            if typ == 'N':
                agg[name] = round(agg.get(name, 0.0) + eff, 4)
            else:
                sub = CORP.get(name)
                if sub is None:
                    missing.append(name)
                else:
                    walk(sub, eff)
    walk(SHARE[m], 100.0)
    ubo = {n: round(v, 2) for n, v in agg.items() if v >= UBO_MIN - 1e-9}
    return ubo, (len(missing) == 0), missing, {n: round(v, 2) for n, v in agg.items()}

def chain_text(m):
    """穿透链文本：'王某鹏65%（直接）；杭州云贝投资35%（法人股东）→ 陈某35%×70%=24.5%（间接）'"""
    out = []
    for name, typ, pct in SHARE[m]:
        if typ == 'N':
            out.append('%s %.4g%%（直接）' % (name, pct))
        else:
            sub = CORP.get(name)
            if sub is None:
                out.append('%s %.4g%%（法人股东，上层股东未申报）' % (name, pct))
            else:
                subs = '、'.join('%s %.4g%%×%.4g%%=%.4g%%' % (n2, pct, p2, pct * p2 / 100.0) for n2, t2, p2 in sub if t2 == 'N')
                out.append('%s %.4g%%（法人股东）→ %s' % (name, pct, subs))
    return '；'.join(out)

# ============ 4. 名单与平台关联数据（附件02表3~5 + 附件05） ============
DEADBEAT = {   # 失信被执行人名单：证件号 -> 明细
 PID['王某杰']: dict(name='王某杰', court='宁波市鄞州区人民法院', date='2025-06-18',
                    cause='买卖合同纠纷（2025）浙0212执1834号', amount='86万元', status='全部未履行'),
}
ABNORMAL = {   # 经营异常名录：主体名称 -> (列入原因, 列入日期, 移出日期或None在列)
 '苏州萌芽洗护用品有限公司': ('未按期限公示2024年度报告', '2025-07-10', None),
 '佛山棉柔坊日用品有限公司': ('未按期限公示2024年度报告', '2025-07-15', '2025-09-22'),
 '青岛初乳时光食品有限公司': ('公示信息隐瞒真实情况、弄虚作假', '2025-08-02', None),
}
SERIOUS = {    # 严重违法失信名单：主体名称 -> (列入事由, 列入日期)
 '青岛初乳时光食品有限公司': ('生产不符合食品安全标准的婴幼儿辅助食品被行政处罚', '2025-09-20'),
}
BLACKLIST = {  # 平台清退商家实控人黑名单（附件05表1）：证件号 -> 明细
 PID['孙某']: dict(name='孙某', shop='贝贝屋母婴专营店', date='2024-11-15',
                  reason='销售假冒品牌纸尿裤，平台清退并列入实控人黑名单'),
}
OPERATING = {  # 在营商家实控人清单（附件05表2）：证件号 -> 店铺（一店原则比对底表，本批次无命中）
 '3505**********9901': '童梦谷母婴旗舰店', '3301**********7702': '小鹿出行用品专营店',
 '4403**********5503': '安睡岛寝居专营店', '3101**********8804': '咕咚辅食专营店',
 '3205**********2205': '积木熊玩具专营店', '4406**********1106': '暖阳童装专营店',
}

# ============ 5. 逐家核验（EV-01~08） ============
VERDICT_RANK = {'驳回': 4, '补件': 3, '暂缓': 2, '通过': 1, '关注': 0}
results = {}   # code -> dict
problems = []  # 问题清单

for i, mt in enumerate(MERCHANTS):
    code, shop, entity, p17, legal, cap_d, cap_o, fdate, status, close_d, city = mt
    issues = []  # (级别, 规则, 明细)；级别∈{驳回,补件,暂缓,关注}
    # --- EV-02 USCC 第18位校验码 + 与官方底档一致性 ---
    uscc_d, uscc_o = USCC_DECL[code], USCC_OFF[code]
    uscc_ok = uscc_valid(uscc_d)
    if not uscc_ok or uscc_d != uscc_o:
        issues.append(('驳回', 'EV-02',
                       '申报营业执照USCC %s 第18位校验码不符（按GB32100-2015应为%s）且与官方底档%s不一致，执照真伪存疑'
                       % (uscc_d, uscc_check(p17), uscc_o)))
    # --- EV-03 登记信息一致性（名称/法定代表人不一致→驳回；注册资本/成立日期不一致→补件） ---
    if cap_d != cap_o:
        issues.append(('补件', 'EV-03',
                       '注册资本申报%d万元与官方底档%d万元不一致，须提交差异说明与最新公司章程' % (cap_d, cap_o)))
    # --- EV-04 官方登记状态 ---
    if status != '存续':
        issues.append(('驳回', 'EV-04',
                       '官方登记状态为"%s"（%s），申报表仍报"存续"，主体资格已灭失' % (status, close_d)))
    # --- EV-05 股权穿透与UBO ---
    ubo, complete, missing, agg = penetrate(code)
    if not complete:
        issues.append(('补件', 'EV-05',
                       '法人股东%s上层股东未申报，股权链无法穿透至自然人，须补充完整股权结构图' % '、'.join(missing)))
    else:
        decl_set = set(DECLARED_UBO[code])
        act_set = set(ubo.keys())
        if decl_set != act_set:
            miss = sorted(act_set - decl_set)
            issues.append(('补件', 'EV-05',
                           '申报受益所有人%s与实际穿透结果%s不一致，漏报%s' %
                           ('、'.join(sorted(decl_set)),
                            '、'.join('%s%.4g%%' % (n, ubo[n]) for n in sorted(act_set)),
                            '、'.join('%s%.4g%%' % (n, ubo[n]) for n in miss))))
    # --- EV-06 名单比对（主体/法定代表人/UBO） ---
    if entity in SERIOUS:
        r, d = SERIOUS[entity]
        issues.append(('驳回', 'EV-06', '主体命中严重违法失信名单（%s列入：%s）' % (d, r)))
    if entity in ABNORMAL:
        r, d_in, d_out = ABNORMAL[entity]
        if d_out is None:
            issues.append(('补件', 'EV-06', '主体在经营异常名录在列未移出（%s列入：%s），移出后复核' % (d_in, r)))
        else:
            issues.append(('关注', 'EV-06', '主体曾列入经营异常名录（%s列入，%s移出），移出不满6个月列入观察期' % (d_in, d_out)))
    if PID[legal] in DEADBEAT:
        x = DEADBEAT[PID[legal]]
        issues.append(('驳回', 'EV-06',
                       '法定代表人%s命中失信被执行人名单（%s由%s立案，%s，%s）' % (legal, x['date'], x['court'], x['cause'], x['status'])))
    for n in ubo:
        if n != legal and PID[n] in DEADBEAT:
            x = DEADBEAT[PID[n]]
            issues.append(('驳回', 'EV-06', '受益所有人%s命中失信被执行人名单（%s）' % (n, x['cause'])))
    # --- EV-07 关联风险：平台清退黑名单 + 同批次一实控人一主体 ---
    for n in ubo:
        if PID[n] in BLACKLIST:
            b = BLACKLIST[PID[n]]
            issues.append(('驳回', 'EV-07',
                           '受益所有人%s系平台清退商家"%s"实际控制人（%s清退：%s）' % (n, b['shop'], b['date'], b['reason'])))
    shared_hold = None
    for prev in MERCHANTS[:i]:
        pcode = prev[0]
        pubo, pcomplete, _, _ = penetrate(pcode)
        if not pcomplete:
            continue
        shared = sorted(n for n in ubo if n in pubo)
        if shared:
            shared_hold = (shared, pcode, prev[2])
            issues.append(('暂缓', 'EV-07',
                           '受益所有人%s与同批次%s（%s）受益所有人相同（证件号%s），同一实际控制人同批次仅允许一个主体入驻，暂缓至下一入驻批次'
                           % ('、'.join(shared), pcode, prev[2], PID[shared[0]])))
            break
    # --- EV-08 结论分级：驳回 > 补件 > 暂缓 > 通过 ---
    if any(x[0] == '驳回' for x in issues):
        verdict = '驳回'
    elif any(x[0] == '补件' for x in issues):
        verdict = '补件'
    elif any(x[0] == '暂缓' for x in issues):
        verdict = '暂缓'
    else:
        verdict = '通过'
    watch = any(x[0] == '关注' for x in issues)
    action = {'通过': '进入保证金缴纳与开店环节' + ('（列入6个月观察期）' if watch else ''),
              '补件': '限期7个工作日补正材料后复核',
              '驳回': '终止入驻流程并告知原因；涉嫌伪造证照的移交法务',
              '暂缓': '同批次暂缓，下一批次重新激活核验'}[verdict]
    results[code] = dict(verdict=verdict, watch=watch, issues=issues, action=action,
                         ubo=ubo, complete=complete, missing=missing, agg=agg,
                         uscc_ok=uscc_ok, chain=chain_text(code))
    for lv, rule, detail in issues:
        if lv != '关注':
            problems.append((code, shop, lv, rule, detail))

n_pass = sum(1 for r in results.values() if r['verdict'] == '通过')
n_supp = sum(1 for r in results.values() if r['verdict'] == '补件')
n_rej = sum(1 for r in results.values() if r['verdict'] == '驳回')
n_hold = sum(1 for r in results.values() if r['verdict'] == '暂缓')
assert (n_pass, n_supp, n_rej, n_hold) == (4, 4, 5, 1), (n_pass, n_supp, n_rej, n_hold)
assert len(problems) == 11, len(problems)

# ---- 打印核对 ----
print('== 核验结论 ==')
for mt in MERCHANTS:
    r = results[mt[0]]
    print(mt[0], mt[1], '=>', r['verdict'], '+关注' if r['watch'] else '')
    for lv, rule, d in r['issues']:
        print('   ', lv, rule, d[:80])
    print('    UBO:', r['ubo'], 'agg:', r['agg'])
print('分布: 通过%d 补件%d 驳回%d 暂缓%d | 问题清单%d项' % (n_pass, n_supp, n_rej, n_hold, len(problems)))

# ============ 6. 附件01 商家主体申报信息表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '主体申报信息'
write_title(ws, '棉朵BloomBaby · 附件01 商家主体申报信息表（%s，%s共14家，核验基准日%s）' % (BATCH, BATCH, BASE_DATE), 11)
ws.append([])
hdr = ['批次序号', '商家编号', '店铺名', '主体名称', '统一社会信用代码(申报)', '法定代表人',
       '注册资本(万元,申报)', '成立日期', '申报登记状态', '注册地址', '申请经营类目']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
CATS = {'M-3001': '母婴日用品', 'M-3002': '童装童鞋', 'M-3003': '婴幼儿辅食', 'M-3004': '玩具',
        'M-3005': '母婴日用品', 'M-3006': '婴幼儿辅食', 'M-3007': '婴童洗护', 'M-3008': '母婴日用品',
        'M-3009': '床品家居', 'M-3010': '婴幼儿食品', 'M-3011': '母婴日用品', 'M-3012': '婴童洗护',
        'M-3013': '童装童鞋', 'M-3014': '母婴日用品'}
for i, mt in enumerate(MERCHANTS, 1):
    code, shop, entity, p17, legal, cap_d, cap_o, fdate, status, close_d, city = mt
    ws.append([i, code, shop, entity, USCC_DECL[code], legal, cap_d, fdate, '存续',
               '%s市（注册地址详见营业执照）' % city, CATS[code]])
autowidth(ws, [8, 9, 16, 24, 22, 10, 15, 12, 12, 26, 12])
wrap_all(ws, ws.max_row - len(MERCHANTS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('批次口径', '%s共14家申请商家，均已通过类目资质初审，进入主体资质穿透核验环节；核验基准日%s，须于%s前出具结论' % (BATCH, BASE_DATE, DEADLINE)),
 ('申报口径', '本表为商家入驻系统申报信息（申报口径），与官方登记底档（附件02表1）逐字段比对是EV-03一致性判定的输入'),
 ('登记状态', '商家申报登记状态一律自报"存续"，以官方登记底档（附件02表1）为准'),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_商家主体申报信息表.xlsx')); print('att01 done')

# ============ 7. 附件02 官方登记与信用核查数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '官方登记底档'
write_title(ws, '棉朵BloomBaby · 附件02 官方登记与信用核查数据（工商底档+信用名单，核查基准日%s）' % BASE_DATE, 9)
ws.append([])
hdr = ['商家编号', '主体名称', '统一社会信用代码(官方)', '法定代表人', '注册资本(万元,官方)',
       '成立日期', '官方登记状态', '注销/吊销日期', '登记机关']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mt in MERCHANTS:
    code, shop, entity, p17, legal, cap_d, cap_o, fdate, status, close_d, city = mt
    ws.append([code, entity, USCC_OFF[code], legal, cap_o, fdate, status, close_d or '—', '%s市市场监督管理局' % city])
autowidth(ws, [9, 24, 22, 10, 15, 12, 12, 13, 24])
wrap_all(ws, ws.max_row - len(MERCHANTS) + 1)

ws2 = wb.create_sheet('USCC校验规则')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('编码结构', '统一社会信用代码18位=登记管理部门代码(1位,9=工商)+机构类别代码(1位)+行政区划码(6位)+组织机构代码(9位)+校验码(1位)'),
 ('字符集', '0-9及A-Z中去除I、O、S、V、Z共31字符：' + CHARSET),
 ('加权因子', '第1~17位加权因子依次为：' + '、'.join(map(str, W17))),
 ('校验算法', 'S=Σ(第i位字符值×第i位加权因子)，i=1..17；C=(31-S mod 31) mod 31；第18位字符值应=C对应字符，否则校验不符'),
 ('核验用途', 'EV-02：校验码不符或申报USCC与官方底档不一致→营业执照真伪存疑→驳回'),
]:
    ws2.append([a, b])
autowidth(ws2, [12, 110]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('失信被执行人名单')
write_title(ws3, '附件02-表3 失信被执行人名单（核查基准日%s，比对对象=法定代表人+受益所有人证件号）' % BASE_DATE, 6)
ws3.append([])
hdr3 = ['姓名', '证件号(脱敏)', '执行法院', '立案日期', '案由/案号', '履行情况']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for pid, x in DEADBEAT.items():
    ws3.append([x['name'], pid, x['court'], x['date'], x['cause'] + '，未履行金额' + x['amount'], x['status']])
autowidth(ws3, [9, 20, 20, 12, 40, 12])
wrap_all(ws3, 3)

ws4 = wb.create_sheet('经营异常名录')
write_title(ws4, '附件02-表4 经营异常名录（核查基准日%s，比对对象=申请主体名称）' % BASE_DATE, 5)
ws4.append([])
hdr4 = ['主体名称', '列入原因', '列入日期', '移出日期', '当前状态']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for ent, (r, d_in, d_out) in ABNORMAL.items():
    ws4.append([ent, r, d_in, d_out or '—', '在列' if d_out is None else '已移出'])
autowidth(ws4, [26, 34, 12, 12, 9])
wrap_all(ws4, 3)

ws5 = wb.create_sheet('严重违法失信名单')
write_title(ws5, '附件02-表5 严重违法失信名单（核查基准日%s，比对对象=申请主体名称）' % BASE_DATE, 3)
ws5.append([])
hdr5 = ['主体名称', '列入事由', '列入日期']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
for ent, (r, d) in SERIOUS.items():
    ws5.append([ent, r, d])
autowidth(ws5, [26, 60, 12])
wrap_all(ws5, 3)
wb.save(os.path.join(ATT, '附件02_官方登记与信用核查数据.xlsx')); print('att02 done')

# ============ 8. 附件03 股权结构与穿透底稿 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '直接股东名册'
write_title(ws, '棉朵BloomBaby · 附件03 股权结构与穿透底稿（%s 14家商家申报股权数据）' % BATCH, 6)
ws.append([])
hdr = ['商家编号', '主体名称', '股东名称', '股东类型', '直接持股比例%', '证件号(脱敏,自然人)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mt in MERCHANTS:
    code, entity = mt[0], mt[2]
    for name, typ, pct in SHARE[code]:
        ws.append([code, entity, name, '自然人' if typ == 'N' else '法人', pct,
                   PID.get(name, '—') if typ == 'N' else '—'])
autowidth(ws, [9, 24, 22, 9, 13, 20])
wrap_all(ws, ws.max_row - sum(len(v) for v in SHARE.values()) + 1)

ws2 = wb.create_sheet('法人股东上层结构')
write_title(ws2, '附件03-表2 法人股东上层股东名册（穿透第二层，EV-05输入；"未申报"=商家未披露该法人股东的股权结构）', 5)
ws2.append([])
hdr2 = ['法人股东名称', '其股东名称', '股东类型', '持股比例%', '证件号(脱敏,自然人)']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for corp, subs in CORP.items():
    if subs is None:
        ws2.append([corp, '（商家未申报上层股东）', '—', '—', '—'])
    else:
        for n2, t2, p2 in subs:
            ws2.append([corp, n2, '自然人' if t2 == 'N' else '法人', p2, PID.get(n2, '—')])
autowidth(ws2, [24, 22, 9, 10, 20])
wrap_all(ws2, 3)

ws3 = wb.create_sheet('申报受益所有人UBO')
write_title(ws3, '附件03-表3 商家申报受益所有人（UBO）清单（EV-05一致性比对输入）', 5)
ws3.append([])
hdr3 = ['商家编号', '主体名称', '申报受益所有人', '证件号(脱敏)', '申报合计持股%']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for mt in MERCHANTS:
    code, entity = mt[0], mt[2]
    for n in DECLARED_UBO[code]:
        # 申报持股=申报方填写口径（按直接持股申报）
        decl_pct = next((pct for nm, t, pct in SHARE[code] if nm == n), None)
        ws3.append([code, entity, n, PID[n], decl_pct if decl_pct is not None else '间接'])
autowidth(ws3, [9, 24, 14, 20, 13])
wrap_all(ws3, 3)

ws4 = wb.create_sheet('穿透口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('穿透口径', '股权穿透=沿持股链逐层向上直至自然人；自然人合并持股=直接持股+Σ各法人股东路径间接持股（各层比例连乘）'),
 ('UBO阈值', 'EV-05：合并持股≥%d%%的自然人为受益所有人；申报UBO清单须与实际穿透结果一致（按证件号比对）' % UBO_MIN),
 ('披露完整性', '任一法人股东上层股东未申报即视为披露不完整→无法完成穿透→补件'),
 ('比对单位', 'UBO与名单比对以证件号为准（同名不同人证件号不同）；本表自然人证件号与附件05黑名单/在营清单同一口径'),
]:
    ws4.append([a, b])
autowidth(ws4, [16, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件03_股权结构与穿透底稿.xlsx')); print('att03 done')

# ============ 9. 附件04 主体资质核验规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则EV-01~08'
write_title(ws, '棉朵BloomBaby · 附件04 主体资质核验规则（EV-01~08，本次穿透核验唯一判定依据）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容/判定公式', '结论级别']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['EV-01', '核验对象与维度', '对批次内每家申请主体执行4维核验：①执照真伪与登记一致性、②官方登记状态、③股权穿透与UBO、④名单比对与关联风险；14家×4维=56核验点，逐项留痕', '全维留痕'],
 ['EV-02', '营业执照真伪', 'USCC第18位校验码按附件02表2算法核验；校验码不符，或申报USCC与官方底档不一致→营业执照真伪存疑', '驳回'],
 ['EV-03', '登记信息一致性', '申报4字段（主体名称/法定代表人/注册资本/成立日期）与官方底档逐一比对；名称或法定代表人不一致→驳回；注册资本或成立日期不一致→补件（提交差异说明+最新章程）', '驳回/补件'],
 ['EV-04', '官方登记状态', '官方登记状态须为"存续（在业）"；注销/吊销/迁出→主体资格灭失', '驳回'],
 ['EV-05', '股权穿透与UBO', '①沿持股链逐层穿透至自然人，间接持股=各层比例连乘，同一自然人直接与间接合并计算；②合并持股≥25%的自然人为受益所有人；③申报UBO与实际穿透结果不一致（漏报/错报）→补件；④法人股东上层股东未申报→无法穿透→补件', '补件'],
 ['EV-06', '名单比对', '以核查基准日口径比对三类名单：①法定代表人或任一UBO命中失信被执行人名单→驳回；②主体命中严重违法失信名单→驳回；③主体在经营异常名录在列未移出→补件（移出后复核）；④曾列入已移出→通过但列入6个月观察期并标注"关注"', '驳回/补件/关注'],
 ['EV-07', '关联风险', '①任一UBO命中平台清退商家实控人黑名单（附件05表1）→驳回；②任一UBO命中在营商家实控人清单（附件05表2，一店原则）→暂缓；③UBO与同批次申请序号更早商家UBO相同（按证件号）→同一实控人同批次仅允许一个主体入驻，序号靠后主体暂缓至下一批次', '驳回/暂缓'],
 ['EV-08', '结论分级', '每商家结论四取一：通过/补件/驳回/暂缓；多问题并存时级别取最高：驳回>补件>暂缓>通过；补件限期7个工作日，暂缓批次结束自动失效', '四级结论'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [9, 18, 100, 12])
wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('核验留痕模板')
write_title(ws2, '附件04-表2 核验留痕字段模板（每商家×4维逐项登记）', 4)
ws2.append([])
hdr2 = ['留痕字段', '字段说明', '示例', '必填']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
 ['核验维度', '4维之一：执照真伪/登记状态/股权穿透/名单关联', '股权穿透', '是'],
 ['判定结果', '通过/驳回/补件/暂缓/关注', '补件', '是'],
 ['命中规则', 'EV-02~08编号', 'EV-05', '是'],
 ['证据来源', '附件编号+表名+行定位', '附件03表2 义乌恒通贸易有限公司行', '是'],
 ['问题明细', '具体差异/命中内容', '漏报受益所有人张某70%', '问题项必填'],
 ['复核人', '双人复核签字位', '审核员A/组长B', '是'],
]:
    ws2.append(list(r))
autowidth(ws2, [14, 40, 34, 10])
wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件04_主体资质核验规则.xlsx')); print('att04 done')

# ============ 10. 附件05 历史处置与关联主体表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清退黑名单'
write_title(ws, '棉朵BloomBaby · 附件05 历史处置与关联主体表（平台侧关联风险数据，EV-07比对底表）', 5)
ws.append([])
hdr = ['实控人姓名', '证件号(脱敏)', '被清退店铺', '清退日期', '清退原因']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for pid, b in BLACKLIST.items():
    ws.append([b['name'], pid, b['shop'], b['date'], b['reason']])
autowidth(ws, [12, 20, 18, 12, 46])
wrap_all(ws, ws.max_row - len(BLACKLIST) + 1)

ws2 = wb.create_sheet('在营商家实控人清单')
write_title(ws2, '附件05-表2 在营商家实控人清单（一店原则比对底表，核查基准日%s在营口径）' % BASE_DATE, 3)
ws2.append([])
hdr2 = ['实控人证件号(脱敏)', '在营店铺', '开店日期']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
op_dates = ['2023-04-18', '2023-09-02', '2024-03-27', '2024-08-15', '2025-01-20', '2025-06-30']
for (pid, shop), d in zip(OPERATING.items(), op_dates):
    ws2.append([pid, shop, d])
autowidth(ws2, [22, 22, 12])
wrap_all(ws2, 3)

ws3 = wb.create_sheet('同批次申请主体清单')
write_title(ws3, '附件05-表3 %s申请主体清单（批次序号=EV-07③排序依据）' % BATCH, 5)
ws3.append([])
hdr3 = ['批次序号', '商家编号', '店铺名', '主体名称', '申报实控人']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for i, mt in enumerate(MERCHANTS, 1):
    ws3.append([i, mt[0], mt[1], mt[2], '、'.join(DECLARED_UBO[mt[0]])])
autowidth(ws3, [8, 9, 16, 24, 16])
wrap_all(ws3, 3)

ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('黑名单口径', '表1为平台历史清退商家的实际控制人名单（永久限制入驻），EV-07①比对对象为本批次商家实际穿透出的UBO证件号'),
 ('一店原则', '表2为在营商家实控人清单；EV-07②命中→暂缓（同一实控人只允许一个主体在营，收购/关店情形除外）'),
 ('同批次口径', 'EV-07③：同批次内两主体UBO相同→申请序号靠前者继续核验，靠后者暂缓至下一批次；比对以证件号为准'),
 ('时效口径', '名单与清单均为核查基准日%s快照；批次结束后数据失效不可复用' % BASE_DATE),
]:
    ws4.append([a, b])
autowidth(ws4, [16, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件05_历史处置与关联主体表.xlsx')); print('att05 done')

# ============ 11. 交付物《商家主体资质穿透核验报告.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核验结论总表'
write_title(ws, '棉朵BloomBaby · 商家主体资质穿透核验报告 · Sheet1 核验结论总表（%s，基准日%s，规则EV-01~08）' % (BATCH, BASE_DATE), 9)
ws.append([])
hdr = ['批次序号', '商家编号', '店铺名', '主体名称', '四维核验结果(执照/状态/股权/名单关联)', '结论', '问题明细', '处理建议', '关注标注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for i, mt in enumerate(MERCHANTS, 1):
    code, shop, entity = mt[0], mt[1], mt[2]
    r = results[code]
    dims = []
    has_uscc = any('EV-02' == x[1] for x in r['issues'])
    has_stat = any('EV-04' == x[1] or 'EV-03' == x[1] for x in r['issues'])
    has_ubo = any('EV-05' == x[1] for x in r['issues'])
    has_list = any(x[1] in ('EV-06', 'EV-07') for x in r['issues'])
    dims = [('执照异常' if has_uscc else '执照通过'), ('登记异常' if has_stat else '登记通过'),
            ('股权问题' if has_ubo else '股权通过'), ('名单/关联命中' if has_list else '名单通过')]
    prob = '；'.join(x[2] for x in r['issues'] if x[0] != '关注') or '—'
    ws.append([i, code, shop, entity, ' / '.join(dims), r['verdict'] + ('(关注)' if r['watch'] and r['verdict'] == '通过' else ''),
               prob, r['action'], '列入6个月观察期' if r['watch'] else '—'])
autowidth(ws, [8, 9, 16, 24, 40, 9, 60, 30, 14])
wrap_all(ws, ws.max_row - len(MERCHANTS) + 1)

ws2 = wb.create_sheet('执照与登记核验明细')
write_title(ws2, '核验报告 · Sheet2 执照与登记核验明细（EV-02/03/04：USCC校验码+4字段一致性+官方登记状态）', 10)
ws2.append([])
hdr2 = ['商家编号', '主体名称', '申报USCC', '第18位校验码', '官方USCC', 'USCC一致', '注册资本(申报/官方,万元)',
        '成立日期一致', '官方登记状态', '判定']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for mt in MERCHANTS:
    code, entity = mt[0], mt[2]
    legal = mt[4]
    cap_d, cap_o, fdate, status = mt[5], mt[6], mt[7], mt[8]
    r = results[code]
    chk = '校验通过' if r['uscc_ok'] else '校验不符'
    uscc_same = '是' if USCC_DECL[code] == USCC_OFF[code] else '否（申报%s≠官方%s）' % (USCC_DECL[code][-1], USCC_OFF[code][-1])
    cap_s = '%d/%d%s' % (cap_d, cap_o, '' if cap_d == cap_o else '（不一致→补件）')
    judge = '；'.join('%s:%s' % (x[0], x[1]) for x in r['issues'] if x[1] in ('EV-02', 'EV-03', 'EV-04')) or '通过'
    ws2.append([code, entity, USCC_DECL[code], chk, USCC_OFF[code], uscc_same, cap_s, '是', status, judge])
autowidth(ws2, [9, 24, 22, 11, 22, 24, 20, 10, 12, 46])
wrap_all(ws2, ws2.max_row - len(MERCHANTS) + 1)

ws3 = wb.create_sheet('股权穿透与UBO明细')
write_title(ws3, '核验报告 · Sheet3 股权穿透与受益所有人明细（EV-05：逐层穿透至自然人，直接与间接合并≥25%为UBO）', 7)
ws3.append([])
hdr3 = ['商家编号', '主体名称', '穿透链（直接/间接持股）', '自然人合并持股%', '申报UBO', '实际穿透UBO(≥25%)', '披露判定']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for mt in MERCHANTS:
    code, entity = mt[0], mt[2]
    r = results[code]
    agg_s = '、'.join('%s%.4g%%' % (n, v) for n, v in sorted(r['agg'].items(), key=lambda kv: -kv[1]))
    ubo_s = '、'.join('%s%.4g%%' % (n, v) for n, v in sorted(r['ubo'].items(), key=lambda kv: -kv[1])) if r['ubo'] else '—'
    decl_s = '、'.join(DECLARED_UBO[code])
    if not r['complete']:
        judge = '披露不完整→补件（%s上层未申报）' % '、'.join(r['missing'])
    elif set(DECLARED_UBO[code]) != set(r['ubo']):
        judge = '披露不符→补件（漏报%s）' % '、'.join(sorted(set(r['ubo']) - set(DECLARED_UBO[code])))
    else:
        judge = '一致'
    ws3.append([code, entity, r['chain'], agg_s, decl_s, ubo_s, judge])
autowidth(ws3, [9, 24, 60, 36, 14, 20, 34])
wrap_all(ws3, ws3.max_row - len(MERCHANTS) + 1)

ws4 = wb.create_sheet('名单比对与关联判定')
write_title(ws4, '核验报告 · Sheet4 名单比对与关联风险判定（EV-06三类名单+EV-07黑名单/一店/同批次）', 8)
ws4.append([])
hdr4 = ['商家编号', '主体名称', '失信被执行人(法人/UBO)', '经营异常名录(主体)', '严重违法失信(主体)',
        '平台清退黑名单(UBO)', '同批次UBO重复', '判定']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for mt in MERCHANTS:
    code, entity = mt[0], mt[2]
    legal = mt[4]
    r = results[code]
    # 失信
    db_hits = [x['name'] for pid, x in DEADBEAT.items() if pid in [PID[legal]] + [PID[n] for n in r['ubo']]]
    db_s = '、'.join(db_hits) + '命中' if db_hits else '未命中'
    # 异常
    if entity in ABNORMAL:
        rr, d_in, d_out = ABNORMAL[entity]
        ab_s = '%s（%s列入）' % ('在列未移出' if d_out is None else '已移出', d_in)
    else:
        ab_s = '未命中'
    sr_s = ('命中（%s列入）' % SERIOUS[entity][1]) if entity in SERIOUS else '未命中'
    bl_s = '、'.join('%s命中' % n for n in r['ubo'] if PID[n] in BLACKLIST) or '未命中'
    dup = next((x for x in r['issues'] if x[1] == 'EV-07' and x[0] == '暂缓'), None)
    dup_s = '与同批次%s重复' % dup[2].split('同批次')[1][:6] if dup else '未命中'
    judge = '；'.join('%s:%s' % (x[0], x[1]) for x in r['issues'] if x[1] in ('EV-06', 'EV-07')) or '通过'
    ws4.append([code, entity, db_s, ab_s, sr_s, bl_s, dup_s, judge])
autowidth(ws4, [9, 24, 18, 22, 22, 16, 18, 50])
wrap_all(ws4, ws4.max_row - len(MERCHANTS) + 1)

ws5 = wb.create_sheet('统计汇总与口径')
write_title(ws5, '核验报告 · Sheet5 统计汇总与口径（基准日%s）' % BASE_DATE, 3)
ws5.append([])
ws5.append(['指标', '数值/判定', '口径说明']); style_header(ws5, ws5.max_row, 3)
rej_ids = '、'.join(mt[0] for mt in MERCHANTS if results[mt[0]]['verdict'] == '驳回')
supp_ids = '、'.join(mt[0] for mt in MERCHANTS if results[mt[0]]['verdict'] == '补件')
hold_ids = '、'.join(mt[0] for mt in MERCHANTS if results[mt[0]]['verdict'] == '暂缓')
pass_ids = '、'.join(mt[0] for mt in MERCHANTS if results[mt[0]]['verdict'] == '通过')
rows5 = [
 ('核验对象', '%s %d家商家×4维=%d核验点' % (BATCH, len(MERCHANTS), len(MERCHANTS) * 4), 'EV-01'),
 ('结论分布', '通过%d家 / 补件%d家 / 驳回%d家 / 暂缓%d家' % (n_pass, n_supp, n_rej, n_hold), 'EV-08 四级分级'),
 ('通过名单', pass_ids, '其中%s为移出经营异常后通过（关注标注，观察期6个月）' % 'M-3012'),
 ('补件名单', supp_ids, '限期7个工作日补正后复核'),
 ('驳回名单', rej_ids, '终止入驻并告知原因；M-3004涉嫌伪造证照移交法务'),
 ('暂缓名单', hold_ids, '与同批次M-3001同一实控人，暂缓至下一批次'),
 ('USCC校验', '14家申报，1家校验码不符（M-3004）', 'EV-02 GB32100-2015'),
 ('股权穿透', '13家完成穿透，1家披露不全（M-3011）；1家申报UBO漏报（M-3008漏张某70%）', 'EV-05 合并≥25%阈值'),
 ('名单命中', '失信1人（M-3006法人）/严重违法1家（M-3010）/经营异常在列2家（M-3007、M-3010）/已移出1家（M-3012）', 'EV-06'),
 ('关联命中', '黑名单1人（M-3009 UBO孙某）/同批次UBO重复1对（M-3013=M-3001王某鹏）', 'EV-07'),
 ('问题清单', '%d项问题明细（含M-3010双原因）+1项关注标注（M-3012）' % len(problems), '逐项留痕可复核'),
]
for r in rows5:
    ws5.append(list(r))
autowidth(ws5, [14, 70, 44])
wrap_all(ws5, 3)
ws6 = wb.create_sheet('问题清单')
write_title(ws6, '核验报告 · Sheet6 问题清单（%d项，按结论级别与批次序号排序）' % len(problems), 5)
ws6.append([])
hdr6 = ['商家编号', '店铺名', '问题级别', '命中规则', '问题明细']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
for p in sorted(problems, key=lambda x: (-VERDICT_RANK[x[2]], x[0])):
    ws6.append(list(p))
autowidth(ws6, [9, 16, 9, 9, 80])
wrap_all(ws6, ws6.max_row - len(problems) + 1)
wb.save(os.path.join(DEL, '商家主体资质穿透核验报告.xlsx')); print('deliverable done')

# ============ 12. stats.json（关键数字自洽证据） ============
stats = dict(
    base_date=BASE_DATE, batch=BATCH, merchants=len(MERCHANTS), check_points=len(MERCHANTS) * 4,
    uscc={m[0]: dict(decl=USCC_DECL[m[0]], off=USCC_OFF[m[0]], valid=uscc_valid(USCC_DECL[m[0]])) for m in MERCHANTS},
    verdicts={m[0]: dict(verdict=results[m[0]]['verdict'], watch=results[m[0]]['watch'],
                         issues=[dict(level=x[0], rule=x[1], detail=x[2]) for x in results[m[0]]['issues']]) for m in MERCHANTS},
    ubo_actual={m[0]: results[m[0]]['ubo'] for m in MERCHANTS},
    ubo_declared=DECLARED_UBO,
    agg_all={m[0]: results[m[0]]['agg'] for m in MERCHANTS},
    penetrate_complete={m[0]: results[m[0]]['complete'] for m in MERCHANTS},
    dist=dict(pass_=n_pass, supp=n_supp, reject=n_rej, hold=n_hold),
    pass_ids=pass_ids, supp_ids=supp_ids, rej_ids=rej_ids, hold_ids=hold_ids,
    problem_count=len(problems),
    problems=[dict(m=p[0], shop=p[1], level=p[2], rule=p[3], detail=p[4]) for p in problems],
    deadbeat_hits={m[0]: [x['name'] for pid, x in DEADBEAT.items()
                        if pid in [PID[m[4]]] + [PID[n] for n in results[m[0]]['ubo']]] for m in MERCHANTS},
    abnormal=ABNORMAL, serious=list(SERIOUS), blacklist_hits={m[0]: [n for n in results[m[0]]['ubo'] if PID[n] in BLACKLIST] for m in MERCHANTS},
    shared_ubo={'M-3013': '与M-3001同一实控人王某鹏（%s）' % PID['王某鹏']},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
