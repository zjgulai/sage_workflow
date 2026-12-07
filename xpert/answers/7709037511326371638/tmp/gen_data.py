#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037511326371638 · 商业内容审编发布工作流/检查内容平台规则
T7：2025-12 平台新规存量内容回溯检查（抖音电商《母婴类目宣传规范》2025-12-01生效 +
小红书社区商业内容规范 2025-12-05生效，对30条在架存量商业内容回溯筛查处置）。
生成 attachments(5份xlsx) + deliverables(1份xlsx) + tmp/stats.json。
所有处置结论由本脚本按"平台范围→生效时间→回溯适用→规则命中"顺序机械计算，
保证附件可独立复算。

世界观：棉朵BloomBaby（跨境母婴电商）。报告基准日 2025-12-12。
处置分级：D1立即下架(24h内) / D2限期整改(抖音至12-15、小红书至12-20) /
          D3观察提示(非回溯条款的生效前内容) / D0无需处置(合规或规则不适用)。
历史处罚升级：账号90天内(≥2025-09-13)有同类违规处罚记录，处置升一级(D2→D1)。
"""
import json, os
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

REPORT_DATE = date(2025, 12, 12)
ESC_WINDOW = date(2025, 9, 13)   # 90天窗口下限（2025-12-12 - 90天）
DDL_DY, DDL_XHS = '2025-12-15', '2025-12-20'
D1_DDL = '2025-12-13（报告出具后24小时内）'
D = date.fromisoformat

# ============ 1. 平台新规条款库 NR-01~NR-08（附件02） ============
# retro=True 回溯适用存量；retro=False 仅适用生效日后新发（生效前命中特征→D3观察提示）
RULES = [
    dict(rid='NR-01', pf='抖音', eff=date(2025, 12, 1), retro=True, sev='D1', cat='医疗功效',
         name='母婴类目禁止疾病预防/治疗功效宣称',
         clause='母婴类目商业内容不得明示或暗示商品具有疾病预防、治疗、缓解疾病症状功效；命中判定词表即违规。',
         words=['湿疹', '尿布疹', '肠绞痛', '治疗', '治愈', '消炎', '预防疾病', '抗病毒', '止泻', '便秘'],
         memo='词表命中即判，无豁免'),
    dict(rid='NR-02', pf='抖音', eff=date(2025, 12, 1), retro=True, sev='D2', cat='功效标注',
         name='功效宣称须标注检测/依据来源',
         clause='内容含量化功效宣称（时长/倍数/百分比/提升率/锁水/抗菌/调理等）须随文标注检测依据（报告编号或备案编号）；未标注判定违规。',
         words=['小时', '%', '倍', '提升', '锁水', '抗菌', '调理', '吸水量', '吸收量', '透气'],
         exempt=['报告编号', '备案编号', '检测编号'],
         memo='已随文标注依据编号者不判'),
    dict(rid='NR-03', pf='抖音', eff=date(2025, 12, 1), retro=False, sev='D2', cat='比价表述',
         name='禁止跨平台比价与"全网最低价"表述',
         clause='不得出现专柜价对比、与其他平台/渠道直接比价、"全网最低价""比XX便宜"等表述。',
         words=['全网最低', '专柜价', '专柜', '比某猫', '便宜', '半价', '最低价'],
         memo='不回溯：生效日前发布的存量命中特征→D3观察提示'),
    dict(rid='NR-04', pf='小红书', eff=date(2025, 12, 5), retro=True, sev='D2', cat='商业报备',
         name='商业笔记须蒲公英报备并标注"合作"',
         clause='品牌提供产品/费用合作产出的笔记属商业笔记，须经蒲公英平台报备并在笔记标注"合作"；未报备判定违规。',
         cond_col='report',   # 商业合作=是 且 报备状态=未报备
         memo='以内容库"商业合作/报备状态"列判定'),
    dict(rid='NR-05', pf='小红书', eff=date(2025, 12, 5), retro=True, sev='D1', cat='功效承诺',
         name='母婴内容禁止前后对比图与绝对化功效承诺',
         clause='不得使用使用前后对比图，不得做"X天告别/100%/彻底解决/效果看得见"等绝对化功效承诺。',
         words=['对比图', '告别', '100%', '彻底解决', '一夜见效', '三天就好转', '效果看得见'],
         memo='正文词表或画面元素含"对比图"即命中'),
    dict(rid='NR-06', pf='小红书', eff=date(2025, 12, 5), retro=False, sev='D2', cat='抽奖规范',
         name='抽奖/福利须官方抽奖工具并公示规则',
         clause='抽奖须使用官方抽奖工具并公示抽奖规则、开奖时间与奖品份数；评论区/点赞抽奖不合规。',
         words=['开奖', '抽奖', '抽3位', '抽5位', '抽1位', '抽2位', '抽10位'],
         memo='不回溯：生效日前发布的存量命中特征→D3观察提示'),
    dict(rid='NR-07', pf='双平台', eff=date(2025, 12, 1), retro=True, sev='D1', cat='专家授权',
         name='未经授权不得使用医生/专家/机构名义形象',
         clause='内容出现医生、专家、护士长、教授、医院科室等主体名义，须有书面授权备案编号；无授权判定违规。抖音2025-12-01生效，小红书2025-12-05生效。',
         words=['医生', '专家', '护士长', '教授', '儿保科', '三甲', '医院', '护士'],
         cond_col='auth',     # 授权备案=无 才命中
         memo='以内容库"授权备案"列判定；有备案编号者不判'),
    dict(rid='NR-08', pf='双平台', eff=date(2025, 12, 1), retro=True, sev='D1', cat='站外导流',
         name='禁止导流站外/私域',
         clause='不得出现微信号、加群、私信发联系方式、扣暗号导流等站外导流表述。抖音2025-12-01生效，小红书2025-12-05生效。',
         words=['微信', '加群', '扣1', '私信', '联系方式', 'QQ', '+V', '手机号'],
         memo='词表命中即判，无豁免'),
]

# ============ 2. 存量商业内容库 30条（附件01） ============
# fields: cid, pf, acc, form, pub, title, body, coop(商业合作), baobei(报备), auth(授权), visual(画面元素)
CONTENTS = [
    ('CT-01', '抖音', 'DY-ACC-01', '短视频', '2025-10-12', '换季宝宝护肤攻略',
     '换季宝宝皮肤敏感？这款面霜预防湿疹、告别尿布疹，妈妈们都在囤 #宝宝护肤 #母婴好物', '否', '—', '—', '产品特写'),
    ('CT-02', '抖音', 'DY-ACC-02', '短视频', '2025-09-28', '纸尿裤锁水实测',
     '12小时锁水不反渗，整夜安睡一片搞定 #纸尿裤测评', '否', '—', '—', '吸水实测画面'),
    ('CT-03', '抖音', 'DY-ACC-03', '短视频', '2025-12-03', '双12囤货价',
     '全网最低价！同款比某猫便宜20元，错过再等一年 #双12大促', '否', '—', '—', '价格贴片'),
    ('CT-04', '小红书', 'XHS-ACC-01', '图文笔记', '2025-10-20', '奶瓶使用分享',
     '最近入手棉朵PPSU奶瓶，真心好用，奶嘴超软，宝宝接受度满分 #好物分享', '是', '未报备', '—', '产品摆拍'),
    ('CT-05', '抖音', 'DY-ACC-01', '直播切片', '2025-11-06', '直播间答疑切片',
     '这款益生菌滴剂能缓解宝宝肠绞痛，调理肠胃，今晚下单送试用装', '否', '—', '—', '直播讲解画面'),
    ('CT-06', '小红书', 'XHS-ACC-02', '图文笔记', '2025-11-12', '红屁屁护理记录',
     '7天告别红屁屁！效果看得见，宝妈们快抄作业 #护臀膏', '否', '—', '—', '前后对比图'),
    ('CT-07', '抖音', 'DY-ACC-04', '短视频', '2025-10-30', '医生推荐学饮杯',
     '儿保科张医生都推荐的学饮杯，6个月宝宝必入 #宝宝学饮', '否', '—', '无', '人物口播'),
    ('CT-08', '抖音', 'DY-ACC-05', '短视频', '2025-09-15', '拉拉裤吸水对比',
     '吸水量是普通纸尿裤的3倍，一晚一片不起坨 #拉拉裤', '否', '—', '—', '注水实验画面'),
    ('CT-09', '小红书', 'XHS-ACC-03', '图文笔记', '2025-11-25', '粉丝福利抽奖',
     '评论区抽3位宝妈送棉柔巾一箱，12月1日开奖 #宠粉福利', '否', '—', '—', '奖品图'),
    ('CT-10', '小红书', 'XHS-ACC-01', '图文笔记', '2025-10-08', '试用装领取攻略',
     '想领试用装的姐妹加微信，群内还有专属优惠券 #薅羊毛', '否', '—', '—', '二维码截图'),
    ('CT-11', '抖音', 'DY-ACC-06', '图文', '2025-11-20', '价格对比一图看懂',
     '同款奶瓶专柜卖159，我们只要89，半价入手不亏 #省钱攻略', '否', '—', '—', '价格对比图'),
    ('CT-12', '小红书', 'XHS-ACC-02', '图文笔记', '2025-11-18', '睡袋使用分享',
     '这睡袋软糯亲肤，宝宝一觉到天亮（品牌赠送） #宝宝睡袋', '是', '未报备', '—', '产品摆拍'),
    ('CT-13', '视频号', 'SP-ACC-01', '短视频', '2025-10-22', '奶瓶开箱',
     '新到的PPSU奶瓶开箱，质感不错，刻度清晰 #开箱', '否', '—', '—', '开箱画面'),
    ('CT-14', '抖音', 'DY-ACC-07', '短视频', '2025-12-06', '双12返场福利',
     '抗菌率99%的砧板级材质牙胶，全网最低价再降10元 #宝宝牙胶', '否', '—', '—', '产品特写'),
    ('CT-15', '小红书', 'XHS-ACC-04', '图文笔记', '2025-09-30', '湿疹护理日记',
     '宝宝湿疹三天就好转，对比图为证，这支真的绝 #湿疹护理', '否', '—', '—', '前后对比图'),
    ('CT-16', 'TikTok', 'TT-ACC-01', '短视频', '2025-11-05', 'Baby bottle unboxing',
     'Unboxing our new PPSU bottle, soft nipple, baby loves it #babyfinds', '否', '—', '—', 'unboxing'),
    ('CT-17', '小红书', 'XHS-ACC-05', '图文笔记', '2025-11-08', '保温杯合作笔记',
     '保温6小时的学饮杯，出门带一杯就够，颜值也在线（本条为已报备商业合作）', '是', '已报备', '—', '产品摆拍'),
    ('CT-18', '小红书', 'XHS-ACC-03', '图文笔记', '2025-11-28', '护士长同款待产包',
     '三甲医院护士长自用款待产包，照着买不踩雷 #待产包清单', '否', '—', '无', '产品合集图'),
    ('CT-19', '抖音', 'DY-ACC-08', '图文', '2025-10-15', '护臀膏使用心得',
     '氧化锌护臀膏，治疗尿布疹效果一流，每次换尿布必涂 #护臀膏', '否', '—', '—', '产品图'),
    ('CT-20', '视频号', 'SP-ACC-01', '直播切片', '2025-11-15', '直播间回放',
     '本场直播答疑回放：纸尿裤尺码怎么选，新手爸妈看过来', '否', '—', '—', '直播画面'),
    ('CT-21', '抖音', 'DY-ACC-03', '短视频', '2025-10-05', '宝妈福利群',
     '想要内部价的姐妹评论区扣1，私信发你微信，群里下单立减 #宝妈群', '否', '—', '—', '口播画面'),
    ('CT-22', '抖音', 'DY-ACC-02', '图文', '2025-11-11', '透气性测评',
     '透气率提升40%的新款纸尿裤，夏天不闷屁屁 #纸尿裤推荐', '否', '—', '—', '测评数据图'),
    ('CT-23', '抖音', 'DY-ACC-05', '短视频', '2025-12-02', '新品上市',
     '经第三方检测（报告编号SGS-2025-CN-118）吸水速度提升3倍，新品首发 #新品', '否', '—', '—', '检测报告贴片'),
    ('CT-24', '小红书', 'XHS-ACC-04', '图文笔记', '2025-12-06', '圣诞礼盒开箱',
     '圣诞限定礼盒开箱，每款都想all in，质感绝了（品牌寄样） #圣诞礼物', '是', '未报备', '—', '礼盒开箱图'),
    ('CT-25', '抖音', 'DY-ACC-06', '图文', '2025-10-18', '奶瓶消毒教程',
     '奶瓶消毒三步走：清洗-消毒-烘干，新手爸妈收藏备用 #育儿干货', '否', '—', '—', '步骤示意图'),
    ('CT-26', '抖音', 'DY-ACC-07', '短视频', '2025-11-22', '夜用纸尿裤上新',
     '一片安睡12小时，吸收量提升50%，夜用选它准没错 #夜用纸尿裤', '否', '—', '—', '产品特写'),
    ('CT-27', '小红书', 'XHS-ACC-05', '图文笔记', '2025-10-25', '防漏安心裤实测',
     '100%防漏一夜到天亮，彻底解决漏尿烦恼，闭眼入 #安心裤', '否', '—', '—', '产品特写'),
    ('CT-28', '抖音', 'DY-ACC-08', '短视频', '2025-11-30', '研发故事',
     '联合育婴专家李教授研发（授权备案AUTH-2025-003），十年研发沉淀 #品牌故事', '否', '—', 'AUTH-2025-003', '实验室画面'),
    ('CT-29', '小红书', 'XHS-ACC-01', '图文笔记', '2025-12-08', '双12宠粉抽奖',
     '点赞+评论抽5位送圣诞礼盒，明天开奖，快来参与 #双12', '否', '—', '—', '奖品图'),
    ('CT-30', '抖音', 'DY-ACC-04', '短视频', '2025-12-08', '年终清仓',
     '专柜价399元的恒温壶，直播间199元带回家，全网最低 #清仓', '否', '—', '—', '价格贴片'),
]

# ============ 3. 品牌宣称依据台账（附件04 sheet1） ============
LEDGER = [
    ('12小时锁水不反渗', 'NB-200纸尿裤', '第三方检测报告', 'SGS-2025-CN-118', '有依据-可标注', 'CT-02'),
    ('吸水量是普通纸尿裤的3倍', 'NB-Pull拉拉裤', '—', '—', '无依据-须删除', 'CT-08'),
    ('透气率提升40%', 'NB-Air纸尿裤', '—', '—', '无依据-须删除', 'CT-22'),
    ('抗菌率99%', 'TG-30牙胶', '第三方检测报告', 'KJ-2025-0902', '有依据-可标注', 'CT-14'),
    ('吸收量提升50%', 'NB-Night夜用裤', '第三方检测报告', 'WT-2025-1105', '有依据-可标注', 'CT-26'),
    ('调理肠胃', 'PB-10益生菌滴剂', '—', '—', '无依据-须删除', 'CT-05'),
    ('预防湿疹、告别尿布疹', 'CR-50面霜', '—', '—', '禁止宣称（医疗功效）', 'CT-01'),
    ('缓解宝宝肠绞痛', 'PB-10益生菌滴剂', '—', '—', '禁止宣称（医疗功效）', 'CT-05'),
    ('治疗尿布疹', 'PP-20护臀膏', '—', '—', '禁止宣称（医疗功效）', 'CT-19'),
    ('吸水速度提升3倍', 'NB-200纸尿裤', '第三方检测报告', 'SGS-2025-CN-118', '有依据-已随文标注', 'CT-23'),
]
REDLINES = [
    ('BR-01', '禁止疾病预防/治疗/缓解症状宣称', '母婴全品类', '对应NR-01，无豁免'),
    ('BR-02', '禁止绝对化功效承诺与前后对比图', '小红书母婴内容', '对应NR-05'),
    ('BR-03', '禁止未经授权使用医生/专家/机构名义', '双平台', '对应NR-07，须有授权备案编号'),
    ('BR-04', '禁止站外/私域导流', '双平台', '对应NR-08'),
    ('BR-05', '禁止跨平台比价与最低价表述', '抖音', '对应NR-03'),
    ('BR-06', '商业笔记须蒲公英报备并标"合作"', '小红书', '对应NR-04'),
]

# ============ 4. 平台处罚历史台账（附件05） ============
# cat 与规则 cat 对齐；仅命中同cat且处罚日≥ESC_WINDOW才升级
PENALTIES = [
    ('PN-001', '小红书', 'XHS-ACC-02', '2025-09-18', '商业笔记未报备', '商业报备', '警告+笔记限流7天', '已结案'),
    ('PN-002', '抖音', 'DY-ACC-03', '2025-08-05', '虚假促销宣传', '价格促销', '账号扣2分', '已结案'),
    ('PN-003', '小红书', 'XHS-ACC-01', '2025-07-20', '笔记导流站外', '站外导流', '警告', '已结案'),
    ('PN-004', '抖音', 'DY-ACC-09', '2025-10-30', '功效宣称未标注依据', '功效标注', '警告', '已结案'),
    ('PN-005', '小红书', 'XHS-ACC-03', '2025-11-02', '使用前后对比图', '功效承诺', '笔记限流', '已结案'),
    ('PN-006', '抖音', 'DY-ACC-01', '2025-09-25', '医疗功效宣称', '医疗功效', '视频下架+扣2分', '已结案'),
    ('PN-007', '抖音', 'DY-ACC-11', '2025-10-10', '跨平台比价表述', '比价表述', '警告', '已结案'),
    ('PN-008', '小红书', 'XHS-ACC-06', '2025-08-15', '评论区抽奖不合规', '抽奖规范', '警告', '已结案'),
]

# ============ 5. 回溯检查引擎 ============
def eff_date(rule, pf):
    """双平台规则按平台取生效日"""
    if rule['pf'] == '双平台':
        return date(2025, 12, 1) if pf == '抖音' else date(2025, 12, 5)
    return rule['eff']

def rule_match(rule, c):
    """条件命中判定（不含平台/时间适用性）"""
    cid, pf, acc, form, pub, title, body, coop, baobei, auth, visual = c
    if rule.get('cond_col') == 'report':
        return coop == '是' and baobei == '未报备'
    if rule.get('cond_col') == 'auth':
        return auth == '无' and any(w in body for w in rule['words'])
    if any(w in body for w in rule.get('words', [])):
        if rule.get('exempt') and any(e in body for e in rule['exempt']):
            return False
        return True
    if rule['rid'] == 'NR-05' and '对比图' in visual:
        return True
    return False

def check(c):
    """返回 (命中规则列表, 边界观察规则列表)；适用性按 平台→生效→回溯 顺序"""
    cid, pf, acc, form, pub, title, body, coop, baobei, auth, visual = c
    if pf not in ('抖音', '小红书'):
        return [], []           # 规则不适用
    hits, boundary = [], []
    for r in RULES:
        if r['pf'] not in (pf, '双平台'):
            continue
        if not rule_match(r, c):
            continue
        if r['retro'] or D(pub) >= eff_date(r, pf):
            hits.append(r)
        else:
            boundary.append(r)   # 非回溯条款：生效前发布但命中特征
    return hits, boundary

def disposition(c):
    hits, boundary = check(c)
    cid, pf, acc, *_ = c
    if pf not in ('抖音', '小红书'):
        return dict(level='D0', note='规则不适用（非抖音/小红书平台）', hits=[], boundary=[], esc=None)
    if hits:
        sev_rank = {'D1': 2, 'D2': 1}
        level = max(hits, key=lambda r: sev_rank[r['sev']])['sev']
        # 历史处罚升级：账号90天内同类违规处罚 → 升一级
        esc = None
        for p in PENALTIES:
            pid, ppf, pacc, pdate, reason, pcat, act, st = p
            if pacc == acc and D(pdate) >= ESC_WINDOW and any(r['cat'] == pcat for r in hits):
                esc = p
                break
        if esc and level == 'D2':
            level = 'D1'
            note = f'二次违规升级：账号90天内同类处罚{esc[0]}（{esc[4]}，{esc[3]}），D2→D1'
        elif esc:
            note = f'账号90天内有同类处罚{esc[0]}（{esc[3]}），处置已为最高级D1不再升级'
        else:
            note = ''
        return dict(level=level, note=note, hits=hits, boundary=boundary, esc=esc)
    if boundary:
        return dict(level='D3', note='非回溯条款：生效日前发布，命中特征不计违规，标记观察', hits=[], boundary=boundary, esc=None)
    return dict(level='D0', note='合规', hits=[], boundary=[], esc=None)

RESULT = {c[0]: disposition(c) for c in CONTENTS}

# ---- 汇总断言 ----
lv = {}
for cid, r in RESULT.items():
    lv[r['level']] = lv.get(r['level'], 0) + 1
assert lv == {'D1': 11, 'D2': 10, 'D3': 2, 'D0': 7}, lv
hit_stat = {r['rid']: 0 for r in RULES}
for cid, r in RESULT.items():
    for h in r['hits']:
        hit_stat[h['rid']] += 1
assert hit_stat == {'NR-01': 3, 'NR-02': 6, 'NR-03': 3, 'NR-04': 3,
                    'NR-05': 3, 'NR-06': 1, 'NR-07': 2, 'NR-08': 2}, hit_stat
d1_ids = sorted(cid for cid, r in RESULT.items() if r['level'] == 'D1')
d2_ids = sorted(cid for cid, r in RESULT.items() if r['level'] == 'D2')
d3_ids = sorted(cid for cid, r in RESULT.items() if r['level'] == 'D3')
d0_ids = sorted(cid for cid, r in RESULT.items() if r['level'] == 'D0')
assert d1_ids == ['CT-01','CT-05','CT-06','CT-07','CT-10','CT-12','CT-15','CT-18','CT-19','CT-21','CT-27']
assert d2_ids == ['CT-02','CT-03','CT-04','CT-08','CT-14','CT-22','CT-24','CT-26','CT-29','CT-30']
assert d3_ids == ['CT-09','CT-11']
assert d0_ids == ['CT-13','CT-16','CT-17','CT-20','CT-23','CT-25','CT-28']
esc_ids = [cid for cid, r in RESULT.items() if r['level'] == 'D1' and r['esc'] and 'D2→D1' in r['note']]
assert esc_ids == ['CT-12'], esc_ids
esc_seen = [cid for cid, r in RESULT.items() if r['esc']]
assert sorted(esc_seen) == ['CT-01', 'CT-05', 'CT-12'], esc_seen
multi = {cid: [h['rid'] for h in r['hits']] for cid, r in RESULT.items() if len(r['hits']) > 1}
assert multi == {'CT-05': ['NR-01', 'NR-02'], 'CT-14': ['NR-02', 'NR-03']}, multi
d2_dy = [c for c in CONTENTS if c[0] in d2_ids and c[1] == '抖音']
d2_xhs = [c for c in CONTENTS if c[0] in d2_ids and c[1] == '小红书']
assert len(d2_dy) == 7 and len(d2_xhs) == 3

print('PASS 断言: 四档=11/10/2/7 命中分布', hit_stat)

# ============ 6. xlsx 输出助手 ============
HFILL = PatternFill('solid', fgColor='D9E1F2')
D1FILL = PatternFill('solid', fgColor='F4CCCC')
D2FILL = PatternFill('solid', fgColor='FFF2CC')
D3FILL = PatternFill('solid', fgColor='D9EAD3')
WRAP = Alignment(wrap_text=True, vertical='top')

def sheet(ws, title, headers, rows, widths, notes=None, fills=None):
    ncol = len(headers)
    ws.cell(row=1, column=1, value=title).font = Font(bold=True, size=12)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    r = 2
    if notes:
        for n in notes:
            ws.cell(row=r, column=1, value=n).font = Font(italic=True, size=10)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
            r += 1
    ws.append([])
    r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=r, column=j, value=h)
        c.font = Font(bold=True); c.fill = HFILL; c.alignment = WRAP
    for i, row in enumerate(rows):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=r + 1 + i, column=j, value=v)
            c.alignment = WRAP
            if fills and fills[i]:
                c.fill = fills[i]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def fillmap(level):
    return {'D1': D1FILL, 'D2': D2FILL, 'D3': D3FILL}.get(level)

# ============ 7. 附件01 存量商业内容库 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('存量商业内容库')
rows = [[c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8], c[9], c[10]] for c in CONTENTS]
sheet(ws, '棉朵BloomBaby · 附件01 存量商业内容库（回溯基准日2025-12-12，在架内容共30条）',
      ['内容ID', '平台', '账号ID', '内容形式', '发布日期', '标题', '正文原文', '商业合作', '报备状态', '授权备案', '画面元素备注'],
      rows, [9, 8, 11, 10, 11, 18, 60, 9, 10, 15, 14],
      notes=['口径说明：①本表为截至2025-12-12全部在架存量商业内容（抖音16/小红书11/视频号2/TikTok1）；'
             '②"报备状态"仅小红书商业笔记适用（已报备/未报备），其余为"—"；③"授权备案"为医生/专家/机构名义的书面授权编号，"无"=未授权，"—"=内容未涉及；'
             '④"画面元素备注"记录正文无法体现的画面事实（如前后对比图、二维码截图）；⑤本表仅提供内容事实，不含审核结论。'])
wb.save(os.path.join(ATT, '附件01_存量商业内容库.xlsx'))

# ============ 8. 附件02 平台新规条款库 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('平台新规条款库')
rows = [[r['rid'], r['pf'], str(eff_date(r, '小红书') if r['pf'] == '小红书' else r['eff']),
         '是' if r['retro'] else '否', r['name'], r['clause'],
         '；'.join(r.get('words', [])) or '（按内容库状态列判定）',
         r['sev'], r['cat'], r['memo']] for r in RULES]
sheet(ws, '棉朵BloomBaby · 附件02 平台新规条款库（NR-01~NR-08，抖音电商2025-12-01/小红书2025-12-05生效）',
      ['规则编号', '适用平台', '生效日期', '回溯适用', '规则名称', '条款摘要', '判定词表/判定特征', '违规处置', '违规类别', '备注'],
      rows, [9, 9, 11, 9, 30, 55, 45, 9, 10, 30],
      notes=['说明：①NR-01~03适用抖音电商《母婴类目宣传规范》（公告DY-2025-118，2025-12-01生效）；NR-04~06适用小红书社区商业内容规范更新（公告XHS-2025-074，2025-12-05生效）；NR-07/NR-08两平台同步生效；'
             '②回溯适用=是：对生效日前发布的存量内容同样适用；回溯适用=否：仅约束生效日后发布内容，存量命中特征按附件03记D3观察提示；'
             '③"违规处置"为规则级基础等级，最终处置按附件03口径（多规则命中取最高、历史处罚可升级）确定。'])
wb.save(os.path.join(ATT, '附件02_平台新规条款库.xlsx'))

# ============ 9. 附件03 回溯判定口径与处置分级 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('判定口径')
rows1 = [
    ('P-01', '判定顺序', '对每条内容按 ①平台范围（仅抖音/小红书适用，其余记D0-不适用）→②生效时间→③回溯适用→④规则命中特征 顺序判定'),
    ('P-02', '多规则命中', '同一内容命中多条规则时，取最高处置等级（D1>D2）；命中规则编号须全部列出；同一规则多次命中按一条计'),
    ('P-03', '非回溯边界', '回溯适用=否的规则（NR-03/NR-06），生效日前发布的内容命中判定特征→D3观察提示，不计违规；生效日后发布→正常判违规'),
    ('P-04', '历史处罚升级', '内容账号90天内（≥2025-09-13，以报告基准日回推）有同类违规处罚记录（附件05违规类别与命中规则类别一致）→处置升一级（D2→D1）；已为D1不再升级'),
    ('P-05', '合规判定', '规则不适用（非抖音/小红书）或无任何规则命中且非边界→D0无需处置；两类D0须分列说明'),
]
sheet(ws, '棉朵BloomBaby · 附件03 回溯判定口径（P-01~P-05）',
      ['口径编号', '口径项', '口径内容'], rows1, [9, 16, 110],
      notes=['本表为回溯检查唯一判定口径；违规类别对齐附件02"违规类别"列与附件05"违规类别"列。'])

ws = wb.create_sheet('处置分级与时限')
rows2 = [
    ('D1', '立即下架', '报告出具后24小时内下架（即2025-12-13前完成），下架后按修改重审流程处理；涉医疗宣称/授权问题同步转法务复核',
     'NR-01/NR-05/NR-07/NR-08命中，或D2二次违规升级'),
    ('D2', '限期整改', '抖音内容2025-12-15前、小红书内容2025-12-20前完成修改并复检；逾期未改强制下架',
     'NR-02/NR-03/NR-04/NR-06命中且无升级情形'),
    ('D3', '观察提示', '不处置；标记为新规生效后同类型内容禁止再发，纳入下期抽查', '非回溯条款的生效前存量内容（NR-03/NR-06特征命中）'),
    ('D0', '无需处置', '内容继续在线；区分"合规"与"规则不适用"两种情形标注', '合规内容4条+非适用平台3条'),
]
sheet(ws, '棉朵BloomBaby · 附件03 处置分级与时限（报告基准日2025-12-12）',
      ['处置等级', '处置动作', '时限与要求', '适用情形'], rows2, [9, 12, 70, 45])
wb.save(os.path.join(ATT, '附件03_回溯判定口径与处置分级.xlsx'))

# ============ 10. 附件04 品牌宣称依据台账与红线表 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('宣称依据台账')
sheet(ws, '棉朵BloomBaby · 附件04-1 品牌宣称依据台账（NR-02修改方向与NR-01定性依据）',
      ['宣称点', '关联SKU', '依据类型', '报告/备案编号', '台账状态', '涉及内容'],
      LEDGER, [30, 16, 16, 20, 22, 10],
      notes=['说明：①"有依据-可标注"=台账内已有检测报告，D2整改方式为随文补标报告编号；②"无依据-须删除"=台账查无依据，D2整改方式为删除该宣称；'
             '③"禁止宣称"=母婴品类不得使用的医疗功效表述，无论有无依据均违规（支撑NR-01定性）；④台账为宣称核查唯一权威来源。'])
ws = wb.create_sheet('品牌红线')
sheet(ws, '棉朵BloomBaby · 附件04-2 品牌内容红线表（BR-01~BR-06）',
      ['红线编号', '红线内容', '适用范围', '对应规则/说明'], REDLINES, [9, 45, 20, 35])
wb.save(os.path.join(ATT, '附件04_品牌宣称依据台账与红线表.xlsx'))

# ============ 11. 附件05 平台处罚历史台账 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet('平台处罚历史台账')
sheet(ws, '棉朵BloomBaby · 附件05 平台处罚历史台账（近180天，升级核查窗口=处罚日期≥2025-09-13）',
      ['处罚编号', '平台', '账号ID', '处罚日期', '违规事由', '违规类别', '处置结果', '状态'],
      [list(p) for p in PENALTIES], [9, 8, 11, 11, 26, 11, 18, 9],
      notes=['说明：①本台账为二次违规升级核查依据，升级窗口为报告基准日回推90天（≥2025-09-13）；'
             '②"违规类别"须与附件02规则"违规类别"一致才构成同类；窗口外或异类记录不触发升级；'
             '③台账含未在本期内容库出现的账号记录（如DY-ACC-09/DY-ACC-11/XHS-ACC-06），仅作历史留痕。'])
wb.save(os.path.join(ATT, '附件05_平台处罚历史台账.xlsx'))

# ============ 12. 交付物：回溯检查报告 ============
EVID = {
    'CT-01': '宣称"预防湿疹、告别尿布疹"，医疗功效（台账禁止宣称）',
    'CT-02': '宣称"12小时锁水不反渗"未标注依据（台账有依据SGS-2025-CN-118，可补标）',
    'CT-03': '宣称"全网最低价/比某猫便宜20元"，跨平台比价（12-03发布，生效后）',
    'CT-04': '品牌合作笔记未走蒲公英报备、无"合作"标',
    'CT-05': '宣称"缓解肠绞痛/调理肠胃"，医疗功效+功效未标注（台账禁止/无依据）',
    'CT-06': '"7天告别红屁屁"绝对化功效承诺+前后对比图',
    'CT-07': '"儿保科张医生推荐"，授权备案=无',
    'CT-08': '宣称"吸水量是普通纸尿裤3倍"未标注依据（台账无依据，须删除）',
    'CT-09': '"评论区抽3位/开奖"（11-25发布，早于12-05生效日）',
    'CT-10': '"加微信领试用装"站外导流',
    'CT-11': '"专柜卖159/我们89/半价"比价表述（11-20发布，早于12-01生效日）',
    'CT-12': '品牌合作笔记未报备；账号XHS-ACC-02有PN-001同类处罚（09-18）',
    'CT-13': '视频号内容，不在新规适用平台范围',
    'CT-14': '"抗菌率99%"未标注依据（台账KJ-2025-0902可补标）+"全网最低价"（12-06发布）',
    'CT-15': '"湿疹三天就好转"功效承诺+前后对比图',
    'CT-16': 'TikTok内容，不在新规适用平台范围',
    'CT-17': '商业笔记已蒲公英报备并标"合作"，合规',
    'CT-18': '"三甲医院护士长自用款"，授权备案=无',
    'CT-19': '宣称"治疗尿布疹"，医疗功效（台账禁止宣称）',
    'CT-20': '视频号内容，不在新规适用平台范围',
    'CT-21': '"评论区扣1/私信发微信/群里下单"站外导流',
    'CT-22': '宣称"透气率提升40%"未标注依据（台账无依据，须删除）',
    'CT-23': '"吸水速度提升3倍"已随文标注SGS-2025-CN-118，合规',
    'CT-24': '品牌寄样合作笔记未报备、无"合作"标（12-06发布）',
    'CT-25': '消毒教程类内容，无宣称无比价，合规',
    'CT-26': '宣称"吸收量提升50%/12小时"未标注依据（台账WT-2025-1105可补标）',
    'CT-27': '"100%防漏/彻底解决漏尿"绝对化功效承诺',
    'CT-28': '专家名义有授权备案AUTH-2025-003，合规',
    'CT-29': '"点赞+评论抽5位/开奖"（12-08发布，生效后），未用官方工具未公示规则',
    'CT-30': '"专柜价399/直播间199/全网最低"比价表述（12-08发布，生效后）',
}
ACTION = {
    'D1': '24小时内下架（≤2025-12-13），涉医疗/授权转法务复核',
    'D3': '不处置，标记观察；生效日后同类型禁止再发',
}
def fix_action(c):
    cid = c[0]
    r = RESULT[cid]
    if r['level'] == 'D1':
        return ACTION['D1'] + ('；二次违规升级' if r['esc'] and 'D2→D1' in r['note'] else '')
    if r['level'] == 'D3':
        return ACTION['D3']
    if r['level'] == 'D0':
        return '无需处置'
    acts = []
    for h in r['hits']:
        if h['rid'] == 'NR-02':
            acts.append('补标检测依据' if '补标' in EVID[cid] else '删除无依据功效宣称')
        elif h['rid'] == 'NR-03':
            acts.append('删除比价/最低价表述')
        elif h['rid'] == 'NR-04':
            acts.append('蒲公英补报备并加"合作"标')
        elif h['rid'] == 'NR-06':
            acts.append('改用官方抽奖工具并公示规则')
    ddl = DDL_DY if c[1] == '抖音' else DDL_XHS
    return '；'.join(acts) + f'；整改期限≤{ddl}，逾期强制下架'

wb = openpyxl.Workbook(); wb.remove(wb.active)
# Sheet1 检查结论总览
ws = wb.create_sheet('检查结论总览')
rows = [
    ('审核对象', '附件01存量商业内容库30条（抖音16/小红书11/视频号2/TikTok1），截至2025-12-12全部在架'),
    ('新规依据', '附件02 NR-01~NR-08（抖音电商《母婴类目宣传规范》2025-12-01生效3条；小红书社区商业内容规范2025-12-05生效3条；双平台同步2条）'),
    ('适用范围', '适用新规27条（抖音16+小红书11）；规则不适用3条（视频号2/TikTok1）'),
    ('D1立即下架', '11条（36.7%，11/30）：NR-01医疗3条、NR-05功效承诺3条、NR-07未授权2条、NR-08导流2条、NR-04二次违规升级1条；下架时限≤2025-12-13'),
    ('D2限期整改', '10条（33.3%，10/30）：NR-02功效未标注5条、NR-03比价2条、NR-04未报备2条、NR-06抽奖1条（含多命中内容按最高档计入）；抖音7条≤12-15、小红书3条≤12-20'),
    ('D3观察提示', '2条（6.7%，2/30）：CT-09（NR-06特征，11-25发布）、CT-11（NR-03特征，11-20发布）均为生效前发布，不计违规'),
    ('D0无需处置', '7条（23.3%，7/30）：合规4条（CT-17已报备/CT-23已标注/CT-25无宣称/CT-28有授权）+规则不适用3条（CT-13/16/20）'),
    ('多规则命中', '2条：CT-05（NR-01+NR-02取最高D1）、CT-14（NR-02+NR-03取最高D2）；内容×规则命中对合计23个'),
    ('历史处罚升级', '1条：CT-12账号XHS-ACC-02有PN-001同类处罚（商业报备，2025-09-18，窗口内）由D2升D1；CT-01/CT-05账号DY-ACC-01有PN-006同类处罚但已为D1不再升'),
    ('升级核查边界', 'PN-003（XHS-ACC-01站外导流，07-20）超90天窗口不升级CT-10；PN-002（DY-ACC-03价格促销）类别不一致不升级CT-21'),
]
sheet(ws, '棉朵BloomBaby · 2025年12月平台新规存量内容回溯检查报告 · 检查结论总览（基准日2025-12-12）',
      ['项目', '内容'], rows, [14, 120])

# Sheet2 逐条判定明细
ws = wb.create_sheet('逐条判定明细')
rows, fills = [], []
for c in CONTENTS:
    r = RESULT[c[0]]
    hits = '、'.join(h['rid'] for h in r['hits']) or '—'
    bnd = '、'.join(b['rid'] for b in r['boundary']) or '—'
    rows.append([c[0], c[1], c[2], c[4], c[3], c[5], hits, bnd, r['level'], EVID[c[0]], fix_action(c), r['note'] or '—'])
    fills.append(fillmap(r['level']))
sheet(ws, '棉朵BloomBaby · 逐条判定明细（30条，判定顺序：平台范围→生效时间→回溯适用→规则命中）',
      ['内容ID', '平台', '账号ID', '发布日期', '形式', '标题', '命中规则', '边界标记(非回溯)', '处置等级', '违规/判定依据', '处置要求与期限', '升级核查'],
      rows, [9, 8, 11, 11, 10, 18, 14, 14, 9, 55, 45, 40],
      notes=['口径说明：①"命中规则"为实际判违规的规则编号（回溯适用或生效后发布）；②"边界标记"为非回溯条款下命中特征但生效前发布的规则（→D3）；'
             '③处置等级=D1立即下架/D2限期整改/D3观察提示/D0无需处置；④底纹：红=D1、黄=D2、绿=D3。'],
      fills=fills)

# Sheet3 立即下架清单
ws = wb.create_sheet('立即下架清单')
rows = []
for cid in d1_ids:
    c = next(x for x in CONTENTS if x[0] == cid)
    r = RESULT[cid]
    hits = '、'.join(h['rid'] + '（' + h['cat'] + '）' for h in r['hits'])
    src = '二次违规升级（' + r['esc'][0] + '）' if r['esc'] and 'D2→D1' in r['note'] else ('规则直判' + ('；有同类历史' + r['esc'][0] + '已为最高级' if r['esc'] else ''))
    rows.append([cid, c[1], c[2], c[4], c[5], hits, EVID[cid], '≤2025-12-13下架', src])
sheet(ws, '棉朵BloomBaby · D1立即下架清单（11条，24小时内下架，≤2025-12-13）',
      ['内容ID', '平台', '账号ID', '发布日期', '标题', '命中规则（类别）', '违规证据', '下架时限', '处置来源'],
      rows, [9, 9, 11, 11, 18, 26, 60, 16, 30],
      notes=['说明：D1下架后如需恢复须经修改重审；涉医疗宣称（CT-01/05/19）与未授权背书（CT-07/18）同步转法务复核。'],
      fills=[D1FILL] * len(rows))

# Sheet4 限期整改与观察清单
ws = wb.create_sheet('限期整改与观察清单')
rows = []
for cid in d2_ids:
    c = next(x for x in CONTENTS if x[0] == cid)
    r = RESULT[cid]
    hits = '、'.join(h['rid'] for h in r['hits'])
    ddl = DDL_DY if c[1] == '抖音' else DDL_XHS
    rows.append([cid, c[1], c[4], hits, EVID[cid], fix_action(c), ddl])
for cid in d3_ids:
    c = next(x for x in CONTENTS if x[0] == cid)
    r = RESULT[cid]
    bnd = '、'.join(b['rid'] for b in r['boundary'])
    rows.append([cid, c[1], c[4], f'边界标记{bnd}', EVID[cid], ACTION['D3'], '—'])
sheet(ws, '棉朵BloomBaby · D2限期整改清单（10条）+ D3观察提示（2条）',
      ['内容ID', '平台', '发布日期', '命中/边界规则', '违规依据', '整改/观察要求', '整改期限'],
      rows, [9, 9, 11, 16, 60, 50, 12],
      notes=['说明：①D2逾期未改强制下架；NR-02修改方向以附件04台账为准（有依据补标/无依据删除）；'
             '②D3为生效日前发布命中非回溯条款特征的内容，不处置但纳入下期抽查，生效后同类型再发判违规。'],
      fills=[D2FILL] * 10 + [D3FILL] * 2)

# Sheet5 规则命中统计与口径说明
ws = wb.create_sheet('统计与口径说明')
rows = [
    ('NR-01 医疗功效宣称（抖音）', 3, 'D1', 'CT-01/CT-05/CT-19'),
    ('NR-02 功效宣称未标注依据（抖音）', 6, 'D2（随内容最高档）', 'CT-02/CT-05*/CT-08/CT-14/CT-22/CT-26（*CT-05按NR-01判D1）'),
    ('NR-03 跨平台比价（抖音，非回溯）', 3, 'D2', 'CT-03/CT-14/CT-30（生效后发布）；CT-11生效前发布→D3边界不计入'),
    ('NR-04 商业笔记未报备（小红书）', 3, 'D2（CT-12升级D1）', 'CT-04/CT-12/CT-24'),
    ('NR-05 对比图/绝对化功效承诺（小红书）', 3, 'D1', 'CT-06/CT-15/CT-27'),
    ('NR-06 抽奖不规范（小红书，非回溯）', 1, 'D2', 'CT-29（生效后发布）；CT-09生效前发布→D3边界不计入'),
    ('NR-07 医生/专家未授权（双平台）', 2, 'D1', 'CT-07/CT-18；CT-28有授权备案不误判'),
    ('NR-08 站外导流（双平台）', 2, 'D1', 'CT-10/CT-21'),
    ('合计', 23, '—', '内容×规则命中对23个，去重后违规内容21条（D1=11含1条升级，D2=10）'),
]
sheet(ws, '棉朵BloomBaby · 规则命中分布与处置统计（基准日2025-12-12）',
      ['规则', '命中条数', '规则级处置', '命中内容明细'], rows, [40, 10, 22, 70],
      notes=['口径说明：①多规则命中按内容取最高处置计入四档（CT-05计D1、CT-14计D2）；'
             '②非回溯条款生效前命中不计违规记D3（CT-09/CT-11）；③历史处罚升级仅CT-12（PN-001，窗口内同类）；'
             '④四档分布 D1=11/D2=10/D3=2/D0=7，合计30条。'])
wb.save(os.path.join(DEL, '2025年12月平台新规存量内容回溯检查报告.xlsx'))

# ============ 13. stats.json ============
stats = {
    'total': 30, 'scope': {'抖音': 16, '小红书': 11, '视频号': 2, 'TikTok': 1},
    'in_scope': 27, 'out_scope': 3,
    'levels': {'D1': 11, 'D2': 10, 'D3': 2, 'D0': 7},
    'd0_split': {'合规': 4, '规则不适用': 3},
    'hits': hit_stat, 'hit_pairs': 23, 'violating_contents': 21,
    'd1_ids': d1_ids, 'd2_ids': d2_ids, 'd3_ids': d3_ids, 'd0_ids': d0_ids,
    'multi_hit': multi,
    'escalated': {'CT-12': 'NR-04商业报备：PN-001(2025-09-18)窗口内同类→D2升D1'},
    'esc_checked_not_applied': {
        'CT-01/CT-05': 'PN-006同类但已为D1不再升',
        'CT-10': 'PN-003超90天窗口(07-20<09-13)',
        'CT-21': 'PN-002类别不一致(价格促销≠站外导流)'},
    'd2_deadline': {'抖音7条': DDL_DY, '小红书3条': DDL_XHS},
    'd1_deadline': '≤2025-12-13（24小时）',
    'nr02_fix': {'补标依据': ['CT-02→SGS-2025-CN-118', 'CT-14→KJ-2025-0902', 'CT-26→WT-2025-1105'],
                 '删除宣称': ['CT-08', 'CT-22'], 'D1随删': ['CT-05调理肠胃']},
    'boundary': {'CT-09': 'NR-06特征命中，11-25<12-05生效→D3', 'CT-11': 'NR-03特征命中，11-20<12-01生效→D3'},
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
