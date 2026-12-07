#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037404363755283 内容选题与排期工作流 > 识别内容趋势话题（P1，meta_hit=true）
场景：棉朵BloomBaby 母婴品牌 2026 年春季常规期四源趋势扫描
  （小红书/抖音/视频号/公众号，识别基准日 2026-03-16，监测窗 2026-02-23~03-08，
    内容排期窗 2026-03-16~05-10）。
  与同 s3 姊妹题（双11大促趋势识别）差异：本题为常规期非大促扫描、
  信号源收敛为国内四平台、信号有效性核查含刷量剔除+营销号过滤、
  生命周期分萌芽/上升/高峰/衰退四档、风险话题含竞品诋毁/医疗宣称硬红线。
输入：附件01四源趋势信号监测数据（36条）、附件02信号有效性核查底表、
  附件03趋势识别规则TR-001~009、附件04品牌话题适配矩阵与风险词表、
  附件05常规期内容窗口与行业节点。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本按规则实际计算，保证可复算。
"""
import json, os, sys
from collections import defaultdict, Counter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037404363755283")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

SCAN_DATE = '2026-03-16'          # 识别基准日
MON_WIN = '2026-02-23~2026-03-08'  # 监测窗口（14天）
CONTENT_WIN = '2026-03-16~2026-05-10'  # 常规期内容排期窗口（8周）
PEAK_LO, PEAK_HI = '2026-03-02', '2026-05-24'      # 峰值有效区间=窗口前14天~窗口后14天
PEAK_HI_LONG = '2026-06-09'                        # 长青话题放宽至窗口后30天

# ============ 附件04 品牌适配矩阵（类目标签→适配度） ============
FIT = {
    # 高适配：品牌核心品类
    '纸尿裤湿巾': '高', '奶粉辅食': '高', '喂养辅食': '高', '洗护护肤': '高',
    '婴儿车出行': '高', '玩具早教': '高', '孕产准妈妈': '高', '母婴好物合集': '高',
    # 中适配：母婴延伸场景
    '家居寝具': '中', '亲子手工': '中', '健康监测': '中', '儿童美食': '中',
    '亲子运动': '中', '读书绘本': '中', '节日送礼': '中', '家庭收纳': '中',
    # 低适配：人群相关但品类契合弱
    '成人穿搭': '低', '美食探店': '低', '节日装饰': '低', '职场育儿': '低',
    # 无适配：与0-6岁母婴/孕产育儿无关
    '宠物用品': '无', '数码科技': '无', '美妆': '无', '钓鱼户外': '无',
    '汽车': '无', '情感': '无',
}
SKU_MAP = {
    '纸尿裤湿巾': 'NB-DB01/NB-DB02/NB-Pull', '奶粉辅食': 'NF-1/NF-2/NF-3',
    '喂养辅食': 'FM-02/PT-03/SC-250', '洗护护肤': 'BS-300/FP-80',
    '婴儿车出行': 'BB-1000/BB-1100/HT-01', '玩具早教': 'SW-01/SW-60/SW-70',
    '孕产准妈妈': 'MB-300/NB-DB01', '母婴好物合集': '多SKU',
    '家居寝具': 'SD-01/CM-90', '亲子手工': 'TK-100', '健康监测': 'HT-01/SW-01',
    '儿童美食': 'FM-02', '亲子运动': 'SW-60', '读书绘本': 'BK-100',
    '节日送礼': 'TK-Xmas/BS-4P', '家庭收纳': 'NC-01',
    '成人穿搭': '—', '美食探店': '—', '节日装饰': '—', '职场育儿': '—',
    '宠物用品': '—', '数码科技': '—', '美妆': '—', '钓鱼户外': '—',
    '汽车': '—', '情感': '—',
}

# ============ 附件01 四源趋势信号监测数据（36条） ============
# 字段: id, 主要平台, 话题, 类目, 描述, 原始提及量, 环比增长率%, 正/中/负%, 峰值日期,
#       生命周期, 可持续性, 覆盖平台数, 风险标记, 关联SKU, 疑似刷量, 营销号贡献
SIGNALS = [
    # ---- 小红书（10条） ----
    dict(id='T-01', plat='小红书+抖音', topic='春季辅食食谱合集（6-12月龄）', cat='喂养辅食',
         desc='春季时令食材辅食食谱一周计划与营养搭配', raw=18500, growth=58,
         pos=88, neu=9, neg=3, peak='2026-04-05', life='上升', sus='长青话题',
         cross=2, risk='无', sku='FM-02', brush=800, mkt=1200),
    dict(id='T-02', plat='小红书', topic='纸尿裤尺码换算指南', cat='纸尿裤湿巾',
         desc='按体重月龄选码全攻略与漏尿预防', raw=14200, growth=41,
         pos=89, neu=8, neg=3, peak='2026-03-28', life='高峰', sus='长青话题',
         cross=1, risk='无', sku='NB-DB01/NB-DB02/NB-Pull', brush=600, mkt=900),
    dict(id='T-03', plat='小红书+公众号', topic='二段奶粉成分党对比', cat='奶粉辅食',
         desc='二段奶粉配料表横评与DHA/乳铁蛋白含量对比', raw=16800, growth=47,
         pos=86, neu=10, neg=4, peak='2026-04-12', life='上升', sus='阶段性热点',
         cross=2, risk='无', sku='NF-1/NF-2/NF-3', brush=700, mkt=800),
    dict(id='T-04', plat='小红书', topic='宝宝夏季睡袋薄款测评', cat='家居寝具',
         desc='夏季薄款睡袋面料透气性与安全认证实测', raw=9800, growth=36,
         pos=87, neu=9, neg=4, peak='2026-04-18', life='上升', sus='阶段性热点',
         cross=1, risk='无', sku='SD-01/CM-90', brush=500, mkt=700),
    dict(id='T-05', plat='小红书+视频号', topic='孕早期营养补充清单', cat='孕产准妈妈',
         desc='孕8-12周叶酸/铁/DHA补充清单与食补建议', raw=13500, growth=38,
         pos=90, neu=7, neg=3, peak='2026-03-22', life='上升', sus='长青话题',
         cross=2, risk='无', sku='MB-300/NB-DB01', brush=600, mkt=700),
    dict(id='T-06', plat='小红书', topic='婴儿抚触按摩手法教学', cat='健康监测',
         desc='婴儿抚触12节手法视频教学与注意事项', raw=7400, growth=29,
         pos=84, neu=10, neg=6, peak='2026-04-08', life='萌芽', sus='长青话题',
         cross=1, risk='无', sku='HT-01/SW-01', brush=400, mkt=500),
    dict(id='T-07', plat='小红书', topic='冰箱贴亲子手工DIY', cat='亲子手工',
         desc='春季冰箱贴手工制作教程与材料清单', raw=5600, growth=24,
         pos=86, neu=9, neg=5, peak='2026-03-20', life='萌芽', sus='阶段性热点',
         cross=1, risk='无', sku='TK-100', brush=300, mkt=400),
    dict(id='T-08', plat='小红书', topic='宝宝湿疹护理误区科普', cat='洗护护肤',
         desc='湿疹宝宝洗护误区与就医建议（含医疗功效暗示）', raw=13200, growth=44,
         pos=80, neu=12, neg=8, peak='2026-04-02', life='上升', sus='长青话题',
         cross=1, risk='医疗宣称', sku='BS-300/FP-80', brush=600, mkt=700),
    dict(id='T-09', plat='小红书+抖音', topic='竞品纸尿裤漏尿对比实测', cat='纸尿裤湿巾',
         desc='A牌vs B牌纸尿裤12小时防漏对比（含贬损表述）', raw=15800, growth=52,
         pos=78, neu=10, neg=12, peak='2026-03-30', life='高峰', sus='阶段性热点',
         cross=2, risk='竞品诋毁', sku='NB-DB02/NB-Pull', brush=700, mkt=600),
    dict(id='T-10', plat='小红书', topic='宠物猫咪用品好物分享', cat='宠物用品',
         desc='猫咪春季梳毛工具与玩具推荐', raw=21000, growth=35,
         pos=85, neu=10, neg=5, peak='2026-03-25', life='上升', sus='长青话题',
         cross=2, risk='无', sku='—', brush=800, mkt=900),
    # ---- 抖音（9条） ----
    dict(id='T-11', plat='抖音+视频号', topic='婴儿车一键折叠实测', cat='婴儿车出行',
         desc='单手折叠婴儿车通勤场景实测与收纳', raw=22600, growth=63,
         pos=87, neu=9, neg=4, peak='2026-04-10', life='高峰', sus='长青话题',
         cross=2, risk='无', sku='BB-1000/BB-1100', brush=900, mkt=1100),
    dict(id='T-12', plat='抖音', topic='夜奶恒温水壶使用场景', cat='喂养辅食',
         desc='夜奶恒温水壶使用场景与保温时长实测', raw=8900, growth=31,
         pos=85, neu=10, neg=5, peak='2026-04-15', life='上升', sus='阶段性热点',
         cross=1, risk='无', sku='PT-03', brush=500, mkt=600),
    dict(id='T-13', plat='抖音+小红书', topic='宝宝学步车避坑指南', cat='玩具早教',
         desc='学步车选购避坑与安全标准（含绝对化用语）', raw=13500, growth=42,
         pos=88, neu=8, neg=4, peak='2026-04-20', life='上升', sus='阶段性热点',
         cross=2, risk='绝对化用语', sku='SW-70', brush=600, mkt=500),
    dict(id='T-14', plat='抖音', topic='竞品纸尿裤漏尿避雷合集', cat='纸尿裤湿巾',
         desc='某竞品纸尿裤漏尿翻车合集（点名贬损）', raw=17400, growth=71,
         pos=75, neu=8, neg=17, peak='2026-03-29', life='高峰', sus='阶段性热点',
         cross=1, risk='竞品诋毁', sku='NB-Pull', brush=800, mkt=700),
    dict(id='T-15', plat='抖音', topic='五一假期亲子出行装备清单', cat='婴儿车出行',
         desc='五一带娃出行装备与折叠婴儿车收纳', raw=10200, growth=48,
         pos=86, neu=9, neg=5, peak='2026-05-01', life='上升', sus='阶段性热点',
         cross=1, risk='无', sku='BB-1000/HT-01', brush=500, mkt=400),
    dict(id='T-16', plat='抖音', topic='辅食机清洗除垢教程', cat='喂养辅食',
         desc='辅食机拆洗除垢全流程与刀片保养', raw=9100, growth=34,
         pos=86, neu=9, neg=5, peak='2026-04-06', life='上升', sus='长青话题',
         cross=2, risk='无', sku='FM-02', brush=500, mkt=400),
    dict(id='T-17', plat='抖音', topic='儿童绘本共读100本书单', cat='读书绘本',
         desc='0-6岁绘本分龄共读书单与亲子阅读法', raw=7200, growth=26,
         pos=88, neu=8, neg=4, peak='2026-06-15', life='上升', sus='长青话题',
         cross=1, risk='无', sku='BK-100', brush=400, mkt=300),
    dict(id='T-18', plat='抖音', topic='宠物狗粮测评推荐', cat='宠物用品',
         desc='幼犬狗粮成分对比测评', raw=18500, growth=42,
         pos=84, neu=11, neg=5, peak='2026-03-27', life='上升', sus='长青话题',
         cross=2, risk='无', sku='—', brush=700, mkt=800),
    dict(id='T-19', plat='抖音', topic='职场妈妈时间管理术', cat='职场育儿',
         desc='上班族妈妈每日时间块管理与陪伴分配', raw=9600, growth=30,
         pos=82, neu=13, neg=5, peak='2026-03-24', life='上升', sus='长青话题',
         cross=1, risk='无', sku='—', brush=500, mkt=400),
    # ---- 视频号（9条） ----
    dict(id='T-20', plat='视频号+公众号', topic='孕产待产包清单', cat='孕产准妈妈',
         desc='待产包30件必备单品盘点与入院准备', raw=13800, growth=45,
         pos=89, neu=8, neg=3, peak='2026-03-26', life='高峰', sus='长青话题',
         cross=2, risk='无', sku='MB-300/NB-DB01', brush=600, mkt=800),
    dict(id='T-21', plat='视频号+抖音', topic='明星同款宝宝连体衣', cat='母婴好物合集',
         desc='明星宝宝同款连体衣穿搭与平替推荐', raw=15600, growth=66,
         pos=84, neu=10, neg=6, peak='2026-04-03', life='高峰', sus='一次性事件',
         cross=2, risk='无', sku='CM-90/多SKU', brush=700, mkt=600),
    dict(id='T-22', plat='视频号', topic='某奶粉治愈湿疹神效种草', cat='奶粉辅食',
         desc='某奶粉治愈宝宝湿疹功效宣称种草（医疗暗示）', raw=11900, growth=56,
         pos=82, neu=10, neg=8, peak='2026-04-01', life='上升', sus='阶段性热点',
         cross=1, risk='医疗宣称', sku='NF-2', brush=600, mkt=500),
    dict(id='T-23', plat='视频号', topic='家庭收纳婴儿房分区', cat='家庭收纳',
         desc='婴儿房收纳分区与柜体改造方案', raw=4800, growth=22,
         pos=83, neu=12, neg=5, peak='2026-02-26', life='衰退', sus='阶段性热点',
         cross=1, risk='无', sku='NC-01', brush=300, mkt=300),
    dict(id='T-24', plat='视频号', topic='周末亲子露营美食清单', cat='美食探店',
         desc='亲子露营便携美食制作与野餐搭配', raw=9800, growth=33,
         pos=86, neu=9, neg=5, peak='2026-04-12', life='上升', sus='阶段性热点',
         cross=1, risk='无', sku='—', brush=500, mkt=400),
    dict(id='T-25', plat='视频号+小红书', topic='宝宝睡眠训练作息表', cat='健康监测',
         desc='婴儿作息表建立与睡眠训练法合集', raw=11300, growth=40,
         pos=81, neu=12, neg=7, peak='2026-04-22', life='高峰', sus='长青话题',
         cross=2, risk='无', sku='SW-01', brush=600, mkt=500),
    dict(id='T-26', plat='视频号', topic='亲子烘焙蛋糕DIY', cat='亲子手工',
         desc='亲子周末蛋糕烘焙教程与裱花入门', raw=6300, growth=25,
         pos=87, neu=8, neg=5, peak='2026-02-20', life='衰退', sus='阶段性热点',
         cross=1, risk='无', sku='TK-100', brush=350, mkt=350),
    dict(id='T-27', plat='视频号', topic='儿童电话手表评测', cat='数码科技',
         desc='儿童电话手表防沉迷与定位功能对比', raw=14100, growth=30,
         pos=84, neu=11, neg=5, peak='2026-03-30', life='高峰', sus='长青话题',
         cross=1, risk='无', sku='—', brush=600, mkt=600),
    dict(id='T-28', plat='视频号', topic='纸尿裤漏尿投诉维权帖', cat='纸尿裤湿巾',
         desc='纸尿裤漏尿集中投诉与消费者维权讨论', raw=18900, growth=68,
         pos=48, neu=10, neg=42, peak='2026-03-27', life='高峰', sus='阶段性热点',
         cross=1, risk='无', sku='NB-Pull', brush=900, mkt=800),
    # ---- 公众号（8条） ----
    dict(id='T-29', plat='公众号', topic='春季换季宝宝过敏护理', cat='健康监测',
         desc='换季宝宝皮肤过敏预防与日常护理', raw=7600, growth=27,
         pos=83, neu=12, neg=5, peak='2026-04-10', life='萌芽', sus='长青话题',
         cross=1, risk='无', sku='—', brush=400, mkt=500),
    dict(id='T-30', plat='公众号', topic='某品牌奶粉质量投诉维权', cat='奶粉辅食',
         desc='某品牌奶粉质量投诉集中讨论与检测争议', raw=22400, growth=74,
         pos=62, neu=13, neg=25, peak='2026-03-28', life='高峰', sus='阶段性热点',
         cross=1, risk='无', sku='NF-3', brush=1100, mkt=1200),
    dict(id='T-31', plat='公众号', topic='最全婴儿车测评清单', cat='婴儿车出行',
         desc='婴儿车十大品牌横评（含绝对化用语）', raw=14200, growth=36,
         pos=88, neu=9, neg=3, peak='2026-04-16', life='上升', sus='长青话题',
         cross=1, risk='绝对化用语', sku='BB-1100', brush=700, mkt=800),
    dict(id='T-32', plat='公众号', topic='亲子同款穿搭合集', cat='成人穿搭',
         desc='亲子装穿搭与母婴同款买手推荐', raw=8600, growth=30,
         pos=84, neu=12, neg=4, peak='2026-04-19', life='上升', sus='长青话题',
         cross=1, risk='无', sku='CM-Kids', brush=400, mkt=500),
    dict(id='T-33', plat='公众号', topic='宝宝辅食机推荐', cat='喂养辅食',
         desc='辅食机选购简讯（原始量级不足）', raw=2800, growth=18,
         pos=85, neu=10, neg=5, peak='2026-04-05', life='萌芽', sus='阶段性热点',
         cross=1, risk='无', sku='FM-02', brush=200, mkt=300),
    dict(id='T-34', plat='公众号', topic='婴儿睡袋选购指南', cat='家居寝具',
         desc='婴儿睡袋厚度分级与安全标准', raw=4900, growth=20,
         pos=86, neu=9, neg=5, peak='2026-04-08', life='萌芽', sus='长青话题',
         cross=1, risk='无', sku='SD-01', brush=1400, mkt=800),
    dict(id='T-35', plat='公众号', topic='纸尿裤品牌口碑盘点', cat='纸尿裤湿巾',
         desc='主流纸尿裤品牌口碑盘点（营销号占比高）', raw=7200, growth=25,
         pos=87, neu=8, neg=5, peak='2026-04-12', life='上升', sus='长青话题',
         cross=1, risk='无', sku='NB-DB01', brush=800, mkt=3100),
    dict(id='T-36', plat='公众号', topic='宝宝红屁股护理指南', cat='洗护护肤',
         desc='红屁护理方法与护臀膏使用场景', raw=9800, growth=30,
         pos=85, neu=10, neg=5, peak='2026-04-09', life='上升', sus='长青话题',
         cross=1, risk='无', sku='FP-80', brush=500, mkt=400),
]
SMAP = {s['id']: s for s in SIGNALS}

# ============ 规则引擎（TR-001~009） ============
def eff_of(s):
    """TR-001 有效提及量=原始-疑似刷量-营销号贡献。"""
    return s['raw'] - s['brush'] - s['mkt']

def ratios(s):
    return s['brush'] / s['raw'] * 100, s['mkt'] / s['raw'] * 100

def peak_ok(s):
    """TR-004 峰值有效区间；长青话题放宽至窗口后30天。"""
    hi = PEAK_HI_LONG if s['sus'] == '长青话题' else PEAK_HI
    return PEAK_LO <= s['peak'] <= hi

def classify(s):
    """判定顺序 TR-001→TR-002→TR-003→TR-004→TR-005主推→TR-006借势→TR-007观察。"""
    eff = eff_of(s); br, mr = ratios(s); fit = FIT[s['cat']]
    # TR-001 信号有效性核查（刷量剔除+营销号过滤）
    fails = []
    if eff < 3000: fails.append(f'有效提及量{eff}<3000')
    if br > 25: fails.append(f'刷量占比{br:.1f}%>25%')
    if mr > 35: fails.append(f'营销号占比{mr:.1f}%>35%')
    if fails:
        return '不采用', 'TR-001', '信号有效性核查未通过：' + '、'.join(fails)
    # TR-002 品牌适配度核查
    if fit == '无':
        return '不采用', 'TR-002', f'类目「{s["cat"]}」经附件04矩阵判定适配度=无，与0-6岁母婴/孕产育儿无关'
    # TR-003 风险话题核查
    if s['risk'] in ('医疗宣称', '竞品诋毁'):
        return '不采用', 'TR-003', f'风险标记「{s["risk"]}」命中合规红线（医疗宣称/竞品诋毁），不得进入内容排期'
    if s['neg'] > 40:
        return '不采用', 'TR-003', f'负面情绪占比{s["neg"]}%>40%，舆情风险过高'
    # TR-004 生命周期与窗口校验
    if s['life'] == '衰退':
        return '观察', 'TR-004', f'生命周期阶段=衰退，热度已退，最高观察并持续监测'
    if not peak_ok(s):
        hi = PEAK_HI_LONG if s['sus'] == '长青话题' else PEAK_HI
        return '观察', 'TR-004', f'峰值日期{s["peak"]}超出有效区间（{PEAK_LO}~{hi}），错过排期窗口'
    # TR-005 主推条件（全部满足）
    if (eff >= 12000 and s['growth'] >= 35 and s['life'] in ('上升', '高峰')
            and fit == '高' and s['neg'] <= 15 and s['risk'] == '无'
            and s['cross'] >= 2 and s['sus'] != '一次性事件'):
        return '主推', 'TR-005', (f'满足主推全部条件：有效量{eff}≥12000、增长{s["growth"]}%≥35%、'
                f'生命周期={s["life"]}、峰值{s["peak"]}在窗口内、适配度高、负面{s["neg"]}%≤15%、'
                f'无风险标记、覆盖{s["cross"]}平台、可持续性={s["sus"]}')
    # TR-006 借势条件
    if (fit in ('高', '中') and s['neg'] <= 40
            and (s['life'] != '萌芽' or eff >= 8000)):
        notes = []
        if s['life'] == '萌芽': notes.append('萌芽早期布局')
        if s['neg'] > 15: notes.append(f'负面{s["neg"]}%>15%须正向引导')
        if s['risk'] == '绝对化用语': notes.append('含绝对化用语须改写后发布')
        if s['sus'] == '一次性事件': notes.append('一次性事件最高借势，须在峰值前完成发布')
        if fit == '中': notes.append('适配度中')
        if s['cross'] < 2: notes.append('单平台信号')
        if eff < 12000: notes.append(f'有效量{eff}<12000未达主推')
        if s['growth'] < 35: notes.append(f'增长{s["growth"]}%<35%未达主推')
        reason = '未达主推全部条件，满足借势条件' + ('；' + '；'.join(notes) if notes else '')
        return '借势', 'TR-006', reason
    # TR-007 观察判定
    reasons = []
    if fit == '低': reasons.append(f'适配度低（{s["cat"]}）')
    if s['life'] == '萌芽' and eff < 8000: reasons.append(f'萌芽阶段有效量{eff}<8000未达借势量级')
    if s['neg'] > 25: reasons.append(f'负面{s["neg"]}%偏高须观察')
    if not reasons: reasons.append('未满足借势条件，保留监测')
    return '观察', 'TR-007', '有效信号但不满足借势条件：' + '、'.join(reasons)

CLASS = {s['id']: classify(s) for s in SIGNALS}

def conf_of(s):
    """TR-001 可信度评级：双占比达标=高；达失真线内=中；超失真线=低。"""
    br, mr = ratios(s)
    if br <= 10 and mr <= 15: return '高'
    if br <= 25 and mr <= 35: return '中'
    return '低'

# ============ 汇总打印（供 spec/golden 引用） ============
cnt = Counter(v[0] for v in CLASS.values())
print('=== 分类 ===', dict(cnt), '合计', sum(cnt.values()))
print('=== 平台 ===', Counter(s['plat'].split('+')[0] for s in SIGNALS))
print('=== 生命周期 ===', Counter(s['life'] for s in SIGNALS))
print('=== 适配度 ===', Counter(FIT[s['cat']] for s in SIGNALS))
print('=== 可持续性 ===', Counter(s['sus'] for s in SIGNALS))
print('=== 有效量区间 ===', min(eff_of(s) for s in SIGNALS), '-', max(eff_of(s) for s in SIGNALS))
for s in SIGNALS:
    t, r, why = CLASS[s['id']]
    print(f"  {s['id']} {s['plat']:<10} {s['topic'][:22]:<24} 有效{eff_of(s):>6} {t}({r}) {why[:60]}")

# ============ 写附件 ============
def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

# ---- 附件01 四源趋势信号监测数据 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '四源趋势信号监测'
data = [[s['id'], s['plat'], s['topic'], s['cat'], s['desc'], s['raw'], s['growth'],
         s['pos'], s['neu'], s['neg'], s['peak'], s['life'], s['sus'], s['cross'],
         s['risk'], s['sku']] for s in SIGNALS]
sheet(ws, ['信号ID', '主要平台', '话题/关键词', '类目标签', '话题描述', '14天原始提及量',
           '环比增长率(%)', '正面情绪占比(%)', '中性情绪占比(%)', '负面情绪占比(%)',
           '峰值日期', '生命周期阶段', '可持续性', '覆盖平台数', '风险标记', '关联SKU建议'],
      data, [9, 13, 24, 11, 40, 13, 12, 11, 11, 11, 11, 11, 11, 10, 10, 18],
      f'棉朵BloomBaby · 内容选题与排期工作流 · 附件01 四源趋势信号监测数据（监测窗口{MON_WIN}，基准日{SCAN_DATE}，共36条）',
      notes=['口径说明：①本表为四平台舆情监测工具导出的原始信号，仅覆盖小红书/抖音/视频号/公众号四源；②14天原始提及量=该话题近14天全平台提及次数（未清洗）；③环比增长率=(近7天提及量-前7天提及量)/前7天提及量；④情绪占比=正面/中性/负面情绪提及占总提及比例；⑤峰值日期=该话题提及量最高的一天；⑥生命周期阶段=监测工具对话题所处生命周期的标注（萌芽/上升/高峰/衰退）；⑦可持续性=监测工具对话题存续属性的标注（长青话题=搜索/讨论型长青，阶段性热点=节点型热点，一次性事件=突发事件型）；⑧覆盖平台数=该话题出现的平台数；⑨风险标记=监测工具对话题内容风险的初判（无/医疗宣称/竞品诋毁/绝对化用语），最终判定以附件04风险词表复核为准；⑩类目标签为监测工具初判，品牌适配度须按附件04矩阵复核；⑪有效提及量与占比须按附件02核查底表复算。'])
wb.save(os.path.join(ATT, '附件01_四源趋势信号监测数据.xlsx'))

# ---- 附件02 信号有效性核查底表 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '信号有效性核查'
data = []
for s in SIGNALS:
    br, mr = ratios(s)
    data.append([s['id'], s['topic'], s['raw'], s['brush'], s['mkt'], eff_of(s),
                 round(br, 1), round(mr, 1), conf_of(s),
                 '通过' if CLASS[s['id']][0] != '不采用' or CLASS[s['id']][1] != 'TR-001' else '不通过'])
sheet(ws, ['信号ID', '话题/关键词', '原始提及量', '疑似刷量提及量', '营销号贡献提及量',
           '有效提及量', '刷量占比(%)', '营销号占比(%)', '信号可信度', '有效性核查结论'],
      data, [9, 26, 12, 14, 16, 12, 11, 13, 10, 13],
      f'棉朵BloomBaby · 附件02 信号有效性核查底表（监测窗口{MON_WIN}，基准日{SCAN_DATE}，共36条）',
      notes=['口径说明：①有效提及量=原始提及量-疑似刷量提及量-营销号贡献提及量（刷量剔除+营销号过滤后的净信号量）；②刷量占比=疑似刷量提及量/原始提及量；③营销号占比=营销号贡献提及量/原始提及量；④信号可信度：刷量≤10%且营销号≤15%判高，刷量≤25%且营销号≤35%判中，超失真线判低；⑤有效性核查结论按TR-001判定：有效提及量≥3000且刷量占比≤25%且营销号占比≤35%为通过，否则不通过（信号不足/信号失真）。'])
wb.save(os.path.join(ATT, '附件02_信号有效性核查底表.xlsx'))

# ---- 附件03 趋势识别规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '趋势识别规则'
rules = [
    ['TR-001', '信号有效性核查', '有效提及量=原始提及量-疑似刷量提及量-营销号贡献提及量（附件02）；通过条件：有效提及量≥3,000 且 刷量占比≤25% 且 营销号占比≤35%。任一不满足判定为"不采用"（信号不足/信号失真），不再进入后续分类'],
    ['TR-002', '品牌适配度核查', '类目标签经附件04适配矩阵映射为高/中/低/无；适配度=无判定为"不采用"（与0-6岁婴幼儿/孕产育儿无关）'],
    ['TR-003', '风险话题核查', '①风险标记∈{医疗宣称,竞品诋毁}判定为"不采用"（合规红线）；②负面情绪占比>40%判定为"不采用"（负面舆情）；③风险标记=绝对化用语不直接否决，借势发布须改写'],
    ['TR-004', '生命周期与窗口校验', '生命周期阶段=衰退判定为"观察"（热度已退）；峰值日期有效区间=2026-03-02~2026-05-24（内容窗口前14天~后14天），长青话题放宽至2026-06-09；峰值日期超出有效区间判定为"观察"'],
    ['TR-005', '主推条件', '全部满足方可判定"主推"：①有效提及量≥12,000；②环比增长率≥35%；③生命周期阶段∈{上升,高峰}；④峰值日期∈有效区间；⑤品牌适配度=高；⑥负面情绪占比≤15%；⑦风险标记=无；⑧覆盖平台数≥2；⑨可持续性≠一次性事件'],
    ['TR-006', '借势条件', '通过TR-001~004，且品牌适配度∈{高,中}、负面情绪占比≤40%、（萌芽阶段另须有效提及量≥8,000），未达TR-005主推全部条件的判定"借势"；一次性事件最高借势不得主推；负面15%~40%借势须做正向引导；绝对化用语借势须改写'],
    ['TR-007', '观察判定', '通过TR-001~003但未满足借势条件的有效信号判定为"观察"：适配度低、萌芽量级不足（有效提及量<8,000）、负面偏高待观察等，保留监测并注明复评触发条件'],
    ['TR-008', '分类汇总口径', '输出四档计数：主推/借势/观察/不采用，全部计数以36条信号为分母并标注占比；逐条判定须给出命中规则编号与理由'],
    ['TR-009', '交付物结构', '《2026年春季常规期四源趋势话题识别报告》须含：识别结论总览、逐信号判定明细、主推与借势清单、观察与不采用清单、生命周期与平台分布、口径与规则说明六部分'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 18, 110],
      f'棉朵BloomBaby · 内容选题与排期工作流 · 附件03 趋势识别规则（TR-001~009，{SCAN_DATE}版）',
      notes=['口径说明：①判定顺序=TR-001有效性→TR-002适配度→TR-003风险→TR-004生命周期窗口→TR-005主推→TR-006借势→TR-007观察；②借势是最常见档位，条件组合多须逐条核验；③不采用是否决档，漏判会让无关/风险话题进入排期；④本规则为趋势识别唯一判定依据。'])
wb.save(os.path.join(ATT, '附件03_趋势识别规则.xlsx'))

# ---- 附件04 品牌话题适配矩阵与风险词表 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品牌话题适配矩阵'
ANGLE = {
    '纸尿裤湿巾': '选码攻略/囤货组合/成分解析', '奶粉辅食': '配料表横评/冲泡教程/品牌对比',
    '喂养辅食': '辅食食谱/辅食机测评/喂养场景', '洗护护肤': '成分党横评/红屁护理/温和清洁',
    '婴儿车出行': '选购指南/折叠实测/出行场景', '玩具早教': '早教玩法/安全标准/避坑指南',
    '孕产准妈妈': '待产清单/营养补充/孕期护理', '母婴好物合集': '好物合集/节日送礼/直播切片',
    '家居寝具': '睡袋床品/收纳/安全认证', '亲子手工': 'DIY教程/亲子活动',
    '健康监测': '睡眠训练/抚触/过敏护理（须科普化改写）', '儿童美食': '辅食食谱/儿童餐食',
    '亲子运动': '亲子运动/户外踏青', '读书绘本': '分龄书单/共读方法',
    '节日送礼': '节日礼物清单/送礼场景', '家庭收纳': '收纳分区/空间改造',
    '成人穿搭': '亲子装延伸（弱相关）', '美食探店': '亲子餐饮延伸（弱相关）',
    '节日装饰': '节日布置延伸（弱相关）', '职场育儿': '时间管理延伸（弱相关）',
    '宠物用品': '—', '数码科技': '—', '美妆': '—', '钓鱼户外': '—',
    '汽车': '—', '情感': '—',
}
data = [[c, FIT[c], SKU_MAP[c], ANGLE[c],
         '可进入借势/主推候选' if FIT[c] == '高' else
         ('可借势，内容须绑定母婴场景' if FIT[c] == '中' else
          ('最高观察，须找到母婴关联角度' if FIT[c] == '低' else '不采用，不进入内容排期'))]
        for c in FIT]
sheet(ws, ['类目标签', '品牌适配度', '关联SKU族', '品牌内容角度', '适配说明'], data,
      [13, 10, 22, 34, 34],
      '棉朵BloomBaby · 内容选题与排期工作流 · 附件04 品牌话题适配矩阵（2026-03版）',
      notes=['说明：①本表为类目标签→品牌适配度的权威映射，高8类/中8类/低4类/无6类共26类；②监测工具类目标签与矩阵不一致时以矩阵为准；③适配度=无表示与0-6岁母婴/孕产育儿无关；④健康监测类话题内容化时须规避医疗宣称，改写为科普/护理角度。'])
ws2 = wb.create_sheet('风险词与禁用话题')
risk_rows = [
    ['医疗功效宣称', '治疗/治愈/预防疾病/杀菌消炎/排毒/适用湿疹肌/神效', '硬红线：命中即不采用，不得进入内容排期；涉及医疗暗示的趋势话题最高借势并改写为科普角度'],
    ['竞品贬损', '点名或暗示竞品更差/避雷XX牌/XX不行/智商税', '硬红线：命中即不采用，内容不得使用'],
    ['负面舆情', '负面情绪占比>40%', '不采用：舆情风险过高，不得用于营销内容'],
    ['负面舆情（中）', '负面情绪占比15%~40%', '最高借势：借势发布须做正向引导，严禁蹭负面流量'],
    ['绝对化用语', '最/第一/100%/永不/任何/所有/best/guaranteed', '借势发布须改写，不得原样使用，无豁免'],
    ['信号失真', '刷量占比>25%或营销号占比>35%', '不采用：信号失真，剔除刷量与营销号贡献后量级不足'],
    ['安全事故事件', '产品召回、质量事故、安全争议集中投诉', '不采用：负面占比高时禁止蹭安全事故流量'],
]
sheet(ws2, ['风险类型', '具体表述/事件', '处理要求'], risk_rows, [14, 50, 80],
      '棉朵BloomBaby · 附件04 风险词与禁用话题（2026-03版）',
      notes=['说明：本表为趋势话题内容化时的风险约束，与附件02 TR-001/TR-003配合使用；具体宣称核验另见商品内容合规规则。'])
wb.save(os.path.join(ATT, '附件04_品牌话题适配矩阵与风险词表.xlsx'))

# ---- 附件05 常规期内容窗口与行业节点 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '常规期内容窗口'
nodes = [
    ['春分换季期', '2026-03-20前后', '换季过敏护理/春季穿搭/开窗通风', '窗口前缓冲期，换季类趋势可提前布局'],
    ['植树节亲子期', '2026-03-12（已过）', '亲子户外/自然教育', '节点已过，相关信号峰值须复核'],
    ['读书日亲子阅读', '2026-04-23', '绘本共读/分龄书单/阅读方法', '读书类趋势峰值须落在4月下旬'],
    ['劳动节假期', '2026-04-30~05-05', '亲子出行/假期装备/短途游', '出行类趋势须在假期前完成发布'],
    ['母亲节关怀', '2026-05-10', '妈妈礼物/感恩内容/女性关怀', '内容窗口收尾节点，礼物类趋势峰值须在5月上旬'],
    ['618种草预热', '2026-05-中下旬', '好物清单/测评种草（非大促）', '属窗口后缓冲，仅长青话题可放宽跟进'],
]
data = [[n, d, f, w] for n, d, f, w in nodes]
data.insert(0, ['常规期内容排期窗口', CONTENT_WIN, '窗口内8周为常规内容排期期', 'TR-004峰值有效区间=窗口前14天~后14天；长青话题放宽至窗口后30天（2026-06-09）'])
sheet(ws, ['日历节点/窗口', '日期范围', '趋势承接重点', '窗口说明'], data, [18, 22, 40, 52],
      f'棉朵BloomBaby · 内容选题与排期工作流 · 附件05 常规期内容窗口与行业节点（基准日{SCAN_DATE}）',
      notes=['说明：①本表为趋势话题排期的日历锚点；②常规期无大促节点，内容以品类教育/场景种草/节点借势为主；③峰值日期早于2026-03-02或晚于2026-05-24（长青至06-09）的信号判定为观察；④窗口边界信号允许个别说明差异但总数须自洽。'])
ws2 = wb.create_sheet('四源平台特性')
plat_rows = [
    ['小红书', '图文种草/搜索长尾', '选购指南/清单/成分党横评/生活场景'],
    ['抖音', '短视频/算法推荐', '实测/对比/避坑/直播切片'],
    ['视频号', '公众号联动/熟人社交', '直播切片/深度测评/社群话题'],
    ['公众号', '深度长文/订阅触达', '测评长文/科普/维权舆情/品牌公告'],
]
sheet(ws2, ['平台', '内容形态', '趋势承接适配'], plat_rows, [10, 22, 40],
      '棉朵BloomBaby · 附件05 四源平台内容形态说明',
      notes=['说明：本表供趋势分类报告输出时参考各平台内容形态差异；四源信号合并判定，平台仅作信号来源标注。'])
wb.save(os.path.join(ATT, '附件05_常规期内容窗口与行业节点.xlsx'))

# ============ deliverable 2026年春季常规期四源趋势话题识别报告 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别结论总览'
fit_c = Counter(FIT[s['cat']] for s in SIGNALS)
life_c = Counter(s['life'] for s in SIGNALS)
tr001_ids = [s['id'] for s in SIGNALS if CLASS[s['id']][1] == 'TR-001']
tr001_desc = '、'.join(f"{s['id']}{CLASS[s['id']][2].split('：')[-1].split('、')[0]}" for s in SIGNALS if CLASS[s['id']][1] == 'TR-001')
d = [
    ['棉朵BloomBaby · 2026年春季常规期四源趋势话题识别报告（识别基准日2026-03-16）', '', ''],
    ['', '', ''],
    ['识别对象', '附件01四源趋势信号监测数据36条（小红书/抖音/视频号/公众号）', ''],
    ['监测窗口', f'{MON_WIN}；内容排期窗口{CONTENT_WIN}', ''],
    ['判定规则', '附件03 TR-001~009；有效性底表附件02；适配矩阵与风险词表附件04；窗口节点附件05', ''],
    ['', '', ''],
    ['分类结论', '数量', '占比（分母=36条信号）'],
]
for tier in ('主推', '借势', '观察', '不采用'):
    d.append([tier, cnt[tier], f'{cnt[tier]}/36={cnt[tier]/36*100:.1f}%'])
d.append(['合计', 36, '100.0%'])
d += [
    ['', '', ''],
    ['生命周期分布', f"萌芽{life_c['萌芽']}/上升{life_c['上升']}/高峰{life_c['高峰']}/衰退{life_c['衰退']}", ''],
    ['适配度分布', f"高{fit_c['高']}/中{fit_c['中']}/低{fit_c['低']}/无{fit_c['无']}（按附件04矩阵映射）", ''],
    ['信号有效性', f'TR-001不通过{len(tr001_ids)}条：{tr001_desc}', ''],
    ['', '', ''],
    ['口径说明', '①分类四档=主推/借势/观察/不采用；②判定顺序TR-001→TR-002→TR-003→TR-004→TR-005→TR-006→TR-007；③占比分母=36条信号；④有效提及量=原始-疑似刷量-营销号贡献（附件02）。', ''],
]
r = 1
ws.cell(r, 1, d[0][0]).font = openpyxl.styles.Font(bold=True, size=12); r += 1
for row in d[2:]:
    for j, v in enumerate(row, 1):
        if v is not None: ws.cell(r, j, v)
    r += 1
autowidth(ws, [16, 80, 8]); wrap_all(ws)

ws2 = wb.create_sheet('逐信号判定明细')
det = []
for s in SIGNALS:
    t, rule, why = CLASS[s['id']]
    det.append([s['id'], s['plat'], s['topic'], s['cat'], FIT[s['cat']],
                s['raw'], eff_of(s), s['growth'], s['pos'], s['neu'], s['neg'],
                s['peak'], s['life'], s['sus'], s['cross'], s['risk'], t, rule, why])
sheet(ws2, ['信号ID', '主要平台', '话题/关键词', '类目标签', '适配度', '原始提及量', '有效提及量',
            '环比增长率(%)', '正面%', '中性%', '负面%', '峰值日期', '生命周期', '可持续性',
            '覆盖平台数', '风险标记', '分类结论', '命中规则', '判定理由'],
      det, [9, 13, 24, 11, 8, 11, 11, 11, 7, 7, 7, 11, 10, 11, 10, 10, 9, 9, 60],
      f'棉朵BloomBaby · 逐信号判定明细（36条，基准日{SCAN_DATE}）',
      notes=['口径说明：①分类四档=主推/借势/观察/不采用；②判定顺序TR-001→TR-002→TR-003→TR-004→TR-005→TR-006→TR-007；③有效提及量由附件02复算；④负面占比>15%的借势信号须正向引导，含绝对化用语的借势信号须改写。'])

ws3 = wb.create_sheet('主推与借势清单')
adv = []
for s in SIGNALS:
    t, rule, why = CLASS[s['id']]
    if t in ('主推', '借势'):
        advice = ('优先排期，常规期内完成内容储备' if t == '主推' else
                  ('一次性事件须在峰值前发布' if s['sus'] == '一次性事件' else
                   '随节点择机借势，避免蹭负面'))
        adv.append([s['id'], s['plat'], s['topic'], FIT[s['cat']], s['sku'], s['peak'], t, advice])
sheet(ws3, ['信号ID', '主要平台', '话题/关键词', '适配度', '关联SKU建议', '峰值日期', '分类', '内容化建议'],
      adv, [9, 13, 26, 8, 20, 11, 8, 34],
      f'棉朵BloomBaby · 主推与借势话题清单（主推{cnt["主推"]}条+借势{cnt["借势"]}条，基准日{SCAN_DATE}）',
      notes=['说明：主推话题进入常规期排期池优先制作；借势话题按节点日历择机发布；负面15%~40%或含绝对化用语的借势信号须正向引导/改写。'])

ws4 = wb.create_sheet('观察与不采用清单')
obs = []
for s in SIGNALS:
    t, rule, why = CLASS[s['id']]
    if t in ('观察', '不采用'):
        act = ('持续监测，窗口匹配或热度回升时重新评估' if t == '观察' else '归档，不进入本轮内容排期')
        obs.append([s['id'], s['plat'], s['topic'], t, why, act])
sheet(ws4, ['信号ID', '话题/关键词', '主要平台', '分类', '判定理由', '后续动作'],
      obs, [9, 26, 13, 8, 66, 34],
      f'棉朵BloomBaby · 观察与不采用清单（观察{cnt["观察"]}条+不采用{cnt["不采用"]}条，基准日{SCAN_DATE}）',
      notes=['说明：观察信号保留监测，窗口匹配或热度回升时重新评估；不采用信号归档备查。'])

ws5 = wb.create_sheet('生命周期与平台分布')
life_rows = []
for lv in ('萌芽', '上升', '高峰', '衰退'):
    sub = [s for s in SIGNALS if s['life'] == lv]
    c = Counter(CLASS[s['id']][0] for s in sub)
    life_rows.append([lv, len(sub), c['主推'], c['借势'], c['观察'], c['不采用'],
                      '、'.join(s['id'] for s in sub)])
sheet(ws5, ['生命周期阶段', '信号数', '主推', '借势', '观察', '不采用', '信号ID'],
      life_rows, [12, 9, 8, 8, 8, 8, 60],
      f'棉朵BloomBaby · 生命周期阶段×分类分布（基准日{SCAN_DATE}）',
      notes=['口径说明：①生命周期阶段为监测工具标注（附件01）；②主推限上升/高峰阶段（TR-005③）；③衰退阶段最高观察（TR-004）；④萌芽阶段借势须有效提及量≥8000（TR-006）。'])
plat_rows = []
for p in ('小红书', '抖音', '视频号', '公众号'):
    sub = [s for s in SIGNALS if p in s['plat'].split('+')]
    c = Counter(CLASS[s['id']][0] for s in sub)
    plat_rows.append([p, len(sub), c['主推'], c['借势'], c['观察'], c['不采用'],
                      '、'.join(s['id'] for s in sub)])
ws6 = wb.create_sheet('平台分布')
sheet(ws6, ['平台', '涉及信号数', '主推', '借势', '观察', '不采用', '信号ID'], plat_rows,
      [10, 12, 8, 8, 8, 8, 60],
      f'棉朵BloomBaby · 四源平台×分类分布（基准日{SCAN_DATE}）',
      notes=['口径说明：①涉及信号数=该平台出现在主要平台字段中的信号数（跨平台信号计入每个相关平台）；②四源信号合并判定，平台仅作信号来源标注。'])

ws7 = wb.create_sheet('口径与规则说明')
cal = [
    ['识别基准日', SCAN_DATE],
    ['监测窗口', MON_WIN],
    ['内容排期窗口', CONTENT_WIN],
    ['峰值有效区间', f'{PEAK_LO}~{PEAK_HI}（长青话题放宽至{PEAK_HI_LONG}）'],
    ['识别对象', '附件01全部36条趋势信号（小红书/抖音/视频号/公众号四源）'],
    ['判定规则', '附件03 TR-001~009；有效性底表附件02；适配矩阵与风险词表附件04；窗口节点附件05'],
    ['判定顺序', 'TR-001有效性→TR-002适配度→TR-003风险→TR-004生命周期窗口→TR-005主推→TR-006借势→TR-007观察'],
    ['有效信号', '有效提及量≥3,000且刷量占比≤25%且营销号占比≤35%（TR-001）'],
    ['主推条件', '有效量≥12,000+增长≥35%+生命周期上升/高峰+峰值在有效区间+适配度高+负面≤15%+风险标记无+覆盖≥2平台+非一次性事件（TR-005）'],
    ['借势条件', '有效+适配≥中+生命周期萌芽/上升/高峰+峰值在有效区间+负面≤40%（萌芽另须有效量≥8,000）（TR-006）'],
    ['一次性事件', '不得主推，最高借势（TR-005⑨/TR-006）'],
    ['负面约束', '负面>40%不采用；15%~40%借势须正向引导（TR-003/TR-006）'],
    ['风险约束', '医疗宣称/竞品诋毁命中即不采用；绝对化用语借势须改写（TR-003）'],
    ['复算方式', '全部分类可由附件01信号数据+附件02有效性底表+附件03规则+附件04矩阵+附件05窗口独立复算'],
]
sheet(ws7, ['项目', '内容'], cal, [16, 100],
      f'棉朵BloomBaby · 口径与规则说明（基准日{SCAN_DATE}）')
wb.save(os.path.join(DEL, '2026年春季常规期四源趋势话题识别报告.xlsx'))

# ============ stats.json ============
stats = dict(
    scan_date=SCAN_DATE, monitor_window=MON_WIN, content_window=CONTENT_WIN,
    peak_window=f'{PEAK_LO}~{PEAK_HI}', peak_window_long=PEAK_HI_LONG,
    signals=len(SIGNALS), platforms=['小红书', '抖音', '视频号', '公众号'],
    tier_counts=dict(cnt),
    tier_pct={k: f'{v}/36={v/36*100:.1f}%' for k, v in cnt.items()},
    lifecycle=dict(Counter(s['life'] for s in SIGNALS)),
    sustainability=dict(Counter(s['sus'] for s in SIGNALS)),
    fit=dict(Counter(FIT[s['cat']] for s in SIGNALS)),
    risk_flags=dict(Counter(s['risk'] for s in SIGNALS if s['risk'] != '无')),
    tr001_fail=[s['id'] for s in SIGNALS if CLASS[s['id']][1] == 'TR-001'],
    tr001_fail_detail={s['id']: CLASS[s['id']][2] for s in SIGNALS if CLASS[s['id']][1] == 'TR-001'},
    main=[s['id'] for s in SIGNALS if CLASS[s['id']][0] == '主推'],
    leverage=[s['id'] for s in SIGNALS if CLASS[s['id']][0] == '借势'],
    observe=[s['id'] for s in SIGNALS if CLASS[s['id']][0] == '观察'],
    reject=[s['id'] for s in SIGNALS if CLASS[s['id']][0] == '不采用'],
    reject_by_rule={r: [s['id'] for s in SIGNALS if CLASS[s['id']][1] == r] for r in ('TR-001', 'TR-002', 'TR-003')},
    edge_cases={
        'T-21': '一次性事件强信号（有效14300/增长66%/高峰/适配高/双平台）被TR-005⑨拦截→借势',
        'T-30': '负面25%借势须正向引导',
        'T-13': '绝对化用语借势须改写',
        'T-31': '绝对化用语+单平台借势须改写',
        'T-35': '有效量3300达标但营销号占比43%>35%→TR-001失真不采用',
        'T-34': '有效量2700<3000且刷量占比28.6%>25%→TR-001双因不采用',
        'T-17': '长青话题峰值2026-06-15>放宽窗06-09→TR-004观察',
        'T-23': '衰退+峰值2026-02-26<03-02已过峰→TR-004观察',
        'T-06': '萌芽有效量6500<8000→TR-007观察',
    },
    effective_range=[min(eff_of(s) for s in SIGNALS), max(eff_of(s) for s in SIGNALS)],
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
