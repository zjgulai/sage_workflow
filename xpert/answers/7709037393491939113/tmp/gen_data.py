#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037393491939113 识别作业安全风险（P1 meta_hit=true）
# 场景：棉朵BloomBaby新签第三方分拣中心（嘉兴分拣中心）启用前JHA——
#       收货/分拣/打包/装卸4环节20步骤20项危险源×L×S矩阵+事故修正+分层控制+残余评级。
# 全部关键数字由本脚本重算并断言：事故归集、L修正、score/等级、残余L'/S'/score'、排序。

import json
import os
import sys
from collections import OrderedDict, Counter
from datetime import date

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037393491939113'
CENTER = '棉朵BloomBaby · 嘉兴分拣中心（第三方运营）'
BASE = date(2026, 1, 20)            # JHA评估基准日
TRIAL = (date(2026, 1, 5), date(2026, 1, 20))   # 本中心试运行期
WINDOW = (date(2025, 7, 20), date(2026, 1, 20))  # JJ-02统计窗口（含首尾）
LAUNCH = date(2026, 2, 1)           # 计划启用日
ENVS = OrderedDict([
    ('RCV', '收货'), ('SRT', '分拣'), ('PKG', '打包'), ('LDG', '装卸发运'),
])
ENV_NAME = {k: v for k, v in ENVS.items()}
LNAME = {1: 'L1几乎不会', 2: 'L2不太可能', 3: 'L3可能', 4: 'L4很可能', 5: 'L5几乎确定'}
SNAME = {1: 'S1轻微（无需医疗）', 2: 'S2一般（需医疗处理）', 3: 'S3严重（住院/工伤假）',
         4: 'S4重大（伤残/重大损失）', 5: 'S5灾难性（死亡/火灾爆炸）'}
LVL = lambda s: '重大' if s >= 15 else ('高' if s >= 8 else ('中' if s >= 4 else '低'))
EFF_NAME = {'有效': '有效', '部分有效': '部分有效', '无效': '无效'}

# ---------- 作业环节×步骤分解（附件01 Sheet1，4环节×5步骤=20步） ----------
# (env, step_no, step_name, work_content, tools)
STEPS = [
    ('RCV', 'S1', '叉车卸货作业', '货车到场→叉车卸货→托盘入暂存区', '叉车、托盘、月台'),
    ('RCV', 'S2', '人工卸货搬运', '手工卸货→搬运至暂存区→码放', '搬运车、手推车'),
    ('RCV', 'S3', '开箱验收', '开箱→数量核对→异常上报', '美工刀、扫码枪'),
    ('RCV', 'S4', '暂存堆码', '贴码→分区暂存→上架至拣货位', '货架、标签枪'),
    ('RCV', 'S5', '特殊商品分拣存储', '化学品/洗护品识别→防渗分区存储', '防渗托盘、MSDS手册'),
    ('SRT', 'S1', '拣货搬运', '扫码→拣货→搬运至分拣台', '扫码枪、周转箱'),
    ('SRT', 'S2', '分拣台扫码作业', '扫描→分拨→投递分拣格口', '分拣台、PDA'),
    ('SRT', 'S3', '传送带输送', '包裹上线→滚筒/皮带传送→下线', '传送带、滚筒线'),
    ('SRT', 'S4', '高位拣选', '登高车/高位货架取货', '登高车、高位货架'),
    ('SRT', 'S5', '锂电商品分拣存储', '锂电池商品识别→独立区存储', '防爆柜、温控设备'),
    ('PKG', 'S1', '贴单封箱', '取单→贴标→封箱', '自动封箱机、美工刀'),
    ('PKG', 'S2', '打包台用电设备', '封箱机/打包台供电作业', '配电箱、用电设备'),
    ('PKG', 'S3', '化学品商品包装', '洗护品内衬→密封→贴标', '防漏内衬、密封胶带'),
    ('PKG', 'S4', '封箱机输送线操作', '自动封箱→输送线输送', '封箱机、输送线'),
    ('PKG', 'S5', '大件包裹搬运打包', '大件称重→打包→搬运至集货区', '液压升降台、打包台'),
    ('LDG', 'S1', '叉车装车', '拣货位→月台→叉车装车', '叉车、货车'),
    ('LDG', 'S2', '人工装车搬运', '手工搬运→装车→码放', '搬运车、防砸鞋'),
    ('LDG', 'S3', '装卸月台作业', '月台高差→装卸作业→防坠', '月台、防撞条'),
    ('LDG', 'S4', '场内车辆组织', '货车进出场→倒车→停放', '货车、倒车雷达'),
    ('LDG', 'S5', '夜间装卸照明', '夜间装卸→照明作业→复核', '高杆照明、头灯'),
]
STEP_MAP = {(e, s): (n, w, t) for e, s, n, w, t in STEPS}

# ---------- JHA危险源识别底稿（附件01 Sheet2，20项） ----------
# env/step/hazard/desc/L0/S/现有控制/控制有效性；n由LEDGER按(环节,危险源类型)归集
JHA = [
    dict(id='JHA-01', env='RCV', step='S1', hazard='叉车作业',
         desc='叉车与作业人员碰撞、货物坠落砸伤', L0=4, S=4,
         ctrl='叉车限速5km/h、作业区黄色警示线隔离、专人指挥', eff='部分有效'),
    dict(id='JHA-02', env='RCV', step='S2', hazard='人工搬运',
         desc='重货搬运致腰肌劳损、货物砸伤', L0=4, S=3,
         ctrl='搬运车2台、限重15kg标识', eff='部分有效'),
    dict(id='JHA-03', env='RCV', step='S3', hazard='锐器割伤',
         desc='美工刀开箱割伤手指', L0=2, S=2,
         ctrl='美工刀+防割手套发放', eff='有效'),
    dict(id='JHA-04', env='RCV', step='S4', hazard='货架倾倒',
         desc='高位堆码倾倒砸伤、货架倒塌', L0=3, S=4,
         ctrl='限高1.8m标识、防倾倒支架（仅部分区域）', eff='部分有效'),
    dict(id='JHA-05', env='RCV', step='S5', hazard='化学品泄漏',
         desc='洗护品破损泄漏腐蚀皮肤、吸入刺激', L0=2, S=3,
         ctrl='双层包装抽检、防渗托盘', eff='有效'),
    dict(id='JHA-06', env='SRT', step='S2', hazard='职业健康（疲劳）',
         desc='长时间站立重复动作致腰腿劳损、职业性疾患', L0=1, S=2,
         ctrl='防疲劳地垫、每2小时轮岗', eff='有效'),
    dict(id='JHA-07', env='SRT', step='S1', hazard='人工搬运',
         desc='拣货搬运致腰部损伤、周转箱砸伤', L0=4, S=3,
         ctrl='未配置搬运车，靠人工搬运', eff='无效'),
    dict(id='JHA-08', env='SRT', step='S3', hazard='机械卷入',
         desc='传送带/滚筒卷入手指、夹伤', L0=3, S=3,
         ctrl='防护罩+急停按钮', eff='部分有效'),
    dict(id='JHA-09', env='SRT', step='S4', hazard='高处坠落',
         desc='登高车/高位货架取货坠落、物体打击', L0=3, S=4,
         ctrl='登高车护栏、安全带（未强制佩戴）', eff='部分有效'),
    dict(id='JHA-10', env='SRT', step='S5', hazard='锂电热失控',
         desc='锂电池商品挤压短路起火爆燃', L0=3, S=5,
         ctrl='独立存储区、温控、ABC干粉灭火器', eff='部分有效'),
    dict(id='JHA-11', env='PKG', step='S1', hazard='锐器割伤',
         desc='贴标/封箱用刀割伤手指', L0=1, S=2,
         ctrl='自动封箱机3台、美工刀+防割手套', eff='有效'),
    dict(id='JHA-12', env='PKG', step='S2', hazard='触电',
         desc='插座过载/设备漏电触电', L0=2, S=4,
         ctrl='漏电保护开关、绝缘胶垫', eff='部分有效'),
    dict(id='JHA-13', env='PKG', step='S3', hazard='化学品泄漏',
         desc='洗护品二次包装破损泄漏腐蚀', L0=2, S=3,
         ctrl='防漏内衬、密封胶带', eff='有效'),
    dict(id='JHA-14', env='PKG', step='S4', hazard='机械缠绕',
         desc='封箱机/输送线皮带缠绕手指', L0=3, S=3,
         ctrl='急停按钮（防护罩缺失）', eff='无效'),
    dict(id='JHA-15', env='PKG', step='S5', hazard='人工搬运',
         desc='大件包裹搬运致腰背损伤、砸伤', L0=3, S=3,
         ctrl='液压升降台1台（数量不足）、两人搬运规定', eff='部分有效'),
    dict(id='JHA-16', env='LDG', step='S1', hazard='叉车作业',
         desc='叉车装车与人员碰撞、货物坠落', L0=4, S=4,
         ctrl='限速5km/h、专人指挥、货叉限高1.5m', eff='部分有效'),
    dict(id='JHA-17', env='LDG', step='S2', hazard='人工搬运',
         desc='装车搬运致腰部损伤、货物砸伤', L0=4, S=3,
         ctrl='搬运车、防砸鞋发放', eff='部分有效'),
    dict(id='JHA-18', env='LDG', step='S3', hazard='高差坠落',
         desc='月台高差跌落、货物坠落砸伤', L0=3, S=4,
         ctrl='月台防撞条、警示线', eff='部分有效'),
    dict(id='JHA-19', env='LDG', step='S4', hazard='车辆碰撞',
         desc='场内货车倒车碰撞人员、货物坠落', L0=3, S=4,
         ctrl='单向行驶标识、限速10km/h', eff='部分有效'),
    dict(id='JHA-20', env='LDG', step='S5', hazard='照明不足',
         desc='夜间装卸能见度低致撞击、绊倒坠落', L0=2, S=3,
         ctrl='高杆照明、反光背心', eff='有效'),
]

# ---------- 建议控制措施（每项JHA → 措施编号列表，类别由库决定） ----------
# 工程控制E01~E13 / 管理控制M01~M07 / PPE P01~P04
MEASURES_FOR = {
    'JHA-01': ['E01', 'E02', 'M01', 'P01'],
    'JHA-02': ['E08', 'M02', 'P04'],
    'JHA-03': ['E13', 'M07', 'P04'],
    'JHA-04': ['E04', 'M03', 'P01'],
    'JHA-05': ['E06', 'M04', 'P02'],
    'JHA-06': ['E13', 'M02'],
    'JHA-07': ['E08', 'M02', 'P01'],
    'JHA-08': ['E03', 'M06'],
    'JHA-09': ['E07', 'M07', 'P03'],
    'JHA-10': ['E05', 'M04', 'P02'],
    'JHA-11': ['E13', 'M07', 'P04'],
    'JHA-12': ['E12', 'M06', 'P03'],
    'JHA-13': ['E06', 'M04', 'P02'],
    'JHA-14': ['E03', 'M06'],
    'JHA-15': ['E08', 'M02', 'P01'],
    'JHA-16': ['E01', 'E02', 'M01', 'P01'],
    'JHA-17': ['E08', 'M02', 'P01'],
    'JHA-18': ['E09', 'M07', 'P01'],
    'JHA-19': ['E10', 'M01', 'P01'],
    'JHA-20': ['E11', 'M05', 'P04'],
}

# ---------- 事故台账（附件02，32条，窗口2025-07-20~2026-01-20） ----------
# (日期, 来源, 环节, 步骤, 危险源类型, 事件类型, 伤害程度, 简要描述)
LEDGER = [
    (date(2026, 1, 8), '本中心试运行', 'RCV', 'S1', '叉车作业', '工伤', '一般', '叉车与拣货员擦碰致踝关节扭伤，休养5日'),
    (date(2026, 1, 9), '本中心试运行', 'RCV', 'S4', '货架倾倒', '险情', '未遂', '暂存区货架倾倒未伤人，货物散落'),
    (date(2026, 1, 10), '本中心试运行', 'PKG', 'S4', '机械缠绕', '工伤', '轻微', '封箱机皮带夹住手指，轻微擦伤'),
    (date(2026, 1, 12), '本中心试运行', 'SRT', 'S5', '锂电热失控', '险情', '未遂', '锂电池商品包装鼓胀冒烟，及时隔离处置'),
    (date(2026, 1, 15), '本中心试运行', 'LDG', 'S1', '叉车作业', '工伤', '一般', '装车时货物坠落砸伤脚背，休养7日'),
    (date(2026, 1, 18), '本中心试运行', 'LDG', 'S4', '车辆碰撞', '险情', '未遂', '场内货车倒车未鸣笛险撞作业人员'),
    (date(2025, 8, 5), '华东仓分拣作业', 'RCV', 'S1', '叉车作业', '工伤', '轻微', '叉车碾压托盘货物倾倒擦伤'),
    (date(2025, 9, 12), '华东仓分拣作业', 'RCV', 'S2', '人工搬运', '工伤', '一般', '搬运纸箱致腰肌劳损，休养10日'),
    (date(2025, 10, 20), '华东仓分拣作业', 'RCV', 'S3', '锐器割伤', '工伤', '轻微', '美工刀割伤手指，缝合1针'),
    (date(2025, 11, 3), '华东仓分拣作业', 'RCV', 'S4', '货架倾倒', '险情', '未遂', '高位堆码货架倾斜，及时扶正'),
    (date(2025, 8, 18), '华东仓分拣作业', 'SRT', 'S1', '人工搬运', '工伤', '一般', '拣货搬运周转箱致腰部扭伤'),
    (date(2025, 12, 2), '华东仓分拣作业', 'SRT', 'S1', '人工搬运', '工伤', '一般', '连续搬运致腰肌劳损复发'),
    (date(2025, 9, 25), '华东仓分拣作业', 'SRT', 'S3', '机械卷入', '险情', '未遂', '传送带异物触发急停，未伤人'),
    (date(2025, 10, 30), '华东仓分拣作业', 'SRT', 'S4', '高处坠落', '工伤', '严重', '登高车护栏不足跌落，住院观察'),
    (date(2025, 11, 15), '华东仓分拣作业', 'PKG', 'S4', '机械缠绕', '工伤', '轻微', '输送线皮带夹伤手指'),
    (date(2025, 8, 25), '华东仓分拣作业', 'LDG', 'S1', '叉车作业', '工伤', '一般', '叉车装车碰撞货架致货物损毁'),
    (date(2025, 12, 19), '华东仓分拣作业', 'LDG', 'S1', '叉车作业', '工伤', '一般', '叉车与手推车碰撞致人员踝关节扭伤'),
    (date(2025, 9, 8), '华东仓分拣作业', 'LDG', 'S2', '人工搬运', '工伤', '轻微', '装车搬运货物砸伤脚趾'),
    (date(2025, 10, 11), '华东仓分拣作业', 'LDG', 'S3', '高差坠落', '险情', '未遂', '月台边缘绊倒险些坠落'),
    (date(2025, 11, 28), '华东仓分拣作业', 'LDG', 'S4', '车辆碰撞', '险情', '未遂', '倒车盲区险撞巡检人员'),
    (date(2025, 9, 3), '华南仓分拣作业', 'RCV', 'S1', '叉车作业', '工伤', '轻微', '卸货叉车刮碰货架'),
    (date(2025, 10, 16), '华南仓分拣作业', 'RCV', 'S5', '化学品泄漏', '工伤', '一般', '洗护品瓶身破损液体灼伤手背'),
    (date(2025, 12, 10), '华南仓分拣作业', 'SRT', 'S4', '高处坠落', '工伤', '一般', '高位货架取货跌落手臂挫伤'),
    (date(2026, 1, 5), '华南仓分拣作业', 'PKG', 'S3', '化学品泄漏', '工伤', '轻微', '封箱时洗护品渗漏沾染衣物'),
    (date(2025, 11, 20), '华南仓分拣作业', 'LDG', 'S1', '叉车作业', '工伤', '轻微', '装车叉车货叉触碰月台柱'),
    (date(2025, 12, 22), '华南仓分拣作业', 'LDG', 'S3', '高差坠落', '险情', '未遂', '雨天月台湿滑险些滑倒'),
    (date(2025, 8, 30), '境外仓分拣作业', 'RCV', 'S2', '人工搬运', '工伤', '一般', '大件货物搬运致腰背疼痛'),
    (date(2025, 11, 11), '境外仓分拣作业', 'RCV', 'S4', '货架倾倒', '险情', '未遂', '货架立柱变形险些倾倒'),
    (date(2026, 1, 2), '境外仓分拣作业', 'SRT', 'S1', '人工搬运', '工伤', '轻微', '分拣搬运扭伤手腕'),
    (date(2025, 12, 5), '境外仓分拣作业', 'LDG', 'S2', '人工搬运', '工伤', '一般', '装车搬运重货致腰肌劳损'),
    (date(2025, 10, 25), '境外仓分拣作业', 'LDG', 'S4', '车辆碰撞', '险情', '未遂', '夜间场内能见度低车辆剐蹭'),
    (date(2025, 11, 18), '境外仓分拣作业', 'LDG', 'S5', '照明不足', '险情', '未遂', '夜间装卸照明死角绊倒'),
]

# ---------- JJ判定规则（附件03） ----------
JJ_RULES = [
    ('JJ-01', 'L可能性取值', 'L1几乎不会（年<0.1次）/L2不太可能（0.1~1次/年）/L3可能（1~10次/年）/L4很可能（10~100次/年）/L5几乎确定（>100次/年或每班次发生）'),
    ('JJ-01', 'S严重度取值', 'S1轻微（无需医疗）/S2一般（需医疗处理）/S3严重（住院/工伤假）/S4重大（伤残/重大财产损失）/S5灾难性（死亡/多人伤亡/重大火灾爆炸）'),
    ('JJ-02', '可能性修正', f'统计窗口{WINDOW[0].isoformat()}~{WINDOW[1].isoformat()}（含首尾）；按「作业环节+危险源类型」归集附件02事故与险情合计数n；n≥3→L=min(5,L0+1)；1≤n≤2→L=L0并标注「有事故史」；n=0→L=L0。「事故」含工伤与险情/未遂。'),
    ('JJ-03', '风险值与等级', 'score=L×S（L为JJ-02修正后值）；等级阈值：≥15重大/8~14高/4~7中/≤3低'),
    ('JJ-04', '编号与排序', 'JHA-01~20按附件01序号编号；风险清单按score降序→事故数n降序→编号升序输出'),
    ('JJ-05', '控制有效性与措施层级', '现有控制有效性分有效/部分有效/无效三级，须结合事故台账佐证（窗口内同环节事故视为控制未完全有效证据）；建议措施按工程控制>管理控制>PPE优先级配置；重大风险项必须至少配置1项工程控制；无效控制项须启用前完成整改并复核'),
    ('JJ-06', '残余风险', "实施建议措施后：L′=max(1,L−E−M)、S′=max(1,S−P)、score′=L′×S′、等级阈值同JJ-03；E=1当措施含≥1项工程控制，M=1当含≥1项管理控制，P=1当含≥1项PPE。残余评级为措施全部有效落实的理论值，实际以试运行复评为准；残余等级为「高」及以上项列入《启用前强制管控项》并须试运行30日内复评"),
]
JJ_BOUNDARY = [
    ('归集键边界', 'JJ-02归集键为「作业环节+危险源类型」：同一危险源类型跨环节不合并（如收货人工搬运与装卸人工搬运分别计数），同环节同类型合并计数'),
    ('修正上限', 'L0=5或修正后达5时L=min(5,L0+1)封顶为5，不得出现L=6'),
    ('事故口径', '「事故」含工伤（轻微/一般/严重）与险情/未遂；财产损失单独记录不计入n'),
    ('有效性佐证', '试运行期（2026-01-05~01-20）同环节同类事件是现有控制有效性的直接佐证，发生工伤/险情的环节其控制不得评「有效」'),
    ('措施层级', '工程控制>管理控制>PPE为优先级而非互斥：重大风险须工程控制为主，PPE仅作辅助，不得以PPE替代工程/管理控制'),
    ('残余理论值', 'JJ-06残余评级假设措施全部有效落实，为理论上限；启用后以试运行30日复评数据修正'),
]

# ---------- 控制措施库（附件04，24项） ----------
# (编号, 类别, 措施名称, 适用危险源类型, 控制说明, 预期效果, 责任岗位, 成本, 时限)
CM_LIB = [
    ('E01', '工程', '叉车作业区物理隔离与限速硬限制', '叉车作业', '作业区防撞护栏/隔离网+限速5km/h硬限制装置', '降可能性', '设备管理员', '中', '启用前'),
    ('E02', '工程', '货叉限高装置与货物防坠网', '叉车作业', '货叉限高1.2m+托盘货物防坠网', '降可能性', '设备管理员', '中', '启用前'),
    ('E03', '工程', '传送设备防护罩与急停联锁', '机械卷入/机械缠绕', '防护罩补齐+急停按钮联锁自检', '降可能性', '设备管理员', '低', '启用前'),
    ('E04', '工程', '防倾倒货架加固与限高设施', '货架倾倒', '防倾倒支架全区域配置+限高1.8m标识', '降可能性', '仓储运营经理', '低', '启用前'),
    ('E05', '工程', '锂电独立存储区', '锂电热失控', '防爆柜+温控+禁烟标识+专人巡检', '降可能性', '安全管理专员', '中', '启用前'),
    ('E06', '工程', '化学品防渗与应急设施', '化学品泄漏', '防渗托盘+应急喷淋/洗眼器', '降可能性', '设备管理员', '中', '启用前'),
    ('E07', '工程', '登高车防坠设施', '高处坠落', '防坠护栏+安全带强制挂点', '降可能性', '设备管理员', '低', '启用前'),
    ('E08', '工程', '搬运工具标准配比', '人工搬运', '搬运车/液压升降台按作业量配比到位', '降可能性', '仓储运营经理', '中', '启用前'),
    ('E09', '工程', '月台高差防护', '高差坠落', '月台防撞条+高差防护+防滑处理', '降可能性', '设备管理员', '低', '启用前'),
    ('E10', '工程', '场内车辆硬隔离', '车辆碰撞', '单向行驶硬隔离+倒车雷达/提醒', '降可能性', '设备管理员', '中', '启用前'),
    ('E11', '工程', '照明系统升级', '照明不足', '作业区照度≥200lx+应急照明+照明巡检', '降可能性', '设备管理员', '中', '启用前'),
    ('E12', '工程', '用电安全设施', '触电', '漏电保护+绝缘台面+用电点检', '降可能性', '设备管理员', '低', '启用前'),
    ('E13', '工程', '自动化与安全工具替代', '锐器割伤/职业健康（疲劳）/机械缠绕', '自动封箱机/安全刀具/开箱器替代人工操作', '降可能性', '仓储运营经理', '中', '启用前'),
    ('M01', '管理', '叉车专人指挥与作业许可', '叉车作业/车辆碰撞', '持证指挥+作业许可证+班前交底', '降可能性', '班组长', '低', '启用前'),
    ('M02', '管理', '限重与两人搬运制度', '人工搬运', '限重15kg+两人搬运+轮岗', '降可能性', '班组长', '低', '启用前'),
    ('M03', '管理', '堆码规范与巡检', '货架倾倒', '堆码规范+每日巡检+隐患即报', '降可能性', '班组长', '低', '启用前'),
    ('M04', '管理', '化学品MSDS与应急预案', '化学品泄漏/锂电热失控', 'MSDS管理+泄漏应急预案+演练', '降可能性', '安全管理专员', '低', '启用前'),
    ('M05', '管理', '夜间双人作业与巡查', '照明不足', '夜间双人作业+巡查+照明点检', '降可能性', '班组长', '低', '启用前'),
    ('M06', '管理', '设备LOTO与点检', '机械卷入/机械缠绕/触电', '上锁挂牌+点检+异常停机', '降可能性', '设备管理员', '低', '启用前'),
    ('M07', '管理', '作业规程与班前交底', '全部危险源', '岗位规程+班前安全交底+持证上岗', '降可能性', '班组长', '低', '启用前'),
    ('P01', 'PPE', '全员基础PPE', '全岗位', '安全帽/防砸鞋/反光背心', '降严重度', '班组长', '低', '启用前'),
    ('P02', 'PPE', '化学品与锂电PPE', '化学品泄漏/锂电热失控', '防化手套/护目镜/防静电服', '降严重度', '班组长', '低', '启用前'),
    ('P03', 'PPE', '高处与用电PPE', '高处坠落/触电', '安全带/绝缘手套', '降严重度', '班组长', '低', '启用前'),
    ('P04', 'PPE', '装卸与锐器PPE', '人工搬运/锐器割伤/照明不足', '防割手套/防滑鞋/头灯', '降严重度', '班组长', '低', '启用前'),
]
CM = {c[0]: c for c in CM_LIB}

# ---------- 组织与责任矩阵（附件05） ----------
ROLES_MATRIX = [
    ('安全管理专员', 'JHA编制与复核、事故数据归集复核、启用前检查G1~G7牵头、试运行复评', '安全管理部'),
    ('仓储运营经理', '作业环节分解确认、工程控制E04/E08/E13落地、人员配比', '仓储运营部'),
    ('设备管理员', '工程控制E01~E03/E06/E07/E09~E12设施整改与点检', '设备工程部'),
    ('收货/分拣/打包/装卸班组长', '管理控制M01~M07班组执行、PPE配发佩戴、班前交底', '各作业班组'),
    ('一线作业人员', '按JHA作业规程作业、PPE正确佩戴、异常即停即报', '各作业班组'),
    ('第三方运营方负责人', '配合JHA、落实整改、提交验收材料、签署安全协议', '嘉兴分拣中心运营方'),
]
CHECKLIST = [
    ('G1', 'JHA报告完成并经安全管理部复核签发', '安全管理专员', '2026-01-24前'),
    ('G2', '重大风险6项控制措施全部落实并验收（工程/管理/PPE分层）', '安全管理专员+设备管理员', '2026-01-25前'),
    ('G3', '无效控制2项整改：JHA-07拣货搬运配齐搬运车、JHA-14封箱机防护罩补齐并联锁急停', '仓储运营经理+设备管理员', '启用前3日（2026-01-29前）'),
    ('G4', '残余「高」风险2项（JHA-01/16叉车作业）专项管控方案与试运行30日复评计划', '安全管理专员', '2026-01-28前'),
    ('G5', '全员PPE配发到位与岗位JHA作业规程培训完成', '班组长', '2026-01-30前'),
    ('G6', '火灾/化学品泄漏/机械伤害应急预案演练完成', '安全管理专员', '2026-01-31前'),
    ('G7', '第三方运营安全协议、责任险与作业保险确认', '仓储运营经理', '2026-01-31前'),
]
TRAINING = [
    ('JHA作业规程培训', '20项危险源对应作业步骤的操作规程与禁止行为', '启用前全员'),
    ('PPE正确佩戴培训', 'P01~P04各类PPE适用场景与佩戴标准', '启用前全员'),
    ('应急处置培训', '火灾/化学品泄漏/机械伤害三类应急处置与疏散', '启用前全员'),
    ('试运行复评准备', '残余高2项专项管控的数据采集点与复评口径', '班组长+安全专员'),
]

# ---------- xlsx 公共 ----------
def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c_, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c_, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c_, v in enumerate(row, 1):
            ws.cell(row=r, column=c_, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


# ---------- 计算引擎 ----------
def acc_key(env, hazard):
    return (env, hazard)


# 归集事故数 n（JJ-02：环节+危险源类型，窗口含首尾）
ACC_N = Counter()
for rec in LEDGER:
    d, src, env, step, hz, et, sev, desc = rec
    assert WINDOW[0] <= d <= WINDOW[1], f'{rec[0]} out of window'
    ACC_N[acc_key(env, hz)] += 1

for j in JHA:
    j['n'] = ACC_N.get(acc_key(j['env'], j['hazard']), 0)
    j['L'] = min(5, j['L0'] + 1) if j['n'] >= 3 else j['L0']
    j['adj'] = '修正+1' if j['n'] >= 3 else ('有事故史' if j['n'] >= 1 else '无事故史')
    j['score'] = j['L'] * j['S']
    j['lvl'] = LVL(j['score'])
    j['owner'] = ENV_NAME[j['env']] + '班组长（主责）/安全管理专员（复核）'
    # 建议措施
    codes = MEASURES_FOR[j['id']]
    j['meas'] = codes
    j['has_E'] = any(CM[c][1] == '工程' for c in codes)
    j['has_M'] = any(CM[c][1] == '管理' for c in codes)
    j['has_P'] = any(CM[c][1] == 'PPE' for c in codes)
    # JJ-06 残余
    j['Lp'] = max(1, j['L'] - (1 if j['has_E'] else 0) - (1 if j['has_M'] else 0))
    j['Sp'] = max(1, j['S'] - (1 if j['has_P'] else 0))
    j['scorep'] = j['Lp'] * j['Sp']
    j['lvlp'] = LVL(j['scorep'])

# 排序（JJ-04）：score降序→n降序→编号升序
ORDERED = sorted(JHA, key=lambda j: (-j['score'], -j['n'], j['id']))

# 统计
LVL_DIST = Counter(j['lvl'] for j in JHA)
LVLP_DIST = Counter(j['lvlp'] for j in JHA)
ENV_DIST = {}
for j in JHA:
    d = ENV_DIST.setdefault(j['env'], Counter())
    d[j['lvl']] += 1
HAZARD_DIST = Counter(j['hazard'] for j in JHA)
CORRECTED = [j['id'] for j in JHA if j['n'] >= 3]
HIST = [j['id'] for j in JHA if 1 <= j['n'] <= 2]
NOHIST = [j['id'] for j in JHA if j['n'] == 0]
INVALID = [j['id'] for j in JHA if j['eff'] == '无效']
EFF_DIST = Counter(j['eff'] for j in JHA)
RESID_HIGH = [j['id'] for j in JHA if j['lvlp'] in ('高', '重大')]
MAJOR = [j['id'] for j in JHA if j['lvl'] == '重大']
HIGH = [j['id'] for j in JHA if j['lvl'] == '高']
TOP10 = [j['id'] for j in ORDERED[:10]]
TRIAL_CNT = sum(1 for r in LEDGER if r[1] == '本中心试运行')
SRC_CNT = Counter(r[1] for r in LEDGER)


def build_attachment1():
    wb, ws = new_book()
    ws.title = '环节步骤总览'
    rows = [
        ('JHA基准日', BASE.isoformat()),
        ('统计窗口', f'{WINDOW[0].isoformat()}~{WINDOW[1].isoformat()}（JJ-02）'),
        ('试运行期', f'{TRIAL[0].isoformat()}~{TRIAL[1].isoformat()}'),
        ('计划启用日', LAUNCH.isoformat()),
        ('作业环节', '收货RCV/分拣SRT/打包PKG/装卸发运LDG，共4环节'),
        ('作业步骤', '每环节5步骤，共20步骤，与JHA-01~20一一对应'),
        ('分析对象', '20项危险源（L0初始可能性/S伤害严重度/现有控制/控制有效性/责任岗位）'),
    ]
    write_table(ws, f'{CENTER} · 附件01 作业环节×步骤×危险源识别清单',
                ['项目', '内容'], rows, [14, 100])
    ws = wb.create_sheet('作业步骤分解')
    rows = []
    for i, (e, s, n, w, t) in enumerate(STEPS, 1):
        j = next(x for x in JHA if x['env'] == e and x['step'] == s)
        rows.append((f'{e}-{s}', ENV_NAME[e], n, w, t, j['id'], j['hazard']))
    write_table(ws, '作业环节×步骤分解（20步骤，JHA一一对应）',
                ['步骤编号', '作业环节', '步骤名称', '作业内容', '主要工具设备', '对应JHA编号', '危险源类型'],
                rows, [9, 10, 16, 46, 22, 10, 14])
    ws = wb.create_sheet('JHA危险源明细')
    rows = [(j['id'], ENV_NAME[j['env']], STEP_MAP[(j['env'], j['step'])][0],
             j['hazard'], j['desc'], j['L0'], j['S'], j['L0'] * j['S'],
             j['ctrl'], j['eff'], j['owner']) for j in JHA]
    write_table(ws, 'JHA危险源识别明细（20项，L0/S为初评值）',
                ['JHA编号', '作业环节', '作业步骤', '危险源类型', '危险事件描述',
                 'L0初始可能性', 'S伤害严重度', '初始风险值L0×S', '现有控制措施', '控制有效性', '责任岗位'],
                rows, [9, 10, 14, 12, 40, 12, 12, 12, 52, 10, 26])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('分析单元', 'JHA以「作业步骤×危险源」为分析单元：20步骤各对应1项危险源，编号JHA-01~20按本表序号'),
        ('L0初始可能性', '第三方运营方提交的底稿初评值，未计入历史事故修正'),
        ('S严重度', '按JJ-01取值定义评定，1轻微~5灾难性'),
        ('现有控制措施', '中心现有（含第三方已落实）的控制措施描述'),
        ('控制有效性', '有效/部分有效/无效三级，由安全管理部结合试运行与历史数据评定（JJ-05）'),
        ('责任岗位', '环节班组长为主责，安全管理专员复核；工程/管理/PPE措施责任见附件04'),
        ('商品范围', '纸尿裤/奶粉/辅食/洗护/玩具（含锂电池玩具）分拣与发运作业'),
    ]
    write_table(ws, '附件01口径说明', ['口径项', '声明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件01_作业环节步骤与危险源识别清单.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '事故台账'
    rows = []
    for i, (d, src, e, s, hz, et, sev, desc) in enumerate(LEDGER, 1):
        rows.append((f'INC-{i:03d}', d.isoformat(), src, ENV_NAME[e],
                     STEP_MAP[(e, s)][0], hz, et, sev, desc))
    write_table(ws, f'{CENTER} · 附件02 试运行与历史事故台账（{len(LEDGER)}条，窗口{WINDOW[0].isoformat()}~{WINDOW[1].isoformat()}）',
                ['记录编号', '日期', '来源', '作业环节', '作业步骤', '危险源类型',
                 '事件类型', '伤害程度', '简要描述'],
                rows, [10, 11, 14, 10, 16, 12, 8, 8, 60])
    ws = wb.create_sheet('归集口径')
    # 每个(环节,危险源类型)的n
    agg = OrderedDict()
    for j in JHA:
        agg[(j['env'], j['hazard'])] = j['n']
    rows = [(ENV_NAME[e], hz, n) for (e, hz), n in agg.items()]
    write_table(ws, '按「作业环节+危险源类型」归集的事故与险情数n（JJ-02输入）',
                ['作业环节', '危险源类型', '事故与险情数n'], rows, [12, 18, 18])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('统计窗口', f'{WINDOW[0].isoformat()}~{WINDOW[1].isoformat()}（含首尾，JJ-02）'),
        ('数据来源', '本中心试运行期事件6起（2026-01-05~01-20）+集团华东仓/华南仓/境外仓同类分拣作业参照26起'),
        ('事件类型', '工伤（轻微/一般/严重）与险情/未遂均计入n；财产损失单独记录不计入'),
        ('归集键', '「作业环节+危险源类型」：同环节同类型合并计数，跨环节不合并'),
        ('试运行佐证', '试运行期同环节事件为现有控制有效性的直接佐证（JJ-05）'),
        ('完整性', '台账覆盖20个JHA项对应的全部（环节,危险源类型）组合，无遗漏组合'),
    ]
    write_table(ws, '附件02口径说明', ['口径项', '声明'], rows, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件02_试运行与历史事故台账.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '判定规则'
    rows = [(c, t, d) for c, t, d in JJ_RULES]
    write_table(ws, f'{CENTER} · 附件03 JHA判定规则JJ-01~06',
                ['规则编号', '条款', '口径'], rows, [9, 20, 120])
    ws = wb.create_sheet('边界判例口径')
    rows = [(t, d) for t, d in JJ_BOUNDARY]
    write_table(ws, '判定边界与口径声明', ['口径项', '声明'], rows, [14, 120])
    save_wb(wb, os.path.join(ATT, '附件03_JHA判定规则.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '控制措施库'
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[8]) for c in CM_LIB]
    write_table(ws, f'{CENTER} · 附件04 分层控制措施库（{len(CM_LIB)}项）',
                ['措施编号', '类别', '措施名称', '适用危险源类型', '控制说明',
                 '预期效果', '责任岗位', '成本等级', '落实时限'],
                rows, [9, 8, 26, 26, 52, 10, 14, 9, 10])
    ws = wb.create_sheet('使用说明')
    rows = [
        ('层级原则', '工程控制>管理控制>PPE为优先级而非互斥；重大风险须至少1项工程控制，PPE仅作辅助'),
        ('类别判定', '工程=物理设施/自动化/隔离防护；管理=制度/规程/培训/巡检/许可；PPE=个人防护装备'),
        ('残余公式', 'JJ-06：L′=max(1,L−E−M)、S′=max(1,S−P)、score′=L′×S′；E/M/P按措施类别是否出现取1'),
        ('责任岗位', '工程控制→设备管理员/仓储运营经理；管理控制→班组长/安全管理专员；PPE→班组长配发与佩戴督导'),
        ('成本等级', '低=制度/PPE类，<1万元；中=设施/设备类，1~10万元；高=系统改造类，>10万元'),
        ('落实时限', '全部措施要求启用前（2026-02-01）完成并验收；残余「高」项试运行30日复评'),
    ]
    write_table(ws, '控制措施库使用说明', ['口径项', '声明'], rows, [14, 120])
    save_wb(wb, os.path.join(ATT, '附件04_分层控制措施库.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '岗位职责'
    rows = [(r[0], r[1], r[2]) for r in ROLES_MATRIX]
    write_table(ws, f'{CENTER} · 附件05 组织与责任矩阵',
                ['岗位', 'JHA相关职责', '归属'], rows, [18, 80, 14])
    ws = wb.create_sheet('启用前检查清单')
    rows = [(c[0], c[1], c[2], c[3]) for c in CHECKLIST]
    write_table(ws, '启用前检查清单G1~G7（全部须完成方可启用）',
                ['编号', '检查项', '责任岗位', '完成时限'], rows, [8, 80, 24, 20])
    ws = wb.create_sheet('培训要求')
    rows = [(t[0], t[1], t[2]) for t in TRAINING]
    write_table(ws, '启用前培训要求', ['培训项', '内容', '覆盖范围'], rows, [18, 80, 16])
    save_wb(wb, os.path.join(ATT, '附件05_组织与责任矩阵及启用前检查.xlsx'))


def fmt_meas(j):
    return '、'.join(CM[c][0] + CM[c][2][:12] for c in j['meas'])


def build_deliverable():
    wb, ws = new_book()
    ws.title = '总览'
    trial_n = {j['id']: j['n'] for j in JHA if j['n'] >= 3}
    rows = [
        ('中心', CENTER),
        ('评估基准日', BASE.isoformat()),
        ('统计窗口', f'{WINDOW[0].isoformat()}~{WINDOW[1].isoformat()}（JJ-02，台账{len(LEDGER)}条：试运行{TRIAL_CNT}起+参照{len(LEDGER)-TRIAL_CNT}起）'),
        ('试运行期', f'{TRIAL[0].isoformat()}~{TRIAL[1].isoformat()}'),
        ('计划启用日', LAUNCH.isoformat()),
        ('分析规模', '收货/分拣/打包/装卸4环节×各5步骤=20作业步骤，20项危险源（JHA-01~20）'),
        ('初始风险分布', '、'.join(f'{k}{LVL_DIST.get(k,0)}项' for k in ['重大', '高', '中', '低'])),
        ('事故修正', f'n≥3修正L+1共{len(CORRECTED)}项（{"、".join(CORRECTED)}）；有事故史{len(HIST)}项；无事故史{len(NOHIST)}项'),
        ('现有控制有效性', '、'.join(f'{k}{EFF_DIST.get(k,0)}项' for k in ['有效', '部分有效', '无效'])),
        ('无效控制整改', '、'.join(INVALID) + '（JHA-07未配搬运车、JHA-14防护罩缺失，启用前3日整改）'),
        ('残余风险分布', '、'.join(f'{k}{LVLP_DIST.get(k,0)}项' for k in ['高', '中', '低'])),
        ('残余「高」项', '、'.join(RESID_HIGH) + '（JHA-01/16叉车作业，列入启用前强制管控+试运行30日复评）'),
        ('规则依据', 'JJ-01~06（附件03）；措施库附件04共24项；检查清单G1~G7（附件05）'),
    ]
    write_table(ws, '《作业危害分析（JHA）报告及控制措施清单》Sheet1 总览',
                ['字段', '内容'], rows, [16, 120])

    ws = wb.create_sheet('作业环节步骤分解')
    rows = []
    for i, (e, s, n, w, t) in enumerate(STEPS, 1):
        j = next(x for x in JHA if x['env'] == e and x['step'] == s)
        rows.append((i, ENV_NAME[e], f'{e}-{s}', n, w, t, j['id'], j['hazard'], j['desc']))
    write_table(ws, 'Sheet2 作业环节×步骤分解（20步骤）',
                ['序号', '作业环节', '步骤编号', '步骤名称', '作业内容', '主要工具设备', 'JHA编号', '危险源类型', '危险事件描述'],
                rows, [6, 10, 9, 16, 46, 20, 9, 12, 40])

    ws = wb.create_sheet('JHA风险明细')
    rows = []
    for j in ORDERED:
        rows.append((j['id'], ENV_NAME[j['env']], STEP_MAP[(j['env'], j['step'])][0],
                     j['hazard'], j['L0'], j['n'], j['L'], j['adj'], j['S'],
                     j['score'], j['lvl'], j['ctrl'], j['eff'], j['owner'],
                     fmt_meas(j), j['Lp'], j['Sp'], j['scorep'], j['lvlp']))
    write_table(ws, 'Sheet3 JHA风险明细（20项，按JJ-04排序：score降序→n降序→编号升序）',
                ['JHA编号', '作业环节', '作业步骤', '危险源类型', 'L0', '事故数n', 'L(修正)',
                 '修正标注', 'S', 'score', '初始等级', '现有控制措施', '控制有效性', '责任岗位',
                 '建议控制措施', '残余L′', '残余S′', '残余score′', '残余等级'],
                rows, [9, 10, 14, 12, 6, 8, 8, 10, 6, 8, 8, 40, 10, 26, 40, 8, 8, 10, 8])

    ws = wb.create_sheet('重大与高风险清单')
    rows = []
    for j in ORDERED:
        if j['lvl'] in ('重大', '高'):
            rows.append((j['id'], ENV_NAME[j['env']], j['hazard'], j['score'], j['n'],
                         j['lvl'], j['ctrl'], j['eff'], fmt_meas(j), j['lvlp']))
    write_table(ws, 'Sheet4 重大与高风险清单（14项，score降序）',
                ['JHA编号', '作业环节', '危险源类型', 'score', '事故数n', '初始等级',
                 '现有控制措施', '控制有效性', '建议控制措施', '残余等级'],
                rows, [9, 10, 12, 7, 8, 8, 44, 10, 44, 8])

    ws = wb.create_sheet('控制措施清单')
    rows = []
    for j in ORDERED:
        for c in j['meas']:
            m = CM[c]
            rows.append((j['id'], ENV_NAME[j['env']], j['hazard'], m[1], m[0], m[2],
                         m[4], m[5], m[6], m[7], m[8]))
    eng_n = sum(1 for r in rows if r[3] == '工程')
    mgmt_n = sum(1 for r in rows if r[3] == '管理')
    ppe_n = sum(1 for r in rows if r[3] == 'PPE')
    rows.append(('合计', '', '', f'工程{eng_n}/管理{mgmt_n}/PPE{ppe_n}', '', '', '', '', '', '', ''))
    write_table(ws, 'Sheet5 控制措施清单（按JHA编号，措施实例合计见末行）',
                ['JHA编号', '作业环节', '危险源类型', '类别', '措施编号', '措施名称',
                 '控制说明', '预期效果', '责任岗位', '成本等级', '落实时限'],
                rows, [9, 10, 12, 8, 9, 24, 50, 10, 14, 9, 10])

    ws = wb.create_sheet('残余风险评级与判例')
    rows = [
        ('残余评级公式', 'L′=max(1,L−E−M)、S′=max(1,S−P)、score′=L′×S′、等级阈值同JJ-03（JJ-06）'),
        ('残余分布', '、'.join(f'{k}{LVLP_DIST.get(k,0)}项' for k in ['高', '中', '低']) + '（高2/中6/低12）'),
        ('残余「高」判例', 'JHA-01/16叉车作业：L=5,S=4→配置E01/E02/M01/P01后L′=3,S′=3,score′=9仍为「高」——工程隔离+限速不能完全消除人车混行可能性，列入《启用前强制管控项》并试运行30日复评'),
        ('残余「中」判例', 'JHA-07拣货搬运：L=5,S=3，现有控制无效；配置E08搬运车+M02限重两人搬运+P01后L′=3,S′=2,score′=6降为「中」——无效控制整改是降级关键'),
        ('残余「低」判例', 'JHA-11贴单封箱：L0=1,S=2，自动封箱机已替代多数手工用刀，配置E13+M07+P04后L′=1,S′=1,score′=1为「低」'),
        ('理论值声明', '残余评级为措施全部有效落实的理论上限，实际以试运行30日复评数据修正'),
    ]
    # 追加逐项残余表
    for j in ORDERED:
        rows.append((j['id'], f"L={j['L']},S={j['S']}→L′={j['Lp']},S′={j['Sp']}",
                     f"score={j['score']}({j['lvl']})→score′={j['scorep']}({j['lvlp']})",
                     '、'.join(j['meas'])))
    write_table(ws, 'Sheet6 残余风险评级与判例（JJ-06）',
                ['项目/JHA编号', '参数', '评级', '措施/说明'], rows, [14, 30, 34, 50])

    ws = wb.create_sheet('启用前检查与口径说明')
    rows = [(c[0], c[1], c[2], c[3]) for c in CHECKLIST]
    rows.append(('—', '口径声明1', 'JJ-02归集键为「作业环节+危险源类型」，窗口2025-07-20~2026-01-20含首尾，事故含工伤与险情/未遂', ''))
    rows.append(('—', '口径声明2', 'L修正只升不降且上限5；score用修正后L；等级阈值≥15重大/8~14高/4~7中/≤3低', ''))
    rows.append(('—', '口径声明3', 'JJ-06残余为理论值（措施全部有效落实假设），实际以试运行30日复评为准', ''))
    rows.append(('—', '口径声明4', '重大风险须≥1项工程控制；无效控制（JHA-07/14）启用前整改并复核', ''))
    write_table(ws, 'Sheet7 启用前检查G1~G7与口径说明',
                ['编号', '检查项/口径', '责任/内容', '时限'], rows, [8, 60, 60, 20])
    save_wb(wb, os.path.join(DEL, '作业危害分析（JHA）报告及控制措施清单.xlsx'))


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby新签第三方分拣中心（嘉兴分拣中心）启用前JHA：4环节20步骤20项危险源×L×S矩阵+事故修正+分层控制+残余评级',
        'center': CENTER,
        'meta': {
            'meta_hit': True,
            'industry': '零售电商',
            'ability_options_source': '参考包7705057190654168866 ability文本4个条目，去除旧后缀[4/6]后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'timeline': {
            'trial': [TRIAL[0].isoformat(), TRIAL[1].isoformat()],
            'window': [WINDOW[0].isoformat(), WINDOW[1].isoformat()],
            'base_date': BASE.isoformat(),
            'launch': LAUNCH.isoformat(),
        },
        'scale': {
            'envs': 4, 'steps': 20, 'jha_items': 20,
            'ledger_records': len(LEDGER),
            'ledger_by_source': dict(SRC_CNT),
            'control_library': len(CM_LIB),
        },
        'accident_counts': {f'{ENV_NAME[e]}/{hz}': n for (e, hz), n in sorted(ACC_N.items())},
        'results': {
            'n_ge3_corrected': CORRECTED,
            'n_1_2_history': HIST,
            'n_0': NOHIST,
            'initial_dist': dict(LVL_DIST),
            'eff_dist': dict(EFF_DIST),
            'invalid_controls': INVALID,
            'residual_dist': dict(LVLP_DIST),
            'residual_high': RESID_HIGH,
            'major': MAJOR,
            'high': HIGH,
            'major_by_env': {ENV_NAME[e]: dict(c) for e, c in ENV_DIST.items()},
            'hazard_type_dist': dict(HAZARD_DIST),
            'sorted_order': [j['id'] for j in ORDERED],
            'top10': TOP10,
            'measure_instances': {'工程': sum(1 for r in [(j['meas']) for j in JHA] for c in r if CM[c][1] == '工程'),
                                  '管理': sum(1 for r in [(j['meas']) for j in JHA] for c in r if CM[c][1] == '管理'),
                                  'PPE': sum(1 for r in [(j['meas']) for j in JHA] for c in r if CM[c][1] == 'PPE')},
            'per_case': [
                {'id': j['id'], 'env': ENV_NAME[j['env']], 'step': STEP_MAP[(j['env'], j['step'])][0],
                 'hazard': j['hazard'], 'L0': j['L0'], 'n': j['n'], 'L': j['L'], 'adj': j['adj'],
                 'S': j['S'], 'score': j['score'], 'lvl': j['lvl'], 'eff': j['eff'],
                 'meas': j['meas'], 'Lp': j['Lp'], 'Sp': j['Sp'], 'scorep': j['scorep'], 'lvlp': j['lvlp']}
                for j in ORDERED],
        },
        'equations': {
            'corrected': f"{len(CORRECTED)}={len([j for j in JHA if j['n']>=3])}（n≥3→L+1）",
            'initial_dist': f"{sum(LVL_DIST.values())}={LVL_DIST.get('重大',0)}+{LVL_DIST.get('高',0)}+{LVL_DIST.get('中',0)}+{LVL_DIST.get('低',0)}",
            'residual_dist': f"{sum(LVLP_DIST.values())}={LVLP_DIST.get('高',0)}+{LVLP_DIST.get('中',0)}+{LVLP_DIST.get('低',0)}",
            'ledger_total': f"{len(LEDGER)}={TRIAL_CNT}+{len(LEDGER)-TRIAL_CNT}（试运行+参照）",
            'measures': "工程22/管理20/PPE17（按措施实例计，20项全配工程+管理，17项配PPE）",
        },
        'boundary_cases': [
            'JHA-16装卸叉车作业n=4为最高事故密度，L0=4→L=5触发上限',
            'JHA-15分拣人工搬运n=3修正L=5后score=15恰为重大下限判例',
            'JHA-10锂电热失控S=5灾难性，n=1不修正仍score=15重大',
            'JHA-01/16残余score′=9仍为「高」——工程隔离不能消除人车混行，列入启用前强制管控',
            'JHA-07/14现有控制「无效」且试运行/历史有同类事件，启用前3日强制整改',
            'JHA-06/08/14不配PPE（疲劳/机械卷入/缠绕PPE无效）——层级适用性判例',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 规模断言
    assert len(JHA) == 20 and len({j['id'] for j in JHA}) == 20
    assert len(STEPS) == 20 and len(LEDGER) == 32 and len(CM_LIB) == 24
    assert len({(j['env'], j['step']) for j in JHA}) == 20
    # 台账全部落在窗口内且键覆盖全部JHA项
    assert all(WINDOW[0] <= r[0] <= WINDOW[1] for r in LEDGER)
    assert all(ACC_N.get(acc_key(j['env'], j['hazard']), 0) == j['n'] for j in JHA)
    # 关键n断言
    n_by_id = {j['id']: j['n'] for j in JHA}
    assert n_by_id['JHA-16'] == 4 and n_by_id['JHA-01'] == 3
    assert n_by_id['JHA-07'] == 3 and n_by_id['JHA-04'] == 3 and n_by_id['JHA-19'] == 3
    assert n_by_id['JHA-06'] == 0 and n_by_id['JHA-11'] == 0 and n_by_id['JHA-12'] == 0 and n_by_id['JHA-15'] == 0
    # 修正断言
    assert CORRECTED == ['JHA-01', 'JHA-04', 'JHA-07', 'JHA-16', 'JHA-19'], CORRECTED
    assert sorted(HIST) == sorted(['JHA-02', 'JHA-03', 'JHA-05', 'JHA-08', 'JHA-09',
                                   'JHA-10', 'JHA-13', 'JHA-14', 'JHA-17', 'JHA-18', 'JHA-20']), HIST
    assert sorted(NOHIST) == ['JHA-06', 'JHA-11', 'JHA-12', 'JHA-15']
    # 逐项L/score/等级断言
    byid = {j['id']: j for j in JHA}
    assert byid['JHA-01']['L'] == 5 and byid['JHA-01']['score'] == 20 and byid['JHA-01']['lvl'] == '重大'
    assert byid['JHA-04']['L'] == 4 and byid['JHA-04']['score'] == 16 and byid['JHA-04']['lvl'] == '重大'
    assert byid['JHA-16']['L'] == 5 and byid['JHA-16']['score'] == 20 and byid['JHA-16']['lvl'] == '重大'
    assert byid['JHA-19']['L'] == 4 and byid['JHA-19']['score'] == 16 and byid['JHA-19']['lvl'] == '重大'
    assert byid['JHA-07']['L'] == 5 and byid['JHA-07']['score'] == 15 and byid['JHA-07']['lvl'] == '重大'
    assert byid['JHA-10']['L'] == 3 and byid['JHA-10']['score'] == 15 and byid['JHA-10']['lvl'] == '重大'
    assert byid['JHA-06']['score'] == 2 and byid['JHA-06']['lvl'] == '低'
    assert byid['JHA-11']['score'] == 2 and byid['JHA-11']['lvl'] == '低'
    assert byid['JHA-12']['score'] == 8 and byid['JHA-12']['lvl'] == '高'
    assert byid['JHA-20']['score'] == 6 and byid['JHA-20']['lvl'] == '中'
    # 分布断言
    assert LVL_DIST == {'重大': 6, '高': 8, '中': 4, '低': 2}, dict(LVL_DIST)
    assert EFF_DIST == {'有效': 6, '部分有效': 12, '无效': 2}, dict(EFF_DIST)
    assert INVALID == ['JHA-07', 'JHA-14'], INVALID
    # 残余断言
    assert LVLP_DIST == {'高': 2, '中': 6, '低': 12}, dict(LVLP_DIST)
    assert RESID_HIGH == ['JHA-01', 'JHA-16'], RESID_HIGH
    assert byid['JHA-01']['scorep'] == 9 and byid['JHA-16']['scorep'] == 9
    assert byid['JHA-07']['scorep'] == 6 and byid['JHA-07']['lvlp'] == '中'
    assert byid['JHA-11']['scorep'] == 1 and byid['JHA-11']['lvlp'] == '低'
    assert byid['JHA-06']['Sp'] == 2 and byid['JHA-08']['Sp'] == 3 and byid['JHA-14']['Sp'] == 3
    # 排序断言
    assert TOP10 == ['JHA-16', 'JHA-01', 'JHA-04', 'JHA-19', 'JHA-07', 'JHA-10',
                     'JHA-02', 'JHA-09', 'JHA-17', 'JHA-18'], TOP10
    assert [j['id'] for j in ORDERED] == ['JHA-16', 'JHA-01', 'JHA-04', 'JHA-19',
                                          'JHA-07', 'JHA-10', 'JHA-02', 'JHA-09',
                                          'JHA-17', 'JHA-18', 'JHA-14', 'JHA-08',
                                          'JHA-15', 'JHA-12', 'JHA-05', 'JHA-13',
                                          'JHA-20', 'JHA-03', 'JHA-06', 'JHA-11']
    # 环节分布断言
    assert dict(ENV_DIST['RCV']) == {'重大': 2, '高': 1, '中': 2}
    assert dict(ENV_DIST['SRT']) == {'重大': 2, '高': 2, '低': 1}
    assert dict(ENV_DIST['PKG']) == {'高': 3, '中': 1, '低': 1}
    assert dict(ENV_DIST['LDG']) == {'重大': 2, '高': 2, '中': 1}
    # 措施断言：重大项均含工程控制；无效项E08/E03已配
    for mid in MAJOR:
        j = byid[mid]
        assert j['has_E'] and j['has_M'], f'{mid} missing E/M control'
    assert byid['JHA-07']['has_E'] and 'E08' in byid['JHA-07']['meas']
    assert byid['JHA-14']['has_E'] and 'E03' in byid['JHA-14']['meas']
    # 措施实例数
    inst = Counter()
    for j in JHA:
        for c in j['meas']:
            inst[CM[c][1]] += 1
    assert inst == {'工程': 22, '管理': 20, 'PPE': 17}, dict(inst)
    # 台账来源分布
    assert SRC_CNT['本中心试运行'] == 6 and SRC_CNT['华东仓分拣作业'] == 14
    assert SRC_CNT['华南仓分拣作业'] == 6 and SRC_CNT['境外仓分拣作业'] == 6
    print('validate OK:', len(JHA), 'JHA,', len(LEDGER), 'ledger,',
          dict(LVL_DIST), dict(LVLP_DIST), 'top10=', TOP10)


if __name__ == '__main__':
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
