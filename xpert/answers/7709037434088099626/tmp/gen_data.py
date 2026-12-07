#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037434088099626 记录安全检查缺陷（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2025年11月月度安全巡检缺陷台账——8处设施巡检记录圈定缺陷
#       + 情形码矩阵分级（重大/较大/一般）+ 责任人矩阵 + 整改时限倒排 + 复查计划
#       字段化 + 复查闭环状态 + 检查覆盖率统计 + 重复缺陷判定。
# 全部关键数字由本脚本重算并断言：缺陷数、级部分布、时限/复查计划日、闭环状态、
# 覆盖率、重复缺陷清单，均可由附件01~05按DL-01~08复算。

import json
import os
import sys
from collections import OrderedDict
from datetime import date, timedelta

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

TID = '7709037434088099626'
BRAND = '棉朵BloomBaby'
BASELINE = date(2025, 11, 30)          # 台账编制基准日
WINDOW_START = date(2025, 11, 5)       # 巡检窗口起
WINDOW_END = date(2025, 11, 27)        # 巡检窗口止

# ============================================================
# 设施台账（附件01 Sheet1）：8处设施
# ============================================================
FAC_ORDER = ['HD', 'HN', 'HB', 'DC', 'CW', 'SH', 'CD', 'SZ']
LOGI = {'HD', 'HN', 'HB', 'DC', 'CW'}          # 仓储与冷链物流设施
ST = {'SH', 'CD', 'SZ'}                        # 线下门店
CW_ONLY = {'CW'}

FACILITIES = [
    dict(code='HD', name='华东仓',       ftype='自营仓储中心', city='嘉兴', area=18000, staff=120, forklifts=10,
         inspect=date(2025, 11, 5),  verifier='林晚', manager=None),
    dict(code='HN', name='华南仓',       ftype='自营仓储中心', city='广州', area=9500,  staff=60,  forklifts=5,
         inspect=date(2025, 11, 8),  verifier='周正', manager=None),
    dict(code='HB', name='华北仓',       ftype='自营仓储中心', city='天津', area=8000,  staff=45,  forklifts=4,
         inspect=date(2025, 11, 12), verifier='陈静', manager=None),
    dict(code='DC', name='物流分拣中心', ftype='自营分拣中心', city='嘉兴', area=6000,  staff=85,  forklifts=3,
         inspect=date(2025, 11, 17), verifier='吴桦', manager=None),
    dict(code='CW', name='冷链仓',       ftype='自营冷链仓',   city='上海青浦', area=4500, staff=30, forklifts=2,
         inspect=date(2025, 11, 21), verifier='郑洁', manager=None),
    dict(code='SH', name='上海旗舰店',   ftype='直营门店',     city='上海静安', area=320,  staff=18,  forklifts=0,
         inspect=date(2025, 11, 25), verifier='林晚', manager='王丽华'),
    dict(code='CD', name='成都体验店',   ftype='直营门店',     city='成都高新', area=260,  staff=14,  forklifts=0,
         inspect=date(2025, 11, 26), verifier='周正', manager='张伟民'),
    dict(code='SZ', name='深圳社区店',   ftype='加盟门店',     city='深圳南山', area=200,  staff=10,  forklifts=0,
         inspect=date(2025, 11, 27), verifier='陈静', manager='刘芳'),
]
FAC = {f['code']: f for f in FACILITIES}

# ============================================================
# 检查项目录（附件01 Sheet3）：(item_id, 类别, 检查项, 适用范围, [合法情形码])
# 适用范围: ALL=全部8设施 / LOGI=仓储冷链5设施 / CW=仅冷链仓 / ST=3家门店
# ============================================================
ALLF = 'ALL'
ITEMS = [
    # ---- 消防安全 ----
    ('I-F01', '消防安全', '消防通道畅通性',       ALLF,  ['FIRE-01', 'FIRE-02']),
    ('I-F02', '消防安全', '安全出口可用性',       ALLF,  ['FIRE-03', 'EMER-01']),
    ('I-F03', '消防安全', '灭火器配置与有效期',   ALLF,  ['FIRE-05', 'FIRE-06', 'FIRE-07']),
    ('I-F04', '消防安全', '疏散指示与应急照明',   ALLF,  ['EMER-02', 'FIRE-04']),
    # ---- 电气安全 ----
    ('I-E01', '电气安全', '配电箱与开关柜状态',   ALLF,  ['ELEC-01', 'ELEC-02', 'ELEC-06']),
    ('I-E02', '电气安全', '临时用电管理',         ALLF,  ['ELEC-03', 'ELEC-04']),
    ('I-E03', '电气安全', '线路绝缘与插座',       ALLF,  ['ELEC-05', 'ELEC-06', 'ELEC-07']),
    # ---- 仓储货架（仅仓储冷链） ----
    ('I-R01', '仓储货架', '货架载荷合规',         'LOGI', ['RACK-01', 'RACK-05']),
    ('I-R02', '仓储货架', '货架结构状态',         'LOGI', ['RACK-02', 'RACK-08']),
    ('I-R03', '仓储货架', '防撞护栏',             'LOGI', ['RACK-03']),
    ('I-R04', '仓储货架', '高位堆垛',             'LOGI', ['RACK-04', 'RACK-06']),
    ('I-R05', '仓储货架', '作业通道宽度与堆放',   'LOGI', ['RACK-07', 'RACK-09', 'VEH-05']),
    # ---- 叉车与车辆（仅仓储冷链） ----
    ('I-V01', '叉车车辆', '叉车年检与证件',       'LOGI', ['VEH-01']),
    ('I-V02', '叉车车辆', '叉车载货规范',         'LOGI', ['VEH-02', 'VEH-03']),
    ('I-V03', '叉车车辆', '行人车辆隔离',         'LOGI', ['VEH-04']),
    ('I-V04', '叉车车辆', '充电区管理',           'LOGI', ['VEH-06', 'VEH-07', 'ELEC-08']),
    # ---- 化学品与危险品（仅仓储冷链） ----
    ('I-C01', '化学品危险品', '化学品存放合规',   'LOGI', ['CHEM-01']),
    ('I-C02', '化学品危险品', '锂电产品混存与温控','LOGI', ['CHEM-02', 'CHEM-04']),
    ('I-C03', '化学品危险品', '危险品标签与SDS',  'LOGI', ['CHEM-03', 'CHEM-06']),
    ('I-C04', '化学品危险品', '废弃物与电池管理', 'LOGI', ['CHEM-05', 'CHEM-07']),
    # ---- PPE与作业防护 ----
    ('I-P01', 'PPE与作业防护', '劳保用品配发',    ALLF,  ['PPE-01']),
    ('I-P02', 'PPE与作业防护', '大件搬运与高处防护','LOGI',['PPE-02', 'PPE-03']),
    ('I-P03', 'PPE与作业防护', '高处取货防坠',    'LOGI', ['PPE-04']),
    ('I-P04', 'PPE与作业防护', '噪音与化学防护',  'LOGI', ['PPE-05', 'PPE-06', 'PPE-07']),
    # ---- 应急与疏散 ----
    ('I-M01', '应急与疏散', '应急预案与培训',     ALLF,  ['EMER-03', 'EMER-07', 'EMER-08']),
    ('I-M02', '应急与疏散', '急救设施',           ALLF,  ['EMER-04']),
    ('I-M03', '应急与疏散', '应急集合点',         ALLF,  ['EMER-05']),
    ('I-M04', '应急与疏散', '消防与应急演练',     'LOGI', ['EMER-06']),
    # ---- 标识与记录 ----
    ('I-S01', '标识与记录', '区域安全标识',       ALLF,  ['SIGN-01', 'SIGN-03']),
    ('I-S02', '标识与记录', '巡检记录完整性',     ALLF,  ['SIGN-02', 'SIGN-04']),
    # ---- 环境与卫生 ----
    ('I-N01', '环境与卫生', '地面与通道卫生',     ALLF,  ['ENV-01', 'ENV-02']),
    ('I-N02', '环境与卫生', '温湿度与照度',       'LOGI', ['ENV-03', 'ENV-04', 'ENV-05']),
    # ---- 冷链温控（仅冷链仓） ----
    ('I-N03', '冷链温控', '冷链温度监控记录',     'CW',   ['COLD-01']),
    ('I-N04', '冷链温控', '冷链库温与断电应急',   'CW',   ['COLD-02', 'COLD-03', 'COLD-04']),
    # ---- 门店专项（仅门店） ----
    ('I-ST1', '门店专项', '陈列堆头与试乘区防护', 'ST',   ['STORE-01', 'STORE-02']),
    ('I-ST2', '门店专项', '母婴食品陈列温控',     'ST',   ['STORE-03']),
    ('I-ST3', '门店专项', '门店仓储角与补货通道', 'ST',   ['STORE-04', 'STORE-05']),
]
ITEM = {i[0]: dict(id=i[0], cat=i[1], name=i[2], scope=i[3], sits=i[4]) for i in ITEMS}


def item_applies(item, fac):
    s = item['scope']
    if s == ALLF:
        return True
    if s == 'LOGI':
        return fac in LOGI
    if s == 'CW':
        return fac in CW_ONLY
    if s == 'ST':
        return fac in ST
    raise ValueError(s)


# ============================================================
# 情形码→缺陷级别矩阵（附件05 Sheet3）：情形码: (情形描述, 级别)
# 级别: 重大 / 较大 / 一般
# ============================================================
SITUATIONS = {
    # 消防安全
    'FIRE-01': ('消防通道/安全出口被货物设备完全占用且无替代通道', '重大'),
    'FIRE-02': ('消防通道被部分占用但存在替代通道', '较大'),
    'FIRE-03': ('安全出口被锁闭或上锁仅作仓储通道使用', '重大'),
    'FIRE-04': ('疏散指示标识缺失或损坏', '一般'),
    'FIRE-05': ('灭火器超过检验有效期', '较大'),
    'FIRE-06': ('灭火器压力表指针不在绿区', '一般'),
    'FIRE-07': ('区域灭火器配置数量不足', '一般'),
    # 电气安全
    'ELEC-01': ('配电箱带电裸露/箱门损坏无法关闭', '重大'),
    'ELEC-02': ('配电室警示/门禁标识缺失', '一般'),
    'ELEC-03': ('临时用电私拉乱接（插线板串接/超负荷）', '较大'),
    'ELEC-04': ('电气设备进水受潮仍在使用', '较大'),
    'ELEC-05': ('线路/插座绝缘破损未处理', '一般'),
    'ELEC-06': ('设备接地保护缺失（外壳带电风险）', '较大'),
    'ELEC-07': ('穿墙/穿楼板电缆桥架开孔未做防火封堵', '较大'),
    'ELEC-08': ('充电区通风不足且无氢气报警装置', '较大'),
    # 仓储货架
    'RACK-01': ('货架超额定载荷存放', '较大'),
    'RACK-02': ('货架立柱/横梁变形未报修', '较大'),
    'RACK-03': ('叉车通道侧防撞护栏缺失/损坏', '一般'),
    'RACK-04': ('高位堆垛超安全高度且无防倾倒措施', '较大'),
    'RACK-05': ('单件≥15kg货物堆叠层数超规定', '一般'),
    'RACK-06': ('库位/货架承重标识缺失', '一般'),
    'RACK-07': ('作业通道宽度不足规定值', '一般'),
    'RACK-08': ('货架锚固件松动', '一般'),
    'RACK-09': ('通道临时堆放周转车/纸箱杂物', '一般'),
    'VEH-05': ('周转车/手持终端堆放堵塞通道', '一般'),
    # 叉车与车辆
    'VEH-01': ('叉车超期未年检或操作证过期', '较大'),
    'VEH-02': ('叉车载货超高/无防滚架遮挡视线', '一般'),
    'VEH-03': ('叉车作业未按规定系安全带', '一般'),
    'VEH-04': ('行人与叉车混行无隔离设施', '较大'),
    'VEH-06': ('充电区禁烟/警示标识缺失', '一般'),
    'VEH-07': ('充电区通风/消防配置不达标', '较大'),
    # 化学品与危险品
    'CHEM-01': ('化学品未按SDS规定存放/通风不良', '较大'),
    'CHEM-02': ('锂电池含电产品与易燃品混存', '较大'),
    'CHEM-03': ('化学品容器缺GHS/中文警示标签', '一般'),
    'CHEM-04': ('洗护/原料储存温度超标', '一般'),
    'CHEM-05': ('废弃电池与正常货物混放', '较大'),
    'CHEM-06': ('化学品泄漏应急物资缺失', '一般'),
    'CHEM-07': ('废弃物未分类/超期堆放', '一般'),
    # PPE与作业防护
    'PPE-01': ('拣货/搬运岗位劳保手套配发不足', '一般'),
    'PPE-02': ('大件（≥15kg）搬运无双人作业标识/辅助工具', '较大'),
    'PPE-03': ('高处取货（>2m）无防坠措施/未配安全带', '较大'),
    'PPE-04': ('高处取货无防坠装置（分拣/仓储）', '较大'),
    'PPE-05': ('化学品接触岗位未配护目镜/防化围裙', '一般'),
    'PPE-06': ('夜间作业反光背心配发不足', '一般'),
    'PPE-07': ('冷链低温作业未配防寒服/防滑鞋', '一般'),
    # 应急与疏散
    'EMER-01': ('疏散通道/安全出口被锁或堵塞', '重大'),
    'EMER-02': ('应急照明/疏散指示灯不亮', '较大'),
    'EMER-03': ('应急预案未张贴/员工不熟悉', '一般'),
    'EMER-04': ('急救箱缺失或物品过期', '一般'),
    'EMER-05': ('应急集合点标识缺失', '一般'),
    'EMER-06': ('消防/应急演练未按期执行', '一般'),
    'EMER-07': ('新员工上岗前安全培训记录不全', '一般'),
    'EMER-08': ('应急预案未更新（版本过期）', '一般'),
    # 标识与记录
    'SIGN-01': ('高压/叉车通行等区域安全标识缺失', '一般'),
    'SIGN-02': ('巡检/检查记录缺失或未签字', '一般'),
    'SIGN-03': ('危险品/化学品警示标识缺失', '一般'),
    'SIGN-04': ('库位/货架承重标识缺失', '一般'),
    # 环境与卫生
    'ENV-01': ('地面油污/积水/冰碴未清理（滑倒风险）', '较大'),
    'ENV-02': ('通道堆放纸箱杂物', '一般'),
    'ENV-03': ('库房温湿度异常影响存储', '一般'),
    'ENV-04': ('拣货/作业区照明照度不足', '一般'),
    'ENV-05': ('库房湿度超标影响产品存储', '一般'),
    # 冷链温控
    'COLD-01': ('冷链温度监控记录缺失', '一般'),
    'COLD-02': ('冷链断电应急预案缺失/未演练', '较大'),
    'COLD-03': ('库温连续超标未处置', '较大'),
    'COLD-04': ('冷藏门密封/结霜影响温控', '一般'),
    # 门店专项
    'STORE-01': ('陈列堆头超高/无防倾倒（可能砸伤顾客）', '较大'),
    'STORE-02': ('试乘区防护设施缺失（护栏/限速）', '一般'),
    'STORE-03': ('奶粉/辅食常温陈列超期或温控缺失', '一般'),
    'STORE-04': ('仓储角消防通道堆放物料', '较大'),
    'STORE-05': ('补货通道堆放纸箱杂物', '一般'),
}
SIT_LEVEL = {k: v[1] for k, v in SITUATIONS.items()}
LEVEL_ORDER = {'重大': 0, '较大': 1, '一般': 2}
LEVEL_NAME = {'重大': '重大', '较大': '较大', '一般': '一般'}

# ============================================================
# 缺陷分级与登记规则（附件05 Sheet1/Sheet2）：DL-01~08
# ============================================================
DL_RULES = [
    ('DL-01', '登记范围与判定', '判定=不符合的行生成缺陷；判定=符合/不适用的行不生成缺陷；缺陷描述以巡检记录客观描述为准'),
    ('DL-02', '缺陷分级', '缺陷级别∈{重大,较大,一般}，以情形码→级别矩阵为唯一判定依据；检查员建议级别仅作参考不作为判定依据'),
    ('DL-03', '整改时限', '整改时限按级别倒排：重大7日、较大15日、一般30日，自巡检发现日期起算，计划完成日=发现日期+时限；重大缺陷另须在24小时内落实临时控制措施并报安全经理；复查不合格退回整改的重新整改时限为5日'),
    ('DL-04', '责任人判定', '按检查类别→责任部门→责任人矩阵判定；门店专项类缺陷责任人=该店店长；复查人=设施巡检计划指定复查负责人，复查人不得与该缺陷责任人为同一人'),
    ('DL-05', '缺陷编号', '缺陷编号SAF-001起，按附件02→03顺序（华东→华南→华北→分拣→冷链→上海→成都→深圳）+文件内行序（检查项目录顺序）连续编号'),
    ('DL-06', '重复缺陷', '同设施+同检查项+同情形码在巡检日期前90天内历史缺陷台账存在，且历史整改状态∈{整改中,逾期未整改,复查不合格-复发}→标记重复缺陷并列明命中历史编号；历史状态=已闭环(复查合格)不算重复缺陷'),
    ('DL-07', '复查要求', '复查方式按级别：重大=现场复查+安全经理签认；较大=现场复查；一般=资料复查。复查计划日=计划完成日+复查时限（重大3日/较大5日/一般7日）。复查状态字段化：已闭环/待复查/复查不合格-退回整改/未闭环-未到期/未闭环-已到期'),
    ('DL-08', '检查覆盖率', '设施覆盖率=已检项数÷应检项数；应检项数=检查项目录中适用该设施的检查项数；已检项数=巡检记录中该设施出现的不同检查项数（同一检查项多条缺陷只计1项，判定=不适用的行计入已检）；缺检项=应检-已检须单独列示'),
]

LEVEL_CRITERIA = [
    ('重大', '可能造成人员重伤/死亡，或造成重大财产损失，或违反强制性安全技术规范且持续存在',
     '如：消防通道/安全出口完全占用或被锁闭（FIRE-01/FIRE-03/EMER-01）、配电箱带电裸露（ELEC-01）',
     '整改时限7日+24小时临时控制+现场复查安全经理签认'),
    ('较大', '可能造成人员轻伤或较大财产损失，或管理失控存在事故隐患',
     '如：通道部分占用（FIRE-02）、灭火器过期（FIRE-05）、私拉乱电（ELEC-03）、接地缺失（ELEC-06）、叉车年检过期（VEH-01）、行人混行（VEH-04）、化学品混存（CHEM-01/02）、高位堆垛超限（RACK-04）、地面油污积水（ENV-01）、库温超标（COLD-03）、陈列堆头超高（STORE-01）',
     '整改时限15日+现场复查'),
    ('一般', '管理不规范或轻微隐患，不直接造成人身伤害',
     '如：标识/记录缺失（SIGN/FIRE-04/EMER-03~08/PPE-01/05/06/07）、照度/温湿度异常（ENV-03/04/05/COLD-01/04）、配置数量不足（FIRE-07）、载货规范（VEH-02/03）',
     '整改时限30日+资料复查'),
]

# 整改时限（DL-03）：自巡检发现日期起算的自然日
SLA_DAYS = {'重大': 7, '较大': 15, '一般': 30}
# 复查时限（DL-07）：自计划完成日起算的自然日
VSL_DAYS = {'重大': 3, '较大': 5, '一般': 7}
VERIFY_MODE = {'重大': '现场复查（安全经理签认）', '较大': '现场复查', '一般': '资料复查'}
TEMP_CTRL = {'重大': '24小时内落实临时控制措施并报安全经理', '较大': '—', '一般': '—'}

# 责任矩阵（DL-04）：检查类别→(责任部门, 责任人)；门店专项按店取店长
RESP = {
    '消防安全': ('设施安全部', '沈立群'),
    '电气安全': ('设施安全部', '高志远'),
    '仓储货架': ('仓储运营部', '罗建国'),
    '叉车车辆': ('仓储运营部', '韩雪梅'),
    '化学品危险品': ('供应链中心', '唐晓峰'),
    'PPE与作业防护': ('人力资源部', '苏婉清'),
    '应急与疏散': ('行政部', '何俊杰'),
    '标识与记录': ('行政部', '许文博'),
    '环境与卫生': ('行政部', '许文博'),
    '冷链温控': ('冷链运营部', '冯启明'),
    '门店专项': ('门店运营部', None),   # None → 该店店长
}

# ============================================================
# 原始巡检缺陷数据：{fac: [(item_id, sit, desc, insp_override), ...]}
# insp_override=None 表示与矩阵一致；否则为检查员建议级别（制造噪声）
# 同一检查项可有多条缺陷（不同情形码）
# ============================================================
FAC_DEFECTS = {
    'HD': [
        ('I-F01', 'FIRE-01', 'A区纸尿裤高位货架前消防通道被临时周转车与空纸箱堆满，通道净宽不足0.5m，无替代通道', '一般'),
        ('I-F01', 'FIRE-02', 'B区西侧消防通道被托盘堆放占用约30%，东侧有替代通道可用', None),
        ('I-F03', 'FIRE-05', 'B区5具干粉灭火器检验有效期至2025-08-31已过期未更换', None),
        ('I-F04', 'EMER-02', 'B区应急照明灯4盏不亮（电池耗尽）', '一般'),
        ('I-E01', 'ELEC-01', '配电房主配电箱箱门变形无法关闭，内部母排裸露可触及', '较大'),
        ('I-E02', 'ELEC-03', '拣货区使用插线板三级串接（3级）供3台贴标机用电', None),
        ('I-E03', 'ELEC-07', '穿越防火墙的电缆桥架开孔未做防火封堵（约6处）', None),
        ('I-R01', 'RACK-01', 'A-12货架纸尿裤存放超额定载荷约20%（标称800kg/层）', None),
        ('I-R02', 'RACK-08', 'B-07货架底部锚固件松动未紧固', None),
        ('I-R04', 'RACK-04', '高位区堆垛高度2.8m超限高2.4m且无防倾倒网', None),
        ('I-V01', 'VEH-01', '2号叉车年检有效期至2025-09-30已过期仍在使用', None),
        ('I-C01', 'CHEM-01', '清洁剂未按SDS存放：混放、无防漏托盘、通风不良', None),
        ('I-P01', 'PPE-01', '夜班拣货岗位劳保手套配发不足（需40副实有22副）', None),
        ('I-M01', 'EMER-03', '新版应急预案未张贴，抽查5名员工仅2人能说出集合点', None),
        ('I-S02', 'SIGN-04', 'D区退货处理区库位标识缺失18处', None),
        ('I-N01', 'ENV-01', '拣货区地面油污与纸箱散落未清理（滑倒风险）', None),
    ],
    'HN': [
        ('I-F02', 'FIRE-03', '员工通道安全出口上锁（仅保安持钥匙），无疏散指示替代', '较大'),
        ('I-F03', 'FIRE-06', '收货区2具灭火器压力表指针不在绿区', None),
        ('I-E01', 'ELEC-02', '配电房警示标识与门禁缺失', None),
        ('I-E02', 'ELEC-04', '3台贴标机进水受潮未断电处理仍在使用', None),
        ('I-R02', 'RACK-02', 'A区货架横梁变形约2cm未报修', None),
        ('I-R04', 'RACK-06', '库位标识缺失8处', None),
        ('I-V03', 'VEH-04', '拣货通道行人与叉车混行无隔离带/护栏', None),
        ('I-C02', 'CHEM-02', '含锂电池产品（充电宝/遥控玩具）与纸尿裤纸箱混存在同一区域', None),
        ('I-C04', 'CHEM-07', '生活垃圾与工业废弃物混放未分类', None),
        ('I-P02', 'PPE-03', '高位货架（>2m）取货无防坠措施/安全带配备', None),
        ('I-M04', 'EMER-06', '上半年消防演练仅执行1次，未按季度执行', '较大'),
    ],
    'HB': [
        ('I-F01', 'FIRE-02', 'B区消防通道被空托盘堆放占用约25%，东侧有替代通道', None),
        ('I-E01', 'ELEC-06', '5台输送机金属外壳接地线断开/未接地', None),
        ('I-E03', 'ELEC-05', '拣货区插座线路绝缘胶带老化破损未处理（6处）', None),
        ('I-R01', 'RACK-05', 'C区单件≥15kg货物堆叠4层超规定3层', None),
        ('I-R03', 'RACK-03', '叉车主通道侧货架防撞护栏缺失约15m', None),
        ('I-V01', 'VEH-01', '1号叉车操作证1人过期未复审', None),
        ('I-V02', 'VEH-02', '叉车载运大件床垫无防滚架遮挡视线', None),
        ('I-C01', 'CHEM-01', '清洁剂未按SDS分区存放，通风不良', None),
        ('I-C03', 'CHEM-03', '次氯酸钠消毒液原液容器缺GHS/中文警示标签', None),
        ('I-M01', 'EMER-07', 'Q3新入职9人安全培训记录不全（仅5人有记录）', None),
        ('I-N01', 'ENV-02', 'B-C通道纸箱杂物堆放未定置', None),
    ],
    'DC': [
        ('I-F02', 'EMER-01', '打包区安全出口堆放待发货纸箱并锁闭', '较大'),
        ('I-E02', 'ELEC-03', '打包台私接排插超负荷（同时使用4台设备）', None),
        ('I-R02', 'RACK-02', 'A区货架横梁变形约2cm未报修', None),
        ('I-V01', 'VEH-01', '1号牵引车年检有效期至2025-10-15已过期仍在使用', None),
        ('I-V03', 'VEH-04', '分拣线行人与牵引车混行无隔离', None),
        ('I-C02', 'CHEM-02', '锂电池SKU（充电宝/遥控玩具）与清洁剂混存', None),
        ('I-P01', 'PPE-01', '分拣岗位劳保手套配发不足（需60副实有38副）', None),
        ('I-M01', 'EMER-08', '应急预案仍为2024版未更新', None),
        ('I-N01', 'ENV-01', '分拣区地面油污与纸箱散落未清理', None),
        ('I-S01', 'SIGN-01', '高压配电区与叉车通行区安全标识缺失', None),
    ],
    'CW': [
        ('I-F01', 'FIRE-01', '冷库A区消防通道被托盘与货架完全占用，无替代通道', '一般'),
        ('I-E02', 'ELEC-03', '冷库临时用电私拉乱接（插线板串接供2台除霜机）', None),
        ('I-R04', 'RACK-04', '冷藏高位区堆垛高度2.6m超限高2.2m且无防倾倒措施', None),
        ('I-V04', 'ELEC-08', '叉车充电区无氢气报警装置且通风量不足', None),
        ('I-P04', 'PPE-07', '冷库低温作业岗位未配发防寒服与防滑鞋', None),
        ('I-M02', 'EMER-04', '冷库急救箱缺失（仅月台有1个）', None),
        ('I-N01', 'ENV-01', '月台通道地面积水与冰碴未清理（滑倒风险）', None),
        ('I-N03', 'COLD-01', '冷库B区温度监控记录缺失2天（11-15~11-16）', None),
        ('I-N04', 'COLD-03', '库温连续4小时超标（-18℃区间升至-12℃）未处置', None),
        ('I-N04', 'COLD-04', '冷藏门3号密封条老化破损结霜严重', None),
    ],
    'SH': [
        ('I-F01', 'FIRE-02', '促销堆头占用展示区消防通道约25%，有替代通道', None),
        ('I-F03', 'FIRE-05', '收银台区域1具灭火器检验过期', None),
        ('I-E03', 'ELEC-05', '收银台后插座线路老化绝缘破损', None),
        ('I-M01', 'EMER-03', '应急预案未张贴', None),
        ('I-N01', 'ENV-01', '试乘区地面有积水未清理', None),
        ('I-ST1', 'STORE-01', '母婴用品陈列堆头高度1.8m无防倾倒固定', '一般'),
    ],
    'CD': [
        ('I-F03', 'FIRE-06', '仓储角2具灭火器压力表指针不在绿区', None),
        ('I-F04', 'EMER-02', '仓储角应急照明1盏不亮', None),
        ('I-E02', 'ELEC-03', '吧台区域私接排插超负荷', None),
        ('I-P01', 'PPE-01', '仓储角员工搬运未配发劳保手套', None),
        ('I-S02', 'SIGN-02', '月度安全巡检记录缺失2个月（9-10月）', None),
        ('I-ST3', 'STORE-04', '仓储角消防通道堆放待上架纸箱与促销物料', '一般'),
    ],
    'SZ': [
        ('I-F02', 'FIRE-03', '仓储角安全出口堆放货物锁闭', '较大'),
        ('I-E02', 'ELEC-04', '收银台插排进水受潮未断电处理仍在使用', None),
        ('I-M01', 'EMER-03', '应急预案未更新（仍为2024版）', None),
        ('I-ST1', 'STORE-02', '婴儿车试乘区护栏缺失1段', None),
    ],
}

# 不适用噪声：(fac,item_id)->原因；判定=不适用的行不生成缺陷但计入已检项数
NA_ITEMS = {
    ('DC', 'I-P03'): '分拣中心无>2m高位取货作业，该项不适用',
    ('HB', 'I-P04'): '华北仓噪音低于85dB且无化学品接触岗位，该项不适用',
    ('HN', 'I-P04'): '华南仓噪音低于85dB且无化学品接触岗位，该项不适用',
    ('SH', 'I-ST3'): '旗舰店奶粉/辅食全部冷藏柜管理、常温散装无库存，该项并入冷藏管理不单列',
}

# 缺检项（覆盖率缺口）：适用但巡检记录中无行
MISSING_ITEMS = {
    ('HB', 'I-V04'): '华北仓充电区管理未列入本次巡检计划执行',
    ('DC', 'I-C04'): '分拣中心废弃物与电池管理未列入本次巡检计划执行',
    ('CW', 'I-M04'): '冷链仓消防与应急演练由物业统一组织，本次我方巡检未单列',
    ('CW', 'I-S02'): '冷链仓巡检记录完整性未列入本次巡检计划执行',
    ('SZ', 'I-ST3'): '深圳社区店仓储角与补货通道未列入本次巡检计划执行',
}

# 检查区域池（按设施，缺陷行轮换取用）
ZONES = {
    'HD': ['A区高位货架区', 'B区纸尿裤存储区', 'C区大件仓储区', 'D区退货处理区',
           '拣货打包区', '充电区', '配电房', '化学品暂存区', '员工通道'],
    'HN': ['A区存储区', 'B区拣货区', '收货区', '充电区', '配电房', '化学品区', '退货区'],
    'HB': ['A区货架区', 'B区bulk存储区', '拣货区', '充电区', '配电房', '化学品暂存区'],
    'DC': ['分拣区', '打包区', '充电区', '配电房', '退货区', '作业通道'],
    'CW': ['冷库A区', '冷库B区', '收货区', '充电区', '配电房', '月台通道'],
    'SH': ['展示区', '试乘区', '收银台', '仓储角', '前台'],
    'CD': ['展示区', '试乘区', '收银台', '仓储角', '前台'],
    'SZ': ['展示区', '试乘区', '收银台', '仓储角'],
}

# ============================================================
# 历史缺陷台账（附件04 Sheet1）：2025-08~10季度检查及复查
# (编号, 设施, 检查类别, 检查项, 情形码, 发现日期, 整改状态, 备注)
# 整改状态: 已闭环(复查合格) / 整改中 / 逾期未整改 / 复查不合格-复发
# ============================================================
HISTORY = [
    ('H-01', 'HD', '消防安全',     'I-F01', 'FIRE-02', date(2025, 9, 20),  '整改中',             '通道占用整改中'),
    ('H-02', 'HD', '叉车车辆',     'I-V01', 'VEH-01',  date(2025, 8, 10),  '逾期未整改',         '叉车年检逾期未完成'),
    ('H-03', 'HD', '环境与卫生',   'I-N01', 'ENV-01',  date(2025, 9, 15),  '已闭环(复查合格)',   '地面已清理复查合格'),
    ('H-04', 'HD', '电气安全',     'I-E01', 'ELEC-01', date(2025, 7, 20),  '已闭环(复查合格)',   '配电箱已更换'),
    ('H-05', 'HD', '应急与疏散',   'I-M01', 'EMER-03', date(2025, 9, 8),   '整改中',             '预案张贴整改中'),
    ('H-06', 'HN', '化学品危险品', 'I-C02', 'CHEM-02', date(2025, 10, 5),  '复查不合格-复发',    '混存问题复查不合格复发'),
    ('H-07', 'HN', '叉车车辆',     'I-V03', 'VEH-04',  date(2025, 9, 28),  '整改中',             '行人隔离改造中'),
    ('H-08', 'HN', 'PPE与作业防护','I-P02', 'PPE-03',  date(2025, 10, 10), '已闭环(复查合格)',   '防坠装置已配发'),
    ('H-09', 'HB', '电气安全',     'I-E01', 'ELEC-06', date(2025, 9, 10),  '逾期未整改',         '接地整改逾期'),
    ('H-10', 'HB', '叉车车辆',     'I-V01', 'VEH-01',  date(2025, 8, 25),  '已闭环(复查合格)',   '叉车证件已补齐'),
    ('H-11', 'HB', '化学品危险品', 'I-C01', 'CHEM-01', date(2025, 8, 30),  '已闭环(复查合格)',   'SDS存放已整改'),
    ('H-12', 'DC', '叉车车辆',     'I-V03', 'VEH-04',  date(2025, 10, 12), '整改中',             '隔离设施安装中'),
    ('H-13', 'DC', '应急与疏散',   'I-F02', 'EMER-01', date(2025, 9, 5),   '已闭环(复查合格)',   '出口已解锁'),
    ('H-14', 'DC', '电气安全',     'I-E02', 'ELEC-03', date(2025, 10, 18), '已闭环(复查合格)',   '排插已更换'),
    ('H-15', 'CW', '冷链温控',     'I-N04', 'COLD-03', date(2025, 10, 20), '整改中',             '库温超标处置中'),
    ('H-16', 'CW', '仓储货架',     'I-R04', 'RACK-04', date(2025, 9, 18),  '逾期未整改',         '高位堆垛整改逾期'),
    ('H-17', 'SH', '消防安全',     'I-F01', 'FIRE-02', date(2025, 10, 15), '复查不合格-复发',    '通道占用复发'),
    ('H-18', 'SH', '环境与卫生',   'I-N01', 'ENV-01',  date(2025, 9, 25),  '已闭环(复查合格)',   '积水已清理'),
    ('H-19', 'CD', '电气安全',     'I-E02', 'ELEC-03', date(2025, 10, 8),  '整改中',             '吧台用电整改中'),
    ('H-20', 'SZ', '消防安全',     'I-F02', 'FIRE-03', date(2025, 10, 22), '逾期未整改',         '出口锁闭逾期'),
    ('H-21', 'HB', '仓储货架',     'I-R03', 'RACK-03', date(2025, 10, 25), '已闭环(复查合格)',   '护栏已补装'),
    ('H-22', 'CW', '应急与疏散',   'I-M02', 'EMER-04', date(2025, 9, 30),  '已闭环(复查合格)',   '急救箱已补齐'),
]
HIST_REPEAT_STATUS = {'整改中', '逾期未整改', '复查不合格-复发'}
HIST_NONREPEAT_STATUS = {'已闭环(复查合格)'}

# ============================================================
# 11月整改与复查记录（附件04 Sheet2）：已闭环/待复查/复查不合格
# 键: (fac,item,sit) → dict(整改完成, 复查日期, 复查人, 结论, 说明, 闭环日期, 备注)
# 结论: 合格→已闭环 / 不合格→复查不合格-退回整改 / 待复查→待复查
# ============================================================
VERIFY_REC = {
    ('HD', 'I-F01', 'FIRE-01'): dict(done=date(2025, 11, 9),  vdate=date(2025, 11, 12), result='不合格',
        note='整改后通道再次被占用，退回重新整改', closed=None,
        remark='重新整改期限2025-11-17，再次复查截至2025-11-20；截至基准日尚无再次复查记录'),
    ('HD', 'I-E01', 'ELEC-01'): dict(done=date(2025, 11, 11), vdate=date(2025, 11, 14), result='合格',
        note='配电箱已更换并复测合格', closed=date(2025, 11, 14), remark=''),
    ('HD', 'I-N01', 'ENV-01'): dict(done=date(2025, 11, 13), vdate=date(2025, 11, 17), result='合格',
        note='地面油污已清理，复查合格', closed=date(2025, 11, 17), remark=''),
    ('HD', 'I-P01', 'PPE-01'): dict(done=date(2025, 11, 19), vdate=date(2025, 11, 22), result='合格',
        note='劳保手套已补齐配发', closed=date(2025, 11, 22), remark=''),
    ('HD', 'I-S02', 'SIGN-04'): dict(done=date(2025, 11, 20), vdate=None, result='待复查',
        note='库位标识已补齐，待复查', closed=None, remark=''),
    ('HN', 'I-F02', 'FIRE-03'): dict(done=date(2025, 11, 15), vdate=date(2025, 11, 18), result='合格',
        note='安全出口已解锁并恢复疏散指示', closed=date(2025, 11, 18), remark=''),
    ('HN', 'I-V03', 'VEH-04'): dict(done=date(2025, 11, 20), vdate=date(2025, 11, 24), result='合格',
        note='行人隔离护栏已安装', closed=date(2025, 11, 24), remark=''),
    ('HN', 'I-C02', 'CHEM-02'): dict(done=date(2025, 11, 22), vdate=None, result='待复查',
        note='锂电产品已分区存放，待复查', closed=None, remark=''),
    ('DC', 'I-E02', 'ELEC-03'): dict(done=date(2025, 11, 24), vdate=None, result='待复查',
        note='私接排插已拆除，待复查', closed=None, remark=''),
    ('CW', 'I-N01', 'ENV-01'): dict(done=date(2025, 11, 27), vdate=None, result='待复查',
        note='月台积水冰碴已清理，待复查', closed=None, remark=''),
}

# ============================================================
# 巡检记录构建：每设施按检查项目录生成行
# ============================================================
def applicable_items(fac):
    return [it for it in ITEM.values() if item_applies(it, fac)]


def build_checks():
    """返回 {fac: [row,...]}；row=dict(item,cat,name,zone,verdict,sit,desc,insp_sev,photo,date)
    verdict ∈ {符合, 不符合, 不适用}
    """
    rows = {}
    seq = {f: 0 for f in FAC_ORDER}
    for fac in FAC_ORDER:
        recs = []
        fdate = FAC[fac]['inspect']
        dmap = {}
        for iid, sit, desc, insp in FAC_DEFECTS.get(fac, []):
            dmap.setdefault(iid, []).append((sit, desc, insp))
        zones = ZONES[fac]
        zi = 0
        for it in ITEM.values():
            iid = it['id']
            if not item_applies(it, fac):
                continue
            if (fac, iid) in MISSING_ITEMS:
                continue
            zone = zones[zi % len(zones)]
            zi += 1
            if (fac, iid) in NA_ITEMS:
                recs.append(dict(item=iid, cat=it['cat'], name=it['name'], zone=zone,
                                 verdict='不适用', sit='', desc=NA_ITEMS[(fac, iid)],
                                 insp_sev='', photo='', date=fdate))
                continue
            defects = dmap.get(iid, [])
            if not defects:
                recs.append(dict(item=iid, cat=it['cat'], name=it['name'], zone=zone,
                                 verdict='符合', sit='', desc='检查合格',
                                 insp_sev='', photo='', date=fdate))
                continue
            for sit, desc, insp in defects:
                seq[fac] += 1
                recs.append(dict(item=iid, cat=it['cat'], name=it['name'], zone=zone,
                                 verdict='不符合', sit=sit, desc=desc,
                                 insp_sev=insp or SIT_LEVEL[sit],
                                 photo=f'{fac}-P{seq[fac]:03d}', date=fdate))
        rows[fac] = recs
    return rows


CHECKS = build_checks()


# ============================================================
# 缺陷登记表：编号 SAF-001 起，按附件02(HD→HN→HB→DC→CW)→附件03(SH→CD→SZ)
# 行序=巡检记录行序（检查项目录顺序）
# ============================================================
def owner_for(cat, fac):
    dept, person = RESP[cat]
    if cat == '门店专项':
        return dept, FAC[fac]['manager']
    return dept, person


def build_register():
    reg = []
    n = 0
    for fac in FAC_ORDER:
        fdate = FAC[fac]['inspect']
        for r in CHECKS[fac]:
            if r['verdict'] != '不符合':
                continue
            n += 1
            lvl = SIT_LEVEL[r['sit']]
            plan = fdate + timedelta(days=SLA_DAYS[lvl])
            vplan = plan + timedelta(days=VSL_DAYS[lvl])
            dept, person = owner_for(r['cat'], fac)
            # 历史匹配：同设施+同检查项+同情形码，巡检日前90天内
            win_start = fdate - timedelta(days=90)
            hist = [h for h in HISTORY
                    if h[1] == fac and h[3] == r['item'] and h[4] == r['sit']
                    and win_start <= h[5] <= fdate]
            repeat = any(h[6] in HIST_REPEAT_STATUS for h in hist)
            vrec = VERIFY_REC.get((fac, r['item'], r['sit']))
            if vrec:
                if vrec['result'] == '合格':
                    status = '已闭环'
                elif vrec['result'] == '不合格':
                    status = '复查不合格-退回整改'
                else:
                    status = '待复查'
            else:
                status = '未闭环-已到期' if plan < BASELINE else '未闭环-未到期'
            reg.append(dict(no=f'SAF-{n:03d}', fac=fac, cat=r['cat'], item=r['item'],
                            item_name=r['name'], zone=r['zone'], sit=r['sit'],
                            sit_desc=SITUATIONS[r['sit']][0], level=lvl,
                            desc=r['desc'], insp_sev=r['insp_sev'], photo=r['photo'],
                            date=fdate, dept=dept, owner=person,
                            sla=SLA_DAYS[lvl], plan=plan, vmode=VERIFY_MODE[lvl],
                            verifier=FAC[fac]['verifier'], vplan=vplan,
                            status=status, vrec=vrec,
                            repeat=repeat, hist_ids=[h[0] for h in hist]))
    return reg


REGISTER = build_register()

# ============================================================
# xlsx 公共
# ============================================================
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


# ============================================================
# 附件01：设施台账与月度巡检计划
# ============================================================
def build_attachment1():
    wb, ws = new_book()
    ws.title = '设施台账'
    rows = [(f['code'], f['name'], f['ftype'], f['city'], f['area'], f['staff'],
             f['forklifts'], f['inspect'].isoformat(), f['verifier'],
             f['manager'] or '—')
            for f in FACILITIES]
    write_table(ws, f'{BRAND} · 附件01 设施台账（2025年11月月度安全巡检覆盖8处设施）',
                ['设施代码', '设施名称', '设施类型', '所在城市', '面积(m²)', '员工数',
                 '叉车/牵引车台数', '巡检日期', '复查负责人', '门店店长'],
                rows, [10, 14, 14, 10, 10, 9, 14, 12, 12, 10],
                )
    ws = wb.create_sheet('月度巡检计划')
    rows = []
    for f in FACILITIES:
        n_app = len(applicable_items(f['code']))
        n_chk = len([r for r in CHECKS[f['code']]])
        rows.append((f['code'], f['name'], f['inspect'].isoformat(), '安全管理部巡检组',
                     f['verifier'], n_app, n_chk, '已完成'))
    write_table(ws, '2025年11月月度安全巡检计划（巡检窗口2025-11-05~11-27）',
                ['设施代码', '设施名称', '巡检日期', '巡检组', '复查负责人',
                 '应检项数', '实检记录行数', '巡检状态'],
                rows, [10, 14, 12, 16, 12, 10, 12, 10])
    ws = wb.create_sheet('检查项目录')
    scope_name = {ALLF: '全部设施', 'LOGI': '仓储冷链设施（华东/华南/华北仓、分拣中心、冷链仓）',
                  'CW': '仅冷链仓', 'ST': '门店（上海/成都/深圳）'}
    rows = [(it[0], it[1], it[2], scope_name[it[3]], '、'.join(it[4])) for it in ITEMS]
    write_table(ws, f'{BRAND} · 2025年11月安全巡检检查项目录（{len(ITEMS)}项）',
                ['检查项编号', '检查类别', '检查项', '适用设施范围', '合法情形码'],
                rows, [10, 14, 24, 40, 44])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('巡检窗口', '2025-11-05~2025-11-27，8处设施全部完成月度巡检'),
        ('应检项数', '检查项目录中适用该设施的检查项数；判定=不适用的行计入已检'),
        ('实检记录行数', '巡检记录中该设施的记录行数；同一检查项多条缺陷记录计多行'),
        ('复查负责人', '安全管理部指定复查人，不得与缺陷责任人为同一人（DL-04）'),
        ('缺检项', '适用但无巡检记录行的检查项，计入覆盖率缺口（DL-08）'),
    ]
    write_table(ws, '附件01口径说明', ['口径项', '声明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件01_设施台账与月度巡检计划.xlsx'))


# ============================================================
# 附件02：仓储与冷链设施巡检记录（HD/HN/HB/DC/CW）
# 附件03：门店巡检记录（SH/CD/SZ）
# ============================================================
def build_checks_file(facs, fname, title):
    wb, ws = new_book()
    ws.title = '巡检记录'
    rows = []
    seq = 0
    for fac in facs:
        for r in CHECKS[fac]:
            seq += 1
            rows.append((seq, FAC[fac]['name'], r['cat'], r['name'], r['zone'],
                         r['verdict'], r['sit'], r['desc'], r['insp_sev'],
                         r['photo'], r['date'].isoformat()))
    write_table(ws, title,
                ['序号', '设施', '检查类别', '检查项', '检查区域', '判定', '情形码',
                 '客观描述', '检查员建议级别', '照片编号', '巡检日期'],
                rows, [6, 12, 12, 20, 14, 8, 9, 60, 12, 10, 12])
    save_wb(wb, os.path.join(ATT, fname))
    return len(rows)


# ============================================================
# 附件04：历史缺陷台账与整改复查记录
# ============================================================
def build_attachment4():
    wb, ws = new_book()
    ws.title = '历史缺陷台账'
    rows = [(h[0], h[1], FAC[h[1]]['name'], h[2], h[3], h[4], h[5].isoformat(), h[6], h[7])
            for h in HISTORY]
    write_table(ws, f'{BRAND} · 附件04 Sheet1 历史缺陷台账（2025-08~10季度检查及复查，{len(HISTORY)}条）',
                ['历史编号', '设施代码', '设施名称', '检查类别', '检查项', '情形码',
                 '发现日期', '整改状态', '备注'],
                rows, [10, 9, 12, 12, 10, 10, 12, 16, 30])
    ws = wb.create_sheet('11月整改复查记录')
    # 按 SAF 编号排序输出
    bykey = {(d['fac'], d['item'], d['sit']): d for d in REGISTER}
    rows = []
    for (fac, iid, sit), v in sorted(VERIFY_REC.items(),
                                     key=lambda kv: bykey[kv[0]]['no']):
        d = bykey[(fac, iid, sit)]
        rows.append((d['no'], FAC[fac]['name'], d['level'],
                     v['done'].isoformat(),
                     v['vdate'].isoformat() if v['vdate'] else '—',
                     FAC[fac]['verifier'], v['result'], v['note'],
                     v['closed'].isoformat() if v['closed'] else '—', v['remark'] or '—'))
    write_table(ws, f'2025年11月巡检缺陷整改与复查记录（{len(VERIFY_REC)}条）',
                ['缺陷编号', '设施', '缺陷级别', '整改完成日期', '复查日期', '复查人',
                 '复查结论', '复查说明', '闭环日期', '备注'],
                rows, [10, 12, 9, 12, 12, 10, 10, 40, 12, 50])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('历史台账范围', '2025-08~10季度安全检查及复查记录，快照截至2025-10-31'),
        ('整改状态枚举', '已闭环(复查合格)/整改中/逾期未整改/复查不合格-复发'),
        ('重复缺陷窗口', '同设施+同检查项+同情形码在巡检日期前90天内存在即命中（DL-06）'),
        ('复查结论枚举', '合格→已闭环；不合格→复查不合格-退回整改；待复查→已完成整改待复查'),
        ('闭环日期', '复查结论=合格当日即闭环日期；未闭环项为空'),
    ]
    write_table(ws, '附件04口径说明', ['口径项', '声明'], rows, [16, 100])
    save_wb(wb, os.path.join(ATT, '附件04_历史缺陷台账与整改复查记录.xlsx'))


# ============================================================
# 附件05：缺陷分级与登记规则
# ============================================================
def build_attachment5():
    wb, ws = new_book()
    ws.title = '登记规则DL'
    write_table(ws, f'{BRAND} · 附件05 缺陷分级与登记规则（DL-01~08）',
                ['规则编号', '规则名称', '口径'], DL_RULES, [9, 14, 110])
    ws = wb.create_sheet('分级判定条件')
    rows = [(LEVEL_CRITERIA[0][0], LEVEL_CRITERIA[0][1], LEVEL_CRITERIA[0][2], LEVEL_CRITERIA[0][3]),
            (LEVEL_CRITERIA[1][0], LEVEL_CRITERIA[1][1], LEVEL_CRITERIA[1][2], LEVEL_CRITERIA[1][3]),
            (LEVEL_CRITERIA[2][0], LEVEL_CRITERIA[2][1], LEVEL_CRITERIA[2][2], LEVEL_CRITERIA[2][3])]
    write_table(ws, '缺陷分级判定条件（重大/较大/一般）',
                ['级别', '判定条件', '判定锚点（情形码示例）', '对应处置要求'], rows,
                [8, 50, 70, 40])
    ws = wb.create_sheet('情形码级别矩阵')
    rows = [(code, SITUATIONS[code][0], SITUATIONS[code][1]) for code in SITUATIONS]
    write_table(ws, f'情形码→缺陷级别矩阵（{len(SITUATIONS)}个情形码）',
                ['情形码', '情形描述', '缺陷级别'], rows, [10, 70, 9])
    ws = wb.create_sheet('责任矩阵')
    rows = [(cat, dept, ('该店店长（按设施）' if cat == '门店专项' else person))
            for cat, (dept, person) in RESP.items()]
    write_table(ws, '检查类别→责任部门→责任人矩阵（DL-04）',
                ['检查类别', '责任部门', '责任人'], rows, [16, 14, 30])
    ws = wb.create_sheet('时限与覆盖率口径')
    rows = [
        ('整改时限（DL-03）', '按级别倒排：重大7日、较大15日、一般30日，自巡检发现日期起算；计划完成日=发现日期+时限'),
        ('临时控制（DL-03）', '重大缺陷须在24小时内落实临时控制措施并报安全经理'),
        ('复查时限（DL-07）', '复查计划日=计划完成日+复查时限：重大3日、较大5日、一般7日'),
        ('复查方式（DL-07）', '重大=现场复查（安全经理签认）；较大=现场复查；一般=资料复查'),
        ('复查人（DL-04）', '设施巡检计划指定复查负责人，不得与该缺陷责任人为同一人'),
        ('复查状态枚举', '已闭环/待复查/复查不合格-退回整改/未闭环-未到期/未闭环-已到期'),
        ('覆盖率口径（DL-08）', '设施覆盖率=已检项数÷应检项数；已检项数按不同检查项数计（同项多缺陷计1项，不适用行计入已检）'),
        ('缺陷编号（DL-05）', 'SAF-001起，按附件02→03顺序+文件内行序连续编号'),
        ('重复缺陷（DL-06）', '同设施+同检查项+同情形码在巡检日前90天内历史台账存在且状态∈{整改中,逾期未整改,复查不合格-复发}'),
    ]
    write_table(ws, '整改时限/复查/覆盖率口径汇总', ['口径项', '声明'], rows, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件05_缺陷分级与登记规则.xlsx'))


# ============================================================
# 交付物：《2025年11月安全巡检缺陷台账》
# ============================================================
def build_deliverable():
    # 统计量
    lvl_dist = OrderedDict()
    fac_dist = OrderedDict()
    cat_dist = OrderedDict()
    for d in REGISTER:
        lvl_dist[d['level']] = lvl_dist.get(d['level'], 0) + 1
        fac_dist[d['fac']] = fac_dist.get(d['fac'], 0) + 1
        cat_dist[d['cat']] = cat_dist.get(d['cat'], 0) + 1
    repeats = [d for d in REGISTER if d['repeat']]
    hits_nonrepeat = [d for d in REGISTER if d['hist_ids'] and not d['repeat']]
    # Sheet2 状态分布
    st_dist = {}
    for d in REGISTER:
        st_dist[d['status']] = st_dist.get(d['status'], 0) + 1
    # 判定分布
    verdicts = {}
    for f in FAC_ORDER:
        for r in CHECKS[f]:
            verdicts[r['verdict']] = verdicts.get(r['verdict'], 0) + 1
    total_rows = sum(len(CHECKS[f]) for f in FAC_ORDER)
    n_att2 = sum(len(CHECKS[f]) for f in ['HD', 'HN', 'HB', 'DC', 'CW'])
    n_att3 = sum(len(CHECKS[f]) for f in ['SH', 'CD', 'SZ'])
    n_insp_mm = sum(1 for d in REGISTER if d['insp_sev'] != d['level'])
    n_under = sum(1 for d in REGISTER if LEVEL_ORDER[d['insp_sev']] > LEVEL_ORDER[d['level']])
    n_over = n_insp_mm - n_under
    # 覆盖率
    cov_rows = []
    tot_app = tot_chk = 0
    for f in FACILITIES:
        code = f['code']
        n_app = len(applicable_items(code))
        n_chk = len({r['item'] for r in CHECKS[code]})
        missing = sorted(i for (fc, i) in MISSING_ITEMS if fc == code)
        cov_rows.append((code, f['name'], n_app, n_chk, n_app - n_chk,
                         f'{n_chk}/{n_app}',
                         f'{n_chk/n_app*100:.1f}%', '、'.join(missing) if missing else '无'))
        tot_app += n_app
        tot_chk += n_chk
    n_def = len(REGISTER)
    n_insp_mismatch = n_insp_mm

    wb, ws = new_book()
    ws.title = '总览'
    lvl_str = '、'.join(f'{k}{v}条' for k, v in lvl_dist.items())
    fac_str = '、'.join(f'{FAC[c]["name"]}{fac_dist.get(c,0)}' for c in FAC_ORDER)
    rows = [
        ('台账基准日', BASELINE.isoformat()),
        ('巡检窗口', f'{WINDOW_START.isoformat()}~{WINDOW_END.isoformat()}（8处设施）'),
        ('巡检记录', f'附件02仓储与冷链{n_att2}行+附件03门店{n_att3}行={total_rows}行；'
                     f'判定=不符合{n_def}行→缺陷{n_def}条；'
                     f'符合{verdicts.get("符合",0)}行、不适用{verdicts.get("不适用",0)}行不生成'),
        ('缺陷总数', f'{n_def}条'),
        ('级别分布', f'{lvl_str}'),
        ('设施分布', fac_str),
        ('重复缺陷', f'{len(repeats)}条（命中历史台账且状态∈整改中/逾期未整改/复查不合格-复发）'),
        ('复查闭环', f"已闭环{st_dist.get('已闭环',0)}条/待复查{st_dist.get('待复查',0)}条/"
                    f"复查不合格-退回整改{st_dist.get('复查不合格-退回整改',0)}条/"
                    f"未闭环{st_dist.get('未闭环-已到期',0)+st_dist.get('未闭环-未到期',0)}条"
                    f"（其中已到期未闭环{st_dist.get('未闭环-已到期',0)}条、"
                    f"未到期{st_dist.get('未闭环-未到期',0)}条）"),
        ('检查覆盖率', f'已检{tot_chk}/应检{tot_app}={tot_chk/tot_app*100:.1f}%，缺检{tot_app-tot_chk}项'),
        ('检查员建议纠正', f'{n_insp_mismatch}条缺陷检查员建议级别与矩阵级别不一致'
                          f'（{n_under}条低估、{n_over}条高估），均按矩阵纠正'),
    ]
    write_table(ws, f'{BRAND} · 《2025年11月安全巡检缺陷台账》Sheet1 总览',
                ['字段', '内容'], rows, [16, 110])

    ws = wb.create_sheet('缺陷台账明细')
    rows = []
    for d in REGISTER:
        v = d['vrec']
        rows.append((d['no'], FAC[d['fac']]['name'], d['cat'], d['item'], d['item_name'],
                     d['zone'], d['sit'], d['level'], d['desc'], d['insp_sev'], d['photo'],
                     d['date'].isoformat(), d['dept'], d['owner'], d['sla'],
                     d['plan'].isoformat(), TEMP_CTRL[d['level']], d['vmode'],
                     d['verifier'], d['vplan'].isoformat(), d['status'],
                     v['vdate'].isoformat() if v and v['vdate'] else '—',
                     v['result'] if v else '—',
                     v['closed'].isoformat() if v and v['closed'] else '—',
                     '是' if d['repeat'] else '否', '、'.join(d['hist_ids']) if d['hist_ids'] else '—'))
    write_table(ws, 'Sheet2 缺陷台账明细（74条，SAF-001~074）',
                ['缺陷编号', '设施', '检查类别', '检查项编号', '检查项', '检查区域',
                 '情形码', '缺陷级别', '缺陷描述', '检查员建议级别', '照片编号', '巡检日期',
                 '责任部门', '责任人', '整改时限(天)', '计划完成日', '临时控制要求',
                 '复查方式', '复查人', '复查计划日', '复查状态', '实际复查日', '复查结论',
                 '闭环日期', '重复缺陷', '命中历史编号'],
                rows, [9, 11, 11, 9, 18, 12, 9, 8, 52, 11, 9, 11, 11, 9, 10, 11, 26, 14, 9, 11, 16, 11, 9, 11, 9, 12])

    ws = wb.create_sheet('分级分类统计')
    rows = [
        ('缺陷总数', f'{n_def}条', ''),
        ('级别分布', '、'.join(f'{k}×{lvl_dist.get(k,0)}' for k in ['重大', '较大', '一般']), ''),
        ('设施×级别', '', ''),
    ]
    for c in FAC_ORDER:
        sub = {k: 0 for k in ['重大', '较大', '一般']}
        for d in REGISTER:
            if d['fac'] == c:
                sub[d['level']] += 1
        rows.append((FAC[c]['name'], f"重大{sub['重大']}/较大{sub['较大']}/一般{sub['一般']}（共{fac_dist[c]}条）", ''))
    rows.append(('检查类别分布', '、'.join(f'{k}{v}' for k, v in cat_dist.items()), ''))
    write_table(ws, 'Sheet3 缺陷分级与分类统计（各分组计数之和=缺陷总数）',
                ['统计项', '结果', '备注'], rows, [16, 80, 30])

    ws = wb.create_sheet('整改复查计划')
    plan_dist = {}
    for d in REGISTER:
        plan_dist[d['plan'].isoformat()] = plan_dist.get(d['plan'].isoformat(), 0) + 1
    vplan_dist = {}
    for d in REGISTER:
        vplan_dist[d['vplan'].isoformat()] = vplan_dist.get(d['vplan'].isoformat(), 0) + 1
    rows = [
        ('整改时限规则', '重大7日/较大15日/一般30日（自巡检发现日起算，DL-03）', ''),
        ('计划完成日分布', '、'.join(f'{k}:{v}条' for k, v in sorted(plan_dist.items())), ''),
        ('复查计划日分布', '、'.join(f'{k}:{v}条' for k, v in sorted(vplan_dist.items())), ''),
        ('已到期未闭环', f'{st_dist.get("未闭环-已到期",0)}条（计划完成日早于基准日2025-11-30且未闭环）',
         '、'.join(d['no'] for d in REGISTER if d['status'] == '未闭环-已到期')),
        ('未到期未闭环', f'{st_dist.get("未闭环-未到期",0)}条', ''),
        ('复查不合格退回', 'SAF-001：复查不合格退回整改，重新整改期限2025-11-17、再次复查截至2025-11-20', ''),
    ]
    write_table(ws, 'Sheet4 整改时限与复查计划统计',
                ['统计项', '结果', '说明'], rows, [18, 90, 60])

    ws = wb.create_sheet('复查闭环记录')
    rows = []
    for d in REGISTER:
        if d['vrec']:
            v = d['vrec']
            rows.append((d['no'], FAC[d['fac']]['name'], d['level'], d['item_name'],
                         v['done'].isoformat(), v['vdate'].isoformat() if v['vdate'] else '—',
                         d['verifier'], v['result'], v['note'],
                         v['closed'].isoformat() if v['closed'] else '—', d['status']))
    write_table(ws, 'Sheet5 复查闭环台账（附件04 Sheet2对应10条）',
                ['缺陷编号', '设施', '级别', '检查项', '整改完成日', '复查日', '复查人',
                 '复查结论', '复查说明', '闭环日', '台账复查状态'],
                rows, [9, 11, 7, 20, 11, 11, 9, 10, 36, 11, 18])

    ws = wb.create_sheet('覆盖率与重复缺陷')
    rows = [(r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7]) for r in cov_rows]
    rows.append(('合计', '—', tot_app, tot_chk, tot_app - tot_chk,
                 f'{tot_chk}/{tot_app}', f'{tot_chk/tot_app*100:.1f}%', '缺检项见各设施行'))
    write_table(ws, 'Sheet6 检查覆盖率统计（DL-08）',
                ['设施', '名称', '应检项数', '已检项数', '缺检项数', '覆盖率(已检/应检)', '覆盖率', '缺检项清单'],
                rows, [9, 14, 10, 10, 10, 14, 9, 50])
    ws2 = wb.create_sheet('重复缺陷清单')
    rep_rows = [(d['no'], FAC[d['fac']]['name'], d['item_name'], d['sit'],
                 '、'.join(d['hist_ids'])) for d in repeats]
    write_table(ws2, f'重复缺陷清单（{len(repeats)}条，DL-06）',
                ['缺陷编号', '设施', '检查项', '情形码', '命中历史编号'], rep_rows,
                [9, 11, 20, 10, 18])
    ws3 = wb.create_sheet('重复缺陷判定说明')
    note_rows = [
        ('命中历史但不算重复', f'{len(hits_nonrepeat)}条：' + '、'.join(d['no'] for d in hits_nonrepeat) +
         '（历史状态=已闭环(复查合格)，DL-06不计入）'),
        ('超出90天窗口', 'SAF-005（华东仓 I-E01 ELEC-01）命中H-04但发现日期2025-07-20早于窗口下限2025-08-07，不计入'),
        ('复查状态分布', '、'.join(f'{k}×{v}' for k, v in sorted(st_dist.items()))),
    ]
    write_table(ws3, '重复缺陷判定说明', ['口径项', '说明'], note_rows, [18, 110])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('缺陷总数', '判定=不符合的行数74→缺陷74条；符合132行、不适用4行不生成（DL-01）'),
        ('缺陷级别', '以情形码→级别矩阵为唯一依据；检查员建议级别不作为判定依据（DL-02）'),
        ('责任人', '按检查类别→责任部门→责任人矩阵；门店专项类责任人=该店店长（DL-04）'),
        ('整改时限', '按级别倒排：重大7日/较大15日/一般30日，自巡检发现日起算（DL-03）'),
        ('复查计划', '复查方式按级别；复查计划日=计划完成日+复查时限（重大3/较大5/一般7日）（DL-07）'),
        ('复查闭环', '结合附件04 Sheet2整改复查记录判定复查状态；未闭环按计划完成日与基准日判定未到期/已到期'),
        ('重复缺陷', '同设施+同检查项+同情形码在巡检日前90天内历史台账存在且状态∈{整改中,逾期未整改,复查不合格-复发}（DL-06）'),
        ('检查覆盖率', '已检项数=巡检记录中不同检查项数（同项多缺陷计1项，不适用行计入已检）；应检项数=适用检查项数（DL-08）'),
        ('可复算性', '全部结论可由附件01~05按DL-01~08复算'),
    ]
    write_table(ws, '台账口径说明', ['口径项', '声明'], rows, [14, 110])
    save_wb(wb, os.path.join(DEL, '2025年11月安全巡检缺陷台账.xlsx'))


# ============================================================
# stats.json
# ============================================================
def write_stats():
    lvl_dist = OrderedDict()
    fac_dist = OrderedDict()
    cat_dist = OrderedDict()
    for d in REGISTER:
        lvl_dist[d['level']] = lvl_dist.get(d['level'], 0) + 1
        fac_dist[d['fac']] = fac_dist.get(d['fac'], 0) + 1
        cat_dist[d['cat']] = cat_dist.get(d['cat'], 0) + 1
    st_dist = {}
    for d in REGISTER:
        st_dist[d['status']] = st_dist.get(d['status'], 0) + 1
    cov = []
    tot_app = tot_chk = 0
    for f in FACILITIES:
        code = f['code']
        n_app = len(applicable_items(code))
        n_chk = len({r['item'] for r in CHECKS[code]})
        cov.append({'fac': code, 'name': f['name'], 'applicable': n_app,
                    'checked': n_chk, 'missing': n_app - n_chk,
                    'rate': round(n_chk / n_app, 4),
                    'missing_items': sorted(i for (fc, i) in MISSING_ITEMS if fc == code)})
        tot_app += n_app
        tot_chk += n_chk
    verdicts = {}
    for f in FAC_ORDER:
        for r in CHECKS[f]:
            verdicts[r['verdict']] = verdicts.get(r['verdict'], 0) + 1
    row_total = sum(len(CHECKS[f]) for f in FAC_ORDER)
    n_def = len(REGISTER)
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 2025年11月月度安全巡检缺陷台账：8处设施巡检记录圈定缺陷+情形码矩阵分级+责任人+整改时限倒排+复查计划字段化+复查闭环+检查覆盖率+重复缺陷判定',
        'brand': BRAND,
        'meta': {
            'meta_hit': True,
            'industry': '零售电商',
            'ability_options_source': '参考包7705056920055172879 ability文本4个条目，去除旧后缀[4/6]后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'period': {
            'inspection_window': [WINDOW_START.isoformat(), WINDOW_END.isoformat()],
            'baseline': BASELINE.isoformat(),
            'facilities': [{'code': f['code'], 'name': f['name'], 'inspect': f['inspect'].isoformat(),
                            'verifier': f['verifier']} for f in FACILITIES],
        },
        'rules': {
            'levels': ['重大', '较大', '一般'],
            'sla_days': SLA_DAYS,
            'verify_days': VSL_DAYS,
            'verify_mode': VERIFY_MODE,
            'n_situations': len(SITUATIONS),
            'n_items': len(ITEMS),
        },
        'checks': {
            'total_rows': row_total,
            'by_facility': {f: len(CHECKS[f]) for f in FAC_ORDER},
            'verdicts': verdicts,
            'defect_rows': n_def,
            'na_rows': verdicts.get('不适用', 0),
            'pass_rows': verdicts.get('符合', 0),
        },
        'register': {
            'total': n_def,
            'level_dist': dict(lvl_dist),
            'facility_dist': dict(fac_dist),
            'category_dist': dict(cat_dist),
            'per_defect': [
                {'no': d['no'], 'fac': d['fac'], 'item': d['item'], 'sit': d['sit'],
                 'level': d['level'], 'plan': d['plan'].isoformat(), 'vplan': d['vplan'].isoformat(),
                 'status': d['status'], 'repeat': d['repeat'], 'hist_ids': d['hist_ids'],
                 'insp_sev': d['insp_sev'], 'dept': d['dept'], 'owner': d['owner']}
                for d in REGISTER],
        },
        'repeats': {
            'repeat_ids': [d['no'] for d in REGISTER if d['repeat']],
            'nonrepeat_hit_ids': [d['no'] for d in REGISTER if d['hist_ids'] and not d['repeat']],
            'outside_window': ['SAF-005'],
            'n_history': len(HISTORY),
        },
        'closed_loop': {
            'status_dist': dict(st_dist),
            'closed': [d['no'] for d in REGISTER if d['status'] == '已闭环'],
            'pending': [d['no'] for d in REGISTER if d['status'] == '待复查'],
            'rejected': [d['no'] for d in REGISTER if d['status'] == '复查不合格-退回整改'],
            'overdue_open': [d['no'] for d in REGISTER if d['status'] == '未闭环-已到期'],
            'ontrack_open': [d['no'] for d in REGISTER if d['status'] == '未闭环-未到期'],
        },
        'coverage': {
            'per_facility': cov,
            'total_applicable': tot_app,
            'total_checked': tot_chk,
            'total_missing': tot_app - tot_chk,
            'overall_rate': round(tot_chk / tot_app, 4),
        },
        'inspector_mismatch': {
            'count': sum(1 for d in REGISTER if d['insp_sev'] != d['level']),
            'under': [d['no'] for d in REGISTER if LEVEL_ORDER[d['insp_sev']] > LEVEL_ORDER[d['level']]],
            'over': [d['no'] for d in REGISTER if LEVEL_ORDER[d['insp_sev']] < LEVEL_ORDER[d['level']]],
        },
        'equations': {
            'defects': f"{n_def}={sum(1 for f in FAC_ORDER for r in CHECKS[f] if r['verdict']=='不符合')}",
            'levels': f"{n_def}={lvl_dist.get('重大',0)}+{lvl_dist.get('较大',0)}+{lvl_dist.get('一般',0)}",
            'rows': f"{row_total}=附件02({sum(len(CHECKS[f]) for f in ['HD','HN','HB','DC','CW'])})+附件03({sum(len(CHECKS[f]) for f in ['SH','CD','SZ'])})",
            'verdicts': f"{row_total}={verdicts.get('符合',0)}+{verdicts.get('不符合',0)}+{verdicts.get('不适用',0)}",
            'coverage': f"{tot_chk}/{tot_app}={tot_chk/tot_app*100:.1f}%",
        },
        'boundary_cases': [
            'SAF-001（重大FIRE-01）：复查不合格-退回整改，重新整改期限2025-11-17、再次复查截至2025-11-20',
            'SAF-005（重大ELEC-01）：命中H-04但发现日期2025-07-20超出90天窗口下限2025-08-07，不算重复',
            'SAF-016/026/032/033/035/039/040/054/063：命中历史台账但历史状态=已闭环(复查合格)，不算重复',
            '重复缺陷12条：SAF-002/011/014/023/024/029/043/051/057/059/067/071',
            '缺检5项：HB-I-V04、DC-I-C04、CW-I-M04、CW-I-S02、SZ-I-ST3',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


# ============================================================
# validate：关键数字断言（gen_data 自洽证据）
# ============================================================
def validate():
    n = len(REGISTER)
    assert n == 74, f'缺陷总数应=74，实际{n}'
    assert REGISTER[0]['no'] == 'SAF-001' and REGISTER[-1]['no'] == 'SAF-074'
    assert [d['no'] for d in REGISTER] == [f'SAF-{i:03d}' for i in range(1, 75)]
    # 级别分布
    ld = {}
    for d in REGISTER:
        ld[d['level']] = ld.get(d['level'], 0) + 1
    assert ld == {'重大': 6, '较大': 38, '一般': 30}, ld
    # 设施分布
    fd = {}
    for d in REGISTER:
        fd[d['fac']] = fd.get(d['fac'], 0) + 1
    assert fd == {'HD': 16, 'HN': 11, 'HB': 11, 'DC': 10, 'CW': 10, 'SH': 6, 'CD': 6, 'SZ': 4}, fd
    # 情形码合法性
    for d in REGISTER:
        assert d['sit'] in ITEM[d['item']]['sits'], f"{d['no']} 情形码{d['sit']}不属于{d['item']}合法集合"
        assert d['level'] == SIT_LEVEL[d['sit']]
    # 时限/复查计划日
    for d in REGISTER:
        fdate = FAC[d['fac']]['inspect']
        assert d['plan'] == fdate + timedelta(days=SLA_DAYS[d['level']])
        assert d['vplan'] == d['plan'] + timedelta(days=VSL_DAYS[d['level']])
    # 复查状态分布
    sd = {}
    for d in REGISTER:
        sd[d['status']] = sd.get(d['status'], 0) + 1
    assert sd == {'已闭环': 5, '待复查': 4, '复查不合格-退回整改': 1,
                  '未闭环-已到期': 18, '未闭环-未到期': 46}, sd
    # 重复缺陷
    rep = [d['no'] for d in REGISTER if d['repeat']]
    assert rep == ['SAF-002', 'SAF-011', 'SAF-014', 'SAF-023', 'SAF-024', 'SAF-029',
                   'SAF-043', 'SAF-051', 'SAF-057', 'SAF-059', 'SAF-067', 'SAF-071'], rep
    hits = [d['no'] for d in REGISTER if d['hist_ids'] and not d['repeat']]
    assert hits == ['SAF-016', 'SAF-026', 'SAF-032', 'SAF-033', 'SAF-035',
                    'SAF-039', 'SAF-040', 'SAF-054', 'SAF-063'], hits
    # SAF-005 命中历史但超窗 → hist_ids 应为空
    d005 = next(d for d in REGISTER if d['no'] == 'SAF-005')
    assert d005['hist_ids'] == [] and not d005['repeat']
    # 检查覆盖率
    cov = {f['code']: (len(applicable_items(f['code'])),
                       len({r['item'] for r in CHECKS[f['code']]})) for f in FACILITIES}
    assert cov['HD'] == (32, 32) and cov['HN'] == (32, 32) and cov['HB'] == (32, 31)
    assert cov['DC'] == (32, 31) and cov['CW'] == (34, 32)
    assert cov['SH'] == (17, 17) and cov['CD'] == (17, 17) and cov['SZ'] == (17, 16)
    tot_app = sum(a for a, _ in cov.values())
    tot_chk = sum(c for _, c in cov.values())
    assert tot_app == 213 and tot_chk == 208
    # 行数
    total_rows = sum(len(CHECKS[f]) for f in FAC_ORDER)
    assert total_rows == 210, total_rows
    verdicts = {}
    for f in FAC_ORDER:
        for r in CHECKS[f]:
            verdicts[r['verdict']] = verdicts.get(r['verdict'], 0) + 1
    assert verdicts == {'符合': 132, '不符合': 74, '不适用': 4}, verdicts
    # 检查员建议纠正
    mm = [d for d in REGISTER if d['insp_sev'] != d['level']]
    assert len(mm) == 10, len(mm)
    assert sum(1 for d in mm if LEVEL_ORDER[d['insp_sev']] > LEVEL_ORDER[d['level']]) == 9
    assert sum(1 for d in mm if LEVEL_ORDER[d['insp_sev']] < LEVEL_ORDER[d['level']]) == 1
    # Sheet2 键完整性
    assert len(VERIFY_REC) == 10
    for key in VERIFY_REC:
        assert key in {(d['fac'], d['item'], d['sit']) for d in REGISTER}, key
    print(f'validate OK: 74缺陷 重大{ld["重大"]}/较大{ld["较大"]}/一般{ld["一般"]} '
          f'覆盖率{tot_chk}/{tot_app}={tot_chk/tot_app*100:.1f}% 重复{len(rep)} 闭环状态{sd}')


def main():
    validate()
    build_attachment1()
    n2 = build_checks_file(['HD', 'HN', 'HB', 'DC', 'CW'],
                           '附件02_仓储与冷链设施巡检记录.xlsx',
                           f'{BRAND} · 附件02 仓储与冷链设施巡检记录（2025-11月度，华东/华南/华北仓+分拣中心+冷链仓）')
    n3 = build_checks_file(['SH', 'CD', 'SZ'],
                           '附件03_门店巡检记录.xlsx',
                           f'{BRAND} · 附件03 门店巡检记录（2025-11月度，上海/成都/深圳）')
    print('checks rows: att02=', n2, 'att03=', n3)
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'done tid={TID} defects={len(REGISTER)} rows={n2+n3}')


if __name__ == '__main__':
    main()
