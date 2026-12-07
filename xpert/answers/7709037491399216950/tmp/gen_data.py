#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037491399216950 记录安全检查缺陷（P1 meta_hit=true）
# 场景：棉朵BloomBaby「双11前门店+仓库联合安全检查」——
#   6设施（门店2/仓库3/分拣中心1）×双检查组（安环部自查组A/中安联复核组B）独立检查，
#   跨场景缺陷归集（双记归并/单记标注）+优先级交叉验证（判级一致采信/一致纠正/分歧仲裁）
#   +情形码严重度矩阵定级（一般/较大/重大）+90天窗口重复缺陷判定+整改时限矩阵。
# 全部关键数字由本脚本重算并断言：检查行数、缺陷数、双记/单记、级别分布、
# 交叉验证分布、重复缺陷数、窗口边界。

import json
import os
import sys
from collections import Counter, defaultdict
from datetime import date, timedelta

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all, TITLE_FONT  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037491399216950'
PLATFORM = '棉朵BloomBaby安全管理部'
GROUP_A = '检查组A（安环部自查组）'
GROUP_B = '检查组B（中安联复核组）'
BASE_DATE = '2025-11-03'
WINDOW_DAYS = 90

# ================= 设施台账（6个：门店2/仓库3/分拣中心1） =================
# fid, name, scene, city, area_m2, staff, dateA, dateB, note
FACILITIES = [
    ('S-SH', '上海体验店',     '门店',     '上海',   280,   12, '2025-10-20', '2025-10-27', '国内体验店·静安寺商圈'),
    ('S-CD', '成都体验店',     '门店',     '成都',   320,   14, '2025-10-21', '2025-10-28', '国内体验店·高新区'),
    ('W-HD', '华东仓（嘉兴）', '仓库',     '嘉兴', 12000,   86, '2025-10-22', '2025-10-29', '自营仓·纸尿裤/辅食主仓'),
    ('W-HN', '华南仓（广州）', '仓库',     '广州', 15000,   95, '2025-10-23', '2025-10-30', '自营仓·华南大区履约'),
    ('W-HB', '华北仓（天津）', '仓库',     '天津',  8000,   58, '2025-10-24', '2025-10-31', '自营仓·轻型纸品仓'),
    ('D-YW', '义乌分拣中心',   '分拣中心', '义乌',  6000,   72, '2025-10-25', '2025-11-01', '第三方分拣·跨境小包转运'),
]
FAC = {f[0]: f for f in FACILITIES}
FAC_ORDER = [f[0] for f in FACILITIES]
SCENE_OF = {f[0]: f[2] for f in FACILITIES}
DATE_A = {f[0]: f[6] for f in FACILITIES}
DATE_B = {f[0]: f[7] for f in FACILITIES}

# ================= 检查项目录（21项，6类，52个情形码） =================
# item, name, category, scenes(tuple), situations=[(sit_code, sit_desc, grade)]
ALL = ('门店', '仓库', '分拣中心')
WH = ('仓库', '分拣中心')          # 仓库+分拣中心
STORE = ('门店',)
SORT = ('分拣中心',)
G_MAJOR, G_MID, G_MIN = '重大', '较大', '一般'

ITEMS = [
    # ---- 消防安全 FIRE ----
    ('I-F01', '消防通道与疏散通道畅通性', 'FIRE', ALL, [
        ('FIRE-01', '消防通道被货物/设备完全占用且无替代通道', G_MAJOR),
        ('FIRE-02', '消防通道局部堆放货物但尚可通行', G_MID),
        ('FIRE-03', '疏散指示/通道标识缺失', G_MIN)]),
    ('I-F02', '灭火器配置与有效期', 'FIRE', WH, [
        ('FIRE-04', '灭火器超过检验有效期或压力不足', G_MID),
        ('FIRE-05', '灭火器配置数量不足或缺失', G_MAJOR),
        ('FIRE-06', '灭火器月度检查记录缺失', G_MIN)]),
    ('I-F03', '应急照明与疏散指示', 'FIRE', ALL, [
        ('FIRE-07', '应急照明灯具损坏不亮', G_MID),
        ('FIRE-08', '疏散方向指示标志缺失', G_MIN)]),
    ('I-F04', '防火门与防火分区', 'FIRE', ('门店', '仓库'), [
        ('FIRE-09', '防火门闭门器失效/防火门常开', G_MID),
        ('FIRE-10', '防火门门体损坏无法闭合', G_MAJOR)]),
    # ---- 电气安全 ELEC ----
    ('I-E01', '配电箱与开关柜状态', 'ELEC', ALL, [
        ('ELEC-01', '配电箱带电裸露/箱门变形无法关闭', G_MAJOR),
        ('ELEC-02', '配电箱周边堆放物品阻碍操作', G_MID),
        ('ELEC-03', '配电柜绝缘防护缺失', G_MID)]),
    ('I-E02', '临时用电与插排规范', 'ELEC', ALL, [
        ('ELEC-04', '私拉乱接/插排串联超载', G_MID),
        ('ELEC-05', '电线绝缘破损露铜', G_MAJOR),
        ('ELEC-06', '大功率设备未专线供电', G_MIN)]),
    ('I-E03', '固定电气线路敷设', 'ELEC', ALL, [
        ('ELEC-07', '固定线路绝缘老化破损', G_MAJOR),
        ('ELEC-08', '线槽盖板缺失', G_MIN)]),
    # ---- 作业安全 OPS ----
    ('I-O01', '货架承重与结构状态', 'OPS', WH, [
        ('OPS-01', '货架明显变形/倾斜存在倾覆风险', G_MAJOR),
        ('OPS-02', '货架锚固缺失/螺栓松动', G_MID),
        ('OPS-03', '货架超载存放超出额定承重', G_MID)]),
    ('I-O02', '堆垛规范与通道间距', 'OPS', WH, [
        ('OPS-04', '超高堆垛无防护网/无标识', G_MAJOR),
        ('OPS-05', '堆垛间距不足影响消防通道', G_MIN),
        ('OPS-06', '堆垛标识缺失/不清晰', G_MIN)]),
    ('I-O03', '叉车与搬运设备作业', 'OPS', WH, [
        ('OPS-07', '无证操作/违规作业', G_MAJOR),
        ('OPS-08', '叉车未按期检验/证件过期', G_MID),
        ('OPS-09', '叉车行驶速度超标/视线遮挡', G_MID)]),
    ('I-O04', '分拣输送带安全防护', 'OPS', SORT, [
        ('OPS-10', '输送带防护罩缺失仍运行', G_MAJOR),
        ('OPS-11', '输送带急停装置失效', G_MAJOR),
        ('OPS-12', '输送带急停警示标识缺失', G_MIN)]),
    ('I-O05', '劳动防护用品佩戴', 'OPS', WH, [
        ('OPS-13', '作业人员未按要求佩戴PPE', G_MID),
        ('OPS-14', '特种作业人员无证上岗', G_MAJOR)]),
    # ---- 场地环境 ENV ----
    ('I-V01', '地面防滑与通道清洁', 'ENV', ALL, [
        ('ENV-01', '地面积水/油污存在打滑风险', G_MID),
        ('ENV-02', '通道堆放物品影响通行', G_MID),
        ('ENV-03', '地面破损存在绊倒风险', G_MIN)]),
    ('I-V02', '作业区域照明照度', 'ENV', ('门店', '仓库'), [
        ('ENV-04', '作业区域照度不足', G_MIN),
        ('ENV-05', '灯具损坏/电气裸露', G_MID)]),
    ('I-V03', '安全警示标识', 'ENV', ALL, [
        ('ENV-06', '安全警示标识缺失/模糊不清', G_MIN),
        ('ENV-07', '危险区域未划线隔离', G_MID)]),
    # ---- 母婴专项 BB ----
    ('I-B01', '母婴用品离地防潮存储', 'BB', ALL, [
        ('BB-01', '母婴用品直接落地存储存在受潮风险', G_MID),
        ('BB-02', '存储区温湿度超出标准范围', G_MIN)]),
    ('I-B02', '玩具陈列防倾倒', 'BB', STORE, [
        ('BB-03', '玩具陈列架不稳/超高存在倾倒风险', G_MID),
        ('BB-04', '玻璃/镜面陈列无防护', G_MAJOR)]),
    ('I-B03', '化学品存放管理', 'BB', ALL, [
        ('BB-05', '清洁剂/酒精等化学品未分类上锁存放', G_MAJOR),
        ('BB-06', '化学品SDS/MSDS资料缺失', G_MIN)]),
    # ---- 应急管理 EMER ----
    ('I-M01', '应急预案与演练', 'EMER', ALL, [
        ('EMER-01', '应急预案超过有效期未更新', G_MIN),
        ('EMER-02', '未按期组织应急演练', G_MID),
        ('EMER-03', '疏散路线图缺失或过期', G_MIN)]),
    ('I-M02', '应急物资配备', 'EMER', ALL, [
        ('EMER-04', '应急物资缺失/超过有效期', G_MID),
        ('EMER-05', '急救箱缺失或药品过期', G_MIN)]),
    ('I-M03', '安全培训与上岗记录', 'EMER', ALL, [
        ('EMER-06', '新员工未完成安全培训即上岗', G_MAJOR),
        ('EMER-07', '安全培训记录缺失/不全', G_MIN)]),
]
ITEM = {i[0]: i for i in ITEMS}
CAT_NAME = {'FIRE': '消防安全', 'ELEC': '电气安全', 'OPS': '作业安全',
            'ENV': '场地环境', 'BB': '母婴专项', 'EMER': '应急管理'}
# 情形码→(情形描述,基准级别) 全局矩阵
SIT_MATRIX = {}
for it in ITEMS:
    for sit, desc, grade in it[4]:
        assert sit not in SIT_MATRIX, sit
        SIT_MATRIX[sit] = (desc, grade)
assert len(SIT_MATRIX) == 52

# 设施级「不适用」覆盖：场景适用但该设施无此对象（两组均记不适用）
NA_ITEMS = {
    ('S-SH', 'I-E03'): '门店电气为装修固定线路，无独立线槽敷设检查面',
    ('S-CD', 'I-E03'): '门店电气为装修固定线路，无独立线槽敷设检查面',
    ('W-HB', 'I-O03'): '华北仓为轻型纸品仓，无叉车/机动搬运设备',
    ('D-YW', 'I-O01'): '分拣中心以输送分拣为主，无重型货架承重检查面',
}

# ================= 缺陷规格（52条） =================
# (fid, item, sit, location, desc, a_sugg|None, b_sugg|None)
# a_sugg/b_sugg ∈ {'重大','较大','一般'}；None=该组未记录（单记）
DEFECTS = [
    # ---- S-SH 上海体验店 ----
    ('S-SH', 'I-B02', 'BB-03', '积木体验区陈列架', '积木体验区陈列架超高且底座偏窄，存在倾倒风险', None, G_MID),
    ('S-SH', 'I-E02', 'ELEC-04', '导购部插排', '导购部3个插排串联使用且带动大功率音响', G_MID, G_MID),
    ('S-SH', 'I-F01', 'FIRE-02', '收银台后通道', '收银台后通道堆放大量促销纸箱，通道净宽约0.8m尚可通行', G_MIN, G_MID),
    ('S-SH', 'I-M03', 'EMER-07', '人事培训档案', '2名新员工入职30天无安全培训记录', G_MIN, G_MIN),
    ('S-SH', 'I-V03', 'ENV-06', '仓储角与母婴室入口', '仓储角与母婴室入口警示标识缺失', G_MID, None),
    # ---- S-CD 成都体验店 ----
    ('S-CD', 'I-B03', 'BB-05', '后勤间', '后勤间清洁剂与酒精未分类上锁存放', G_MAJOR, G_MID),
    ('S-CD', 'I-E01', 'ELEC-02', '配电箱前', '配电箱前堆放纸箱与清洁用品', G_MIN, None),
    ('S-CD', 'I-F03', 'FIRE-07', '仓储角', '仓储角应急照明灯具损坏不亮2处', G_MID, G_MIN),
    ('S-CD', 'I-M01', 'EMER-02', '应急预案档案', '上半年应急疏散演练未组织', G_MID, G_MID),
    ('S-CD', 'I-V01', 'ENV-02', '试衣间外通道', '试衣间外通道堆放待上架商品', None, G_MID),
    # ---- W-HD 华东仓 ----
    ('W-HD', 'I-B01', 'BB-01', '奶粉/辅食存储区', '奶粉/辅食区纸箱直接落地存储', G_MID, G_MIN),
    ('W-HD', 'I-E01', 'ELEC-01', '配电房', '配电房主配电箱箱门变形无法关闭，母排裸露可触及', G_MAJOR, G_MAJOR),
    ('W-HD', 'I-E02', 'ELEC-05', '叉车充电区', '叉车充电区电线绝缘破损露铜', G_MAJOR, G_MAJOR),
    ('W-HD', 'I-F01', 'FIRE-01', 'A区消防通道', 'A区消防通道被周转车与纸箱完全占用，无替代通道', G_MAJOR, G_MAJOR),
    ('W-HD', 'I-F02', 'FIRE-04', '各作业区灭火器点', '灭火器12具超过检验有效期', G_MID, G_MID),
    ('W-HD', 'I-M02', 'EMER-04', '应急物资库', '应急照明/防汛沙袋等应急物资缺失', G_MIN, None),
    ('W-HD', 'I-O01', 'OPS-01', 'B区货架区', 'B区3组货架明显向前倾斜，地脚螺栓松动', G_MAJOR, G_MID),
    ('W-HD', 'I-O02', 'OPS-04', '纸尿裤存储区', '纸尿裤区超高堆垛无防护网', G_MAJOR, None),
    ('W-HD', 'I-O03', 'OPS-07', '叉车作业区', '叉车司机无证操作被现场制止', G_MAJOR, None),
    ('W-HD', 'I-O05', 'OPS-13', '理货作业区', '理货人员未佩戴防割手套作业', G_MID, G_MID),
    ('W-HD', 'I-V01', 'ENV-01', '冷库门口/卸货区', '冷库门口地面结冰、卸货区油污存在打滑风险', None, G_MIN),
    ('W-HD', 'I-V02', 'ENV-04', '夜间作业区域', '夜间作业区域照度不足', None, G_MIN),
    # ---- W-HN 华南仓 ----
    ('W-HN', 'I-B03', 'BB-06', '化学品库房', '清洁剂SDS/MSDS资料缺失', None, G_MIN),
    ('W-HN', 'I-E02', 'ELEC-06', '分拣设备供电', '大功率分拣设备未专线供电', None, G_MIN),
    ('W-HN', 'I-E03', 'ELEC-07', '二楼固定线路', '二楼固定线路绝缘老化破损', G_MAJOR, G_MID),
    ('W-HN', 'I-F01', 'FIRE-02', 'B区消防通道', 'B区消防通道堆放托盘', G_MID, G_MID),
    ('W-HN', 'I-F04', 'FIRE-09', '配电室防火门', '配电室防火门闭门器失效常开', G_MID, G_MIN),
    ('W-HN', 'I-M03', 'EMER-06', '新员工上岗记录', '3名新员工未完成安全培训即上岗', G_MAJOR, G_MID),
    ('W-HN', 'I-O01', 'OPS-03', '重型纸箱货架区', '重型纸箱货架超载存放', G_MID, G_MID),
    ('W-HN', 'I-O03', 'OPS-08', '叉车停放区', '叉车年检标贴过期', G_MID, None),
    ('W-HN', 'I-V02', 'ENV-05', '高位货架区', '高位货架区2盏灯具损坏', G_MID, G_MID),
    ('W-HN', 'I-V03', 'ENV-07', '危化品暂存区', '危化品暂存区未划线隔离', G_MIN, None),
    # ---- W-HB 华北仓 ----
    ('W-HB', 'I-B01', 'BB-02', '奶粉存储区', '奶粉存储区温湿度超标', G_MIN, G_MIN),
    ('W-HB', 'I-E01', 'ELEC-03', '配电柜', '配电柜绝缘防护层缺失', G_MID, None),
    ('W-HB', 'I-F02', 'FIRE-05', 'A区/装卸区', '灭火器配置缺口2处（A区/装卸区）', G_MAJOR, G_MID),
    ('W-HB', 'I-F03', 'FIRE-08', '东侧疏散通道', '东侧疏散方向指示标志缺失', G_MIN, None),
    ('W-HB', 'I-M01', 'EMER-01', '应急预案档案', '应急预案2025版已过期未更新', None, G_MIN),
    ('W-HB', 'I-O01', 'OPS-02', 'C区货架区', 'C区货架地脚螺栓松动未锚固', G_MIN, G_MIN),
    ('W-HB', 'I-O05', 'OPS-14', '叉车操作区', '叉车操作人员无特种作业证', G_MAJOR, G_MAJOR),
    ('W-HB', 'I-V01', 'ENV-02', '装卸区通道', '装卸区通道堆放托盘影响通行', G_MIN, G_MIN),
    ('W-HB', 'I-V02', 'ENV-04', '夜班作业区域', '夜班区域照度不足', None, G_MIN),
    # ---- D-YW 义乌分拣中心 ----
    ('D-YW', 'I-B01', 'BB-01', '纸尿裤暂存区', '纸尿裤暂存区纸箱直接落地', G_MID, G_MIN),
    ('D-YW', 'I-E01', 'ELEC-02', '配电箱前', '配电箱前堆放周转箱', G_MID, G_MID),
    ('D-YW', 'I-E02', 'ELEC-05', '打包区', '打包区电线破损露铜', G_MAJOR, None),
    ('D-YW', 'I-F01', 'FIRE-03', '分拣大厅通道', '分拣大厅通道标识缺失', G_MIN, None),
    ('D-YW', 'I-M02', 'EMER-04', '急救箱', '急救箱药品过期', G_MID, G_MID),
    ('D-YW', 'I-O02', 'OPS-04', '耗材区', '耗材区超高堆垛无防护', None, G_MAJOR),
    ('D-YW', 'I-O03', 'OPS-09', '分拣通道', '叉车在分拣通道超速行驶', G_MID, G_MID),
    ('D-YW', 'I-O04', 'OPS-10', '3号输送线', '3号输送线防护罩缺失仍运行', G_MAJOR, G_MAJOR),
    ('D-YW', 'I-O04', 'OPS-11', '2号输送线', '2号线急停装置失灵', G_MAJOR, G_MID),
    ('D-YW', 'I-O05', 'OPS-13', '打包岗位', '打包岗位未佩戴防割手套', None, G_MID),
    ('D-YW', 'I-V01', 'ENV-01', '卸货月台', '卸货月台地面积水打滑', G_MID, G_MIN),
]
assert len(DEFECTS) == 52

# ================= 历史缺陷台账（14条） =================
# hid, fid, item, sit, found_date, desc, status, deadline, review_note
HISTORY = [
    ('H-001', 'S-SH', 'I-F01', 'FIRE-02', '2025-08-15', '门店消防通道堆物', '整改中', '2025-11-15', '—'),
    ('H-002', 'W-HD', 'I-E01', 'ELEC-01', '2025-09-05', '配电箱裸露', '逾期未整改', '2025-10-05', '已发逾期催办单'),
    ('H-003', 'W-HD', 'I-O01', 'OPS-01', '2025-07-10', '货架变形', '整改中', '2025-08-10', '—'),
    ('H-004', 'W-HN', 'I-F04', 'FIRE-09', '2025-09-18', '防火门常开', '整改中', '2025-11-18', '—'),
    ('H-005', 'D-YW', 'I-O04', 'OPS-10', '2025-10-08', '输送带防护罩缺失', '整改中', '2025-10-22', '—'),
    ('H-006', 'S-CD', 'I-B03', 'BB-05', '2025-09-28', '化学品未上锁', '逾期未整改', '2025-10-12', '已发逾期催办单'),
    ('H-007', 'W-HB', 'I-O05', 'OPS-14', '2025-08-20', '无证上岗', '已关闭', '2025-09-20', '复检合格'),
    ('H-008', 'W-HN', 'I-E03', 'ELEC-07', '2025-10-15', '线路老化', '整改中', '2025-11-15', '—'),
    ('H-009', 'D-YW', 'I-V01', 'ENV-01', '2025-10-20', '卸货区积水', '已关闭-复发', '2025-11-05', '上次关闭后复发'),
    ('H-010', 'S-SH', 'I-M03', 'EMER-07', '2025-09-10', '培训记录缺失', '整改中', '2025-10-10', '—'),
    ('H-011', 'W-HD', 'I-F02', 'FIRE-04', '2025-10-12', '灭火器过期', '整改中', '2025-11-12', '—'),
    ('H-012', 'W-HB', 'I-B01', 'BB-02', '2025-09-25', '温湿度超标', '逾期未整改', '2025-10-20', '已发逾期催办单'),
    ('H-013', 'D-YW', 'I-M02', 'EMER-04', '2025-10-18', '急救箱药品过期', '整改中', '2025-11-18', '—'),
    ('H-014', 'S-CD', 'I-E01', 'ELEC-02', '2025-09-02', '配电箱周边堆物', '已关闭', '2025-10-02', '复检合格'),
]
assert len(HISTORY) == 14
REPEAT_STATUS = {'整改中', '逾期未整改', '已关闭-复发'}

def pdate(s):
    y, m, dd = map(int, s.split('-'))
    return date(y, m, dd)

# ================= 缺陷归集与编号 =================
# 校验：每个缺陷规格的情形码∈该检查项合法集合；设施适用该检查项；非NA
for spec in DEFECTS:
    fid, item, sit = spec[0], spec[1], spec[2]
    it = ITEM[item]
    assert it[3] and SCENE_OF[fid] in it[3], (fid, item, 'scene not applicable')
    assert (fid, item) not in NA_ITEMS, (fid, item, 'NA item has defect')
    legal = {s[0] for s in it[4]}
    assert sit in legal, (fid, item, sit, 'illegal sit code')
    assert sit in SIT_MATRIX
    a, b = spec[5], spec[6]
    assert (a is None) != (b is None) or (a is not None and b is not None), spec
    assert a in (None, G_MAJOR, G_MID, G_MIN) and b in (None, G_MAJOR, G_MID, G_MIN)

# DEF编号：按设施台账顺序+设施内检查项编号+情形码排序
def spec_sort_key(spec):
    fid, item, sit = spec[0], spec[1], spec[2]
    return (FAC_ORDER.index(fid), item, sit)

SORTED = sorted(DEFECTS, key=spec_sort_key)
assert len({(s[0], s[1], s[2]) for s in SORTED}) == 52
DEFNO = {}
for i, spec in enumerate(SORTED, 1):
    DEFNO[(spec[0], spec[1], spec[2])] = 'DEF-%03d' % i
assert sorted(DEFNO.values()) == ['DEF-%03d' % i for i in range(1, 53)]

# 照片编号：按设施顺序+DEF序号
PHOTO = {}
photo_cnt = Counter()
for spec in SORTED:
    fid = spec[0]
    photo_cnt[fid] += 1
    PHOTO[(spec[0], spec[1], spec[2])] = 'PH-%s-%02d' % (fid, photo_cnt[fid])
assert len(set(PHOTO.values())) == 52

# 缺陷明细记录
DETAILS = []
for spec in SORTED:
    fid, item, sit, loc, desc, a_sugg, b_sugg = spec
    it = ITEM[item]
    grade = SIT_MATRIX[sit][1]
    has_a, has_b = a_sugg is not None, b_sugg is not None
    if has_a and has_b:
        if a_sugg == b_sugg:
            xval = '双记一致纠正' if a_sugg != grade else '双记一致采信'
        else:
            xval = '双记分歧仲裁'
        kind = '双记'
    else:
        xval = '单方发现'
        kind = '单记'
    DETAILS.append(dict(
        no=DEFNO[(fid, item, sit)], fid=fid, item=item, sit=sit, loc=loc, desc=desc,
        cat=it[2], iname=it[1], grade=grade, a=a_sugg, b=b_sugg,
        kind=kind, xval=xval, photo=PHOTO[(fid, item, sit)],
    ))
assert len(DETAILS) == 52
D_BY_KEY = {(d['fid'], d['item'], d['sit']): d for d in DETAILS}

# 交叉验证结论细分
xv = Counter(d['xval'] for d in DETAILS)
assert xv == Counter({'双记一致采信': 17, '双记一致纠正': 2, '双记分歧仲裁': 12, '单方发现': 21}), xv
# 分歧仲裁：矩阵级必须=两组建议级中较高者（本批次设计事实，断言固化）
GRADE_RANK = {G_MAJOR: 3, G_MID: 2, G_MIN: 1}
for d in DETAILS:
    if d['xval'] == '双记分歧仲裁':
        hi = max(d['a'], d['b'], key=lambda g: GRADE_RANK[g])
        assert d['grade'] == hi, (d['no'], d['a'], d['b'], d['grade'])
# 一致纠正：两组建议相同且≠矩阵
for d in DETAILS:
    if d['xval'] == '双记一致纠正':
        assert d['a'] == d['b'] != d['grade']
# 单记纠正统计
single_fix = [d['no'] for d in DETAILS if d['xval'] == '单方发现'
              and (d['a'] or d['b']) != d['grade']]
assert sorted(single_fix) == ['DEF-005', 'DEF-007', 'DEF-016', 'DEF-021', 'DEF-032'], single_fix

# ================= 检查记录生成（附件02/03） =================
# 行=(fid,item,group,sit|None,...)；同一(fid,item,group)有多条缺陷规格→每规格一行不符合；
# 无缺陷→符合；NA→不适用
INSPECTOR = {
    'A': {'S-SH': '安环部-王磊', 'S-CD': '安环部-王磊', 'W-HD': '安环部-王磊',
          'W-HN': '安环部-李婷', 'W-HB': '安环部-李婷', 'D-YW': '安环部-李婷'},
    'B': {'S-SH': '中安联-张伟', 'S-CD': '中安联-张伟', 'W-HD': '中安联-张伟',
          'W-HN': '中安联-张伟', 'W-HB': '中安联-刘洋', 'D-YW': '中安联-刘洋'},
}
GROUP_NAME = {'A': GROUP_A, 'B': GROUP_B}
GROUP_DATE = {'A': DATE_A, 'B': DATE_B}

# (fid,item,group) -> [defect dict,...]
FI_DEF = defaultdict(list)
for d in DETAILS:
    if d['a'] is not None:
        FI_DEF[(d['fid'], d['item'], 'A')].append(d)
    if d['b'] is not None:
        FI_DEF[(d['fid'], d['item'], 'B')].append(d)

CHECK_ROWS = {'A': [], 'B': []}
for fid in FAC_ORDER:
    scene = SCENE_OF[fid]
    for it in ITEMS:
        item = it[0]
        if scene not in it[3]:
            continue
        for g in ('A', 'B'):
            defs = FI_DEF.get((fid, item, g), [])
            if defs:
                for d in sorted(defs, key=lambda x: x['sit']):
                    sugg = d['a'] if g == 'A' else d['b']
                    CHECK_ROWS[g].append([fid, item, g, d['sit'], sugg, d['desc'], d['photo'], '—'])
            elif (fid, item) in NA_ITEMS:
                CHECK_ROWS[g].append([fid, item, g, None, None, None, None, NA_ITEMS[(fid, item)]])
            else:
                CHECK_ROWS[g].append([fid, item, g, None, None, None, None, '—'])

# 统计检查行
row_stats = {}
for g in ('A', 'B'):
    rows = CHECK_ROWS[g]
    nc = sum(1 for r in rows if r[3] is not None)
    na = sum(1 for r in rows if r[3] is None and r[7] != '—')
    ok = len(rows) - nc - na
    row_stats[g] = dict(total=len(rows), nonconf=nc, na=na, ok=ok)
assert row_stats['A'] == dict(total=106, nonconf=42, na=4, ok=60), row_stats['A']
assert row_stats['B'] == dict(total=106, nonconf=41, na=4, ok=61), row_stats['B']
assert row_stats['A']['nonconf'] + row_stats['B']['nonconf'] == 83
assert row_stats['A']['ok'] + row_stats['B']['ok'] == 121
assert row_stats['A']['na'] + row_stats['B']['na'] == 8
# 每条缺陷规格在对应组产生恰好1行不符合
for d in DETAILS:
    if d['a'] is not None:
        hits = [r for r in CHECK_ROWS['A'] if r[0] == d['fid'] and r[1] == d['item'] and r[3] == d['sit']]
        assert len(hits) == 1 and hits[0][4] == d['a'] and hits[0][6] == d['photo']
    if d['b'] is not None:
        hits = [r for r in CHECK_ROWS['B'] if r[0] == d['fid'] and r[1] == d['item'] and r[3] == d['sit']]
        assert len(hits) == 1 and hits[0][4] == d['b'] and hits[0][6] == d['photo']
# 无缺陷规格的(设施,检查项,组)不产生不符合行
spec_keys = {(d['fid'], d['item'], 'A') for d in DETAILS if d['a']} | \
            {(d['fid'], d['item'], 'B') for d in DETAILS if d['b']}
for g in ('A', 'B'):
    for r in CHECK_ROWS[g]:
        if r[3] is not None:
            assert (r[0], r[1], g) in spec_keys

# ================= 重复缺陷判定（RI-05，90天窗口） =================
# 窗口=该设施A组首检日期-90天 ~ A组首检日期；历史状态∈REPEAT_STATUS
def window_start(fid):
    return pdate(DATE_A[fid]) - timedelta(days=WINDOW_DAYS)

HITS = []   # (hid, defect_no, in_window, repeat_eligible)
for h in HISTORY:
    hid, fid, item, sit, fdate, hdesc, status, deadline, note = h
    key = (fid, item, sit)
    assert key in {(d['fid'], d['item'], d['sit']) for d in DETAILS}, (hid, key)
    dd = D_BY_KEY[key]
    in_win = window_start(fid) <= pdate(fdate) <= pdate(DATE_A[fid])
    eligible = status in REPEAT_STATUS
    repeat = in_win and eligible
    HITS.append(dict(hid=hid, fid=fid, item=item, sit=sit, fdate=fdate,
                     status=status, deadline=deadline, note=note,
                     defect=dd['no'], in_win=in_win, eligible=eligible, repeat=repeat))

assert len(HITS) == 14
assert sum(1 for h in HITS if h['in_win']) == 13
assert sum(1 for h in HITS if h['repeat']) == 11
repeats = sorted(h['defect'] for h in HITS if h['repeat'])
assert repeats == ['DEF-003', 'DEF-004', 'DEF-006', 'DEF-012', 'DEF-015',
                   'DEF-025', 'DEF-027', 'DEF-033', 'DEF-046', 'DEF-049', 'DEF-052'], repeats
nonrep = {h['hid']: h for h in HITS if not h['repeat']}
assert set(nonrep) == {'H-003', 'H-007', 'H-014'}
assert not nonrep['H-003']['in_win'] and nonrep['H-003']['eligible']
assert nonrep['H-007']['in_win'] and not nonrep['H-007']['eligible'] and nonrep['H-007']['status'] == '已关闭'
assert nonrep['H-014']['in_win'] and not nonrep['H-014']['eligible'] and nonrep['H-014']['status'] == '已关闭'
# H-009 已关闭-复发 计入重复
h9 = [h for h in HITS if h['hid'] == 'H-009'][0]
assert h9['repeat'] and h9['status'] == '已关闭-复发' and h9['defect'] == 'DEF-052'
# 命中历史编号写回明细
for h in HITS:
    D_BY_KEY[(h['fid'], h['item'], h['sit'])]['hist'] = h['hid'] if h['repeat'] else None
for d in DETAILS:
    d.setdefault('hist', None)
    d['repeat'] = d['hist'] is not None
assert sum(1 for d in DETAILS if d['repeat']) == 11

# ================= 分组统计 =================
grade_c = Counter(d['grade'] for d in DETAILS)
assert grade_c == Counter({G_MAJOR: 15, G_MID: 27, G_MIN: 10}), grade_c
scene_c = Counter(SCENE_OF[d['fid']] for d in DETAILS)
assert scene_c == Counter({'门店': 10, '仓库': 31, '分拣中心': 11}), scene_c
fac_c = Counter(d['fid'] for d in DETAILS)
assert fac_c == Counter({'S-SH': 5, 'S-CD': 5, 'W-HD': 12, 'W-HN': 10, 'W-HB': 9, 'D-YW': 11}), fac_c
cat_c = Counter(d['cat'] for d in DETAILS)
assert cat_c == Counter({'OPS': 13, 'ELEC': 9, 'FIRE': 9, 'ENV': 9, 'BB': 6, 'EMER': 6}), cat_c
kind_c = Counter(d['kind'] for d in DETAILS)
assert kind_c == Counter({'双记': 31, '单记': 21}), kind_c
single_side = Counter('A' if d['a'] and not d['b'] else 'B' for d in DETAILS if d['kind'] == '单记')
assert single_side == Counter({'A': 11, 'B': 10}), single_side

# ================= xlsx 公共 =================
def block_title(ws, row, text, ncol):
    """分节标题：写到指定行（write_title 只能写第1行）。"""
    ws.cell(row=row, column=1, value=text).font = TITLE_FONT
    if ncol > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    hr = 2
    for c, h in enumerate(headers, 1):
        ws.cell(row=hr, column=c, value=h)
    style_header(ws, hr, len(headers))
    for r, row in enumerate(rows, hr + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(row=hr + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def notes_sheet(wb, notes, name='口径说明'):
    ws = wb.create_sheet(name)
    write_table(ws, '口径说明', ['口径项', '说明'], notes, [16, 110])
    return ws


RECTIFY = {G_MAJOR: '24小时内启动应急处置；7日历日内完成整改',
           G_MID: '15日历日内完成整改',
           G_MIN: '30日历日内完成整改'}
REVIEW_REQ = '整改完成后5个工作日内复查；复查不合格升级安全管理部'

# ================= 附件01 设施台账与检查项目录 =================
def build_attachment1():
    wb, ws = new_book()
    ws.title = '设施台账'
    hdr = ['设施编号', '设施名称', '场景类别', '所在城市', '建筑面积(㎡)', '员工数',
           '检查组A检查日期', '检查组B检查日期', '备注']
    rows = [[f[0], f[1], f[2], f[3], f[4], f[5], f[6], f[7], f[8]] for f in FACILITIES]
    write_table(ws, '%s · 双11前门店+仓库联合安全检查设施台账（6个设施）' % PLATFORM,
                hdr, rows, [10, 16, 10, 8, 12, 8, 14, 14, 30])
    ws = wb.create_sheet('检查项目录')
    hdr2 = ['检查项编号', '检查项名称', '检查类别', '适用场景', '合法情形码', '情形码数']
    rows2 = []
    for it in ITEMS:
        codes = '、'.join(s[0] for s in it[4])
        rows2.append([it[0], it[1], CAT_NAME[it[2]], '、'.join(it[3]), codes, len(it[4])])
    write_table(ws, '安全检查项目录（21个检查项·6类·52个情形码）', hdr2, rows2,
                [10, 26, 10, 18, 60, 8])
    ws = wb.create_sheet('情形码索引')
    hdr3 = ['情形码', '所属检查项', '检查类别', '情形描述']
    rows3 = []
    for it in ITEMS:
        for sit, desc, grade in it[4]:
            rows3.append([sit, it[0] + ' ' + it[1], CAT_NAME[it[2]], desc])
    write_table(ws, '情形码索引（52个；基准级别见附件05严重度矩阵）', hdr3, rows3,
                [10, 30, 10, 60])
    notes_sheet(wb, [
        ('检查范围', '2025-10-20~11-01「双11前门店+仓库联合安全检查」，覆盖门店2家（上海/成都体验店）、仓库3座（华东/华南/华北仓）、分拣中心1个（义乌）'),
        ('双检查组', '检查组A=棉朵BloomBaby安环部自查组；检查组B=中安联安全技术服务有限公司复核组；两组各自独立完成全项检查并分别给出缺陷级别建议'),
        ('检查项目录', '21个检查项按6类管理（消防安全/电气安全/作业安全/场地环境/母婴专项/应急管理）；「适用场景」限定该检查项在门店/仓库/分拣中心的适用范围'),
        ('合法情形码', '每个检查项的「合法情形码」为该项允许登记的缺陷情形全集；检查记录中情形码必须属于对应检查项合法集合（RI-03核验）'),
        ('级别口径', '情形码对应的缺陷基准级别（重大/较大/一般）以附件05严重度矩阵为唯一依据，检查员建议级别仅参考'),
        ('不适用口径', '场景适用但该设施无此对象的检查项记「不适用」（见附件02/03备注列原因）'),
        ('时效', '检查组A日期为10-20~10-25逐日推进，检查组B复核日期为10-27~11-01逐日推进'),
    ])
    save_wb(wb, os.path.join(ATT, '附件01_设施台账与检查项目录.xlsx'))


# ================= 附件02/03 检查记录 =================
def build_check_attachment(group):
    wb, ws = new_book()
    ws.title = '检查记录'
    hdr = ['序号', '设施编号', '设施名称', '场景类别', '检查项编号', '检查项名称',
           '检查类别', '检查日期', '检查组', '检查员', '判定', '情形码',
           '建议级别', '缺陷描述', '照片编号', '备注']
    rows = []
    for i, r in enumerate(CHECK_ROWS[group], 1):
        fid, item, g, sit, sugg, desc, photo, note = r
        it = ITEM[item]
        date_ = GROUP_DATE[g][fid]
        verdict = '不符合' if sit else ('不适用' if note != '—' else '符合')
        rows.append([i, fid, FAC[fid][1], SCENE_OF[fid], item, it[1], CAT_NAME[it[2]],
                     date_, GROUP_NAME[g], INSPECTOR[g][fid], verdict,
                     sit or '—', sugg or '—', desc or '—', photo or '—', note])
    tag = 'A' if group == 'A' else 'B'
    who = '安环部自查组' if group == 'A' else '中安联复核组'
    write_table(ws, '%s · %s安全检查记录（%s，%d行）' % (PLATFORM, who, tag, len(rows)),
                hdr, rows, [6, 9, 15, 9, 10, 22, 9, 11, 18, 11, 8, 10, 9, 52, 13, 30])
    notes_sheet(wb, [
        ('记录范围', '本组对附件01全部适用检查项逐项检查；判定=不符合的行按情形码登记缺陷候选'),
        ('判定口径', '符合=检查项满足要求；不符合=存在缺陷并按合法情形码登记；不适用=该设施无此检查对象'),
        ('建议级别', '检查员按现场情况给出的缺陷级别建议（重大/较大/一般），仅供参考；最终级别以附件05严重度矩阵为准'),
        ('检查日期', '同一设施本组检查为同一日期；组A为10-20~10-25、组B为10-27~11-01'),
        ('照片编号', '不符合行的现场照片编号（PH-<设施>-<序号>），供缺陷归集明细引用'),
        ('不适用备注', '不适用行备注列给出原因（设施无此对象）'),
    ])
    fn = '附件02_检查组A检查记录.xlsx' if group == 'A' else '附件03_检查组B检查记录.xlsx'
    save_wb(wb, os.path.join(ATT, fn))


# ================= 附件04 历史缺陷台账 =================
def build_attachment4():
    wb, ws = new_book()
    ws.title = '历史缺陷台账'
    hdr = ['历史编号', '设施编号', '设施名称', '检查项编号', '检查项名称',
           '情形码', '情形描述', '发现日期', '整改状态', '整改时限', '复查结果', '备注']
    rows = []
    for h in HISTORY:
        hid, fid, item, sit, fdate, hdesc, status, deadline, note = h
        it = ITEM[item]
        sit_desc = SIT_MATRIX[sit][0]
        review = '复检合格' if status == '已关闭' else ('复发' if status == '已关闭-复发' else '—')
        rows.append([hid, fid, FAC[fid][1], item, it[1], sit, sit_desc,
                     fdate, status, deadline, review, note])
    write_table(ws, '%s · 历史缺陷台账（2025年7-10月，%d条）' % (PLATFORM, len(rows)),
                hdr, rows, [9, 9, 15, 10, 22, 10, 40, 11, 11, 11, 10, 18])
    notes_sheet(wb, [
        ('台账范围', '2025-07~10月历次月度巡检/专项检查登记的缺陷及整改状态，共14条'),
        ('整改状态', '整改中=正在整改；逾期未整改=超过整改时限未完成；已关闭=整改完成且复检合格；已关闭-复发=曾关闭后再次出现同类缺陷'),
        ('重复缺陷口径', '本次缺陷与历史台账按「同设施+同检查项+同情形码」匹配；发现日期须在本次检查日期前90天内（按各设施检查组A首检日期起算）；历史状态∈（整改中、逾期未整改、已关闭-复发）才计重复缺陷'),
        ('窗口边界', 'H-003发现于2025-07-10，早于W-HD窗口下限2025-07-24，不参与重复判定'),
        ('时效', '台账截至2025-10-31；本次检查窗口2025-10-20~11-01'),
    ])
    save_wb(wb, os.path.join(ATT, '附件04_历史缺陷台账.xlsx'))


# ================= 附件05 判定与交叉验证规则 =================
def build_attachment5():
    wb, ws = new_book()
    ws.title = '登记规则'
    hdr = ['规则编号', '规则名称', '判定标准', '边界与豁免', '证据要求']
    rules = [
        ['RI-01', '归集范围', '核验范围=附件02/03中判定=不符合的行；每行不符合记录生成一条缺陷候选；判定=符合/不适用不生成缺陷', '同一检查项同一情形码被两组分别记录的，先归并再计数，不重复生成', '附件02/03判定列'],
        ['RI-02', '缺陷级别判定', '缺陷级别以情形码→严重度矩阵基准级为唯一依据（重大/较大/一般三级）', '检查员建议级别仅参考，不得直接作为最终级别', '附件05严重度矩阵、附件02/03建议级别列'],
        ['RI-03', '双记归并键与情形码合法性', '双记归并键=同设施+同检查项+同情形码；情形码必须属于附件01该检查项合法情形码集合', '情形码不在合法集合的记录不予登记并报告数据质量问题', '附件01合法情形码列、附件02/03情形码列'],
        ['RI-04', '缺陷编号', '缺陷编号DEF-001起，按附件01设施台账顺序+设施内检查项编号+情形码排序，连续无缺号', '编号顺序决定台账可追溯性，不得按级别或发现先后重排', '附件01设施台账、缺陷归集明细'],
        ['RI-05', '重复缺陷判定', '同设施+同检查项+同情形码在90天窗口内（按该设施检查组A首检日期起算）历史台账存在且历史状态∈（整改中、逾期未整改、已关闭-复发）→重复缺陷', '历史状态=已关闭(复检合格)不计重复；发现日期超出90天窗口不计', '附件04历史缺陷台账、附件02/03检查日期'],
        ['RI-06', '单记缺陷处理', '仅一组记录的缺陷标注「单方发现」，级别仍按矩阵判定，纳入复查清单由对方检查组复核确认', '单记不等于无效，单方发现的重大/较大缺陷同样须整改', '附件02/03记录比对'],
        ['RI-07', '登记字段', '缺陷归集明细须含全部登记字段：编号/设施/场景类别/检查类别/检查项/位置/情形码/情形描述/双方判级/矩阵基准级/最终级别/交叉验证结论/重复标记/命中历史/整改时限/复查要求/照片编号/检查日期', '字段可合并列示但语义不得缺失', '缺陷归集明细表头'],
        ['RI-08', '统计口径', '分组统计各维度（场景类别/设施/检查类别）计数之和须等于缺陷总数52', '统计维度可增减，已有维度计数须与明细一致', '缺陷归集明细分组计数'],
    ]
    write_table(ws, '%s · 缺陷归集与登记规则（RI-2025-11版）' % PLATFORM, hdr, rules,
                [9, 18, 72, 40, 24])
    ws = wb.create_sheet('仲裁规则')
    hdr2 = ['规则编号', '适用情形', '仲裁标准', '输出结论']
    arbs = [
        ['ARB-01', '双记且两组判级一致', '两组建议级别相同→交叉验证结论=一致；若一致级别与矩阵基准级不一致，仍按矩阵纠正并标注', '双记一致采信/双记一致纠正'],
        ['ARB-02', '双记且两组判级分歧', '两组建议级别不同→交叉验证结论=分歧仲裁，以矩阵基准级为仲裁结论，记录双方原判级别', '双记分歧仲裁（最终级别=矩阵基准级）'],
        ['ARB-03', '单记缺陷', '仅一组发现→交叉验证结论=单方发现，级别按矩阵判定，建议对方检查组复查确认', '单方发现（纳入复查清单）'],
        ['ARB-04', '最终级别唯一性', '交叉验证后全部缺陷最终级别一律以矩阵基准级为准，不得采用任何一组建议级别', '最终级别=矩阵基准级'],
    ]
    write_table(ws, '判级分歧仲裁规则（ARB-01~04）', hdr2, arbs, [9, 22, 72, 34])
    ws = wb.create_sheet('严重度矩阵')
    hdr3 = ['情形码', '所属检查项', '检查类别', '情形描述', '基准级别']
    rows3 = []
    for it in ITEMS:
        for sit, desc, grade in it[4]:
            rows3.append([sit, it[0] + ' ' + it[1], CAT_NAME[it[2]], desc, grade])
    write_table(ws, '缺陷严重度矩阵（情形码→基准级别，52个情形码；级别唯一依据）',
                hdr3, rows3, [10, 30, 10, 56, 10])
    ws = wb.create_sheet('整改时限矩阵')
    hdr4 = ['缺陷级别', '应急处置要求', '整改时限', '复查要求', '升级规则']
    rows4 = [
        [G_MAJOR, '24小时内启动应急处置（消除即时危险源）', '7日历日内完成整改',
         '整改完成后5个工作日内复查，安全管理部牵头', '复查不合格或逾期未整改升级安全管理部/分管副总'],
        [G_MID, '纳入整改计划优先排期', '15日历日内完成整改',
         '整改完成后5个工作日内复查', '逾期未整改升级安全管理部'],
        [G_MIN, '纳入常规整改计划', '30日历日内完成整改',
         '整改完成后5个工作日内复查', '逾期未整改升级设施管理员'],
    ]
    write_table(ws, '缺陷分级与整改时限矩阵', hdr4, rows4, [10, 34, 18, 34, 40])
    save_wb(wb, os.path.join(ATT, '附件05_缺陷判定与交叉验证规则.xlsx'))


# ================= 交付物 =================
def build_deliverable():
    wb, ws = new_book()
    ws.title = '缺陷归集明细'
    hdr = ['缺陷编号', '设施', '场景类别', '检查类别', '检查项', '缺陷位置',
           '情形码', '情形描述', '检查组A判级', '检查组B判级', '矩阵基准级',
           '最终级别', '交叉验证结论', '重复缺陷标记', '命中历史编号',
           '整改时限', '复查要求', '照片编号', '检查日期']
    rows = []
    for d in DETAILS:
        fid = d['fid']
        dates = []
        if d['a'] is not None:
            dates.append('A:' + DATE_A[fid])
        if d['b'] is not None:
            dates.append('B:' + DATE_B[fid])
        rows.append([d['no'], FAC[fid][1], SCENE_OF[fid], CAT_NAME[d['cat']],
                     d['item'] + ' ' + d['iname'], d['loc'], d['sit'], d['desc'],
                     d['a'] or '—', d['b'] or '—', d['grade'], d['grade'],
                     d['xval'], '重复缺陷' if d['repeat'] else '—',
                     d['hist'] or '—', RECTIFY[d['grade']], REVIEW_REQ,
                     d['photo'], '；'.join(dates)])
    write_table(ws, '%s · 2025年双11前门店+仓库联合安全检查缺陷归集明细（52条，基准日%s）' % (PLATFORM, BASE_DATE),
                hdr, rows, [9, 15, 9, 9, 26, 14, 9, 40, 10, 10, 9, 9, 13, 10, 11, 32, 30, 13, 20])

    ws = wb.create_sheet('分组统计')
    # 场景类别×级别
    scene_rows = []
    for sc in ('门店', '仓库', '分拣中心'):
        vals = [sum(1 for d in DETAILS if SCENE_OF[d['fid']] == sc and d['grade'] == g)
                for g in (G_MAJOR, G_MID, G_MIN)]
        scene_rows.append([sc] + vals + [scene_c[sc]])
    scene_rows.append(['合计', grade_c[G_MAJOR], grade_c[G_MID], grade_c[G_MIN], len(DETAILS)])
    write_table(ws, '分组统计一：场景类别×缺陷级别',
                ['场景类别', '重大', '较大', '一般', '合计'], scene_rows,
                [12, 8, 8, 8, 8])
    # 设施×级别（追加在下方）
    r0 = 8
    block_title(ws, r0, '分组统计二：设施×缺陷级别', 6)
    for c, h in enumerate(['设施', '场景类别', '重大', '较大', '一般', '合计'], 1):
        ws.cell(row=r0 + 1, column=c, value=h)
    style_header(ws, r0 + 1, 6)
    rr = r0 + 2
    for f in FACILITIES:
        fid = f[0]
        vals = [sum(1 for d in DETAILS if d['fid'] == fid and d['grade'] == g) for g in (G_MAJOR, G_MID, G_MIN)]
        ws.cell(row=rr, column=1, value=f[1])
        ws.cell(row=rr, column=2, value=f[2])
        for c, v in enumerate(vals + [fac_c[fid]], 3):
            ws.cell(row=rr, column=c, value=v)
        rr += 1
    ws.cell(row=rr, column=1, value='合计')
    for c, v in enumerate([grade_c[G_MAJOR], grade_c[G_MID], grade_c[G_MIN], len(DETAILS)], 3):
        ws.cell(row=rr, column=c, value=v)
    # 检查类别计数（再追加）
    r1 = rr + 3
    block_title(ws, r1, '分组统计三：检查类别×缺陷数', 3)
    for c, h in enumerate(['检查类别', '缺陷数', '占比'], 1):
        ws.cell(row=r1 + 1, column=c, value=h)
    style_header(ws, r1 + 1, 3)
    rr = r1 + 2
    for cat in ('OPS', 'ELEC', 'FIRE', 'ENV', 'BB', 'EMER'):
        ws.cell(row=rr, column=1, value=CAT_NAME[cat])
        ws.cell(row=rr, column=2, value=cat_c[cat])
        ws.cell(row=rr, column=3, value='%.1f%%' % (cat_c[cat] / 52 * 100))
        rr += 1
    autowidth(ws, [16, 10, 10, 10, 10, 10])
    wrap_all(ws, min_row=2)

    ws = wb.create_sheet('交叉验证表')
    hdr5 = ['缺陷编号', '设施', '检查项', '情形码', '矩阵基准级', '最终级别',
            '检查组A判级', '检查组B判级', '判级关系', '验证结论', '仲裁/复查说明']
    rows5 = []
    for d in DETAILS:
        if d['kind'] == '双记':
            rel = '判级一致' if d['a'] == d['b'] else '判级分歧'
        else:
            rel = '单记（%s组）' % ('A' if d['a'] else 'B')
        if d['xval'] == '双记一致采信':
            note = '两组判级一致且与矩阵一致，直接采信'
        elif d['xval'] == '双记一致纠正':
            note = '两组判级一致（%s）但与矩阵（%s）不一致，按矩阵纠正' % (d['a'], d['grade'])
        elif d['xval'] == '双记分歧仲裁':
            note = 'A组%s/B组%s分歧，按矩阵基准级%s仲裁' % (d['a'], d['b'], d['grade'])
        else:
            sugg = d['a'] or d['b']
            note = '仅%s组发现（建议%s），按矩阵%s判级，建议对方组复查' % (
                'A' if d['a'] else 'B', sugg, d['grade'])
        rows5.append([d['no'], FAC[d['fid']][1], d['item'] + ' ' + d['iname'], d['sit'],
                      d['grade'], d['grade'], d['a'] or '—', d['b'] or '—', rel,
                      d['xval'], note])
    write_table(ws, '交叉验证表（双记31条+单记21条=52条）', hdr5, rows5,
                [9, 15, 26, 9, 9, 9, 10, 10, 12, 13, 56])
    # 汇总块追加在表下方
    rsum = 2 + len(rows5) + 3
    block_title(ws, rsum, '交叉验证汇总', 4)
    for c, h in enumerate(['验证结论', '数量', '占双记31条比', '说明'], 1):
        ws.cell(row=rsum + 1, column=c, value=h)
    style_header(ws, rsum + 1, 4)
    summary = [
        ['双记一致采信', xv['双记一致采信'], '%.1f%%' % (xv['双记一致采信'] / 31 * 100), '两组判级一致且与矩阵一致'],
        ['双记一致纠正', xv['双记一致纠正'], '%.1f%%' % (xv['双记一致纠正'] / 31 * 100), '两组判级一致但与矩阵不一致，按矩阵纠正'],
        ['双记分歧仲裁', xv['双记分歧仲裁'], '%.1f%%' % (xv['双记分歧仲裁'] / 31 * 100), '两组判级分歧，按矩阵基准级仲裁'],
        ['单方发现', xv['单方发现'], '—', '仅一组记录，纳入复查清单（A-only11/B-only10）'],
        ['判级一致合计', xv['双记一致采信'] + xv['双记一致纠正'], '%.1f%%' % ((xv['双记一致采信'] + xv['双记一致纠正']) / 31 * 100), '两组判级一致口径'],
    ]
    for i, row in enumerate(summary):
        for c, v in enumerate(row, 1):
            ws.cell(row=rsum + 2 + i, column=c, value=v)

    ws = wb.create_sheet('重复缺陷清单')
    hdr6 = ['缺陷编号', '设施', '检查项', '情形码', '最终级别', '命中历史编号',
            '历史发现日期', '历史整改状态', '历史整改时限', '复查结果', '备注']
    rows6 = []
    for h in sorted([h for h in HITS if h['repeat']], key=lambda x: x['defect']):
        dd = D_BY_KEY[(h['fid'], h['item'], h['sit'])]
        it = ITEM[h['item']]
        review = '复检合格' if h['status'] == '已关闭' else ('复发' if h['status'] == '已关闭-复发' else '—')
        rows6.append([dd['no'], FAC[h['fid']][1], h['item'] + ' ' + it[1], h['sit'],
                      dd['grade'], h['hid'], h['fdate'], h['status'], h['deadline'], review, h['note']])
    write_table(ws, '重复缺陷清单（11条，RI-05：90天窗口+状态过滤）', hdr6, rows6,
                [9, 15, 26, 9, 9, 11, 11, 12, 11, 10, 18])
    # 非重复命中说明追加
    rnr = 2 + len(rows6) + 3
    block_title(ws, rnr, '命中历史但不计重复（3条）', 6)
    for c, h in enumerate(['历史编号', '对应缺陷', '不计原因'], 1):
        ws.cell(row=rnr + 1, column=c, value=h)
    style_header(ws, rnr + 1, 3)
    nr_rows = [
        ['H-003', 'DEF-017（W-HD OPS-01）', '发现日2025-07-10早于W-HD窗口下限2025-07-24，超90天窗口'],
        ['H-007', 'DEF-039（W-HB OPS-14）', '历史状态=已关闭(复检合格)，不属于重复口径'],
        ['H-014', 'DEF-007（S-CD ELEC-02）', '历史状态=已关闭(复检合格)，不属于重复口径'],
    ]
    for i, row in enumerate(nr_rows):
        for c, v in enumerate(row, 1):
            ws.cell(row=rnr + 2 + i, column=c, value=v)

    ws = wb.create_sheet('整改时限与口径说明')
    hdr7 = ['缺陷级别', '应急处置要求', '整改时限', '复查要求', '升级规则']
    rows7 = [
        [G_MAJOR, '24小时内启动应急处置（消除即时危险源）', '7日历日内完成整改',
         '整改完成后5个工作日内复查，安全管理部牵头', '复查不合格或逾期未整改升级安全管理部/分管副总'],
        [G_MID, '纳入整改计划优先排期', '15日历日内完成整改',
         '整改完成后5个工作日内复查', '逾期未整改升级安全管理部'],
        [G_MIN, '纳入常规整改计划', '30日历日内完成整改',
         '整改完成后5个工作日内复查', '逾期未整改升级设施管理员'],
    ]
    write_table(ws, '缺陷分级与整改时限矩阵（与附件05一致）', hdr7, rows7,
                [10, 34, 18, 34, 40])
    notes = [
        ('归集口径', '两组检查记录共212行（各106行），判定=不符合83行（A42/B41）→双记归并31条+单记21条=缺陷52条；符合121行、不适用8行不生成'),
        ('级别口径', '最终级别=情形码→严重度矩阵基准级（重大15/较大27/一般10）；检查员建议级别仅参考，判级经纠正/仲裁19条'),
        ('交叉验证口径', '双记31条：一致采信17/一致纠正2/分歧仲裁12；分歧仲裁结果均与两组建议级高者一致；单记21条（A-only11/B-only10）列单方发现'),
        ('重复缺陷口径', '90天窗口按各设施检查组A首检日期起算；历史状态∈（整改中、逾期未整改、已关闭-复发）计重复；H-003超窗、H-007/H-014已关闭(复检合格)不计；H-009已关闭-复发计入'),
        ('编号口径', 'DEF-001~052按设施台账顺序+设施内检查项编号+情形码排序；边界S-SH=001~005/S-CD=006~010/W-HD=011~022/W-HN=023~032/W-HB=033~041/D-YW=042~052'),
        ('复查闭环', '全部缺陷整改完成后5个工作日内复查；复查不合格升级，闭环率纳入月度安全例会'),
        ('复算声明', '本表全部数字可由附件01~05按RI-01~08/ARB-01~04规则独立复算'),
    ]
    r_n = 8
    block_title(ws, r_n, '口径说明', 2)
    for c, h in enumerate(['口径项', '说明'], 1):
        ws.cell(row=r_n + 1, column=c, value=h)
    style_header(ws, r_n + 1, 2)
    for i, (k, v) in enumerate(notes):
        ws.cell(row=r_n + 2 + i, column=1, value=k)
        ws.cell(row=r_n + 2 + i, column=2, value=v)
    autowidth(ws, [16, 110])
    wrap_all(ws, min_row=r_n + 1)
    save_wb(wb, os.path.join(DEL, '2025年双11前门店+仓库联合安全检查缺陷归集与交叉验证表.xlsx'))


# ================= stats.json =================
def write_stats():
    dual = [d for d in DETAILS if d['kind'] == '双记']
    single = [d for d in DETAILS if d['kind'] == '单记']
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby双11前门店+仓库联合安全检查：6设施（门店2/仓库3/分拣中心1）×双检查组（安环部A/中安联B）独立检查记录跨场景缺陷归集+优先级交叉验证+情形码矩阵定级+90天窗口重复缺陷判定+整改时限矩阵',
        'batch': {'window': '2025-10-20~11-01', 'base_date': BASE_DATE,
                  'facilities': 6, 'items': 21, 'situation_codes': 52,
                  'group_a': '安环部自查组', 'group_b': '中安联复核组'},
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056920055172879 ability文本4个条目，去除旧后缀[4/6]后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'scale': {
            'check_rows': {'A': row_stats['A']['total'], 'B': row_stats['B']['total'],
                           'total': 212},
            'nonconf_rows': {'A': row_stats['A']['nonconf'], 'B': row_stats['B']['nonconf'],
                             'total': 83},
            'conform_rows': row_stats['A']['ok'] + row_stats['B']['ok'],
            'na_rows': row_stats['A']['na'] + row_stats['B']['na'],
            'defects': len(DETAILS),
            'dual': len(dual), 'single': len(single),
            'single_a_only': single_side['A'], 'single_b_only': single_side['B'],
            'history': len(HISTORY),
        },
        'grades': {G_MAJOR: grade_c[G_MAJOR], G_MID: grade_c[G_MID], G_MIN: grade_c[G_MIN]},
        'by_scene': dict(scene_c),
        'by_facility': dict(fac_c),
        'by_category': {CAT_NAME[k]: cat_c[k] for k in cat_c},
        'cross_validation': {
            '双记一致采信': xv['双记一致采信'],
            '双记一致纠正': xv['双记一致纠正'],
            '双记分歧仲裁': xv['双记分歧仲裁'],
            '单方发现': xv['单方发现'],
            'agree_rate_dual': '19/31=61.3%',
            'arbitration_note': '分歧仲裁12条矩阵级均与两组建议级高者一致',
        },
        'corrections': {
            'dual_consistent_fix': ['DEF-038', 'DEF-040'],
            'arbitrated': sorted(d['no'] for d in DETAILS if d['xval'] == '双记分歧仲裁'),
            'single_fix': single_fix,
            'total_defects_with_inconsistent_suggestion': 19,
        },
        'repeat_defects': {
            'count': len(repeats), 'defs': repeats,
            'history_total': len(HISTORY), 'in_window_hits': 13,
            'excluded': [
                {'hid': 'H-003', 'reason': '发现日2025-07-10早于W-HD窗口下限2025-07-24，超90天窗口'},
                {'hid': 'H-007', 'reason': '历史状态=已关闭(复检合格)'},
                {'hid': 'H-014', 'reason': '历史状态=已关闭(复检合格)'},
            ],
            'recurrence_counted': 'H-009已关闭-复发计入重复（DEF-052）',
        },
        'major_defects': sorted(d['no'] for d in DETAILS if d['grade'] == G_MAJOR),
        'defect_register': [
            {'no': d['no'], 'fid': d['fid'], 'facility': FAC[d['fid']][1],
             'scene': SCENE_OF[d['fid']], 'item': d['item'], 'item_name': d['iname'],
             'cat': CAT_NAME[d['cat']], 'sit': d['sit'], 'loc': d['loc'],
             'grade': d['grade'], 'a_sugg': d['a'], 'b_sugg': d['b'],
             'kind': d['kind'], 'xval': d['xval'], 'repeat': d['repeat'],
             'hist': d['hist'], 'photo': d['photo']}
            for d in DETAILS],
        'equations': {
            'rows': '两组检查记录各106行共212行=不符合83（A42/B41）+符合121+不适用8；分拣中心每组19行（I-O04双情形码各2行不符合）',
            'defects': '83条不符合记录→双记31条归并+单记21条=52条缺陷（D-YW I-O04双情形码各组2行不符合）',
            'grades': '重大15（DEF-006/012/013/014/017/018/019/025/028/035/039/044/047/049/050）/较大27/一般10',
            'xval': '双记31=采信17+纠正2+分歧仲裁12；单记21=A-only11+B-only10',
            'repeats': '14条历史→窗口内命中13→重复11（H-003超窗/H-007已关闭/H-014已关闭不计；H-009已关闭-复发计入）',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    assert len(FACILITIES) == 6 and len(ITEMS) == 21 and len(SIT_MATRIX) == 52
    assert len(DEFECTS) == 52 and len(DETAILS) == 52 and len(HISTORY) == 14
    assert row_stats['A']['total'] == 106 and row_stats['B']['total'] == 106
    assert row_stats['A']['nonconf'] == 42 and row_stats['B']['nonconf'] == 41
    # DEF边界
    by_fac = defaultdict(list)
    for d in DETAILS:
        by_fac[d['fid']].append(d['no'])
    bounds = {'S-SH': ('DEF-001', 'DEF-005'), 'S-CD': ('DEF-006', 'DEF-010'),
              'W-HD': ('DEF-011', 'DEF-022'), 'W-HN': ('DEF-023', 'DEF-032'),
              'W-HB': ('DEF-033', 'DEF-041'), 'D-YW': ('DEF-042', 'DEF-052')}
    for fid, (lo, hi) in bounds.items():
        assert min(by_fac[fid]) == lo and max(by_fac[fid]) == hi, (fid, by_fac[fid])
    # 重大清单
    majors = sorted(d['no'] for d in DETAILS if d['grade'] == G_MAJOR)
    assert majors == ['DEF-006', 'DEF-012', 'DEF-013', 'DEF-014', 'DEF-017', 'DEF-018',
                      'DEF-019', 'DEF-025', 'DEF-028', 'DEF-035', 'DEF-039', 'DEF-044',
                      'DEF-047', 'DEF-049', 'DEF-050'], majors
    # 分歧仲裁编号集合
    arb = sorted(d['no'] for d in DETAILS if d['xval'] == '双记分歧仲裁')
    assert arb == ['DEF-003', 'DEF-006', 'DEF-008', 'DEF-011', 'DEF-017', 'DEF-025',
                   'DEF-027', 'DEF-028', 'DEF-035', 'DEF-042', 'DEF-050', 'DEF-052'], arb
    # D-YW I-O04 双情形码
    o04 = [d for d in DETAILS if d['fid'] == 'D-YW' and d['item'] == 'I-O04']
    assert {d['sit'] for d in o04} == {'OPS-10', 'OPS-11'} and all(d['kind'] == '双记' for d in o04)
    print('validate OK: rows A=%d B=%d nonconf=%d defects=%d dual=%d single=%d grades=%s xv=%s repeats=%d' % (
        row_stats['A']['total'], row_stats['B']['total'],
        row_stats['A']['nonconf'] + row_stats['B']['nonconf'], len(DETAILS),
        kind_c['双记'], kind_c['单记'], dict(grade_c), dict(xv), len(repeats)))


def main():
    validate()
    build_attachment1()
    build_check_attachment('A')
    build_check_attachment('B')
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('done tid=%s defects=%d grades=%s' % (TID, len(DETAILS), dict(grade_c)))


if __name__ == '__main__':
    main()
