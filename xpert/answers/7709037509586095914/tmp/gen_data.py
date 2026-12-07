#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037509586095914 评估组织方案影响（P2 meta_hit=false）
场景：棉朵BloomBaby 国内直营门店「大区扁平化合并 + 区域共享 O2O 履约中台」组织调整方案影响评估
口径：CNY 全口径，基准日 2026-01-31，覆盖 SH-S01 / CD-S01 / 区域督导 / 同城 O2O 履约组共 68 名在册员工
产出：attachments/ 5份 + deliverables/ 1份（6个sheet）+ tmp/stats.json
"""
import json
import os
import sys
from collections import Counter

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

TID = '7709037509586095914'
BASE_DATE = '2026-01-31'

# ============================================================
# 城市社保与法务封顶参数（附件04）
# ============================================================
CITY_PARAMS = {
    '上海': {'social_rate': 0.35, 'avg_wage': 12183, 'cap_3x': 36549, 'max_n': 12},
    '成都': {'social_rate': 0.30, 'avg_wage': 9500,  'cap_3x': 28500, 'max_n': 12},
    '杭州': {'social_rate': 0.32, 'avg_wage': 10800, 'cap_3x': 32400, 'max_n': 12},
}

COST_PARAMS = {
    'transfer_train_per_head': 3200.0,   # 内部转岗赋能培训 CNY/人
    'o2o_train_per_head': 2400.0,        # O2O共享池交叉技能与系统适配培训 CNY/人
    'o2o_dispatch_it_setup': 38000.0,    # 区域共享O2O排班与协同看板一次性配置费 CNY
    'retention_high': 15000.0,           # 高风险(红牌)核心人才6个月留任护航包 CNY/人
    'retention_med': 4000.0,             # 中风险(黄牌)转岗/共享池适应补贴 CNY/人
    'retention_low': 0.0,
}

# ============================================================
# Span of Control 合规区间（ORG-01）
# ============================================================
SPAN_LIMITS = {
    '战略统筹层': (4, 8),
    '职能支持管理层': (4, 10),
    '门店履约管理层': (5, 12),
}

# ============================================================
# O2O 运营产能与门店基线（附件03，2025-08 ~ 2026-01）
# ============================================================
O2O_MONTHS = ['2025-08', '2025-09', '2025-10', '2025-11', '2025-12', '2026-01']
OPS_BASELINE = [
    # (month, hub, offline_gmv, foot_traffic, o2o_orders, avg_daily_o2o, peak_daily_o2o, peak_days, avg_fulfill_min, cross_comm_hrs_wk)
    ('2025-08', '上海SH-S01+华东O2O', 685000, 5420, 3193, 103, 148, 8, 41, 15.0),
    ('2025-09', '上海SH-S01+华东O2O', 712000, 5680, 3300, 110, 152, 8, 40, 15.5),
    ('2025-10', '上海SH-S01+华东O2O', 748000, 5910, 3410, 110, 156, 8, 39, 16.0),
    ('2025-11', '上海SH-S01+华东O2O', 924000, 7180, 3720, 124, 175, 10, 46, 18.5),
    ('2025-12', '上海SH-S01+华东O2O', 836000, 6540, 3534, 114, 162, 9, 42, 16.5),
    ('2026-01', '上海SH-S01+华东O2O', 892000, 6890, 3627, 117, 170, 10, 44, 17.5),
    ('2025-08', '成都CD-S01+西南O2O', 512000, 4360, 2325, 75,  112, 8, 43, 12.0),
    ('2025-09', '成都CD-S01+西南O2O', 534000, 4510, 2460, 82,  118, 8, 42, 12.5),
    ('2025-10', '成都CD-S01+西南O2O', 562000, 4720, 2573, 83,  122, 8, 41, 13.0),
    ('2025-11', '成都CD-S01+西南O2O', 698000, 5790, 2850, 95,  135, 10, 47, 15.5),
    ('2025-12', '成都CD-S01+西南O2O', 628000, 5180, 2635, 85,  126, 9, 43, 13.5),
    ('2026-01', '成都CD-S01+西南O2O', 665000, 5490, 2790, 90,  132, 10, 45, 14.5),
]
O2O_CAPACITY_PARMS = {
    'asis_cap_per_head': 22,       # 独立分仓单人日均处理上限（单/人/日）
    'tobe_cap_per_head': 30,       # 共享中台集中调度+预包装后单人日均上限（单/人/日）
    'peak_load_threshold': 0.90,   # 波峰日安全负载率上限 90.0%
    'weekly_comm_save_rate': 0.55, # 取消L2/L3大区层级后周度无效沟通审批压缩比例 55%
}

# ============================================================
# 68 名员工主数据（原始输入，全部衍生字段均由脚本从本表重算）
# ============================================================
def _emp(eid, name, region, unit, city, role, seq, lvl, mgr,
         join_ym, fixed, perf, bonus_m, grade, cert, key_tag,
         to_unit, to_role, to_seq, to_lvl, to_mgr, action, adj_pct, load_tag):
    return {
        'eid': eid, 'name': name, 'region': region, 'unit': unit, 'city': city,
        'role': role, 'seq': seq, 'lvl': lvl, 'mgr': mgr,
        'join_date': f'{join_ym}-01',
        'fixed': float(fixed), 'perf': float(perf), 'bonus_m': float(bonus_m),
        'grade': grade, 'cert': cert, 'key_tag': key_tag,
        'to_unit': to_unit, 'to_role': to_role, 'to_seq': to_seq,
        'to_lvl': to_lvl, 'to_mgr': to_mgr, 'action': action,
        'adj_pct': float(adj_pct), 'load_tag': load_tag,
    }


EMPLOYEES = [
    # ---------- L1 (1人) ----------
    _emp('E01', '沈明哲', '直营总部', '直营总部', '杭州', '国内直营零售总监', 'M', 'L1', 'ROOT',
         '2023-03', 32000, 8000, 1.0, 'A', '金牌店长认证', '核心',
         '全国直营总部', '国内直营零售总监', 'M', 'L1', 'ROOT', '原岗留任', 0.0, '常规延续'),

    # ---------- L2 (2人) ----------
    # E02 华东大区运营经理：月均应发 34000+8000=42000 > 上海3倍封顶36549，触发封顶截断！
    _emp('E02', '周志远', '华东大区', '华东大区', '上海', '华东大区运营经理', 'M', 'L2', 'E01',
         '2023-06', 34000, 8000, 1.0, 'B', '金牌店长认证', '骨干',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),
    # E03 西南大区运营经理：转岗统筹全国直营督导与陈列质检主管（L2）
    _emp('E03', '林嘉诚', '西南大区', '西南大区', '成都', '西南大区运营经理', 'M', 'L2', 'E01',
         '2023-05', 25000, 5000, 1.0, 'S', '金牌店长认证', '核心',
         '全国直营督导组', '全国直营督导与陈列质检主管', 'M', 'L2', 'E01', '内部转岗', 0.08, '跨区统筹扩权'),

    # ---------- L3 (6人) ----------
    _emp('E04', '陈思颖', '华东大区', '华东督导组', '上海', '华东门店督导甲', 'M', 'L3', 'E02',
         '2023-08', 15000, 3000, 1.0, 'S', '高级育婴师/营养师', '核心',
         '直营私域赋能组', '直营私域与育儿赋能主管', 'M', 'L2', 'E01', '内部转岗', 0.08, '跨区统筹扩权'),
    _emp('E05', '许泽宇', '华东大区', '华东督导组', '上海', '华东门店督导乙', 'M', 'L3', 'E02',
         '2024-02', 13500, 2500, 1.0, 'A', '门店陈列师', '骨干',
         '全国直营督导组', '全国巡店督导专员', 'P', 'L3', 'E03', '内部转岗', 0.0, '跨区巡店负荷'),
    _emp('E06', '吴启航', '华东大区', '华东O2O履约组', '上海', '华东O2O履约主管', 'M', 'L3', 'E02',
         '2023-09', 14500, 3000, 1.0, 'S', 'O2O调度认证', '核心',
         '区域共享O2O履约中台', '区域共享O2O履约中台负责人', 'M', 'L2', 'E01', '内部转岗', 0.10, '跨区统筹扩权'),
    _emp('E07', '唐晓琳', '西南大区', '西南督导组', '成都', '西南门店督导甲', 'M', 'L3', 'E03',
         '2024-01', 12000, 2200, 1.0, 'A', '门店陈列师', '骨干',
         '全国直营督导组', '全国巡店督导专员', 'P', 'L3', 'E03', '内部转岗', 0.0, '跨区巡店负荷'),
    _emp('E08', '何建波', '西南大区', '西南督导组', '成都', '西南门店督导乙', 'M', 'L3', 'E03',
         '2024-08', 11500, 2000, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),
    _emp('E09', '罗敏慧', '西南大区', '西南O2O履约组', '成都', '西南O2O履约主管', 'M', 'L3', 'E03',
         '2024-04', 11800, 2200, 1.0, 'B', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),

    # ---------- L4 (8人) ----------
    # SH-S01 店长 E10：原岗留任，To-Be Span 6->13（超幅预警+1人）+ 金牌店长 -> 触发ORG-07！
    _emp('E10', '顾若曦', '华东大区', 'SH-S01旗舰店', '上海', 'SH-S01旗舰店店长', 'M', 'L4', 'E04',
         '2023-04', 15500, 3500, 1.0, 'S', '金牌店长认证', '核心',
         'SH-S01旗舰店', 'SH-S01旗舰店店长', 'M', 'L2', 'E01', '原岗留任', 0.05, '跨区统筹扩权'),
    # SH-S01 副店长 E11：M转P去管理化，司龄18个月=1年6月(测试用若离职N=2.0) -> 高风险红牌！
    _emp('E11', '梁宇轩', '华东大区', 'SH-S01旗舰店', '上海', 'SH-S01副店长', 'M', 'L4', 'E04',
         '2024-05', 11500, 2500, 1.0, 'A', '高级育婴师/营养师', '核心',
         'SH-S01旗舰店', 'SH-S01资深陈列与排班指导员', 'P', 'L3', 'E10', '内部转岗', 0.0, '管理转专业P岗'),
    # SH-S01 育儿顾问组长 E12：M转P去管理化 + 高级育婴师/营养师 -> 高风险红牌！
    _emp('E12', '张雪梅', '华东大区', 'SH-S01旗舰店', '上海', 'SH-S01育儿顾问组长', 'M', 'L4', 'E05',
         '2024-03', 10500, 2200, 1.0, 'S', '高级育婴师/营养师', '核心',
         'SH-S01旗舰店', 'SH-S01首席母婴育儿专家', 'P', 'L3', 'E10', '内部转岗', 0.0, '管理转专业P岗'),
    _emp('E13', '高俊杰', '华东大区', '华东O2O履约组', '上海', '华东O2O调度班长', 'M', 'L4', 'E06',
         '2024-07', 9200, 1800, 1.0, 'B', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),
    # CD-S01 店长 E14：原岗留任，To-Be Span 5->11 + 金牌店长 -> 触发ORG-07！
    _emp('E14', '王诗涵', '西南大区', 'CD-S01旗舰店', '成都', 'CD-S01旗舰店店长', 'M', 'L4', 'E07',
         '2023-07', 12500, 2800, 1.0, 'S', '金牌店长认证', '核心',
         'CD-S01旗舰店', 'CD-S01旗舰店店长', 'M', 'L2', 'E01', '原岗留任', 0.05, '跨区统筹扩权'),
    _emp('E15', '赵志强', '西南大区', 'CD-S01旗舰店', '成都', 'CD-S01副店长', 'M', 'L4', 'E07',
         '2024-08', 9500, 2000, 1.0, 'B', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),
    # CD-S01 育儿顾问组长 E16：M转P去管理化 + 高级育婴师/营养师 -> 高风险红牌！
    _emp('E16', '刘佳欣', '西南大区', 'CD-S01旗舰店', '成都', 'CD-S01育儿顾问组长', 'M', 'L4', 'E08',
         '2024-04', 8800, 1800, 1.0, 'A', '高级育婴师/营养师', '核心',
         'CD-S01旗舰店', 'CD-S01首席母婴育儿专家', 'P', 'L3', 'E14', '内部转岗', 0.0, '管理转专业P岗'),
    _emp('E17', '孙伟平', '西南大区', '西南O2O履约组', '成都', '西南O2O调度班长', 'M', 'L4', 'E09',
         '2024-09', 7800, 1500, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),

    # ---------- L5: SH-S01 母婴育儿顾问 8人 (E18~E25, As-Is mgr=E12) ----------
    _emp('E18', '沈心怡', '华东大区', 'SH-S01旗舰店', '上海', '高级母婴育儿顾问', 'P', 'L5', 'E12',
         '2024-02', 8200, 1800, 1.0, 'S', '高级育婴师/营养师', '核心',
         'SH-S01旗舰店', '高级母婴育儿顾问', 'P', 'L3', 'E10', '原岗留任', 0.0, '私域赋能双线'),
    _emp('E19', '叶紫萱', '华东大区', 'SH-S01旗舰店', '上海', '母婴育儿顾问', 'P', 'L5', 'E12',
         '2024-06', 7600, 1500, 1.0, 'A', '高级育婴师/营养师', '骨干',
         'SH-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E20', '陆瑶佳', '华东大区', 'SH-S01旗舰店', '上海', '母婴育儿顾问', 'P', 'L5', 'E12',
         '2024-09', 7400, 1500, 1.0, 'B', '母婴护理师', '骨干',
         'SH-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E21', '苏蔓婷', '华东大区', 'SH-S01旗舰店', '上海', '母婴育儿顾问', 'P', 'L5', 'E12',
         '2025-01', 7200, 1400, 1.0, 'A', '母婴护理师', '常规',
         'SH-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E22', '朱雨晴', '华东大区', 'SH-S01旗舰店', '上海', '母婴育儿顾问', 'P', 'L5', 'E12',
         '2025-03', 7000, 1400, 1.0, 'B', '无', '常规',
         'SH-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E23', '蒋文静', '华东大区', 'SH-S01旗舰店', '上海', '母婴育儿顾问', 'P', 'L5', 'E12',
         '2025-05', 7000, 1300, 1.0, 'B', '无', '常规',
         'SH-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E24', '夏可欣', '华东大区', 'SH-S01旗舰店', '上海', '高级母婴育儿顾问', 'P', 'L5', 'E12',
         '2024-04', 8000, 1700, 1.0, 'S', '高级育婴师/营养师', '核心',
         '直营私域赋能组', '线上育儿赋能专员', 'P', 'L3', 'E04', '内部转岗', 0.0, '私域赋能双线'),
    # E25：司龄18个月整(2024-08~2026-01 = 18月 -> 1年6个月 -> N=2.0)
    _emp('E25', '方思琪', '华东大区', 'SH-S01旗舰店', '上海', '母婴育儿顾问', 'P', 'L5', 'E12',
         '2024-08', 7100, 1200, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),

    # ---------- L5: SH-S01 导购/收银/体验专员 11人 (E26~E36) ----------
    _emp('E26', '曹梦洁', '华东大区', 'SH-S01旗舰店', '上海', '资深门店导购', 'O', 'L5', 'E10',
         '2023-10', 6800, 1400, 1.0, 'A', '门店陈列师', '骨干',
         'SH-S01旗舰店', '资深门店导购', 'O', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E27', '姚依琳', '华东大区', 'SH-S01旗舰店', '上海', '门店导购', 'O', 'L5', 'E10',
         '2024-05', 6200, 1200, 1.0, 'B', '无', '常规',
         'SH-S01旗舰店', '门店导购', 'O', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E28', '胡静雯', '华东大区', 'SH-S01旗舰店', '上海', '门店导购', 'O', 'L5', 'E10',
         '2025-02', 6000, 1200, 1.0, 'B', '无', '常规',
         'SH-S01旗舰店', '门店导购', 'O', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E29', '施雅琪', '华东大区', 'SH-S01旗舰店', '上海', '收银专员', 'O', 'L5', 'E10',
         '2024-10', 6100, 1000, 1.0, 'A', '无', '常规',
         'SH-S01旗舰店', '收银专员', 'O', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E30', '范梓涵', '华东大区', 'SH-S01旗舰店', '上海', '体验区互动专员', 'O', 'L5', 'E10',
         '2025-04', 6000, 1100, 1.0, 'B', '无', '常规',
         'SH-S01旗舰店', '体验区互动专员', 'O', 'L3', 'E10', '原岗留任', 0.0, '常规延续'),
    _emp('E31', '严一鸣', '华东大区', 'SH-S01旗舰店', '上海', '陈列支持专员', 'O', 'L5', 'E10',
         '2024-03', 6800, 1300, 1.0, 'A', '门店陈列师', '骨干',
         '全国直营督导组', '陈列质检专员', 'P', 'L3', 'E03', '内部转岗', 0.0, '跨区巡店负荷'),
    _emp('E32', '季宏伟', '华东大区', 'SH-S01旗舰店', '上海', '门店排班支持专员', 'O', 'L5', 'E11',
         '2024-07', 6600, 1200, 1.0, 'A', '无', '骨干',
         '全国直营督导组', '排班赋能专员', 'P', 'L3', 'E03', '内部转岗', 0.0, '跨区巡店负荷'),
    _emp('E33', '韩佳琪', '华东大区', 'SH-S01旗舰店', '上海', '会员接待导购', 'O', 'L5', 'E11',
         '2024-05', 6500, 1300, 1.0, 'A', '无', '骨干',
         '直营私域赋能组', '私域会员运营专员', 'P', 'L3', 'E04', '内部转岗', 0.0, '私域赋能双线'),
    _emp('E34', '董晓彤', '华东大区', 'SH-S01旗舰店', '上海', '体验区互动专员', 'O', 'L5', 'E11',
         '2024-11', 6400, 1200, 1.0, 'B', '无', '常规',
         '直营私域赋能组', '私域内容运营专员', 'P', 'L3', 'E04', '内部转岗', 0.0, '私域赋能双线'),
    _emp('E35', '俞子墨', '华东大区', 'SH-S01旗舰店', '上海', '驻店O2O核销专员', 'O', 'L5', 'E11',
         '2024-06', 6300, 1200, 1.0, 'A', 'O2O调度认证', '骨干',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    # E36：2025-09入职，司龄5个月(<6个月 -> N=0.5 边界!)
    _emp('E36', '陶俊熙', '华东大区', 'SH-S01旗舰店', '上海', '门店导购', 'O', 'L5', 'E11',
         '2025-09', 6000, 1000, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),

    # ---------- L5: CD-S01 母婴育儿顾问 7人 (E37~E43, As-Is mgr=E16) ----------
    _emp('E37', '彭若兰', '西南大区', 'CD-S01旗舰店', '成都', '高级母婴育儿顾问', 'P', 'L5', 'E16',
         '2024-01', 6800, 1400, 1.0, 'S', '高级育婴师/营养师', '核心',
         'CD-S01旗舰店', '高级母婴育儿顾问', 'P', 'L3', 'E14', '原岗留任', 0.0, '私域赋能双线'),
    _emp('E38', '曾雅妮', '西南大区', 'CD-S01旗舰店', '成都', '母婴育儿顾问', 'P', 'L5', 'E16',
         '2024-05', 6200, 1200, 1.0, 'A', '母婴护理师', '骨干',
         'CD-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E39', '钟沛然', '西南大区', 'CD-S01旗舰店', '成都', '母婴育儿顾问', 'P', 'L5', 'E16',
         '2024-10', 6000, 1200, 1.0, 'B', '母婴护理师', '常规',
         'CD-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E40', '邓欣然', '西南大区', 'CD-S01旗舰店', '成都', '母婴育儿顾问', 'P', 'L5', 'E16',
         '2025-02', 5800, 1100, 1.0, 'A', '无', '常规',
         'CD-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E41', '谢诗雨', '西南大区', 'CD-S01旗舰店', '成都', '母婴育儿顾问', 'P', 'L5', 'E16',
         '2025-04', 5800, 1100, 1.0, 'B', '无', '常规',
         'CD-S01旗舰店', '母婴育儿顾问', 'P', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E42', '傅雪莹', '西南大区', 'CD-S01旗舰店', '成都', '高级母婴育儿顾问', 'P', 'L5', 'E16',
         '2024-03', 6600, 1400, 1.0, 'S', '高级育婴师/营养师', '核心',
         '直营私域赋能组', '线上育儿赋能专员', 'P', 'L3', 'E04', '内部转岗', 0.0, '私域赋能双线'),
    _emp('E43', '龚佳怡', '西南大区', 'CD-S01旗舰店', '成都', '母婴育儿顾问', 'P', 'L5', 'E16',
         '2025-01', 5900, 1000, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),

    # ---------- L5: CD-S01 导购/收银/体验专员 10人 (E44~E53) ----------
    _emp('E44', '邱子涵', '西南大区', 'CD-S01旗舰店', '成都', '资深门店导购', 'O', 'L5', 'E14',
         '2023-11', 5600, 1200, 1.0, 'A', '门店陈列师', '骨干',
         'CD-S01旗舰店', '资深门店导购', 'O', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E45', '肖婉婷', '西南大区', 'CD-S01旗舰店', '成都', '门店导购', 'O', 'L5', 'E14',
         '2024-06', 5100, 1000, 1.0, 'B', '无', '常规',
         'CD-S01旗舰店', '门店导购', 'O', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E46', '雷诺然', '西南大区', 'CD-S01旗舰店', '成都', '门店导购', 'O', 'L5', 'E14',
         '2025-03', 5000, 1000, 1.0, 'B', '无', '常规',
         'CD-S01旗舰店', '门店导购', 'O', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E47', '潘雅文', '西南大区', 'CD-S01旗舰店', '成都', '收银专员', 'O', 'L5', 'E14',
         '2024-09', 5100, 900, 1.0, 'A', '无', '常规',
         'CD-S01旗舰店', '收银专员', 'O', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E48', '魏思敏', '西南大区', 'CD-S01旗舰店', '成都', '体验区互动专员', 'O', 'L5', 'E14',
         '2025-05', 5000, 900, 1.0, 'B', '无', '常规',
         'CD-S01旗舰店', '体验区互动专员', 'O', 'L3', 'E14', '原岗留任', 0.0, '常规延续'),
    _emp('E49', '丁晨曦', '西南大区', 'CD-S01旗舰店', '成都', '陈列支持专员', 'O', 'L5', 'E15',
         '2024-04', 5600, 1100, 1.0, 'A', '门店陈列师', '骨干',
         '全国直营督导组', '陈列质检专员', 'P', 'L3', 'E03', '内部转岗', 0.0, '跨区巡店负荷'),
    _emp('E50', '田昊天', '西南大区', 'CD-S01旗舰店', '成都', '门店培训支持专员', 'O', 'L5', 'E15',
         '2024-07', 5500, 1100, 1.0, 'A', '无', '骨干',
         '全国直营督导组', '门店培训专员', 'P', 'L3', 'E03', '内部转岗', 0.0, '跨区巡店负荷'),
    _emp('E51', '侯乐怡', '西南大区', 'CD-S01旗舰店', '成都', '会员接待导购', 'O', 'L5', 'E15',
         '2024-08', 5400, 1100, 1.0, 'A', '无', '骨干',
         '直营私域赋能组', '私域会员运营专员', 'P', 'L3', 'E04', '内部转岗', 0.0, '私域赋能双线'),
    _emp('E52', '康语嫣', '西南大区', 'CD-S01旗舰店', '成都', '驻店O2O核销专员', 'O', 'L5', 'E15',
         '2024-05', 5300, 1000, 1.0, 'A', 'O2O调度认证', '骨干',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E53', '段鹏飞', '西南大区', 'CD-S01旗舰店', '成都', '门店导购', 'O', 'L5', 'E15',
         '2025-06', 5000, 900, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),

    # ---------- L5: 华东 O2O 履约组 8人 (E54~E61, As-Is mgr=E13) ----------
    _emp('E54', '袁浩轩', '华东大区', '华东O2O履约组', '上海', 'O2O调度专员', 'O', 'L5', 'E13',
         '2024-02', 6600, 1200, 1.0, 'A', 'O2O调度认证', '骨干',
         '区域共享O2O履约中台', '共享O2O调度专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E55', '任子怡', '华东大区', '华东O2O履约组', '上海', 'O2O拣货打包员', 'O', 'L5', 'E13',
         '2024-04', 6000, 1100, 1.0, 'A', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E56', '史明杰', '华东大区', '华东O2O履约组', '上海', 'O2O拣货打包员', 'O', 'L5', 'E13',
         '2024-09', 5900, 1100, 1.0, 'B', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E57', '黎安琪', '华东大区', '华东O2O履约组', '上海', 'O2O同城配送协调员', 'O', 'L5', 'E13',
         '2025-01', 6100, 1100, 1.0, 'A', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E58', '汪宇航', '华东大区', '华东O2O履约组', '上海', 'O2O拣货打包员', 'O', 'L5', 'E13',
         '2025-03', 5900, 1000, 1.0, 'B', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E59', '钱若菲', '华东大区', '华东O2O履约组', '上海', 'O2O售后协调员', 'O', 'L5', 'E13',
         '2024-06', 6400, 1200, 1.0, 'A', '无', '骨干',
         '直营私域赋能组', 'O2O私域客服专员', 'P', 'L3', 'E04', '内部转岗', 0.0, '私域赋能双线'),
    _emp('E60', '贾志豪', '华东大区', '华东O2O履约组', '上海', 'O2O拣货打包员', 'O', 'L5', 'E13',
         '2024-11', 5900, 1000, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),
    _emp('E61', '崔博文', '华东大区', '华东O2O履约组', '上海', 'O2O同城配送协调员', 'O', 'L5', 'E13',
         '2025-07', 5800, 1000, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),

    # ---------- L5: 西南 O2O 履约组 7人 (E62~E68, As-Is mgr=E17) ----------
    _emp('E62', '雷思远', '西南大区', '西南O2O履约组', '成都', 'O2O调度专员', 'O', 'L5', 'E17',
         '2024-03', 5600, 1100, 1.0, 'A', 'O2O调度认证', '骨干',
         '区域共享O2O履约中台', '共享O2O调度专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E63', '白露洁', '西南大区', '西南O2O履约组', '成都', 'O2O拣货打包员', 'O', 'L5', 'E17',
         '2024-06', 5000, 900, 1.0, 'A', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E64', '贺佳明', '西南大区', '西南O2O履约组', '成都', 'O2O拣货打包员', 'O', 'L5', 'E17',
         '2024-10', 4900, 900, 1.0, 'B', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E65', '倪婉清', '西南大区', '西南O2O履约组', '成都', 'O2O同城配送协调员', 'O', 'L5', 'E17',
         '2025-02', 5100, 900, 1.0, 'A', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E66', '滕浩然', '西南大区', '西南O2O履约组', '成都', 'O2O拣货打包员', 'O', 'L5', 'E17',
         '2025-04', 4900, 900, 1.0, 'B', '无', '常规',
         '区域共享O2O履约中台', '共享O2O履约专员', 'O', 'L3', 'E06', 'O2O共享池整合', 0.0, '共享池轮值'),
    _emp('E67', '孔祥瑞', '西南大区', '西南O2O履约组', '成都', 'O2O拣货打包员', 'O', 'L5', 'E17',
         '2024-11', 4900, 800, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),
    _emp('E68', '严若涵', '西南大区', '西南O2O履约组', '成都', 'O2O同城配送协调员', 'O', 'L5', 'E17',
         '2025-08', 4800, 800, 1.0, 'C', '无', '常规',
         '优化分流退出', '优化分流退出', '退出', '退出', 'EXIT', '合规优化分流', 0.0, '退出'),
]

assert len(EMPLOYEES) == 68, f'Expected 68, got {len(EMPLOYEES)}'
EMP_MAP = {e['eid']: e for e in EMPLOYEES}


# ============================================================
# 计算逻辑：司龄、树深、Span、薪酬、N+1、风险评分（全部程序重算）
# ============================================================
def tenure_months_of(join_date_str):
    """截至 2026-01-31 的在职整月数（每月1日入职，含 2026-01 整月）。"""
    y, m, _ = map(int, join_date_str.split('-'))
    return (2026 - y) * 12 + (1 - m) + 1


def n_years_of(months):
    """劳动合同法47条 N 折算：每满1年计1；余<6月按0.5；余>=6月按1；封顶12。"""
    full = months // 12
    rem = months % 12
    half = 0.0 if rem == 0 else (0.5 if rem < 6 else 1.0)
    return min(12.0, full + half)


def annual_cost_of(fixed, perf, bonus_m, city):
    rate = CITY_PARAMS[city]['social_rate']
    gross = fixed * (12.0 + bonus_m) + perf * 12.0
    return round(gross * (1.0 + rate), 2)


def tree_depths(nodes, mgr_key):
    """根据上级指针计算组织树每个节点的层级深度（ROOT 下一层为 1）。"""
    children = {}
    roots = []
    for e in nodes:
        m = e[mgr_key]
        if m == 'ROOT':
            roots.append(e['eid'])
        elif m != 'EXIT':
            children.setdefault(m, []).append(e['eid'])
    depth = {}
    queue = [(r, 1) for r in roots]
    while queue:
        nid, d = queue.pop(0)
        depth[nid] = d
        for ch in children.get(nid, []):
            queue.append((ch, d + 1))
    return depth, children


def span_category(e, mode):
    """将管理节点映射至 ORG-01 的三类跨度基准类别。"""
    lvl = e['lvl'] if mode == 'asis' else e['to_lvl']
    role = e['role'] if mode == 'asis' else e['to_role']
    if lvl == 'L1':
        return '战略统筹层'
    if '店长' in role or 'O2O' in role or '班长' in role:
        return '门店履约管理层'
    return '职能支持管理层'


def eval_span(nodes, mgr_key, mode):
    depth, children = tree_depths(nodes, mgr_key)
    max_depth = max(depth.values())
    rows = []
    for e in nodes:
        if mode == 'tobe' and e['action'] == '合规优化分流':
            continue
        subs = children.get(e['eid'], [])
        if len(subs) == 0:
            continue
        cat = span_category(e, mode)
        lo, hi = SPAN_LIMITS[cat]
        sp = len(subs)
        if sp < lo:
            status = '不合规-过窄冗余'
            ok = False
        elif sp > hi:
            status = '预警-超幅过载'
            ok = False
        else:
            status = '合规'
            ok = True
        rows.append({
            'eid': e['eid'],
            'name': e['name'],
            'role': e['role'] if mode == 'asis' else e['to_role'],
            'unit': e['unit'] if mode == 'asis' else e['to_unit'],
            'lvl': f'L{depth[e["eid"]]}',
            'cat': cat,
            'lo': lo,
            'hi': hi,
            'span': sp,
            'status': status,
            'ok': ok,
            'subs': subs,
        })
    return max_depth, depth, rows


def compute_risk(e, asis_spans, tobe_spans):
    """对保留池（54人）按 ORG-05~07 计算流失风险四维得分与硬规则校正。"""
    if e['action'] == '合规优化分流':
        return None
    sp_before = asis_spans.get(e['eid'], 0)
    sp_after = tobe_spans.get(e['eid'], 0)
    # R1 角色与汇报链冲击度 (满分30)
    if e['seq'] == 'M' and e['to_seq'] == 'P':
        r1 = 30
        r1_why = '原管理岗取消带队职责转P专业序列'
    elif e['action'] == 'O2O共享池整合':
        r1 = 22
        r1_why = '划入区域共享O2O中台改变排班与考核模式'
    elif e['action'] == '内部转岗' and e['to_seq'] != 'M':
        r1 = 18
        r1_why = '跨单元平级转岗至全国督导/私域支持组'
    elif (sp_before > 0 and sp_after >= sp_before * 1.5) or (e['action'] == '内部转岗' and e['to_seq'] == 'M'):
        r1 = 14
        r1_why = f'管理职级升格或幅度扩增≥50%（Span {sp_before}→{sp_after}）'
    else:
        r1 = 6
        r1_why = '原岗留任且核心职责延续'

    # R2 薪酬与负荷变动 (满分25)
    if e['adj_pct'] < 0:
        r2 = 25
        r2_why = '薪酬下调'
    elif e['adj_pct'] == 0 and (sp_after >= 11 or e['load_tag'] in ('管理转专业P岗', '共享池轮值', '跨区巡店负荷', '私域赋能双线')):
        r2 = 16
        r2_why = f'薪酬持平但工作负荷加重（{e["load_tag"]}）'
    elif e['adj_pct'] == 0:
        r2 = 6
        r2_why = '薪酬持平且工作负荷常规延续'
    elif e['adj_pct'] > 0 and (sp_after >= 11 or e['load_tag'] == '跨区统筹扩权'):
        r2 = 10
        r2_why = f'加薪{e["adj_pct"]*100:.0f}%但承接高幅度/跨区职责（{e["load_tag"]}）'
    else:
        r2 = 0
        r2_why = '薪酬上调且负荷正常'

    # R3 稀缺资质与不可替代性 (满分25)
    if e['key_tag'] == '核心' and e['cert'] in ('高级育婴师/营养师', '金牌店长认证'):
        r3 = 25
        r3_why = f'核心关键人才+稀缺资质（{e["cert"]}）'
    elif e['key_tag'] == '骨干' or e['cert'] != '无':
        r3 = 15
        r3_why = f'骨干员工或持证资质（{e["cert"]}）'
    else:
        r3 = 5
        r3_why = '标准化常规岗位'

    # R4 司龄敏感度与绩效抢手度 (满分20)
    tm = e['tenure_m']
    if 12 <= tm < 30:
        t_pts = 14
        t_why = f'司龄{tm}月∈[12,30)黄金跳槽期'
    elif tm < 12:
        t_pts = 11
        t_why = f'司龄{tm}月<12新入职磨合期'
    else:
        t_pts = 9
        t_why = f'司龄{tm}月≥30资深期'
    g_map = {'S': 6, 'A': 4, 'B': 2, 'C': 0}
    g_pts = g_map[e['grade']]
    r4 = t_pts + g_pts
    r4_why = f'{t_why}+绩效{e["grade"]}({g_pts}分)'

    total = r1 + r2 + r3 + r4
    band = '高风险' if total >= 70 else ('中风险' if total >= 50 else '低风险')

    # ORG-07 硬规则：核心人才 + 稀缺双证/金牌店长 + (R1+R2 >= 24) -> 强制下限高风险
    hard_org07 = (
        e['key_tag'] == '核心'
        and e['cert'] in ('高级育婴师/营养师', '金牌店长认证')
        and (r1 + r2) >= 24
    )
    final_grade = '高风险' if (hard_org07 and band != '高风险') else band
    rule_note = '命中ORG-07升级高风险' if (hard_org07 and band != '高风险') else ('高风险(兼符合ORG-07)' if hard_org07 else '分数档位')

    if final_grade == '高风险':
        ret_cost = COST_PARAMS['retention_high']
    elif final_grade == '中风险':
        ret_cost = COST_PARAMS['retention_med']
    else:
        ret_cost = COST_PARAMS['retention_low']

    return {
        'r1': r1, 'r1_why': r1_why,
        'r2': r2, 'r2_why': r2_why,
        'r3': r3, 'r3_why': r3_why,
        'r4': r4, 'r4_why': r4_why,
        'total': total, 'band': band, 'hard_org07': hard_org07,
        'final_grade': final_grade, 'rule_note': rule_note,
        'ret_cost': ret_cost,
    }


def compute_all():
    # 1. 基础衍生字段
    for e in EMPLOYEES:
        e['tenure_m'] = tenure_months_of(e['join_date'])
        e['avg_pay_12m'] = round(e['fixed'] + e['perf'], 2)
        e['asis_annual_cost'] = annual_cost_of(e['fixed'], e['perf'], e['bonus_m'], e['city'])
        if e['action'] == '合规优化分流':
            e['to_fixed'] = 0.0
            e['to_perf'] = 0.0
            e['to_annual_cost'] = 0.0
            n_m = n_years_of(e['tenure_m'])
            cap = CITY_PARAMS[e['city']]['cap_3x']
            capped_base = min(e['avg_pay_12m'], cap)
            e['n_months'] = n_m
            e['cap_triggered'] = e['avg_pay_12m'] > cap
            e['sev_base'] = capped_base
            e['notice_pay'] = e['fixed']
            e['sev_cost'] = round(n_m * capped_base + e['fixed'], 2)
            e['train_cost'] = 0.0
        else:
            e['to_fixed'] = round(e['fixed'] * (1.0 + e['adj_pct']), 2)
            e['to_perf'] = e['perf']
            e['to_annual_cost'] = annual_cost_of(e['to_fixed'], e['to_perf'], e['bonus_m'], e['city'])
            e['n_months'] = 0.0
            e['cap_triggered'] = False
            e['sev_base'] = 0.0
            e['notice_pay'] = 0.0
            e['sev_cost'] = 0.0
            if e['action'] == '内部转岗':
                e['train_cost'] = COST_PARAMS['transfer_train_per_head']
            elif e['action'] == 'O2O共享池整合':
                e['train_cost'] = COST_PARAMS['o2o_train_per_head']
            else:
                e['train_cost'] = 0.0

    # 2. 组织树深度与 Span
    asis_max_depth, asis_depths, asis_span_rows = eval_span(EMPLOYEES, 'mgr', 'asis')
    tobe_max_depth, tobe_depths, tobe_span_rows = eval_span(EMPLOYEES, 'to_mgr', 'tobe')
    asis_span_map = {r['eid']: r['span'] for r in asis_span_rows}
    tobe_span_map = {r['eid']: r['span'] for r in tobe_span_rows}

    # 校验所有职级标记与树计算深度100%一致
    for e in EMPLOYEES:
        assert f'L{asis_depths[e["eid"]]}' == e['lvl'], (e['eid'], asis_depths[e['eid']], e['lvl'])
        if e['action'] != '合规优化分流':
            assert f'L{tobe_depths[e["eid"]]}' == e['to_lvl'], (e['eid'], tobe_depths[e['eid']], e['to_lvl'])

    # 3. 流失风险评分
    for e in EMPLOYEES:
        rk = compute_risk(e, asis_span_map, tobe_span_map)
        e['risk'] = rk
        e['ret_cost'] = rk['ret_cost'] if rk else 0.0
        e['one_time_cost'] = round(e['sev_cost'] + e['train_cost'] + e['ret_cost'], 2)

    # 4. O2O 产能校验
    sh_peak = max(r[6] for r in OPS_BASELINE if 'SH-S01' in r[1])
    cd_peak = max(r[6] for r in OPS_BASELINE if 'CD-S01' in r[1])
    sh_avg = round(sum(r[5] for r in OPS_BASELINE if 'SH-S01' in r[1]) / 6.0, 1)
    cd_avg = round(sum(r[5] for r in OPS_BASELINE if 'CD-S01' in r[1]) / 6.0, 1)
    asis_sh_o2o_n = sum(1 for e in EMPLOYEES if e['unit'] == '华东O2O履约组' and e['lvl'] == 'L5')
    asis_cd_o2o_n = sum(1 for e in EMPLOYEES if e['unit'] == '西南O2O履约组' and e['lvl'] == 'L5')
    tobe_o2o_pool_n = sum(1 for e in EMPLOYEES if e['action'] == 'O2O共享池整合')

    sh_peak_load = round(sh_peak / (asis_sh_o2o_n * O2O_CAPACITY_PARMS['asis_cap_per_head']) * 100, 1)
    cd_peak_load = round(cd_peak / (asis_cd_o2o_n * O2O_CAPACITY_PARMS['asis_cap_per_head']) * 100, 1)
    comb_peak = sh_peak + cd_peak
    comb_cap = tobe_o2o_pool_n * O2O_CAPACITY_PARMS['tobe_cap_per_head']
    tobe_peak_load = round(comb_peak / comb_cap * 100, 1)
    comb_avg = round(sh_avg + cd_avg, 1)
    tobe_avg_load = round(comb_avg / comb_cap * 100, 1)

    avg_sh_comm = round(sum(r[9] for r in OPS_BASELINE if 'SH-S01' in r[1]) / 6.0, 2)
    avg_cd_comm = round(sum(r[9] for r in OPS_BASELINE if 'CD-S01' in r[1]) / 6.0, 2)
    weekly_comm_total = round(avg_sh_comm + avg_cd_comm, 2)
    weekly_comm_saved = round(weekly_comm_total * O2O_CAPACITY_PARMS['weekly_comm_save_rate'], 2)

    # 5. 财务汇总
    asis_annual_total = round(sum(e['asis_annual_cost'] for e in EMPLOYEES), 2)
    tobe_annual_total = round(sum(e['to_annual_cost'] for e in EMPLOYEES), 2)
    annual_net_savings = round(asis_annual_total - tobe_annual_total, 2)
    monthly_net_savings = round(annual_net_savings / 12.0, 2)

    sev_total = round(sum(e['sev_cost'] for e in EMPLOYEES), 2)
    transfer_train_total = round(sum(e['train_cost'] for e in EMPLOYEES if e['action'] == '内部转岗'), 2)
    o2o_train_total = round(sum(e['train_cost'] for e in EMPLOYEES if e['action'] == 'O2O共享池整合'), 2)
    it_setup_total = COST_PARAMS['o2o_dispatch_it_setup']
    ret_total = round(sum(e['ret_cost'] for e in EMPLOYEES), 2)
    base_one_time = round(sev_total + transfer_train_total + o2o_train_total + it_setup_total, 2)
    full_one_time = round(base_one_time + ret_total, 2)

    payback_full_m = round(full_one_time / monthly_net_savings, 2)
    payback_base_m = round(base_one_time / monthly_net_savings, 2)
    year1_net_full = round(annual_net_savings - full_one_time, 2)
    year1_net_base = round(annual_net_savings - base_one_time, 2)

    action_cnt = dict(Counter(e['action'] for e in EMPLOYEES))
    retained_n = sum(1 for e in EMPLOYEES if e['action'] != '合规优化分流')
    risk_cnt = dict(Counter(e['risk']['final_grade'] for e in EMPLOYEES if e['risk']))

    return {
        'asis_max_depth': asis_max_depth,
        'tobe_max_depth': tobe_max_depth,
        'asis_span_rows': asis_span_rows,
        'tobe_span_rows': tobe_span_rows,
        'asis_mgr_cnt': len(asis_span_rows),
        'tobe_mgr_cnt': len(tobe_span_rows),
        'asis_span_ok_cnt': sum(1 for r in asis_span_rows if r['ok']),
        'tobe_span_ok_cnt': sum(1 for r in tobe_span_rows if r['ok']),
        'asis_avg_span': round(sum(r['span'] for r in asis_span_rows) / len(asis_span_rows), 2),
        'tobe_avg_span': round(sum(r['span'] for r in tobe_span_rows) / len(tobe_span_rows), 2),
        'action_cnt': action_cnt,
        'retained_n': retained_n,
        'risk_cnt': risk_cnt,
        'asis_annual_total': asis_annual_total,
        'tobe_annual_total': tobe_annual_total,
        'annual_net_savings': annual_net_savings,
        'monthly_net_savings': monthly_net_savings,
        'sev_total': sev_total,
        'transfer_train_total': transfer_train_total,
        'o2o_train_total': o2o_train_total,
        'it_setup_total': it_setup_total,
        'ret_total': ret_total,
        'base_one_time': base_one_time,
        'full_one_time': full_one_time,
        'payback_full_m': payback_full_m,
        'payback_base_m': payback_base_m,
        'year1_net_full': year1_net_full,
        'year1_net_base': year1_net_base,
        'o2o': {
            'sh_peak': sh_peak, 'cd_peak': cd_peak, 'comb_peak': comb_peak,
            'sh_avg': sh_avg, 'cd_avg': cd_avg, 'comb_avg': comb_avg,
            'asis_sh_o2o_n': asis_sh_o2o_n, 'asis_cd_o2o_n': asis_cd_o2o_n,
            'tobe_o2o_pool_n': tobe_o2o_pool_n,
            'sh_peak_load_pct': sh_peak_load, 'cd_peak_load_pct': cd_peak_load,
            'comb_cap': comb_cap, 'tobe_peak_load_pct': tobe_peak_load,
            'tobe_avg_load_pct': tobe_avg_load,
            'weekly_comm_total': weekly_comm_total, 'weekly_comm_saved': weekly_comm_saved,
        },
    }


S = compute_all()


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 5 份输入附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01：国内直营组织现状与68人花名册 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    roster_rows = [
        [e['eid'], e['name'], e['region'], e['unit'], e['city'], e['role'], e['seq'],
         e['lvl'], e['mgr'], e['join_date'], e['tenure_m'], e['fixed'], e['perf'],
         e['bonus_m'], e['avg_pay_12m'], e['grade'], e['cert'], e['key_tag']]
        for e in EMPLOYEES
    ]
    write_table(wb, '员工花名册', f'棉朵BloomBaby 国内直营事业部组织现状花名册（截至 {BASE_DATE}，共68人，CNY口径）',
                ['工号', '姓名', '所属大区', '所属单元', '城市', '现岗位', '岗位序列', '现管理层级',
                 '直属上级工号', '入职日期', '司龄整月数', '月固定薪资CNY', '月均绩效CNY',
                 '年终奖月数', '近12月月均应发CNY', '近4季度绩效', '核心资质标记', '关键人才标记'],
                roster_rows, [8, 10, 10, 16, 8, 20, 10, 12, 14, 12, 12, 14, 14, 12, 18, 12, 18, 12])

    unit_cnt = Counter(e['unit'] for e in EMPLOYEES)
    mgr_cnt = Counter()
    for r in S['asis_span_rows']:
        mgr_cnt[r['unit']] += 1
    unit_rows = []
    for u, tot in unit_cnt.items():
        lvls = sorted({e['lvl'] for e in EMPLOYEES if e['unit'] == u})
        unit_rows.append([u, tot, mgr_cnt.get(u, 0), tot - mgr_cnt.get(u, 0), '/'.join(lvls)])
    write_table(wb, 'AsIs单元汇总', '现状各组织单元人数与管理岗分布',
                ['所属单元', '总人数', '现管理岗人数', '现一线/非管理人数', '覆盖层级'],
                unit_rows, [18, 10, 14, 18, 16])

    write_table(wb, '口径说明', '花名册与现状架构口径说明',
                ['口径项', '定义与规则'], [
                    ['评估基准日', '2026-01-31（方案计划自 2026-02-01 起实施）'],
                    ['品牌与业务范围', '仅覆盖棉朵BloomBaby国内直营零售事业部（直营总部+SH-S01上海旗舰店+CD-S01成都旗舰店+华东/西南督导及同城O2O履约组），全CNY口径'],
                    ['司龄整月数', '所有员工均按每月1日入职，整月数=(2026-入职年)×12+(1-入职月)+1（含2026-01整月）'],
                    ['近12月月均应发', '月固定薪资+月均绩效（不含年终奖），作为N+1经济补偿测算税前基数'],
                    ['管理层级定义', '按直属上级汇报树计算：ROOT下属E01为L1，逐层向下直至一线员工L5，现状深度共5级'],
                    ['岗位序列定义', 'M=带队管理序列（在现状或目标树有直接下属），P=专业序列（育儿顾问/督导专员/私域等），O=门店/履约一线操作序列'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件01_国内直营组织现状与68人花名册.xlsx'))

    # ---------- 附件02：大区扁平化与O2O中台调整方案 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    plan_rows = [
        [e['eid'], e['name'], e['unit'], e['role'], e['lvl'],
         e['to_unit'], e['to_role'], e['to_seq'], e['to_lvl'], e['to_mgr'],
         e['action'], f'{e["adj_pct"]*100:.0f}%', e['to_fixed'], e['to_perf'],
         e['bonus_m'] if e['action'] != '合规优化分流' else 0.0, e['load_tag']]
        for e in EMPLOYEES
    ]
    write_table(wb, '68人调整映射明细', '大区扁平化合并与区域共享O2O履约中台调整方案明细（68人逐人映射）',
                ['工号', '姓名', '原单元', '原岗位', '原层级', '目标单元', '目标岗位', '目标序列',
                 '目标层级', '目标直属上级工号', '调整类别', '固定薪资调整幅度', '目标月固定薪资CNY',
                 '目标月均绩效CNY', '目标年终奖月数', '负荷与协同标签'],
                plan_rows, [8, 10, 16, 20, 8, 20, 24, 10, 10, 16, 16, 16, 18, 16, 14, 18])

    unit_map_rows = [
        ['直营总部 (L1)', '全国直营总部 (L1)', '保留', '国内直营零售总监E01直接统管5名单元/门店负责人，取消L2大区经理中梗阻'],
        ['华东大区/西南大区 (L2)', '撤销大区层级', '合并撤销', '撤销大区经理层；华东E02合规优化分流，西南E03竞聘任用为全国直营督导与陈列质检主管(L2)'],
        ['华东督导组/西南督导组 (L3)', '全国直营督导组 (L2→L3)', '合并扁平化', '合并华东/西南督导为全国直营督导组，由E03直管6名巡店/陈列/排班/培训专员'],
        ['华东O2O/西南O2O履约组 (L3→L5)', '区域共享O2O履约中台 (L2→L3)', '池化整合', '取消两地独立班长与分仓架构，由E06统管12名共享O2O履约/调度专员（含2名原驻店核销员划转）'],
        ['SH-S01 / CD-S01 旗舰店 (L4→L5)', 'SH-S01 / CD-S01 旗舰店 (L2→L3)', '去副职扁平化', '撤销副店长与育儿组长管理汇报线，店长E10/E14直接向E01汇报；原骨干组长/副店长转P序列专业岗'],
        ['新增职能协同单元', '直营私域赋能组 (L2→L3)', '合并新建', '由原华东督导E04转任主管，承接两店高潜母婴顾问与导购共6人，统管微信小程序私域与线上育儿赋能'],
    ]
    write_table(wb, '单元重组对照表', 'As-Is 5级架构 → To-Be 3级架构单元重组对照',
                ['现状单元', '目标单元', '重组动作', '业务与组织调整说明'],
                unit_map_rows, [24, 24, 14, 78])

    write_table(wb, '方案口径说明', '组织调整方案口径与四分类互斥规则',
                ['口径项', '说明'], [
                    ['原岗留任', '岗位核心职责与所属单元基本延续（允许L2/L4因去层级引起汇报层级编号变化或小幅扩权加薪）'],
                    ['内部转岗', '跨单元调动或原管理序列(M)转为专业序列(P)岗位，及竞聘升任跨区L2新设主管（如E03/E04/E06）'],
                    ['O2O共享池整合', '划入「区域共享O2O履约中台」执行跨店跨城协同排班与波峰共享的一线履约/调度人员（含门店核销员转入）'],
                    ['合规优化分流', '因扁平化撤销大区/副店长/班长冗余及C绩效优化解除，按《劳动合同法》N+1全额合规补偿'],
                    ['薪酬保护原则', '所有内部转岗与O2O共享池整合人员不降薪（调薪幅度≥0%），M转P保留原固定薪资与绩效基数'],
                    ['驻地社保延续原则', '跨大区合并后所有保留员工仍在原驻地城市参保，雇主社保公积金率沿用现驻地城市标准（上海35%/成都30%/杭州32%）'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件02_大区扁平化与O2O中台调整方案.xlsx'))

    # ---------- 附件03：门店与O2O履约运营人效基线 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ops_rows = [list(r) for r in OPS_BASELINE]
    write_table(wb, '门店与O2O月度运营明细', '2025-08~2026-01 SH-S01与CD-S01门店及同城O2O运营基线',
                ['月份', '门店与履约枢纽', '线下门店GMV_CNY', '月均客流人次', 'O2O月订单数',
                 '日均O2O单量', '波峰日O2O单量', '月波峰天数', '平均同城履约时长分钟', '跨区沟通审批耗时小时每周'],
                ops_rows, [10, 22, 16, 14, 14, 14, 14, 12, 20, 22])

    cap_rows = [
        ['现状独立建制单人日均上限', O2O_CAPACITY_PARMS['asis_cap_per_head'], '单/人/日', '华东8人、西南7人各自独立排班与拣货，波峰无法跨区援手'],
        ['共享中台单人日均上限', O2O_CAPACITY_PARMS['tobe_cap_per_head'], '单/人/日', '区域共享O2O履约中台统一接单调度+爆品预包装+核销一体化，效率提升+36.4%'],
        ['波峰日安全负载率上限', f"{O2O_CAPACITY_PARMS['peak_load_threshold']*100:.1f}%", '百分比', '超过90%即存在超时违约与拣货差错风险'],
        ['跨层级沟通审批压缩率', f"{O2O_CAPACITY_PARMS['weekly_comm_save_rate']*100:.1f}%", '百分比', '撤销L2大区+冗余L3督导层级后，门店与中台直连总监，周沟通耗时下降55%'],
    ]
    write_table(wb, 'O2O共享池产能基准', '区域共享O2O履约中台产能提升与安全负载阈值',
                ['参数名称', '基准取值', '单位', '业务依据与说明'],
                cap_rows, [26, 14, 12, 76])

    write_table(wb, '运营口径说明', '运营人效与波峰承载校验口径',
                ['口径项', '计算公式与说明'], [
                    ['波峰日负载率', '区域或合并波峰日最大O2O单量 ÷ (当期O2O一线人数 × 单人日均产能上限)'],
                    ['合并波峰校验', '取SH-S01与CD-S01近6个月各自最高波峰日单量相加（最严并发压力测试），校验12名共享池专员产能'],
                    ['沟通效率释放', '两枢纽近6月平均每周跨区沟通审批耗时之和 × 55%，折算每周释放的管理协同工时'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件03_门店与O2O履约运营人效基线.xlsx'))

    # ---------- 附件04：薪酬成本与法务遣散参数 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    city_rows = [
        [c, f"{p['social_rate']*100:.1f}%", p['avg_wage'], p['cap_3x'], p['max_n'],
         'N部分受3倍社平封顶；+1代通知金按月固定薪资计发']
        for c, p in CITY_PARAMS.items()
    ]
    write_table(wb, '城市社保与封顶参数', '各城市雇主社保公积金率与《劳动合同法》经济补偿封顶参数',
                ['城市', '雇主社保公积金附加率', '上年度月社平工资CNY', '法定3倍社平封顶上限CNY',
                 'N最高封顶月数', '法务口径备注'],
                city_rows, [10, 22, 22, 24, 16, 52])

    cost_rows = [
        ['内部转岗赋能培训费', COST_PARAMS['transfer_train_per_head'], 'CNY/人', '适用于「内部转岗」人员（含跨组赋能、P岗认证与店长扩权培训）'],
        ['O2O共享池交叉技能培训费', COST_PARAMS['o2o_train_per_head'], 'CNY/人', '适用于「O2O共享池整合」人员（跨店核销、智能拣货与波峰调度培训）'],
        ['O2O共享排班看板配置费', COST_PARAMS['o2o_dispatch_it_setup'], 'CNY/次', '区域共享O2O履约中台轻量化排班与订单路由模块一次性IT适配费用'],
        ['高风险核心人才留任护航包', COST_PARAMS['retention_high'], 'CNY/人', '适用于最终风险=高风险(红牌)的留任/转岗关键人才（6个月过渡期津贴+导师带教补贴）'],
        ['中风险人员过渡适应补贴', COST_PARAMS['retention_med'], 'CNY/人', '适用于最终风险=中风险(黄牌)的跨组转岗/共享池轮值人员'],
    ]
    write_table(wb, '过渡成本与激励单价', '一次性过渡培训、系统适配及关键人才留任护航成本标准',
                ['成本项目', '单价/总额', '计量单位', '适用范围与依据'],
                cost_rows, [28, 14, 12, 72])

    write_table(wb, '成本与法务口径说明', '年化人力成本、N+1补偿与Payback计算口径',
                ['口径项', '精确公式'], [
                    ['单人年化人力总成本', '(月固定薪资×(12+年终奖月数) + 月均绩效×12) × (1 + 城市雇主社保公积金附加率)'],
                    ['N折算规则', '依据《劳动合同法》47条：满1年计1；不满6月按0.5；满6月不满1年按1；最高12个月'],
                    ['N+1遣散费公式', 'N × min(近12月月均应发CNY, 城市3倍社平封顶上限) + 1 × 月固定薪资(代通知金)'],
                    ['基准过渡总成本', 'N+1遣散费 + 内部转岗培训费 + O2O共享培训费 + O2O排班看板配置费'],
                    ['全口径过渡总成本', '基准过渡总成本 + 关键人才留任护航激励池（高风险15,000/人 + 中风险4,000/人）'],
                    ['静态Payback回本周期', '全口径一次性过渡总成本 ÷ (年化常续人力净降本 ÷ 12)，同时列示不含留任包基准回本周期作对照'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件04_薪酬成本与法务遣散参数.xlsx'))

    # ---------- 附件05：组织影响评估规则与风控口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['ORG-01', '管理层级与Span合规规则', '以直属上级树深度计算层级（ROOT下属E01为L1）。仅对有下属的节点统计Span of Control。合规区间：战略统筹层(L1)=[4,8]；职能支持管理层=[4,10]；门店履约管理层=[5,12]。低于下限判过窄冗余，高于上限判超幅预警。', '严格按组织树重算'],
        ['ORG-02', '人员安置四分法口径', '全体68人互斥划分为：原岗留任、内部转岗（含跨组调动、M转P及升任L2主管）、O2O共享池整合（划入共享O2O中台一线池）、合规优化分流。四项加总必须严格=68。', '不可重叠或遗漏'],
        ['ORG-03', 'N+1法务补偿与封顶规则', 'N按司龄整月数折算（余0→0，0<余<6→0.5，余≥6→1.0）。N补偿基数=min(近12月月均应发, 城市3倍社平封顶)；+1代通知金=1×月固定薪资（不封顶）。', '严守劳动合同法47条'],
        ['ORG-04', '财务净降本与Payback口径', '年化常续人力净降本=As-Is(68人)年化总成本−To-Be(54人)年化总成本。全口径一次性过渡成本=N+1遣散+转岗及O2O培训+IT看板配置+留任护航激励池。静态Payback(月)=全口径一次性过渡成本÷(年化净降本÷12)。', 'CNY全口径'],
        ['ORG-05', '流失风险四维评分模型', '仅对54名保留/转岗/共享池员工评分（满分100）：R1角色汇报冲击(30)+R2薪酬负荷变动(25)+R3稀缺资质与关键度(25)+R4司龄敏感度与绩效(20)。', '全部由附件字段计算'],
        ['ORG-06', '流失风险分档与缓释标准', '总分≥70→高风险(红牌，配15,000元6个月留任护航包)；[50,70)→中风险(黄牌，配4,000元过渡适应补贴)；<50→低风险(绿牌，常规跟进)。', '分级配置护航资源'],
        ['ORG-07', '核心店长与双证育儿硬规则', '关键人才=「核心」且核心资质∈{金牌店长认证, 高级育婴师/营养师}，且R1+R2≥24分者，即使总分<70亦强制升级为「高风险(红牌)」优先护航，防止核心店长与双证育儿骨干因跨度骤增或角色冲击流失。', '防核心流失一票闸门'],
        ['ORG-08', '超幅预警与O2O承载闸门', '若To-Be节点出现Span>上限（如SH-S01店长Span=13>12），禁止恢复L4副店长汇报层（保持3级扁平），须采用「非汇报线资深导师带教」或「将1名驻店核销岗划归O2O共享池」消解；共享O2O中台波峰负载率须≤90.0%。', '确保扁平化不反弹'],
    ]
    write_table(wb, '评估规则总表', '棉朵BloomBaby 组织方案影响评估规则 ORG-01~08',
                ['规则编号', '规则名称', '规则正文', '执行要求'], rules, [12, 24, 96, 22])

    score_table = [
        ['R1角色汇报冲击 (30)', '原M管理岗取消带队转P专业序列', '原序列=M 且 目标序列=P', 30, '含副店长/育儿组长转P岗'],
        ['R1角色汇报冲击 (30)', '并入O2O共享池整合', '调整类别=O2O共享池整合', 22, '改变排班模式与跨店考核'],
        ['R1角色汇报冲击 (30)', '跨单元非管理内部转岗', '调整类别=内部转岗 且 目标序列≠M', 18, '如门店转督导专员/私域专员'],
        ['R1角色汇报冲击 (30)', '管理幅度扩增≥50%或跨区升任L2', 'Span扩增≥50% 或 内部转岗至L2管理岗', 14, '如SH-S01/CD-S01店长及E03/E04/E06'],
        ['R1角色汇报冲击 (30)', '原岗留任常规延续', '不满足以上条件之原岗留任', 6, '一线门店常规留任'],
        ['R2薪酬负荷变动 (25)', '薪酬下调', '调薪幅度<0%', 25, '本方案遵循薪酬保护，实发0例'],
        ['R2薪酬负荷变动 (25)', '薪酬持平且工作负荷加重', '调薪=0% 且 (Span≥11或含转型/轮值/双线负荷标签)', 16, '包括M转P、共享池轮值、跨区巡店、私域双线'],
        ['R2薪酬负荷变动 (25)', '加薪但承接高跨度/跨区扩权', '调薪>0% 且 (Span≥11或跨区统筹扩权)', 10, '涵盖店长扩权+5%及L2主管+8%~10%'],
        ['R2薪酬负荷变动 (25)', '薪酬持平且负荷常规延续', '调薪=0% 且 负荷标签=常规延续', 6, '常规门店员工'],
        ['R2薪酬负荷变动 (25)', '加薪且负荷常规', '调薪>0% 且 负荷常规', 0, '—'],
        ['R3稀缺与关键度 (25)', '核心人才+稀缺双证/金牌店长', '关键人才=核心 且 资质∈{高级育婴师/营养师,金牌店长认证}', 25, '外部招聘替换周期长'],
        ['R3稀缺与关键度 (25)', '骨干员工或持单证资质', '关键人才=骨干 或 资质≠无', 15, '门店运营中坚'],
        ['R3稀缺与关键度 (25)', '标准化常规岗位', '关键人才=常规 且 资质=无', 5, '可快速替补'],
        ['R4司龄与绩效 (20)', '司龄基础分：黄金跳槽期', '12 ≤ 司龄月数 < 30', 14, '1~2.5年外部议价力最高'],
        ['R4司龄与绩效 (20)', '司龄基础分：新入职磨合期', '司龄月数 < 12', 11, '融入稳定性偏弱'],
        ['R4司龄与绩效 (20)', '司龄基础分：资深老臣期', '司龄月数 ≥ 30', 9, '司龄粘性较高'],
        ['R4司龄与绩效 (20)', '绩效抢手度附加分', 'S→6分；A→4分；B→2分；C→0分', 6, '与司龄基础分相加，满分20'],
    ]
    write_table(wb, 'Span与风险评分取值表', 'ORG-05 流失风险四维评分取值速查表',
                ['维度(满分)', '分档名称', '触发条件', '得分', '说明'],
                score_table, [20, 26, 46, 8, 36])

    write_table(wb, '留痕字段字典', '组织方案影响评估台账留痕字段字典',
                ['字段/模块', '必填', '来源与校验逻辑'], [
                    ['68人安置四分布', '是', '附件02统计：原岗留任+内部转岗+O2O共享池整合+合规优化分流=68'],
                    ['管理层级与Span节点明细', '是', '依据附件01/02直属上级树动态重算深度(5→3)及每个管理节点Span与合规判定'],
                    ['N+1遣散明细', '是', '严格逐人检验司龄折算N(0.5/1.0梯度)与城市3倍社平封顶截断'],
                    ['年化成本与Payback', '是', '列明全口径与不含留任护航包基准口径两套Payback，避免统计争议'],
                    ['流失风险与ORG-07校正', '是', '逐人保留R1~R4得分、总分、硬规则命中标记与定制缓释动作'],
                ], [24, 10, 82])
    wb.save(os.path.join(ATT, '附件05_组织影响评估规则与风控口径.xlsx'))


# ============================================================
# 交付物：国内直营组织调整影响评估台账（6个Sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 评估总览
    ac = S['action_cnt']
    rk = S['risk_cnt']
    ov_rows = [
        ['人员规模与安置', '现状在册员工总数', 68, '人', '覆盖直营总部、SH-S01、CD-S01及华东/西南督导与O2O组'],
        ['人员规模与安置', '调整后保留编制总数', S['retained_n'], '人', f"含原岗留任{ac['原岗留任']} + 内部转岗{ac['内部转岗']} + O2O共享池整合{ac['O2O共享池整合']}"],
        ['人员规模与安置', '原岗留任人数', ac['原岗留任'], '人', '占比 24/68=35.3%'],
        ['人员规模与安置', '内部转岗人数', ac['内部转岗'], '人', '占比 18/68=26.5%（含M转P、督导/私域转岗与3名L2主管任用）'],
        ['人员规模与安置', 'O2O共享池整合人数', ac['O2O共享池整合'], '人', '占比 12/68=17.6%（华东5+西南5+门店核销转入2）'],
        ['人员规模与安置', '合规优化分流人数', ac['合规优化分流'], '人', '占比 14/68=20.6%（撤销大区/副店/班长冗余及C绩效优化）'],
        ['架构与Span合规', '管理层级深度（As-Is → To-Be）', f"{S['asis_max_depth']}级 → {S['tobe_max_depth']}级", '层', '由5级大区层级扁平化降至3级（总监→单元负责人→一线/专员）'],
        ['架构与Span合规', '管理岗数量（As-Is → To-Be）', f"{S['asis_mgr_cnt']} → {S['tobe_mgr_cnt']}", '人', '管理岗精简11人（-64.7%），管理岗占比从25.0%降至11.1%'],
        ['架构与Span合规', '平均管理跨度（As-Is → To-Be）', f"{S['asis_avg_span']} → {S['tobe_avg_span']}", '人/主管', '平均跨度提升+124.1%，消除L2/L3一对一/一对二虚胖节点'],
        ['架构与Span合规', 'Span合规率（As-Is → To-Be）', f"{S['asis_span_ok_cnt']}/{S['asis_mgr_cnt']}({S['asis_span_ok_cnt']/S['asis_mgr_cnt']*100:.1f}%) → {S['tobe_span_ok_cnt']}/{S['tobe_mgr_cnt']}({S['tobe_span_ok_cnt']/S['tobe_mgr_cnt']*100:.1f}%)", '节点', 'To-Be 5/6节点合规，仅SH-S01店长E10 Span=13(超上限12)触发预警'],
        ['财务影响(CNY)', 'As-Is 年化总人力成本（68人）', S['asis_annual_total'], 'CNY/年', '含13薪、月均绩效及城市雇主社保公积金'],
        ['财务影响(CNY)', 'To-Be 年化常续人力成本（54人）', S['tobe_annual_total'], 'CNY/年', '含扩权L2主管与旗舰店长合规调薪及薪酬保护'],
        ['财务影响(CNY)', '年化常续人力净降本', S['annual_net_savings'], 'CNY/年', f"降幅 {S['annual_net_savings']/S['asis_annual_total']*100:.1f}%；月均净节约 {S['monthly_net_savings']:,.2f} 元"],
        ['财务影响(CNY)', '一次性N+1遣散费合计（14人）', S['sev_total'], 'CNY', '含E02触发上海3倍社平36,549元封顶截断及E36不满6月按0.5N'],
        ['财务影响(CNY)', '全口径一次性过渡总成本', S['full_one_time'], 'CNY', f"遣散{S['sev_total']:,.0f}+培训{S['transfer_train_total']+S['o2o_train_total']:,.0f}+IT看板{S['it_setup_total']:,.0f}+留任护航{S['ret_total']:,.0f}"],
        ['财务影响(CNY)', '静态 Payback 回本周期（全口径）', S['payback_full_m'], '个月', f"不含留任护航包基准口径={S['payback_base_m']}个月；首年净收益={S['year1_net_full']:,.2f}元"],
        ['运营与人才风险', 'O2O共享池波峰日负载率', f"{S['o2o']['tobe_peak_load_pct']}%", '百分比', f"双hub并发波峰{S['o2o']['comb_peak']}单/共享产能{S['o2o']['comb_cap']}单(≤90%安全线)，消除上海99.4%过载"],
        ['运营与人才风险', '54人流失风险分布（高/中/低）', f"高{rk.get('高风险',0)} / 中{rk.get('中风险',0)} / 低{rk.get('低风险',0)}", '人', '含ORG-07硬规则由中风险升级的4名核心骨干(E03/E04/E10/E14)，已配全额留任护航包'],
    ]
    write_table(wb, '评估总览', f'棉朵BloomBaby 国内直营组织调整方案影响评估总览（{BASE_DATE} · CNY口径）',
                ['评估模块', '核心指标', '评估结果', '单位', '依据与关键说明'],
                ov_rows, [18, 28, 22, 10, 68])

    # Sheet 2: 68人安置与成本明细
    emp_rows = []
    for e in EMPLOYEES:
        rk_grade = e['risk']['final_grade'] if e['risk'] else '退出'
        emp_rows.append([
            e['eid'], e['name'], e['unit'], e['role'], e['lvl'], e['city'],
            e['tenure_m'], e['action'], e['to_unit'], e['to_role'], e['to_lvl'],
            e['asis_annual_cost'], e['to_annual_cost'],
            round(e['asis_annual_cost'] - e['to_annual_cost'], 2),
            e['n_months'], '是' if e['cap_triggered'] else '否',
            e['sev_cost'], e['train_cost'], e['ret_cost'], e['one_time_cost'], rk_grade,
        ])
    write_table(wb, '68人安置与成本明细', '68名员工逐人安置去向、年化薪酬变动与一次性过渡成本明细（CNY）',
                ['工号', '姓名', '原单元', '原岗位', '原层级', '城市', '司龄整月',
                 '调整类别', '目标单元', '目标岗位', '目标层级', 'AsIs年化成本',
                 'ToBe年化成本', '年化净变动', 'N折算月数', '触发3倍封顶',
                 'N+1遣散费', '培训费', '留任护航包', '一次性过渡成本合计', '风险定档'],
                emp_rows, [7, 9, 14, 18, 8, 7, 9, 14, 18, 22, 9, 13, 13, 12, 10, 12, 12, 10, 11, 16, 10])

    # Sheet 3: 层级与Span合规分析
    sp_rows = []
    for mode_label, rows in [('As-Is 现状(5级)', S['asis_span_rows']), ('To-Be 调整后(3级)', S['tobe_span_rows'])]:
        for r in rows:
            advice = ''
            if r['status'] == '不合规-过窄冗余':
                advice = '撤销/合并管理层级，释放冗余管理人力'
            elif r['status'] == '预警-超幅过载':
                advice = '保留3级扁平不恢复副店长，由资深专家E11/E12任非汇报线轮值带教或划转1名核销/导购至共享池即降至12人合规'
            else:
                advice = '跨度处于合规区间（E06=12满载建议配合智能排班看板减压）' if r['span'] == r['hi'] else '跨度合规运行'
            sp_rows.append([
                mode_label, r['eid'], r['name'], r['unit'], r['role'], r['lvl'],
                r['cat'], f"[{r['lo']}, {r['hi']}]", r['span'], r['status'], advice,
            ])
    write_table(wb, '层级与Span合规分析', 'As-Is(17节点) vs To-Be(6节点) 管理跨度合规性逐节点审计',
                ['架构阶段', '工号', '姓名', '所属单元', '管理岗位', '树层级',
                 '跨度基准类别', '合规区间', '直属下属Span', '合规判定', '治理与缓释建议'],
                sp_rows, [16, 8, 9, 18, 24, 8, 16, 12, 14, 16, 56])

    # Sheet 4: 财务降本与回本测算
    fin_rows = [
        ['1. 常续年化成本对比', 'As-Is 现状总人力成本（68人）', S['asis_annual_total'], '含基础薪资、绩效、13薪及城市雇主社保公积金'],
        ['1. 常续年化成本对比', 'To-Be 调整后常续成本（54人）', S['tobe_annual_total'], '含3名L2扩权主管+8%~10%、2名店长+5%及全员薪酬保护'],
        ['1. 常续年化成本对比', '年化常续人力净降本', S['annual_net_savings'], f"占As-Is总人力成本 {S['annual_net_savings']/S['asis_annual_total']*100:.1f}%"],
        ['1. 常续年化成本对比', '月均常续人力净节约', S['monthly_net_savings'], '年化常续人力净降本 ÷ 12'],
        ['2. 一次性过渡成本拆分', '合规优化N+1经济补偿金（14人）', S['sev_total'], '含E02(上海42,000→封顶36,549)、E36(5个月→0.5N)、E25(18个月→2.0N)'],
        ['2. 一次性过渡成本拆分', '内部转岗赋能培训费（18人×3,200）', S['transfer_train_total'], 'M转P专业认证、巡店SOP与私域赋能培训'],
        ['2. 一次性过渡成本拆分', 'O2O共享池交叉培训费（12人×2,400）', S['o2o_train_total'], '跨城同城配与小程序核销交叉培训'],
        ['2. 一次性过渡成本拆分', 'O2O共享排班与协同看板配置费', S['it_setup_total'], '一次性轻量化IT模块配置与对接'],
        ['2. 一次性过渡成本拆分', '基准过渡总成本（不含留任护航）', S['base_one_time'], '遣散 + 培训 + IT看板'],
        ['2. 一次性过渡成本拆分', '关键人才留任护航激励池（6个月）', S['ret_total'], f"高风险{S['risk_cnt'].get('高风险',0)}人×15,000 + 中风险{S['risk_cnt'].get('中风险',0)}人×4,000"],
        ['2. 一次性过渡成本拆分', '全口径一次性过渡总成本', S['full_one_time'], '基准过渡总成本 + 关键人才留任护航激励池'],
        ['3. 回本与多年现金流', '静态 Payback 回本周期（全口径）', S['payback_full_m'], '全口径一次性过渡总成本 ÷ 月均常续净节约（个月）'],
        ['3. 回本与多年现金流', '静态 Payback 回本周期（基准口径）', S['payback_base_m'], '不含留任护航包（个月）'],
        ['3. 回本与多年现金流', '第1年净财务收益（全口径）', S['year1_net_full'], '年化净降本 − 全口径一次性过渡总成本'],
        ['3. 回本与多年现金流', '第2年起年化净节约（常续）', S['annual_net_savings'], '过渡成本已出清，每年纯释放人力现金流'],
        ['4. O2O共享产能验证', 'As-Is 上海/成都波峰日负载率', f"{S['o2o']['sh_peak_load_pct']}% / {S['o2o']['cd_peak_load_pct']}%", f"上海波峰{S['o2o']['sh_peak']}单/8人×22={S['o2o']['sh_peak_load_pct']}%过载告警；成都{S['o2o']['cd_peak']}单/7人×22={S['o2o']['cd_peak_load_pct']}%"],
        ['4. O2O共享产能验证', 'To-Be 共享中台波峰负载率（12人）', f"{S['o2o']['tobe_peak_load_pct']}%", f"双hub并发波峰{S['o2o']['comb_peak']}单 ÷ (12人×30单={S['o2o']['comb_cap']}单) ≤ 90%安全阈值"],
        ['4. O2O共享产能验证', '每周跨区沟通审批工时释放', f"{S['o2o']['weekly_comm_saved']} 小时/周", f"两店平均周沟通{S['o2o']['weekly_comm_total']}小时 × 55%扁平压缩率"],
    ]
    write_table(wb, '财务降本与回本测算', 'CNY全口径财务降本、一次性过渡成本、静态Payback与O2O产能验证',
                ['测算分部', '指标项目', '测算结果', '口径与计算过程说明'],
                fin_rows, [22, 32, 20, 68])

    # Sheet 5: 关键人才流失风险与缓释
    risk_rows = []
    mitigation_map = {
        'E10': '配15,000元6个月护航津贴；授权E11/E12任非汇报线“值班带教导师”分担日常排班指导，消解Span=13超幅压力',
        'E14': '配15,000元6个月护航津贴；直连总监E01参与月度经营决策，明确业绩超额分红通道',
        'E11': '保留原薪资+配15,000元护航包；授予“SH-S01资深陈列与排班专家”P序列头衔与专业职级对等平移，保留晋升门店大店长绿色通道',
        'E12': '保留原薪资+配15,000元护航包；升级为“首席母婴育儿专家”，主责高端大件/过敏配方客户一对一顾问与新人带教津贴',
        'E16': '保留原薪资+配15,000元护航包；升级为“CD-S01首席母婴育儿专家”，主责西南区域VIP育儿沙龙与新人实训导师',
        'E18': '配15,000元护航包；明确门店+私域双线成单计提不重算减损，设带教补贴与专家认证津贴',
        'E24': '配15,000元护航包；纳入全国直营私域赋能核心种子团队，开放总部级育儿课程研发分润',
        'E37': '配15,000元护航包；明确门店+私域双线成单计提保底，优先配置高端出行大件体验邀约资源',
        'E42': '配15,000元护航包；纳入全国直营私域赋能核心种子团队，保障成都属地远程协同无需异地搬迁',
    }
    sorted_retained = sorted(
        [e for e in EMPLOYEES if e['risk']],
        key=lambda x: (-{'高风险': 2, '中风险': 1, '低风险': 0}[x['risk']['final_grade']], -x['risk']['total'], x['eid'])
    )
    for e in sorted_retained:
        rk = e['risk']
        mit = mitigation_map.get(
            e['eid'],
            '配4,000元过渡适应补贴，开展1对1目标与排班机制沟通并跟踪90天留存状态' if rk['final_grade'] == '中风险'
            else '纳入常规季度绩效面谈与新架构宣导'
        )
        risk_rows.append([
            e['eid'], e['name'], e['unit'], e['to_unit'], e['to_role'], e['cert'], e['key_tag'],
            rk['r1'], rk['r2'], rk['r3'], rk['r4'], rk['total'], rk['band'],
            rk['rule_note'], rk['final_grade'], rk['ret_cost'], mit,
        ])
    write_table(wb, '关键人才流失风险与缓释', '54名保留/转岗/共享池员工流失风险四维评分与精准缓释举措',
                ['工号', '姓名', '原单元', '目标单元', '目标岗位', '核心资质', '关键标记',
                 'R1冲击(30)', 'R2负荷(25)', 'R3稀缺(25)', 'R4司龄绩效(20)', '风险总分',
                 '分数初判', '硬规则校验', '最终风险等级', '护航预算CNY', '定制缓释举措'],
                risk_rows, [7, 9, 14, 18, 22, 16, 9, 11, 11, 11, 14, 10, 10, 20, 12, 13, 56])

    # Sheet 6: 口径说明
    cal_rows = [
        ['ORG-01 层级与Span', '以直属上级汇报树计算深度(5→3)；Span仅统计direct_reports>0节点；L1[4,8]、职能[4,10]、门店履约[5,12]', '附件01/02/05'],
        ['ORG-02 人员安置四分法', '原岗留任+内部转岗+O2O共享池整合+合规优化分流=68，互斥无重算', '附件02/05'],
        ['ORG-03 法务N+1与封顶', 'N=整年+余月分段(0/0.5/1.0)；N基数=min(近12月月均应发, 城市3倍社平封顶)；+1=月固定薪资', '附件01/04/05'],
        ['ORG-04 财务降本与回本', '年化总成本=(月固定×(12+年终月数)+月均绩效×12)×(1+城市社保率)；全口径Payback=总过渡成本÷月均净节约', '附件01/02/04/05'],
        ['ORG-05~07 流失风险', 'R1(30)+R2(25)+R3(25)+R4(20)=100；≥70红/[50,70)黄/<50绿；核心+双证/店长且R1+R2≥24强制升红', '附件01/02/05'],
        ['ORG-08 O2O并发波峰校验', '双枢纽并发波峰单量÷(共享池人数×30单/人/日)≤90.0%，确认降编不降履约SLA', '附件03/05'],
        ['数据血缘', '68人原数据←附件01；调整去向←附件02；O2O单量与产能←附件03；社保与培训单价←附件04；规则←附件05', '本台账'],
    ]
    write_table(wb, '口径说明', '组织影响评估台账核心公式与数据血缘',
                ['口径项', '公式/定义', '依据来源'], cal_rows, [22, 82, 20])

    wb.save(os.path.join(DEL, '国内直营组织调整影响评估台账.xlsx'))


def build_stats():
    high_risk = [e['eid'] for e in EMPLOYEES if e['risk'] and e['risk']['final_grade'] == '高风险']
    med_risk = [e['eid'] for e in EMPLOYEES if e['risk'] and e['risk']['final_grade'] == '中风险']
    low_risk = [e['eid'] for e in EMPLOYEES if e['risk'] and e['risk']['final_grade'] == '低风险']
    org07_fired = [e['eid'] for e in EMPLOYEES if e['risk'] and e['risk']['hard_org07']]
    org07_upgraded = [e['eid'] for e in EMPLOYEES if e['risk'] and e['risk']['hard_org07'] and e['risk']['band'] != '高风险']
    cap_cases = [e['eid'] for e in EMPLOYEES if e['cap_triggered']]
    exit_cases = [
        {'eid': e['eid'], 'name': e['name'], 'city': e['city'], 'tenure_m': e['tenure_m'],
         'n_months': e['n_months'], 'avg_pay_12m': e['avg_pay_12m'],
         'cap_triggered': e['cap_triggered'], 'sev_base': e['sev_base'],
         'notice_pay': e['notice_pay'], 'sev_cost': e['sev_cost']}
        for e in EMPLOYEES if e['action'] == '合规优化分流'
    ]
    high_risk_detail = [
        {'eid': e['eid'], 'name': e['name'], 'role': e['role'], 'to_role': e['to_role'],
         'r1': e['risk']['r1'], 'r2': e['risk']['r2'], 'r3': e['risk']['r3'], 'r4': e['risk']['r4'],
         'total': e['risk']['total'], 'band': e['risk']['band'],
         'hard_org07': e['risk']['hard_org07'], 'final_grade': e['risk']['final_grade']}
        for e in EMPLOYEES if e['risk'] and e['risk']['final_grade'] == '高风险'
    ]
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby国内直营门店大区扁平化合并与区域共享O2O履约中台组织调整影响评估',
        'currency': 'CNY',
        'base_date': BASE_DATE,
        'total_headcount': len(EMPLOYEES),
        'retained_headcount': S['retained_n'],
        'action_breakdown': S['action_cnt'],
        'hierarchy': {
            'asis_levels': S['asis_max_depth'],
            'tobe_levels': S['tobe_max_depth'],
            'asis_mgr_cnt': S['asis_mgr_cnt'],
            'tobe_mgr_cnt': S['tobe_mgr_cnt'],
            'asis_mgr_ratio_pct': round(S['asis_mgr_cnt'] / len(EMPLOYEES) * 100, 1),
            'tobe_mgr_ratio_pct': round(S['tobe_mgr_cnt'] / S['retained_n'] * 100, 1),
            'asis_avg_span': S['asis_avg_span'],
            'tobe_avg_span': S['tobe_avg_span'],
            'asis_span_ok': f"{S['asis_span_ok_cnt']}/{S['asis_mgr_cnt']}",
            'asis_span_ok_pct': round(S['asis_span_ok_cnt'] / S['asis_mgr_cnt'] * 100, 1),
            'tobe_span_ok': f"{S['tobe_span_ok_cnt']}/{S['tobe_mgr_cnt']}",
            'tobe_span_ok_pct': round(S['tobe_span_ok_cnt'] / S['tobe_mgr_cnt'] * 100, 1),
            'tobe_nodes': [
                {'eid': r['eid'], 'name': r['name'], 'role': r['role'], 'lvl': r['lvl'],
                 'span': r['span'], 'limit': [r['lo'], r['hi']], 'status': r['status']}
                for r in S['tobe_span_rows']
            ],
        },
        'financials': {
            'asis_annual_cost': S['asis_annual_total'],
            'tobe_annual_cost': S['tobe_annual_total'],
            'annual_net_savings': S['annual_net_savings'],
            'savings_pct': round(S['annual_net_savings'] / S['asis_annual_total'] * 100, 1),
            'monthly_net_savings': S['monthly_net_savings'],
            'severance_total': S['sev_total'],
            'cap_triggered_eids': cap_cases,
            'transfer_train_total': S['transfer_train_total'],
            'o2o_train_total': S['o2o_train_total'],
            'it_setup_total': S['it_setup_total'],
            'retention_pool_total': S['ret_total'],
            'base_one_time_cost': S['base_one_time'],
            'full_one_time_cost': S['full_one_time'],
            'payback_full_months': S['payback_full_m'],
            'payback_base_months': S['payback_base_m'],
            'year1_net_full': S['year1_net_full'],
            'year1_net_base': S['year1_net_base'],
        },
        'o2o_capacity': S['o2o'],
        'risk_summary': {
            'counts': S['risk_cnt'],
            'high_risk_eids': high_risk,
            'med_risk_eids': med_risk,
            'low_risk_eids': low_risk,
            'org07_triggered_eids': org07_fired,
            'org07_upgraded_eids': org07_upgraded,
            'high_risk_detail': high_risk_detail,
        },
        'exit_cases_detail': exit_cases,
    }
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print(json.dumps(stats, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
