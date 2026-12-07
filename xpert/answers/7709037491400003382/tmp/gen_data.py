#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037491400003382 设计零售岗位体系（P2 meta_hit=false）
场景：棉朵BloomBaby 国内直营旗舰店（SH-S01/CD-S01）与 O2O 全渠道新零售扩张
     （2026 规划扩至 6 家直营/精选店 + 总部共享支持中心，CNY 口径）零售岗位职级与晋升体系重构设计。
差异化：与 T7（海外多平台跨境电商岗位与 RACI 权责矩阵、USD 口径）彻底区隔。
产出：attachments/ 5份 + deliverables/ 1份（7 sheet）+ tmp/stats.json。
"""
import json
import os
import sys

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

TID = '7709037491400003382'
ANCHOR_DATE = '2025-11-01'
SOCIAL_RATE = 0.30          # 企业五险一金与法定福利附加系数（固定基薪 × 30%）
PROMO_RAISE_RATE = 0.10     # 晋升/转通道调薪增幅（10%，同时满足新职级 Min 保底与 Max 封顶）
NETWORK_LABOR_CAP = 0.165   # 全网络（含总部共享中心 HQ-O2O）年度综合人力费用率红线 16.5%

# ============================================================
# 1. 职级宽带薪酬标准（CNY/月固定基薪，7个职级）
# ============================================================
GRADE_BANDS = [
    dict(grade='P1', track='P', level=1, title='见习级', min_s=4500, q1=4875, mid=5250, q3=5625, max_s=6000,
         eq='见习起点', desc='入职适应与基础辅助执行，掌握标准SOP'),
    dict(grade='P2', track='P', level=2, title='专员级', min_s=5600, q1=6200, mid=6800, q3=7400, max_s=8000,
         eq='标准执行', desc='独立承担门店销售、O2O拣配或收银库存日常闭环'),
    dict(grade='P3', track='P', level=3, title='骨干级', min_s=7800, q1=8700, mid=9600, q3=10500, max_s=11400,
         eq='对齐 M1 下沿（P3↔M1跨通道桥接）', desc='熟练解决专业问题，承担高客单顾问转化、私域运维或人力排班核算'),
    dict(grade='P4', track='P', level=4, title='资深/专家级', min_s=10800, q1=12150, mid=13500, q3=14850, max_s=16200,
         eq='对齐 M2（P4↔M2双通道同薪等）', desc='领域专家，主导大件专业体验、O2O全渠道系统运营或跨店陈列标准制定'),
    dict(grade='M1', track='M', level=3, title='基层管理（副店长/值班）', min_s=9000, q1=10000, mid=11000, q3=12000, max_s=13000,
         eq='对齐 P3 中上（可由 P3 跨通道转入）', desc='班次值守、现场排班调度、初级员工带教与日常合规监督'),
    dict(grade='M2', track='M', level=4, title='中层管理（门店店长/督导）', min_s=12500, q1=14000, mid=15500, q3=17000, max_s=18500,
         eq='对齐 P4（单店经营第一责任人/督导）', desc='单店损益与人效目标达成、人员梯队培养或跨店巡检认证'),
    dict(grade='M3', track='M', level=5, title='资深管理（旗舰店长）', min_s=17000, q1=19250, mid=21500, q3=23750, max_s=26000,
         eq='大店综合统筹', desc='千万级旗舰大店与O2O标杆中心全盘统筹、区域店长带教孵化'),
]
BAND_MAP = {g['grade']: g for g in GRADE_BANDS}

# ============================================================
# 2. 5大职能序列 × 14个标准岗位说明书（JD）
# ============================================================
POSITIONS = [
    # 序列1：门店管理序列（3岗）
    dict(pos='POS-01', name='旗舰店长', seq='门店管理序列', grade='M3', track='M',
         scope='旗舰A级店专属', report_to='零售督导与店训经理/事业部负责人', var_rate=0.25,
         duty='统筹旗舰A级店（如SH-S01）年2000万级线下+O2O全盘经营、大件体验沙龙运营、店长梯队带教与Labor%红线管控',
         req='大专及以上，5年以上母婴/中高端零售大店管理经验，持门店店务与安全合规高级认证',
         kpi='年度营收达成率≥100%、Labor%≤14.5%、店均人效≥125万/FTE、M1/P4孵化≥2人/年',
         path='M2门店店长/零售督导→M3旗舰店长→大区零售总监'),
    dict(pos='POS-02', name='门店店长', seq='门店管理序列', grade='M2', track='M',
         scope='标准B级/精选C级店', report_to='零售督导与店训经理', var_rate=0.25,
         duty='全面负责标准B级或社区精选C级店日常运营、O2O全渠道联动业绩、团队排班激励与盘点防损合规',
         req='大专及以上，3年以上直营零售管理经验，近12月无合规红线记录且通过门店经营认证',
         kpi='月度销售达成率≥100%、单店Labor%达标、企微会员新增及复购率、盘点损耗率<0.2%',
         path='M1副店长→M2门店店长→M3旗舰店长或M2区域督导'),
    dict(pos='POS-03', name='门店副店长/值班经理', seq='门店管理序列', grade='M1', track='M',
         scope='旗舰A级/标准B级店', report_to='旗舰店长/门店店长', var_rate=0.25,
         duty='协助店长分担早晚班值守、高峰时段O2O与线下客流调度、新人带教实操与每日效期/收银稽核',
         req='2年以上零售经验（P3育儿顾问/私域骨干可跨通道转入），通过基层管理胜任力与防损考核',
         kpi='班次销售达成、排班工时合规率100%、O2O履约超时率<2%、所带新人转正留存率≥85%',
         path='P3骨干/外聘主管→M1副店长→M2门店店长'),

    # 序列2：顾问导购与育儿体验序列（4岗）
    dict(pos='POS-04', name='资深母婴育儿顾问', seq='顾问导购与育儿体验序列', grade='P4', track='P',
         scope='旗舰A级/标准B级店', report_to='门店店长/旗舰店长', var_rate=0.20,
         duty='主导高毛利大件耐用品（BB-1000婴儿车/CS-200安全座椅/CM-90床垫）深度咨询与安装示范、主持周末育儿沙龙并带教P2/P3',
         req='3年以上母婴顾问经验，持国家育婴师或品牌认证大件安全实操讲师证，近2季绩效至少1次A/S',
         kpi='大件品类连带成交率≥32%、高客单转化率、企微高净值客群月复购率≥38%、带教通过率≥90%',
         path='P3育儿顾问→P4资深母婴育儿顾问↔M2店长/店训经理（双通道互转）'),
    dict(pos='POS-05', name='育儿顾问', seq='顾问导购与育儿体验序列', grade='P3', track='P',
         scope='全部门店（A/B/C级）', report_to='副店长/门店店长', var_rate=0.20,
         duty='独立承接0-6岁全品类育儿咨询（喂养BF-150/FM-02、洗护BS-300/CM-50、耗材NB-DB01）、大件试推与会员方案定制',
         req='1年以上母婴销售经验，通过母婴育儿与大件专业认证，C2数字化全渠道胜任力≥3.3',
         kpi='个人月度GMV达成、客单价≥420元、连带件数≥2.6件、企微1v1绑定率≥65%',
         path='P2导购专员→P3育儿顾问→P4资深顾问 或 P3→M1副店长'),
    dict(pos='POS-06', name='门店导购专员', seq='顾问导购与育儿体验序列', grade='P2', track='P',
         scope='全部门店（A/B/C级）', report_to='副店长/门店店长', var_rate=0.20,
         duty='负责迎宾接待、纸尿裤NB-DB01/湿巾FW-80/玩具TK-100日常导购、货架补货陈列与引导扫码加入小程序商城',
         req='高中/中专及以上，具备零售服务基础与基本数字化扫码工具使用能力',
         kpi='个人接待成交转化率、小程序拉新企微沉淀数、货架缺货及时补货率≥98%',
         path='P1见习导购→P2门店导购专员→P3育儿顾问或转岗P2 O2O履约专员'),
    dict(pos='POS-07', name='见习导购/实习专员', seq='顾问导购与育儿体验序列', grade='P1', track='P',
         scope='旗舰A级/精选C级店', report_to='副店长/资深育儿顾问', var_rate=0.10,
         duty='承担基础理货补货、试推区清洁安全检查、活动物料派发与高峰期排队分流引导（支持高校兼职折算）',
         req='年满18周岁，完成入职安全与产品基础培训，通过试用期基础SOP测试',
         kpi='基础陈列合规率≥95%、出勤准时率100%、顾客基础满意度无差评',
         path='P1见习导购（满6个月考核）→P2门店导购专员/P2 O2O履约专员'),

    # 序列3：O2O全渠道与私域履约序列（3岗）
    dict(pos='POS-08', name='O2O全渠道运营主管', seq='O2O全渠道与私域履约序列', grade='P4', track='P',
         scope='总部共享中心（服务6店）', report_to='零售督导与店训经理/国内零售负责人', var_rate=0.20,
         duty='统筹6家门店微信小程序商城同城即时达流量承接、LBS库存共享分配、前置仓履约SLA规则制定与全渠道大促活动运营',
         req='3年以上新零售O2O运营或私域操盘经验，精通同城即时达/LBS仓网与门店SOP联动，O2O胜任力≥4.0',
         kpi='全网络O2O营收占比≥35%、30分钟拣配履约准时率≥98%、到店核销转化率≥28%',
         path='P3私域专员/零售运营专员→P4 O2O全渠道运营主管→总部全渠道经理'),
    dict(pos='POS-09', name='门店私域与社群运营专员', seq='O2O全渠道与私域履约序列', grade='P3', track='P',
         scope='旗舰A级/标准B级店', report_to='门店店长（业务虚线受HQ POS-08指导）', var_rate=0.20,
         duty='运营门店周边3-5km企微宝妈社群、执行分月龄育儿内容种草、纸尿裤/湿巾周期复购提醒及小程序直播到店引流',
         req='1年以上社群/私域运营经验，熟悉小程序分销、企微标签与母婴高频耗材复购节奏',
         kpi='单店企微有效好友增量、社群月度复购GMV贡献、小程序拼团/核销订单量',
         path='P2导购/履约专员→P3门店私域运营专员→P4 O2O运营主管或M1副店长'),
    dict(pos='POS-10', name='门店前置仓拣货与O2O履约专员', seq='O2O全渠道与私域履约序列', grade='P2', track='P',
         scope='全部门店（A/B/C级）', report_to='副店长/门店店长', var_rate=0.10,
         duty='专职承接门店3-5km同城即时达及小程序自提订单接单、30分钟内精准拣货打包、骑手交接核验及店间急调出库',
         req='高中及以上，熟悉PDA扫码拣货与防损打包标准（安全座椅/奶粉/洗护分装隔离）',
         kpi='5分钟接单率100%、30分钟拣配出库准时率≥98.5%、错发漏发率<0.1%',
         path='P1见习→P2 O2O履约专员→P3私域专员或P3零售人力运营专员'),

    # 序列4：商品陈列与门店仓配序列（2岗）
    dict(pos='POS-11', name='高级陈列与动线视觉专员', seq='商品陈列与门店仓配序列', grade='P4', track='P',
         scope='总部共享中心（服务6店）', report_to='国内零售负责人', var_rate=0.10,
         duty='制定A/B/C三类店型大件场景化陈列（婴儿车体验坡道/睡眠区）标准图册、季度换季上新橱窗落地与门店坪效诊断优化',
         req='3年以上中高端零售或母婴家居VM视觉陈列经验，能独立输出CAD动线图并巡店督改',
         kpi='6店陈列标准还原度≥95%、重点新品陈列区坪效提升≥12%、新店开业陈列按期交付率100%',
         path='门店骨干→P4高级陈列专员→总部视觉与空间设计经理'),
    dict(pos='POS-12', name='门店收银与库存管理专员', seq='商品陈列与门店仓配序列', grade='P2', track='P',
         scope='全部门店（A/B/C级）', report_to='副店长/门店店长', var_rate=0.10,
         duty='负责POS收银日清日结、高敏耗材（辅食/洗护BS-300/护臀膏CM-50）效期月度预警下架、门店调拨入库与循环盘点防损',
         req='中专/大专及以上，细致合规，零资金差错记录，熟练使用零售ERP与POS系统',
         kpi='账实相符率≥99.8%、临期品零流出、收银长短款差错率=0%、月度盘点按时完成率100%',
         path='P2收银与库存专员→P3人力规划与运营专员 或 M1副店长（需补销服认证）'),

    # 序列5：零售人力与培训督导序列（2岗）
    dict(pos='POS-13', name='零售督导与店训经理', seq='零售人力与培训督导序列', grade='M2', track='M',
         scope='总部共享中心（服务6店）', report_to='国内零售负责人', var_rate=0.20,
         duty='跨店巡检运营合规与安全红线、担任P/M双通道晋升实操认证主考官、主导2026新店筹备期店员带教与门店Labor%巡检',
         req='4年以上直营零售多店督导或店长经验，具备培训师认证与P/M人才评估面试实操经验',
         kpi='所辖门店合规巡检达标率≥96%、新店开业满编就绪率100%、P/M认证考评周期按期率100%',
         path='M2店长→M2零售督导与店训经理→M3大店总或零售运营总监'),
    dict(pos='POS-14', name='零售人力规划与运营专员', seq='零售人力与培训督导序列', grade='P3', track='P',
         scope='总部共享中心（服务6店）', report_to='零售督导与店训经理/HRBP', var_rate=0.10,
         duty='审核6家门店月度排班与兼职工时折算（174h/月）、核算宽带薪资/红绿点调薪/提成台账、监控各店编制缺口与Labor%预警',
         req='本科及以上，2年以上零售HR/排班工时或薪酬数据分析经验，熟练使用Excel建模复算',
         kpi='排班与薪资核算准确率100%、招聘缺口到岗及时率≥90%、月度Labor%预警报告按时率100%',
         path='P2门店骨干→P3零售人力规划与运营专员→P4 O2O运营主管/总部HRBP'),
]
POS_MAP = {p['pos']: p for p in POSITIONS}

# ============================================================
# 3. 门店网络规划（2026扩至6家直营/精选店 + 总部共享中心）与营收预算（CNY）
# ============================================================
TIER_RULES = {
    '旗舰A级': dict(std_fte=16, labor_cap=0.145, area='380-450㎡', desc='核心商圈品牌体验+全品类大件+O2O中心前置仓'),
    '标准B级': dict(std_fte=10, labor_cap=0.150, area='240-300㎡', desc='主力购物中心标准体验店+大件体验+3km同城达'),
    '社区精选C级': dict(std_fte=6, labor_cap=0.135, area='120-160㎡', desc='高周转社区精选店+50%以上O2O即时达与到店核销'),
    '总部共享中心': dict(std_fte=8, labor_cap=None, area='杭州总部', desc='统筹6店O2O流量、视觉陈列、督导认证与人力排班中台'),
}

# 单店标准编制配比矩阵（14岗 × 店型）
TIER_STAFFING = {
    '旗舰A级':     {'POS-01':1,'POS-02':0,'POS-03':2,'POS-04':2,'POS-05':3,'POS-06':3,'POS-07':1,'POS-08':0,'POS-09':1,'POS-10':2,'POS-11':0,'POS-12':1,'POS-13':0,'POS-14':0},
    '标准B级':     {'POS-01':0,'POS-02':1,'POS-03':1,'POS-04':1,'POS-05':2,'POS-06':2,'POS-07':0,'POS-08':0,'POS-09':1,'POS-10':1,'POS-11':0,'POS-12':1,'POS-13':0,'POS-14':0},
    '社区精选C级': {'POS-01':0,'POS-02':1,'POS-03':0,'POS-04':0,'POS-05':1,'POS-06':1,'POS-07':1,'POS-08':0,'POS-09':0,'POS-10':1,'POS-11':0,'POS-12':1,'POS-13':0,'POS-14':0},
    '总部共享中心': {'POS-01':0,'POS-02':0,'POS-03':0,'POS-04':0,'POS-05':0,'POS-06':0,'POS-07':0,'POS-08':2,'POS-09':0,'POS-10':0,'POS-11':2,'POS-12':0,'POS-13':2,'POS-14':2},
}

# JOB-06 爬坡超红线弹性压降优先级（若单店 Labor% > 店型红线，按优先级暂停非刚性编制1 FTE）
ELASTIC_DROP_RULE = {
    '旗舰A级': [('POS-07', 1, '见习导购转为高峰兼职弹性补位')],
    '标准B级': [('POS-04', 1, '新店爬坡期暂缓1名资深顾问，由POS-05+HQ督导带教承接，年化营收突破1150万后释放编制')],
    '社区精选C级': [('POS-07', 1, '爬坡期暂缓1名见习导购，由POS-06/POS-10交叉补位，年化营收突破680万后释放编制')],
}

STORES = [
    dict(code='SH-S01', name='上海静安旗舰体验店', city='上海', tier='旗舰A级', status='在营存量店',
         open_q='2024-Q2', area=420, hours='10:00-22:00',
         cur_rev=18800000, budget_offline=14200000, budget_o2o=6300000,
         note='国内旗舰标杆店，含大件体验沙龙+O2O前置微仓'),
    dict(code='CD-S01', name='成都太古里体验店', city='成都', tier='标准B级', status='在营存量店',
         open_q='2024-Q4', area=280, hours='10:00-22:00',
         cur_rev=11500000, budget_offline=8600000, budget_o2o=4000000,
         note='西南主力标准店，2026升级O2O前置拣配'),
    dict(code='NJ-S01', name='南京德基标准体验店', city='南京', tier='标准B级', status='2026-Q1规划新开',
         open_q='2026-Q1', area=260, hours='10:00-22:00',
         cur_rev=0, budget_offline=8000000, budget_o2o=3800000,
         note='华东重点新开标准B级店，成熟年化营收按1180万预算'),
    dict(code='WH-S01', name='武汉武商标准体验店', city='武汉', tier='标准B级', status='2026-Q2规划新开',
         open_q='2026-Q2', area=250, hours='10:00-22:00',
         cur_rev=0, budget_offline=7100000, budget_o2o=3400000,
         note='华中首店爬坡年化预算1050万，测试编制人效平衡触发'),
    dict(code='HZ-S01', name='杭州西湖社区精选店', city='杭州', tier='社区精选C级', status='2026-Q1规划新开',
         open_q='2026-Q1', area=145, hours='09:30-21:30',
         cur_rev=0, budget_offline=3200000, budget_o2o=4000000,
         note='总部同城O2O示范精选店，O2O营收占比55.6%'),
    dict(code='SZ-S02', name='深圳湾社区精选店', city='深圳', tier='社区精选C级', status='2026-Q2规划新开',
         open_q='2026-Q2', area=135, hours='10:00-22:00',
         cur_rev=0, budget_offline=2900000, budget_o2o=3500000,
         note='华南社区精选店（区别于SZ-P01快闪），爬坡年化640万，触发弹性平衡'),
    dict(code='HQ-O2O', name='国内零售与O2O共享支持中心', city='杭州', tier='总部共享中心', status='存量扩容中台',
         open_q='2024-Q1', area=0, hours='09:00-18:30',
         cur_rev=0, budget_offline=0, budget_o2o=0,
         note='服务6家直营门店的O2O运营/VM陈列/督导店训/人力排班共享中台'),
]

# ============================================================
# 4. 胜任力权重与晋升认证门禁阈值（JOB-02 / JOB-03）
# ============================================================
COMP_DIMS = [
    dict(code='C1', name='产品与育儿专业力', p_w=0.35, m_w=0.20, desc='0-6岁婴幼儿喂养/洗护/大件耐用品知识及安全示范能力'),
    dict(code='C2', name='O2O全渠道与数字化运营力', p_w=0.25, m_w=0.25, desc='微信小程序/企微私域/30min拣配/LBS库存协同操作能力'),
    dict(code='C3', name='客户服务与转化成交力', p_w=0.25, m_w=0.25, desc='场景化需求挖掘、大件连带成交、会员留存与客诉妥处能力'),
    dict(code='C4', name='团队带教与运营合规力', p_w=0.15, m_w=0.30, desc='新人带教、班次调度、效期/盘点/防损合规及人效意识'),
]

PROMO_GATES = {
    'P2': dict(min_tenure=6,  min_weighted=3.20, min_single=3.00, min_c4=0.00, cert='基础SOP与安全合规测试', perf_rule='近2季无C且≥1次A/S'),
    'P3': dict(min_tenure=12, min_weighted=3.60, min_single=3.30, min_c4=0.00, cert='母婴育儿与大件专业认证', perf_rule='近2季无C且≥1次A/S'),
    'P4': dict(min_tenure=12, min_weighted=4.10, min_single=3.80, min_c4=0.00, cert='资深顾问大件讲师/O2O专家认证', perf_rule='近2季无C且≥1次A/S'),
    'M1': dict(min_tenure=12, min_weighted=3.80, min_single=3.50, min_c4=3.80, cert='门店店务与防损合规初级认证', perf_rule='近2季无C且≥1次A/S'),
    'M2': dict(min_tenure=12, min_weighted=4.10, min_single=3.80, min_c4=4.00, cert='门店经营与人效管理认证', perf_rule='近2季无C且≥1次A/S'),
    'M3': dict(min_tenure=12, min_weighted=4.40, min_single=4.10, min_c4=4.30, cert='旗舰大店全盘统筹认证', perf_rule='近2季无C且≥1次A/S'),
}

# ============================================================
# 5. 现行在岗人员花名册（32人：SH-S01 14人 + CD-S01 12人 + HQ-O2O 6人）
# ============================================================
EMPLOYEES = [
    # SH-S01 (14人)
    dict(emp='E001', name='陈静', store='SH-S01', hire='2022-09-01', tenure=38, old_title='旗舰大店经理', old_grade='L6',
         mapped_pos='POS-01', salary=21000, q2='A', q3='A', violation='否'),
    dict(emp='E002', name='周琳', store='SH-S01', hire='2024-01-05', tenure=22, old_title='值班主管', old_grade='L4',
         mapped_pos='POS-03', salary=10800, q2='B+', q3='A', violation='否'),
    dict(emp='E003', name='林涛', store='SH-S01', hire='2023-01-10', tenure=34, old_title='带教店助', old_grade='L4',
         mapped_pos='POS-03', salary=13600, q2='B', q3='B', violation='否'),
    dict(emp='E004', name='苏婉', store='SH-S01', hire='2023-06-01', tenure=29, old_title='首席育儿师', old_grade='L5',
         mapped_pos='POS-04', salary=13800, q2='A', q3='S', violation='否'),
    dict(emp='E005', name='陆明', store='SH-S01', hire='2023-10-15', tenure=25, old_title='大件专家顾问', old_grade='L5',
         mapped_pos='POS-04', salary=13200, q2='B+', q3='A', violation='否'),
    dict(emp='E006', name='许晴', store='SH-S01', hire='2024-05-01', tenure=18, old_title='母婴顾问', old_grade='L3',
         mapped_pos='POS-05', salary=9200, q2='A', q3='S', violation='否'),
    dict(emp='E007', name='吴浩', store='SH-S01', hire='2024-03-01', tenure=20, old_title='母婴顾问', old_grade='L3',
         mapped_pos='POS-05', salary=9500, q2='A', q3='A', violation='否'),
    dict(emp='E008', name='赵雪', store='SH-S01', hire='2024-07-01', tenure=16, old_title='高阶导购', old_grade='L3',
         mapped_pos='POS-05', salary=8900, q2='B', q3='B+', violation='否'),
    dict(emp='E009', name='王敏', store='SH-S01', hire='2022-11-01', tenure=36, old_title='资深营业员', old_grade='L2',
         mapped_pos='POS-06', salary=8500, q2='B', q3='A', violation='否'),
    dict(emp='E010', name='沈佳', store='SH-S01', hire='2024-09-01', tenure=14, old_title='门店营业员', old_grade='L2',
         mapped_pos='POS-06', salary=6400, q2='B', q3='B+', violation='否'),
    dict(emp='E011', name='顾晨', store='SH-S01', hire='2025-03-01', tenure=8, old_title='门店营业员', old_grade='L2',
         mapped_pos='POS-06', salary=5200, q2='A', q3='S', violation='否'),
    dict(emp='E012', name='马悦', store='SH-S01', hire='2025-07-01', tenure=4, old_title='试用导购', old_grade='L1',
         mapped_pos='POS-07', salary=4200, q2='B', q3='B', violation='否'),
    dict(emp='E013', name='何雨', store='SH-S01', hire='2024-08-01', tenure=15, old_title='新媒体社群专员', old_grade='L3',
         mapped_pos='POS-09', salary=9000, q2='B+', q3='A', violation='否'),
    dict(emp='E014', name='郑凯', store='SH-S01', hire='2024-04-01', tenure=19, old_title='收银理货员', old_grade='L2',
         mapped_pos='POS-12', salary=6200, q2='B', q3='B+', violation='否'),

    # CD-S01 (12人)
    dict(emp='E015', name='宋薇', store='CD-S01', hire='2023-03-01', tenure=32, old_title='成都店长', old_grade='L5',
         mapped_pos='POS-02', salary=14500, q2='A', q3='S', violation='否'),
    dict(emp='E016', name='杨帆', store='CD-S01', hire='2024-05-01', tenure=18, old_title='储备副店', old_grade='L4',
         mapped_pos='POS-03', salary=10200, q2='B+', q3='A', violation='是'),
    dict(emp='E017', name='曾雅', store='CD-S01', hire='2023-11-01', tenure=24, old_title='资深顾问', old_grade='L5',
         mapped_pos='POS-04', salary=12400, q2='B+', q3='A', violation='否'),
    dict(emp='E018', name='唐瑜', store='CD-S01', hire='2024-02-01', tenure=21, old_title='育儿顾问', old_grade='L3',
         mapped_pos='POS-05', salary=8800, q2='B', q3='B', violation='否'),
    dict(emp='E019', name='邓欣', store='CD-S01', hire='2024-08-01', tenure=15, old_title='育儿顾问', old_grade='L3',
         mapped_pos='POS-05', salary=9100, q2='B', q3='B+', violation='否'),
    dict(emp='E020', name='刘芳', store='CD-S01', hire='2022-07-01', tenure=40, old_title='老资历营业员', old_grade='L2',
         mapped_pos='POS-06', salary=8300, q2='B', q3='B', violation='否'),
    dict(emp='E021', name='冯琪', store='CD-S01', hire='2024-09-01', tenure=14, old_title='普通导购', old_grade='L2',
         mapped_pos='POS-06', salary=6100, q2='B', q3='B', violation='否'),
    dict(emp='E022', name='彭晨', store='CD-S01', hire='2024-07-01', tenure=16, old_title='普通导购', old_grade='L2',
         mapped_pos='POS-06', salary=6300, q2='B+', q3='A', violation='否'),
    dict(emp='E023', name='廖婷', store='CD-S01', hire='2025-07-01', tenure=4, old_title='见习生', old_grade='L1',
         mapped_pos='POS-07', salary=4100, q2='B', q3='B', violation='否'),
    dict(emp='E024', name='袁磊', store='CD-S01', hire='2024-06-01', tenure=17, old_title='门店收银员', old_grade='L2',
         mapped_pos='POS-12', salary=5900, q2='B', q3='B+', violation='否'),
    dict(emp='E025', name='罗丹', store='CD-S01', hire='2024-12-01', tenure=11, old_title='门店库管员', old_grade='L2',
         mapped_pos='POS-12', salary=5400, q2='B', q3='B', violation='否'),
    dict(emp='E026', name='谢灵', store='CD-S01', hire='2024-10-01', tenure=13, old_title='驻店微商专员', old_grade='L3',
         mapped_pos='POS-09', salary=7500, q2='B', q3='B+', violation='否'),

    # HQ-O2O (6人)
    dict(emp='E027', name='梁超', store='HQ-O2O', hire='2023-09-01', tenure=26, old_title='小程序运营主管', old_grade='L5',
         mapped_pos='POS-08', salary=14000, q2='A', q3='A', violation='否'),
    dict(emp='E028', name='程思', store='HQ-O2O', hire='2024-04-01', tenure=19, old_title='零售人效排班专员', old_grade='L3',
         mapped_pos='POS-14', salary=10200, q2='A', q3='S', violation='否'),
    dict(emp='E029', name='董琪', store='HQ-O2O', hire='2022-12-01', tenure=35, old_title='资深陈列师', old_grade='L5',
         mapped_pos='POS-11', salary=16800, q2='B', q3='A', violation='否'),
    dict(emp='E030', name='贺峰', store='HQ-O2O', hire='2023-07-01', tenure=28, old_title='华东巡店督导', old_grade='L5',
         mapped_pos='POS-13', salary=15600, q2='B+', q3='A', violation='否'),
    dict(emp='E031', name='周宇', store='HQ-O2O', hire='2024-09-01', tenure=14, old_title='零售薪酬专员', old_grade='L3',
         mapped_pos='POS-14', salary=9200, q2='B', q3='B+', violation='否'),
    dict(emp='E032', name='曹敏', store='HQ-O2O', hire='2023-12-01', tenure=23, old_title='门店店训助教', old_grade='L5',
         mapped_pos='POS-13', salary=14200, q2='B+', q3='A', violation='否'),
]
EMP_MAP = {e['emp']: e for e in EMPLOYEES}

# ============================================================
# 6. 晋升与跨通道认证申报明细（10人：6人通过，4人分触G1/G2/G3/G4门禁）
# ============================================================
APPLICATIONS = [
    dict(app='APP-01', emp='E002', target_pos='POS-02', apply_type='纵向晋升(M1→M2)',
         c1=4.1, c2=4.2, c3=4.3, c4=4.3, cert='是', note='值班带店表现优异，拟派驻2026新开标准B级店任店长'),
    dict(app='APP-02', emp='E006', target_pos='POS-04', apply_type='纵向晋升(P3→P4)',
         c1=4.4, c2=4.0, c3=4.2, c4=3.9, cert='是', note='大件连带成交全店第一，主持4场会员育儿沙龙'),
    dict(app='APP-03', emp='E007', target_pos='POS-03', apply_type='跨通道转岗(P3→M1)',
         c1=3.9, c2=3.8, c3=4.0, c4=4.1, cert='是', note='专业骨干转管理入口，带教2名新导购通过考核'),
    dict(app='APP-04', emp='E009', target_pos='POS-05', apply_type='纵向晋升(P2→P3)',
         c1=4.0, c2=3.0, c3=4.1, c4=3.5, cert='是', note='传统导购销冠但O2O小程序/企微数字化操作薄弱（C2=3.0）'),
    dict(app='APP-05', emp='E011', target_pos='POS-05', apply_type='纵向晋升(P2→P3)',
         c1=3.9, c2=3.8, c3=3.9, c4=3.6, cert='是', note='高潜新人绩效S/A且胜任力达标，但当前在岗仅8个月'),
    dict(app='E006', emp='E015', target_pos='POS-01', apply_type='纵向晋升(M2→M3)',
         c1=4.3, c2=4.5, c3=4.5, c4=4.6, cert='是', note='成都店连续4季超额达成，晋升M3旗舰店长级统筹带教'),
    dict(app='APP-07', emp='E016', target_pos='POS-02', apply_type='纵向晋升(M1→M2)',
         c1=4.2, c2=4.1, c3=4.3, c4=4.2, cert='是', note='评分过线但近12月存在辅食效期盘点漏检合规红线违纪'),
    dict(app='APP-08', emp='E018', target_pos='POS-04', apply_type='纵向晋升(P3→P4)',
         c1=4.3, c2=4.1, c3=4.1, c4=4.0, cert='是', note='能力打分达标但近2季绩效均为B，未达至少1次A/S门槛'),
    dict(app='APP-09', emp='E022', target_pos='POS-05', apply_type='纵向晋升(P2→P3)',
         c1=3.9, c2=3.6, c3=3.8, c4=3.5, cert='是', note='导购转型育儿顾问，通过大件试推与耗材连带考核'),
    dict(app='APP-10', emp='E028', target_pos='POS-08', apply_type='专业跨序列晋升(P3→P4)',
         c1=4.0, c2=4.5, c3=4.1, c4=3.9, cert='是', note='主导排班与O2O履约时效分析模型，晋升O2O全渠道运营主管'),
]
# 修正 APP-06 编号笔误保证 APP-01~APP-10 唯一
APPLICATIONS[5]['app'] = 'APP-06'


# ============================================================
# 7. 核心程序化计算引擎（严禁硬编码任何派生数值）
# ============================================================
def annual_cost_of(base_monthly, var_rate):
    """员工年化总人工成本 = 月基薪 × 12 × (1 + 目标浮动绩效系数 + 企业社保福利系数0.30)"""
    return round(base_monthly * 12 * (1.0 + var_rate + SOCIAL_RATE), 2)


def eval_applications():
    results = []
    for a in APPLICATIONS:
        e = EMP_MAP[a['emp']]
        cur_pos = POS_MAP[e['mapped_pos']]
        tgt_pos = POS_MAP[a['target_pos']]
        tgt_grade = tgt_pos['grade']
        tgt_track = tgt_pos['track']
        gate = PROMO_GATES[tgt_grade]

        # 按目标岗位通道计算胜任力加权分
        if tgt_track == 'P':
            w_score = round(a['c1'] * 0.35 + a['c2'] * 0.25 + a['c3'] * 0.25 + a['c4'] * 0.15, 3)
        else:
            w_score = round(a['c1'] * 0.20 + a['c2'] * 0.25 + a['c3'] * 0.25 + a['c4'] * 0.30, 3)
        min_dim = min(a['c1'], a['c2'], a['c3'], a['c4'])

        # 四道门禁逐一判定
        g1_ok = e['tenure'] >= gate['min_tenure']
        g2_ok = (e['q2'] != 'C' and e['q3'] != 'C') and (e['q2'] in ('A', 'S') or e['q3'] in ('A', 'S'))
        g3_ok = (w_score >= gate['min_weighted']) and (min_dim >= gate['min_single']) and (a['c4'] >= gate['min_c4'])
        g4_ok = (a['cert'] == '是') and (e['violation'] == '否')

        reasons = []
        if not g1_ok:
            reasons.append(f"G1司龄不足({e['tenure']}月<{gate['min_tenure']}月)")
        if not g2_ok:
            reasons.append(f"G2绩效未达标({e['q2']}/{e['q3']},需无C且含A/S)")
        if not g3_ok:
            if w_score < gate['min_weighted']:
                reasons.append(f"G3加权分不足({w_score:.3f}<{gate['min_weighted']:.2f})")
            if min_dim < gate['min_single']:
                low_dims = [f"{k}={v}" for k, v in [('C1',a['c1']),('C2',a['c2']),('C3',a['c3']),('C4',a['c4'])] if v < gate['min_single']]
                reasons.append(f"G3单项短板({','.join(low_dims)}<{gate['min_single']:.2f})")
            if a['c4'] < gate['min_c4']:
                reasons.append(f"G3管理合规C4不足({a['c4']}<{gate['min_c4']:.2f})")
        if not g4_ok:
            if e['violation'] == '是':
                reasons.append('G4合规红线一票否决(近12月违纪)')
            if a['cert'] != '是':
                reasons.append('G4专项认证未通过')

        passed = g1_ok and g2_ok and g3_ok and g4_ok
        verdict = '通过认证' if passed else '暂缓/不予通过'
        results.append(dict(
            app=a['app'], emp=e['emp'], name=e['name'], store=e['store'],
            cur_pos=e['mapped_pos'], cur_grade=cur_pos['grade'],
            target_pos=a['target_pos'], target_grade=tgt_grade, target_track=tgt_track,
            apply_type=a['apply_type'], tenure=e['tenure'], perf=f"{e['q2']}/{e['q3']}",
            c1=a['c1'], c2=a['c2'], c3=a['c3'], c4=a['c4'],
            w_score=w_score, min_dim=min_dim, cert=a['cert'], violation=e['violation'],
            g1='通过' if g1_ok else '未通过',
            g2='通过' if g2_ok else '未通过',
            g3='通过' if g3_ok else '未通过',
            g4='通过' if g4_ok else '未通过',
            passed=passed, verdict=verdict,
            fail_reason='；'.join(reasons) if reasons else '全部门禁达标',
            note=a['note'],
        ))
    return results


APP_RESULTS = eval_applications()
APP_BY_EMP = {r['emp']: r for r in APP_RESULTS}


def eval_employees():
    """Step A：现岗映射与宽带红绿点校验；Step B：结合晋升结果计算新月薪与年化人工成本变化。"""
    rows = []
    for e in EMPLOYEES:
        pos = POS_MAP[e['mapped_pos']]
        g = pos['grade']
        b = BAND_MAP[g]
        s0 = e['salary']
        cr0 = round(s0 / b['mid'], 4)

        # 红绿点与区间细分
        if s0 < b['min_s']:
            dot = '绿点(低于Min)'
            zone = '绿点(<Min)'
            s_step_a = b['min_s']
            step_a_action = f'绿点刚性补齐至Min({b["min_s"]})'
        elif s0 > b['max_s']:
            dot = '红点(高于Max)'
            zone = '红点(>Max)'
            s_step_a = s0
            step_a_action = '红点高薪锁定冻薪(保留现薪停普调)'
        else:
            dot = '带宽内正常'
            if s0 < b['q1']:
                zone = '带宽内-低位[Min,Q1)'
            elif s0 <= b['q3']:
                zone = '带宽内-中位[Q1,Q3]'
            else:
                zone = '带宽内-高位(Q3,Max]'
            s_step_a = s0
            step_a_action = '维持现薪(正常纳入年度绩效联动)'

        # Step B：若通过晋升认证，进入目标岗位/职级并按 JOB-04 调薪
        app = APP_BY_EMP.get(e['emp'])
        if app and app['passed']:
            final_pos = app['target_pos']
            final_pos_obj = POS_MAP[final_pos]
            final_grade = final_pos_obj['grade']
            fb = BAND_MAP[final_grade]
            s_final = min(fb['max_s'], max(fb['min_s'], round(s_step_a * (1.0 + PROMO_RAISE_RATE))))
            promo_status = f"晋升通过→{final_pos}({final_grade})"
            final_action = f"晋升调薪至{s_final}元(max(新Min{fb['min_s']},现薪×1.10))"
            final_var = final_pos_obj['var_rate']
        else:
            final_pos = e['mapped_pos']
            final_pos_obj = pos
            final_grade = g
            fb = b
            s_final = s_step_a
            promo_status = f"未通过({app['fail_reason']})" if app else '未申报'
            final_action = step_a_action
            final_var = pos['var_rate']

        cr_final = round(s_final / fb['mid'], 4)
        ann_before = annual_cost_of(s0, pos['var_rate'])
        ann_step_a = annual_cost_of(s_step_a, pos['var_rate'])
        ann_final = annual_cost_of(s_final, final_var)

        rows.append(dict(
            emp=e['emp'], name=e['name'], store=e['store'],
            old_title=e['old_title'], old_grade=e['old_grade'],
            mapped_pos=e['mapped_pos'], mapped_name=pos['name'], mapped_grade=g,
            band_min=b['min_s'], band_mid=b['mid'], band_max=b['max_s'],
            salary_before=s0, cr_before=cr0, dot=dot, zone=zone,
            salary_step_a=s_step_a, green_lift=s_step_a - s0, step_a_action=step_a_action,
            promo_status=promo_status, final_pos=final_pos, final_grade=final_grade,
            salary_final=s_final, promo_lift=s_final - s_step_a, total_lift=s_final - s0,
            cr_final=cr_final, final_action=final_action,
            ann_before=ann_before, ann_step_a=ann_step_a, ann_final=ann_final,
        ))
    return rows


EMP_EVAL = eval_employees()


def eval_store_budgets():
    """测算6店+总部在标准满编(66 FTE)与JOB-06平衡优化(64 FTE)下的成本、Labor%与人效。"""
    def role_mid_annual(pos):
        p = POS_MAP[pos]
        mid = BAND_MAP[p['grade']]['mid']
        return annual_cost_of(mid, p['var_rate'])

    store_rows = []
    for st in STORES:
        tier = st['tier']
        tr = TIER_RULES[tier]
        tmpl = dict(TIER_STAFFING[tier])
        std_fte = sum(tmpl.values())
        std_cost = sum(role_mid_annual(k) * v for k, v in tmpl.items())
        rev = st['budget_offline'] + st['budget_o2o']

        std_labor_pct = round(std_cost / rev, 6) if rev > 0 else None
        std_cap_ok = (std_labor_pct <= tr['labor_cap']) if (rev > 0 and tr['labor_cap'] is not None) else True

        # 应用 JOB-06 弹性平衡规则
        opt_tmpl = dict(tmpl)
        opt_actions = []
        if rev > 0 and tr['labor_cap'] is not None and std_labor_pct > tr['labor_cap']:
            for drop_pos, drop_cnt, drop_reason in ELASTIC_DROP_RULE.get(tier, []):
                if opt_tmpl.get(drop_pos, 0) >= drop_cnt:
                    opt_tmpl[drop_pos] -= drop_cnt
                    opt_actions.append(f"暂缓{drop_pos}({POS_MAP[drop_pos]['name']})×{drop_cnt}: {drop_reason}")
                cur_cost = sum(role_mid_annual(k) * v for k, v in opt_tmpl.items())
                if cur_cost / rev <= tr['labor_cap']:
                    break

        opt_fte = sum(opt_tmpl.values())
        opt_cost = sum(role_mid_annual(k) * v for k, v in opt_tmpl.items())
        opt_labor_pct = round(opt_cost / rev, 6) if rev > 0 else None
        opt_cap_ok = (opt_labor_pct <= tr['labor_cap']) if (rev > 0 and tr['labor_cap'] is not None) else True

        # 现状存量人数与现状年化人工成本
        cur_emps = [r for r in EMP_EVAL if r['store'] == st['code']]
        cur_fte = len(cur_emps)
        cur_cost_before = sum(r['ann_before'] for r in cur_emps)
        cur_cost_after_promo = sum(r['ann_final'] for r in cur_emps)

        store_rows.append(dict(
            code=st['code'], name=st['name'], city=st['city'], tier=tier, status=st['status'],
            cur_rev=st['cur_rev'], budget_offline=st['budget_offline'], budget_o2o=st['budget_o2o'],
            budget_rev=rev, o2o_share=round(st['budget_o2o'] / rev, 4) if rev > 0 else 0.0,
            labor_cap=tr['labor_cap'],
            cur_fte=cur_fte, cur_cost_before=cur_cost_before, cur_cost_after_promo=cur_cost_after_promo,
            std_fte=std_fte, std_cost=std_cost, std_labor_pct=std_labor_pct, std_cap_ok=std_cap_ok,
            std_rev_per_fte=round(rev / std_fte, 2) if rev > 0 else 0.0,
            opt_fte=opt_fte, opt_cost=opt_cost, opt_labor_pct=opt_labor_pct, opt_cap_ok=opt_cap_ok,
            opt_rev_per_fte=round(rev / opt_fte, 2) if rev > 0 else 0.0,
            cost_saved=round(std_cost - opt_cost, 2),
            opt_action='；'.join(opt_actions) if opt_actions else '满编即达标，无需压降',
            std_tmpl=tmpl, opt_tmpl=opt_tmpl,
        ))
    return store_rows


STORE_BUDGETS = eval_store_budgets()


def eval_position_gaps():
    """汇总14标准岗位：现状映射人数(晋升前) / 晋升后可承接人数 / 66满编 / 64优化编制 / 净缺口。"""
    gap_rows = []
    for p in POSITIONS:
        pid = p['pos']
        cur_before = sum(1 for r in EMP_EVAL if r['mapped_pos'] == pid)
        cur_after = sum(1 for r in EMP_EVAL if r['final_pos'] == pid)
        std_req = sum(sr['std_tmpl'][pid] for sr in STORE_BUDGETS)
        opt_req = sum(sr['opt_tmpl'][pid] for sr in STORE_BUDGETS)
        gap_rows.append(dict(
            pos=pid, name=p['name'], seq=p['seq'], grade=p['grade'], track=p['track'],
            cur_before=cur_before, cur_after=cur_after,
            std_req=std_req, opt_req=opt_req,
            net_gap_std=std_req - cur_after,
            net_gap_opt=opt_req - cur_after,
        ))
    return gap_rows


POS_GAPS = eval_position_gaps()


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
# 8. 生成 5 份输入附件（attachments/）
# ============================================================
def generate_attachments():
    # ---------- 附件01_门店规划与营收预算表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s_rows = []
    for st in STORES:
        rev = st['budget_offline'] + st['budget_o2o']
        cap = TIER_RULES[st['tier']]['labor_cap']
        s_rows.append([
            st['code'], st['name'], st['city'], st['tier'], st['status'], st['open_q'],
            st['area'], st['hours'],
            round(st['cur_rev'] / 10000, 2),
            round(st['budget_offline'] / 10000, 2),
            round(st['budget_o2o'] / 10000, 2),
            round(rev / 10000, 2),
            f"{st['budget_o2o'] / rev * 100:.1f}%" if rev > 0 else '总部支持单元',
            f"{cap * 100:.1f}%" if cap is not None else '并入全网络≤16.5%红线',
            st['note']
        ])
    write_table(wb, '门店基础与扩店蓝图',
                f'棉朵BloomBaby 国内直营与O2O全渠道扩店蓝图及年化预算（基准日{ANCHOR_DATE}，CNY口径）',
                ['单元编码', '门店/中心名称', '城市', '店型等级', '当前状态', '开业/启用节点',
                 '面积㎡', '营业时段', '现状年化营收(万元)', '2026线下预算(万元)', '2026 O2O预算(万元)',
                 '2026合计预算营收(万元)', 'O2O营收占比', '店型Labor%红线', '定位说明'],
                s_rows, [10, 24, 8, 14, 14, 10, 8, 14, 16, 16, 16, 18, 12, 16, 40])

    t_rows = []
    for tier, info in TIER_RULES.items():
        t_rows.append([
            tier, info['std_fte'],
            f"{info['labor_cap'] * 100:.1f}%" if info['labor_cap'] is not None else '计入全网络综合≤16.5%',
            info['area'], info['desc']
        ])
    write_table(wb, '店型标准参数与口径', '国内直营门店分级标准与预算口径',
                ['店型等级', '标准满编FTE', '人力费用率红线(Labor%)', '面积参考', '业态定位与O2O履约分工'],
                t_rows, [16, 14, 22, 14, 52])
    wb.save(os.path.join(ATT, '附件01_门店规划与营收预算表.xlsx'))

    # ---------- 附件02_现行组织岗位与在岗人员台账.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    e_rows = [[e['emp'], e['name'], e['store'], e['hire'], e['tenure'],
               e['old_title'], e['old_grade'], e['mapped_pos'], POS_MAP[e['mapped_pos']]['name'],
               e['salary'], e['q2'], e['q3'], e['violation']] for e in EMPLOYEES]
    write_table(wb, '现行在岗人员花名册',
                f'棉朵BloomBaby 国内直营门店与零售支持在岗人员花名册（共{len(EMPLOYEES)}人，CNY口径）',
                ['员工ID', '姓名', '现归属单元', '入职日期', '司龄(月)', '现行非标岗名', '现行旧职级',
                 '映射新岗位编码', '映射标准岗名', '现月固定基薪(元)', 'Q2绩效', 'Q3绩效', '近12月合规红线违纪'],
                e_rows, [10, 10, 12, 12, 10, 18, 10, 14, 24, 16, 10, 10, 18])

    old_titles = sorted(set(e['old_title'] for e in EMPLOYEES))
    pain_rows = [
        ['非标岗名泛滥', f'现状{len(EMPLOYEES)}人共存在{len(old_titles)}种非标岗名（如“老资历营业员/驻店微商专员/门店店训助教”等）', '导致同岗不同酬与晋升路径不透明'],
        ['O2O专职履约缺位', 'SH-S01与CD-S01均未设专职POS-10（前置仓拣货与O2O履约专员），由导购兼任', '高峰期30分钟同城达拣货履约易超时'],
        ['薪酬倒挂与红绿点失序', '旧体系缺乏职级宽带上下限校验，老导购高底薪超上限而部分新岗位起薪低于下限', '存在绿点低薪流失风险与红点高薪成本僵化'],
        ['双通道晋升模糊', '资深育儿顾问与门店副店长/店长之间缺乏统一P/M对等关系与跨通道门禁标准', '专业人员被迫转管理或晋升凭主管主观印象'],
    ]
    write_table(wb, '现行岗位体系痛点诊断', '重构前国内零售组织与岗位痛点梳理',
                ['痛点类别', '现状事实依据', '业务影响'], pain_rows, [22, 58, 42])

    p_rows = [[p['pos'], p['name'], p['seq'], p['grade'], p['track'], p['scope'], p['report_to'],
               p['duty'], p['req'], p['kpi'], p['path']] for p in POSITIONS]
    write_table(wb, '14标准岗位说明书原始清单', '重构后5大职能序列×14标准岗位说明书（JD主数据）',
                ['岗位编码', '标准岗位名称', '所属职能序列', '对应职级', '通道', '配置层级', '直接上级',
                 '核心职责', '任职硬门槛', '关键绩效KPI', '双通道晋升路径'],
                p_rows, [10, 24, 22, 10, 8, 22, 22, 52, 42, 42, 36])
    wb.save(os.path.join(ATT, '附件02_现行组织岗位与在岗人员台账.xlsx'))

    # ---------- 附件03_胜任力评估与晋升认证申报表.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    c_rows = [[d['code'], d['name'], f"{d['p_w']*100:.0f}%", f"{d['m_w']*100:.0f}%", d['desc']] for d in COMP_DIMS]
    write_table(wb, '双通道胜任力权重矩阵', 'P/M双通道四维胜任力权重定义（1.0~5.0分制）',
                ['维度编码', '胜任力维度名称', 'P通道(专业)权重', 'M通道(管理)权重', '行为锚定说明'],
                c_rows, [12, 26, 16, 16, 62])

    g_rows = [[g, th['min_tenure'], f"{th['min_weighted']:.2f}", f"{th['min_single']:.2f}",
               f"{th['min_c4']:.2f}" if th['min_c4'] > 0 else '按通用单项底线',
               th['perf_rule'], th['cert']] for g, th in PROMO_GATES.items()]
    write_table(wb, '晋升认证门禁标准', '各目标职级晋升/转通道认证硬门禁阈值（G1~G4）',
                ['目标职级', 'G1最低现职级司龄(月)', 'G3最低加权综合分', 'G3全维度单项底线',
                 'G3管理合规C4专属底线', 'G2近2季绩效门禁', 'G4必备专项资格认证'],
                g_rows, [12, 20, 18, 18, 22, 24, 34])

    a_rows = []
    for a in APPLICATIONS:
        e = EMP_MAP[a['emp']]
        a_rows.append([
            a['app'], e['emp'], e['name'], e['store'], e['mapped_pos'], POS_MAP[e['mapped_pos']]['grade'],
            a['target_pos'], POS_MAP[a['target_pos']]['grade'], a['apply_type'],
            e['tenure'], e['q2'], e['q3'], a['c1'], a['c2'], a['c3'], a['c4'],
            a['cert'], e['violation'], a['note']
        ])
    write_table(wb, '晋升与转通道申报明细', f'本轮P/M晋升与跨通道认证申报明细（共{len(APPLICATIONS)}人）',
                ['申报单号', '员工ID', '姓名', '门店/中心', '现岗位', '现职级', '申报岗位', '目标职级',
                 '申报类型', '现岗司龄(月)', 'Q2绩效', 'Q3绩效', 'C1专业力', 'C2数字化O2O',
                 'C3服务转化', 'C4带教合规', '专项认证通过', '近12月红线违纪', '申报备注'],
                a_rows, [10, 10, 10, 10, 10, 10, 10, 10, 20, 12, 8, 8, 10, 12, 10, 10, 12, 14, 46])
    wb.save(os.path.join(ATT, '附件03_胜任力评估与晋升认证申报表.xlsx'))

    # ---------- 附件04_宽带薪酬标准与人工成本参数.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    b_rows = []
    for g in GRADE_BANDS:
        spread = (g['max_s'] - g['min_s']) / g['min_s'] * 100
        b_rows.append([g['grade'], g['track'], g['level'], g['title'],
                       g['min_s'], g['q1'], g['mid'], g['q3'], g['max_s'],
                       f"{spread:.1f}%", g['eq'], g['desc']])
    write_table(wb, '职级宽带薪酬表', '零售岗位7职级宽带薪酬标准（月固定基薪 CNY）',
                ['职级', '通道', '职等', '职级名称', 'Min(下限)', 'Q1(25分位)', 'Mid(中位值)',
                 'Q3(75分位)', 'Max(上限)', '带宽跨度(Spread)', '双通道对齐说明', '职级定位'],
                b_rows, [8, 8, 8, 22, 12, 12, 12, 12, 12, 16, 30, 44])

    cost_rows = []
    for p in POSITIONS:
        b = BAND_MAP[p['grade']]
        mid_ann = annual_cost_of(b['mid'], p['var_rate'])
        cost_rows.append([p['pos'], p['name'], p['seq'], p['grade'], b['mid'],
                          f"{p['var_rate']*100:.0f}%", f"{SOCIAL_RATE*100:.0f}%", mid_ann])
    write_table(wb, '岗位成本系数与标准人头预算', '14标准岗位浮动绩效系数与Midpoint年化总成本标准（CNY）',
                ['岗位编码', '标准岗位名称', '职能序列', '职级', 'Mid月基薪(元)',
                 '目标浮动绩效系数', '企业社保福利系数', 'Midpoint年化总人工成本(元)'],
                cost_rows, [10, 26, 22, 8, 14, 18, 18, 24])

    stf_rows = []
    for p in POSITIONS:
        pid = p['pos']
        stf_rows.append([
            pid, p['name'], p['seq'], p['grade'],
            TIER_STAFFING['旗舰A级'][pid],
            TIER_STAFFING['标准B级'][pid],
            TIER_STAFFING['社区精选C级'][pid],
            TIER_STAFFING['总部共享中心'][pid],
        ])
    stf_rows.append([
        '合计', '总编制 FTE', '-', '-',
        sum(TIER_STAFFING['旗舰A级'].values()),
        sum(TIER_STAFFING['标准B级'].values()),
        sum(TIER_STAFFING['社区精选C级'].values()),
        sum(TIER_STAFFING['总部共享中心'].values()),
    ])
    write_table(wb, '单店标准编制配比模型', '各店型与总部共享中心14标准岗位定编矩阵（单位：FTE）',
                ['岗位编码', '标准岗位名称', '职能序列', '职级', '旗舰A级(单店)', '标准B级(单店)',
                 '社区精选C级(单店)', '总部共享中心(HQ-O2O)'],
                stf_rows, [10, 26, 22, 8, 16, 16, 18, 22])
    wb.save(os.path.join(ATT, '附件04_宽带薪酬标准与人工成本参数.xlsx'))

    # ---------- 附件05_岗位体系设计规则与决策口径.xlsx ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['JOB-01', '5大序列14岗与双通道映射',
         '构建门店管理(3)、顾问导购与育儿体验(4)、O2O全渠道与私域履约(3)、商品陈列与门店仓配(2)、零售人力与培训督导(2)共5序列14岗；P3↔M1跨通道桥接，P4↔M2同薪等双通道互转。',
         '所有现行18类非标岗名必须一对一归入14标准岗位'],
        ['JOB-02', '胜任力四维权重模型',
         '1.0~5.0分制四维评估：P通道权重=C1产品育儿35%+C2数字化O2O 25%+C3服务转化25%+C4带教合规15%；M通道权重=C1 20%+C2 25%+C3 25%+C4 30%。按申报目标岗位的通道选取对应权重。',
         '即使P3转M1亦须按目标岗M通道权重算分'],
        ['JOB-03', '晋升认证四道硬门禁(G1~G4)',
         '同时满足四门禁方可通过：G1现职级司龄≥12月(升P2≥6月)；G2近2季无C且≥1次A/S；G3加权分≥目标线、全维单项≥底线、且M通道C4≥专属底线；G4专项认证通过且近12月无合规红线违纪(一票否决)。',
         '任一门禁不满足即判定暂缓或不予通过'],
        ['JOB-04', '宽带薪酬与红绿点校验',
         '先执行Step A现岗宽带校验：Compa-Ratio=现月基薪/映射职级Mid；<Min为绿点须刚性补齐至Min；>Max为红点锁定现薪冻薪停普调。再执行Step B晋升调薪：通过认证者进入新职级，调薪=min(新Max, max(新Min, StepA月基薪×1.10))。',
         '不允许直接降薪，红点仅冻结普调通过晋升或业绩消化'],
        ['JOB-05', '人工成本与人效测算公式',
         '员工年化人工总成本=月固定基薪×12×(1+目标浮动绩效系数+企业社保福利系数0.30)。门店扩张预算按各岗位对应职级Midpoint(50分位)测算；Labor%=年化人工总成本/年化预算营收×100%；人效=年化预算营收/总FTE。',
         '兼职工时按174小时/月=1.0 FTE折算，全网络口径统一CNY'],
        ['JOB-06', '单店编制配比与Labor%平衡规则',
         '店型红线：旗舰A级≤14.5%、标准B级≤15.0%、社区精选C级≤13.5%，全网络含HQ-O2O综合≤16.5%。若单店满编预算Labor%>对应店型红线，按弹性压降优先级暂缓1 FTE非刚性爬坡编制（B级优先暂缓POS-04×1、C级优先暂缓POS-07×1），直至门店与全网络均达标。',
         '压降后标注爬坡期弹性编及转正释放营收门槛'],
        ['JOB-07', '国内门店与海外平台口径边界',
         '本体系严格限定棉朵BloomBaby国内直营旗舰/精选店与O2O全渠道业务（SH-S01/CD-S01及2026拓至6店+HQ-O2O），全部采用CNY人民币；不含Amazon/Shopify/TikTok/Mercado Libre海外跨境平台岗位及RACI权责矩阵。',
         '与海外跨境岗位体系彻底区隔'],
    ]
    write_table(wb, '设计规则总表', '岗位职级、晋升门禁、宽带薪酬与人效平衡规则（JOB-01~07）',
                ['规则编号', '规则名称', '权威计算与判定正文', '执行说明'], rules, [12, 24, 96, 36])

    cr_rows = [
        ['绿点(低于Min)', '现月基薪 < 职级Min', '刚性调增至职级Min（起薪保护）', '纳入重构基线增支测算'],
        ['带宽内-低位', 'Min ≤ 现月基薪 < Q1', '维持现薪，重点培养快速提升至Q1', '正常参与年度调薪'],
        ['带宽内-中位', 'Q1 ≤ 现月基薪 ≤ Q3', '处于市场50分位核心竞争带，维持现薪', '正常绩效联动'],
        ['带宽内-高位', 'Q3 < 现月基薪 ≤ Max', '高绩优匹配高位薪资，限制常规普调幅度', '鼓励冲击下一职级晋升'],
        ['红点(高于Max)', '现月基薪 > 职级Max', '不降薪但冻结固定基薪普调（冻薪锁定）', '高出部分待晋升或浮薪消化'],
    ]
    write_table(wb, '宽带红绿点校验规则', 'Compa-Ratio 与红绿点处置字典',
                ['状态标签', '数值区间判定', '标准调薪处置动作', '预算说明'], cr_rows, [18, 24, 42, 30])

    el_rows = [
        ['旗舰A级', '14.5%', 'POS-07 见习导购×1', '转为高峰兼职小时工补位', '年化预算营收≥2000万保留满编'],
        ['标准B级', '15.0%', 'POS-04 资深育儿顾问×1', '爬坡期由POS-05+HQ督导带教替代', '年化预算营收≥1150万释放POS-04'],
        ['社区精选C级', '13.5%', 'POS-07 见习导购×1', '由POS-06导购与POS-10履约交叉补位', '年化预算营收≥680万释放POS-07'],
        ['全网络含HQ', '16.5%', '汇总上述单店优化结果后复核综合Labor%', '保障6店扩张含总部中台总体不破线', '全网络含HQ综合Labor%≤16.5%'],
    ]
    write_table(wb, '店型人效红线与压降优先级', 'JOB-06 爬坡期弹性压降优先级表',
                ['店型/范围', 'Labor%红线', '优先压降岗位(每次1 FTE)', '业务替代承接方案', '释放恢复满编营收阈值'],
                el_rows, [16, 12, 24, 38, 34])

    dict_rows = [
        ['岗位体系与JD总览', '14行标准岗位、5序列、职级、职责、门槛、KPI、晋升路径', '附件02/04'],
        ['双通道胜任力与晋升认证', '10名申报人G1~G4逐项得分、加权分、认证结论与未通过原因', '附件03/05'],
        ['在岗映射与宽带红绿点校验', '32人新旧岗位、Step A绿点/红点动作、Step B晋升后薪资与成本差', '附件02/04/05'],
        ['单店标准编制与现况缺口', '6店+总部66满编/64优化FTE、14岗现状vs晋升后vs目标缺口', '附件01/02/04'],
        ['年化预算人效与Labor%校验', '存量2店+HQ现状 vs 66满编 vs 64优化营收/成本/人效/Labor%红线对比', '附件01/04/05'],
        ['关键判例与异常处置说明', '绿点、红点、G1/G2/G3/G4、跨通道、WH-S01/SZ-S02爬坡平衡案例', '全过程复算'],
        ['口径与数据血缘说明', '全部公式、参数、CNY单一口径及与T7海外平台RACI任务边界声明', '附件05'],
    ]
    write_table(wb, '交付物留痕字段字典', '《零售岗位职级与晋升薪酬设计台账》7工作表审计字典',
                ['工作表名称', '核心审计内容', '依据来源'], dict_rows, [28, 64, 24])
    wb.save(os.path.join(ATT, '附件05_岗位体系设计规则与决策口径.xlsx'))


# ============================================================
# 9. 生成交付物台账（deliverables/，7个工作表）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 岗位体系与JD总览
    s1_rows = [[p['pos'], p['name'], p['seq'], p['grade'], p['track'],
                BAND_MAP[p['grade']]['min_s'], BAND_MAP[p['grade']]['mid'], BAND_MAP[p['grade']]['max_s'],
                f"{p['var_rate']*100:.0f}%", p['scope'], p['report_to'],
                p['duty'], p['req'], p['kpi'], p['path']] for p in POSITIONS]
    write_table(wb, '岗位体系与JD总览', '棉朵BloomBaby 国内零售5大职能序列×14标准岗位说明书总览',
                ['岗位编码', '标准岗位名称', '职能序列', '职级', '通道', '宽带Min(元)', '宽带Mid(元)', '宽带Max(元)',
                 '浮动绩效', '配置层级', '汇报上级', '核心职责', '任职硬门槛', 'KPI指标', '双通道晋升去向'],
                s1_rows, [10, 22, 22, 8, 6, 12, 12, 12, 10, 20, 20, 48, 40, 38, 34])

    # Sheet 2: 双通道胜任力与晋升认证
    s2_rows = [[r['app'], r['emp'], r['name'], r['store'], r['cur_pos'], r['cur_grade'],
                r['target_pos'], r['target_grade'], r['target_track'], r['apply_type'],
                r['tenure'], r['perf'], r['c1'], r['c2'], r['c3'], r['c4'],
                f"{r['w_score']:.3f}", f"{r['min_dim']:.1f}",
                r['g1'], r['g2'], r['g3'], r['g4'], r['verdict'], r['fail_reason']] for r in APP_RESULTS]
    write_table(wb, '双通道胜任力与晋升认证', 'P/M双通道胜任力加权与G1~G4晋升认证门禁核验（10人）',
                ['申报单号', '员工ID', '姓名', '单元', '现岗位', '现职级', '申报岗位', '目标职级', '目标通道',
                 '申报类型', '司龄(月)', '近2季绩效', 'C1', 'C2', 'C3', 'C4', '加权得分', '最低单项',
                 'G1司龄', 'G2绩效', 'G3能力', 'G4合规认证', '认证结论', '判定依据/未通过原因'],
                s2_rows, [10, 8, 8, 10, 10, 8, 10, 8, 8, 20, 10, 10, 6, 6, 6, 6, 10, 10, 10, 10, 10, 12, 16, 40])

    # Sheet 3: 在岗映射与宽带红绿点校验
    s3_rows = [[r['emp'], r['name'], r['store'], r['old_title'], r['mapped_pos'], r['mapped_name'],
                r['mapped_grade'], r['band_min'], r['band_mid'], r['band_max'],
                r['salary_before'], f"{r['cr_before']*100:.1f}%", r['dot'], r['zone'],
                r['salary_step_a'], r['green_lift'], r['promo_status'],
                r['final_pos'], r['final_grade'], r['salary_final'], r['promo_lift'], r['total_lift'],
                f"{r['cr_final']*100:.1f}%", r['ann_before'], r['ann_final'],
                round(r['ann_final'] - r['ann_before'], 2), r['final_action']] for r in EMP_EVAL]
    write_table(wb, '在岗映射与宽带红绿点校验', '32名现行在岗人员映射、Compa-Ratio红绿点校验与调薪台账（CNY）',
                ['员工ID', '姓名', '单元', '现行非标岗名', '映射标准岗', '标准岗名', '映射职级',
                 'Min', 'Mid', 'Max', '现月基薪', '现CR', '红绿点判定', '宽带细分区间',
                 'StepA基线调薪后', '绿点补齐增额', '晋升认证状态', '最终岗位', '最终职级',
                 '最终月基薪', '晋升调薪增额', '合计月薪增额', '最终CR', '重构前年化成本', '重构后年化成本',
                 '年化成本净增', '处置动作'],
                s3_rows, [8, 8, 10, 16, 10, 22, 8, 8, 8, 8, 10, 8, 14, 18, 14, 12, 24, 10, 8, 10, 12, 12, 8, 14, 14, 12, 34])

    # Sheet 4: 单店标准编制与现况缺口
    s4_rows = [[g['pos'], g['name'], g['seq'], g['grade'],
                g['cur_before'], g['cur_after'], g['std_req'], g['opt_req'],
                g['net_gap_std'], g['net_gap_opt'],
                '内部富余(可调配新店/转岗)' if g['net_gap_opt'] < 0 else ('外部招聘急缺' if g['net_gap_opt'] >= 5 else ('按开店节奏补充' if g['net_gap_opt'] > 0 else '编配刚好平衡'))]
               for g in POS_GAPS]
    s4_rows.append([
        '合计', '全网络14岗汇总', '-', '-',
        sum(g['cur_before'] for g in POS_GAPS),
        sum(g['cur_after'] for g in POS_GAPS),
        sum(g['std_req'] for g in POS_GAPS),
        sum(g['opt_req'] for g in POS_GAPS),
        sum(g['net_gap_std'] for g in POS_GAPS),
        sum(g['net_gap_opt'] for g in POS_GAPS),
        '含晋升内部承接后净增补规模'
    ])
    write_table(wb, '单店标准编制与现况缺口', '14标准岗位存量映射、晋升后承接与2026扩展编制缺口台账（FTE）',
                ['岗位编码', '标准岗位名称', '职能序列', '职级', '现状人数(晋升前)', '晋升后在岗人数',
                 '6店+HQ满编(66FTE)', '平衡优化编制(64FTE)', '满编净缺口', '优化后净缺口', '供需处置建议'],
                s4_rows, [10, 24, 22, 8, 16, 16, 18, 18, 12, 12, 26])

    # Sheet 5: 年化预算人效与Labor%校验
    s5_rows = []
    for sr in STORE_BUDGETS:
        s5_rows.append([
            sr['code'], sr['name'], sr['tier'], sr['status'],
            round(sr['budget_rev'] / 10000, 2) if sr['budget_rev'] > 0 else 0,
            f"{sr['o2o_share']*100:.1f}%" if sr['budget_rev'] > 0 else '-',
            f"{sr['labor_cap']*100:.1f}%" if sr['labor_cap'] is not None else '全网络≤16.5%',
            sr['std_fte'], round(sr['std_cost'] / 10000, 2),
            f"{sr['std_labor_pct']*100:.2f}%" if sr['std_labor_pct'] is not None else '并入总盘',
            '达标' if sr['std_cap_ok'] else '超红线预警',
            round(sr['std_rev_per_fte'] / 10000, 2) if sr['budget_rev'] > 0 else 0,
            sr['opt_fte'], round(sr['opt_cost'] / 10000, 2),
            f"{sr['opt_labor_pct']*100:.2f}%" if sr['opt_labor_pct'] is not None else '并入总盘',
            '达标' if sr['opt_cap_ok'] else '超红线',
            round(sr['opt_rev_per_fte'] / 10000, 2) if sr['budget_rev'] > 0 else 0,
            round(sr['cost_saved'] / 10000, 2), sr['opt_action']
        ])
    tot_rev = sum(sr['budget_rev'] for sr in STORE_BUDGETS)
    tot_std_fte = sum(sr['std_fte'] for sr in STORE_BUDGETS)
    tot_std_cost = sum(sr['std_cost'] for sr in STORE_BUDGETS)
    tot_opt_fte = sum(sr['opt_fte'] for sr in STORE_BUDGETS)
    tot_opt_cost = sum(sr['opt_cost'] for sr in STORE_BUDGETS)
    store_only_std_cost = sum(sr['std_cost'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O')
    store_only_opt_cost = sum(sr['opt_cost'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O')
    s5_rows.append([
        '门店小计', '6家门店合计(不含HQ)', '-', '-', round(tot_rev / 10000, 2), '-', '-',
        sum(sr['std_fte'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O'),
        round(store_only_std_cost / 10000, 2),
        f"{store_only_std_cost / tot_rev * 100:.2f}%", '参考',
        round(tot_rev / sum(sr['std_fte'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O') / 10000, 2),
        sum(sr['opt_fte'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O'),
        round(store_only_opt_cost / 10000, 2),
        f"{store_only_opt_cost / tot_rev * 100:.2f}%", '达标',
        round(tot_rev / sum(sr['opt_fte'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O') / 10000, 2),
        round((store_only_std_cost - store_only_opt_cost) / 10000, 2), '门店层面Labor%由14.16%降至13.68%'
    ])
    s5_rows.append([
        '全网络总计', '6家门店+HQ-O2O全口径', '-', '-', round(tot_rev / 10000, 2), '-', '≤16.5%',
        tot_std_fte, round(tot_std_cost / 10000, 2),
        f"{tot_std_cost / tot_rev * 100:.2f}%",
        '达标' if tot_std_cost / tot_rev <= NETWORK_LABOR_CAP else '超红线预警',
        round(tot_rev / tot_std_fte / 10000, 2),
        tot_opt_fte, round(tot_opt_cost / 10000, 2),
        f"{tot_opt_cost / tot_rev * 100:.2f}%",
        '达标' if tot_opt_cost / tot_rev <= NETWORK_LABOR_CAP else '超红线',
        round(tot_rev / tot_opt_fte / 10000, 2),
        round((tot_std_cost - tot_opt_cost) / 10000, 2), '全网络含总部由16.79%(超线)优化至16.31%(达标)'
    ])
    write_table(wb, '年化预算人效与Labor%校验', '2026年6店+HQ-O2O标准满编vs弹性平衡人效与Labor%校验台账（CNY）',
                ['单元编码', '门店/中心名称', '店型', '状态', '年化预算营收(万)', 'O2O占比', 'Labor%红线',
                 '满编FTE', '满编年成本(万)', '满编Labor%', '满编判定', '满编人效(万/FTE)',
                 '优化FTE', '优化年成本(万)', '优化Labor%', '优化判定', '优化人效(万/FTE)',
                 '年成本节省(万)', '平衡处置措施'],
                s5_rows, [12, 22, 12, 14, 14, 10, 12, 10, 12, 12, 12, 14, 10, 12, 12, 10, 14, 12, 38])

    # Sheet 6: 关键判例与异常处置说明
    case_rows = [
        ['绿点起薪保护(5人)', 'E011(5200<5600)、E012(4200<4500)、E023(4100<4500)、E025(5400<5600)、E026(7500<7800)',
         'Step A 刚性补齐至对应职级Min，合计月基薪补齐+1,600元/月，年化成本增支+27,600元/年（按各自浮动+0.30社保系数），其中E011因G1司龄不足留在P2执行绿点补齐。'],
        ['红点高薪冻薪(4人)', 'E003(M1 13600>13000)、E009(P2 8500>8000)、E020(P2 8300>8000)、E029(P4 16800>16200)',
         '不降薪保护劳动关系但冻结年度基薪普调；其中E009申请升P3因C2=3.0<3.30被G3拦截，继续锁定红点并要求O2O补训，待转岗或晋升后再解锁调薪。'],
        ['晋升门禁四维拦截(4人)', 'E011(G1司龄8月<12月)、E018(G2绩效B/B无A/S)、E009(G3 C2=3.0<3.30)、E016(G4合规违纪一票否决)',
         '验证四道门禁的独立防线作用：任一门禁不达标均不得靠总分或单一长板通融放行，尤其E009加权3.70过线但C2偏科仍暂缓、E016能力绩效全过但效期盘点违纪一票否决。'],
        ['跨通道与专业晋升(6人)', 'E002(M1→M2)、E006(P3→P4)、E007(P3→M1跨通道)、E015(M2→M3)、E022(P2→P3)、E028(P3→P4)',
         'E007成功实现P3育儿顾问向M1副店长跨通道转任，按M通道权重计算3.960≥3.80；6人晋升月基薪增支+9,270元/月，年化增支+166,188元/年。'],
        ['WH-S01与SZ-S02超线平衡', 'WH-S01满编10FTE Labor%=16.45%>15.0%；SZ-S02满编6FTE Labor%=14.07%>13.5%；全网络满编16.79%>16.5%',
         '触发JOB-06弹性压降：WH-S01暂缓POS-04资深顾问1名(年省24.30万)降至14.14%，SZ-S02暂缓POS-07见习导购1名(年省8.82万)降至12.69%，合计年省33.12万元，全网络含总部压降至16.31%≤16.5%。'],
        ['现状结构性错配与内部挖潜', '现状SH-S01与CD-S01均0名专职POS-10(O2O履约)，CD-S01却在POS-06/POS-07/POS-12各超编1人',
         '晋升后E015(M3)与E001构成双旗舰店长储备可跨店带教新店；CD-S01富余收银/导购可经PDA拣配培训转岗补足POS-10 O2O履约专员缺口，大幅降低外部纯新招压力。'],
    ]
    write_table(wb, '关键判例与异常处置说明', '宽带薪酬、晋升门禁与人效平衡关键判例审计说明',
                ['判例类别', '涉及对象/数据事实', '规则触发与管理处置结论'], case_rows, [22, 46, 72])

    # Sheet 7: 口径与数据血缘说明
    cal_rows = [
        ['货币与范围边界', '全部薪酬/预算/人工成本均采用CNY人民币；仅限棉朵BloomBaby国内直营旗舰/精选店与O2O全渠道业务(6店+HQ-O2O)，不含海外跨境平台与RACI矩阵(JOB-07)。', '附件01/05'],
        ['员工年化人工总成本', '月固定基薪 × 12 × (1 + 岗位目标浮动绩效系数 + 企业社保福利系数0.30)；新设或待招缺口按对应岗位职级Midpoint(50分位)测算(JOB-05)。', '附件04/05'],
        ['Compa-Ratio与红绿点', 'CR=现月基薪/对应职级Mid；<Min为绿点刚性补齐至Min，>Max为红点冻薪不降薪；Step B晋升调薪=min(新Max, max(新Min, StepA月基薪×1.10))(JOB-04)。', '附件04/05'],
        ['P/M胜任力与门禁', 'P权重35/25/25/15、M权重20/25/25/30；G1司龄+G2绩效(无C且含A/S)+G3加权及单项底线+G4认证与违纪一票否决(JOB-02/03)。', '附件03/05'],
        ['Labor%与人效', 'Labor%=年化人工总成本/年化预算营收×100%；人效=年化预算营收/总FTE；门店红线A≤14.5%/B≤15.0%/C≤13.5%，全网络含HQ≤16.5%(JOB-06)。', '附件01/05'],
        ['存量基线vs2026蓝图', '存量32人对应当前2店(SH-S01+CD-S01)年化营收3,030万元；2026 6店蓝图预算营收6,900万元(O2O约2,500万占36.2%)，规模效应摊薄HQ中台占比。', '附件01/02'],
    ]
    write_table(wb, '口径与数据血缘说明', '计算口径、公式与数据血缘溯源表',
                ['口径项目', '权威公式与边界定义', '依据附件'], cal_rows, [24, 96, 16])

    wb.save(os.path.join(DEL, '零售岗位职级与晋升薪酬设计台账.xlsx'))


# ============================================================
# 10. 输出 stats.json（供 spec.json / TASK.md / docs 唯一引用）
# ============================================================
def build_stats():
    cur_rev_total = sum(st['cur_rev'] for st in STORES)
    cur_cost_before = round(sum(r['ann_before'] for r in EMP_EVAL), 2)
    cur_cost_step_a = round(sum(r['ann_step_a'] for r in EMP_EVAL), 2)
    cur_cost_final = round(sum(r['ann_final'] for r in EMP_EVAL), 2)

    green_emps = [r for r in EMP_EVAL if r['dot'].startswith('绿点')]
    red_emps = [r for r in EMP_EVAL if r['dot'].startswith('红点')]
    inband_emps = [r for r in EMP_EVAL if r['dot'] == '带宽内正常']

    passed_apps = [r for r in APP_RESULTS if r['passed']]
    failed_apps = [r for r in APP_RESULTS if not r['passed']]

    tot_budget_rev = sum(sr['budget_rev'] for sr in STORE_BUDGETS)
    tot_budget_o2o = sum(sr['budget_o2o'] for sr in STORE_BUDGETS)
    tot_std_fte = sum(sr['std_fte'] for sr in STORE_BUDGETS)
    tot_opt_fte = sum(sr['opt_fte'] for sr in STORE_BUDGETS)
    store_std_fte = sum(sr['std_fte'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O')
    store_opt_fte = sum(sr['opt_fte'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O')

    store_std_cost = round(sum(sr['std_cost'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O'), 2)
    store_opt_cost = round(sum(sr['opt_cost'] for sr in STORE_BUDGETS if sr['code'] != 'HQ-O2O'), 2)
    hq_cost = round(next(sr['std_cost'] for sr in STORE_BUDGETS if sr['code'] == 'HQ-O2O'), 2)
    all_std_cost = round(store_std_cost + hq_cost, 2)
    all_opt_cost = round(store_opt_cost + hq_cost, 2)

    return dict(
        tid=TID,
        anchor_date=ANCHOR_DATE,
        currency='CNY',
        scenario='棉朵BloomBaby国内直营旗舰店与O2O全渠道零售岗位职级与晋升体系重构设计',
        sequences_count=len(set(p['seq'] for p in POSITIONS)),
        positions_count=len(POSITIONS),
        grades_count=len(GRADE_BANDS),
        active_employees=len(EMPLOYEES),
        legacy_titles_count=len(set(e['old_title'] for e in EMPLOYEES)),
        broadband_audit=dict(
            green_count=len(green_emps),
            green_ids=[r['emp'] for r in green_emps],
            green_monthly_lift=sum(r['green_lift'] for r in green_emps),
            green_annual_cost_delta=round(cur_cost_step_a - cur_cost_before, 2),
            red_count=len(red_emps),
            red_ids=[r['emp'] for r in red_emps],
            inband_count=len(inband_emps),
            promo_monthly_lift=sum(r['promo_lift'] for r in EMP_EVAL),
            promo_annual_cost_delta=round(cur_cost_final - cur_cost_step_a, 2),
            total_monthly_lift=sum(r['total_lift'] for r in EMP_EVAL),
            cur_annual_cost_before=cur_cost_before,
            cur_annual_cost_step_a=cur_cost_step_a,
            cur_annual_cost_final=cur_cost_final,
            total_annual_cost_delta=round(cur_cost_final - cur_cost_before, 2),
        ),
        promotions=dict(
            applicants=len(APP_RESULTS),
            passed_count=len(passed_apps),
            passed_ids=[r['emp'] for r in passed_apps],
            failed_count=len(failed_apps),
            failed_cases={r['emp']: r['fail_reason'] for r in failed_apps},
            weighted_scores={r['emp']: r['w_score'] for r in APP_RESULTS},
        ),
        baseline_2stores=dict(
            cur_revenue=cur_rev_total,
            cur_fte=len(EMPLOYEES),
            cur_labor_pct_before=round(cur_cost_before / cur_rev_total * 100, 2),
            cur_labor_pct_after_reorg=round(cur_cost_final / cur_rev_total * 100, 2),
            cur_rev_per_fte=round(cur_rev_total / len(EMPLOYEES), 2),
        ),
        expansion_2026=dict(
            stores_count=len([s for s in STORES if s['code'] != 'HQ-O2O']),
            total_budget_revenue=tot_budget_rev,
            total_o2o_revenue=tot_budget_o2o,
            o2o_share_pct=round(tot_budget_o2o / tot_budget_rev * 100, 2),
            std_total_fte=tot_std_fte,
            std_store_fte=store_std_fte,
            hq_fte=tot_std_fte - store_std_fte,
            opt_total_fte=tot_opt_fte,
            opt_store_fte=store_opt_fte,
            net_hire_vs_32_std=tot_std_fte - len(EMPLOYEES),
            net_hire_vs_32_opt=tot_opt_fte - len(EMPLOYEES),
            std_store_cost=store_std_cost,
            opt_store_cost=store_opt_cost,
            hq_cost=hq_cost,
            std_all_cost=all_std_cost,
            opt_all_cost=all_opt_cost,
            cost_saved_by_balance=round(all_std_cost - all_opt_cost, 2),
            std_store_labor_pct=round(store_std_cost / tot_budget_rev * 100, 2),
            opt_store_labor_pct=round(store_opt_cost / tot_budget_rev * 100, 2),
            std_all_labor_pct=round(all_std_cost / tot_budget_rev * 100, 2),
            opt_all_labor_pct=round(all_opt_cost / tot_budget_rev * 100, 2),
            std_all_rev_per_fte=round(tot_budget_rev / tot_std_fte, 2),
            opt_all_rev_per_fte=round(tot_budget_rev / tot_opt_fte, 2),
            opt_store_rev_per_fte=round(tot_budget_rev / store_opt_fte, 2),
            stores={
                sr['code']: dict(
                    tier=sr['tier'],
                    budget_rev=sr['budget_rev'],
                    cur_fte=sr['cur_fte'],
                    std_fte=sr['std_fte'],
                    std_cost=sr['std_cost'],
                    std_labor_pct=round(sr['std_labor_pct'] * 100, 2) if sr['std_labor_pct'] is not None else None,
                    std_cap_ok=sr['std_cap_ok'],
                    opt_fte=sr['opt_fte'],
                    opt_cost=sr['opt_cost'],
                    opt_labor_pct=round(sr['opt_labor_pct'] * 100, 2) if sr['opt_labor_pct'] is not None else None,
                    opt_cap_ok=sr['opt_cap_ok'],
                    cost_saved=sr['cost_saved'],
                    opt_action=sr['opt_action'],
                ) for sr in STORE_BUDGETS
            },
        ),
        position_gaps={
            g['pos']: dict(
                name=g['name'], grade=g['grade'],
                cur_before=g['cur_before'], cur_after=g['cur_after'],
                std_req=g['std_req'], opt_req=g['opt_req'],
                net_gap_std=g['net_gap_std'], net_gap_opt=g['net_gap_opt'],
            ) for g in POS_GAPS
        },
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('broadband:', json.dumps(stats['broadband_audit'], ensure_ascii=False))
    print('promotions:', json.dumps(stats['promotions'], ensure_ascii=False))
    print('baseline_2stores:', json.dumps(stats['baseline_2stores'], ensure_ascii=False))
    print('expansion_summary:', {k: v for k, v in stats['expansion_2026'].items() if k != 'stores'})


if __name__ == '__main__':
    main()
