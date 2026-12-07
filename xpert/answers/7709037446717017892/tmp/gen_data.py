#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446717017892 跟踪体验改进任务（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2026年中大促（618/暑期档）前改进任务清零专项。
# 基准日2026-05-15（大促开启2026-05-25前约2周），清零死线2026-05-22 18:00。
# 对2026Q1改进任务池42项中的高优任务（P0×6+P1×12=18项）做倒排跟踪：
# 清零率考核、逾期升级路径（责任人→部门负责人→CX总监）、跨部门资源冲突仲裁、
# 未清零任务业务风险敞口量化（关联指标恶化预估）。
# 与同s3姊妹题T6（7709037410341080851，月度常规台账口径）差异化：
# 本题为事件驱动专项口径（倒排/清零率/升级/仲裁/风险敞口），非月度状态机台账。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import datetime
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

TID = '7709037446717017892'
BASELINE = datetime.date(2026, 5, 15)          # 专项基准日（周五）
BASELINE_S = '2026-05-15'
DEADLINE_S = '2026-05-22 18:00'               # 清零死线（618大促开启前最后工作日）
PROMO_START_S = '2026-05-25'                  # 618大促开启日
SUMMER_S = '2026-07-15~2026-08-03'            # 暑期档第二窗口

# ============================================================
# 改进任务池：42项（P0×6 / P1×12 / P2×14 / P3×10）。
# in_scope=True 的18项进入大促清零专项；P2/P3仅登记不纳入。
# 字段：code,name,domain,pri,dept,owner,source,orig_plan,
#       bp_plan(倒排里程碑),progress(基准日完成度%),status,verify,
#       metric,unit,direction,metric_base,metric_target,mult,
#       res(资源需求[(res_code,qty)]),update(最近更新日)
# ============================================================
TASKS = [
    # ---------------- P0 高危 ×6（全部纳入专项） ----------------
    dict(code='IMP-001', name='大促客服首响时效专项（外包加训+排班优化）',
         domain='客服响应', pri='P0', dept='客服运营部', owner='林晓',
         source='Q1客服周报+双11复盘', orig_plan='2026-05-28',
         bp_plan='2026-05-13', progress=85, status='进行中', verify='-',
         metric='客服首响时效', unit='分钟', direction='lower',
         metric_base=46, metric_target=32, mult=1.6,
         res=[('RES-01', 50)], update='2026-05-14'),
    dict(code='IMP-002', name='商品详情页尺码描述全量整改',
         domain='商品内容', pri='P0', dept='商品中心', owner='陈默',
         source='Q1 VOC归因+尺码差评专项', orig_plan='2026-06-05',
         bp_plan='2026-05-10', progress=100, status='已验收', verify='通过',
         metric='尺码描述类差评占比', unit='%', direction='lower',
         metric_base=4.8, metric_target=2.5, mult=1.5,
         res=[], update='2026-05-13'),
    dict(code='IMP-003', name='大促易碎品缓冲包装升级',
         domain='履约破损', pri='P0', dept='供应链中心', owner='赵启铭',
         source='Q1履约复盘+破损率超标', orig_plan='2026-05-30',
         bp_plan='2026-05-09', progress=100, status='已关闭', verify='通过',
         metric='大促履约破损率', unit='%', direction='lower',
         metric_base=1.9, metric_target=1.2, mult=1.4,
         res=[], update='2026-05-12'),
    dict(code='IMP-004', name='退货逆向物流大促SLA预案',
         domain='退货体验', pri='P0', dept='供应链中心', owner='孙立群',
         source='Q1退货时效分析', orig_plan='2026-06-10',
         bp_plan='2026-05-12', progress=100, status='已验收', verify='通过',
         metric='退货处理时效', unit='天', direction='lower',
         metric_base=6.5, metric_target=4.0, mult=1.5,
         res=[], update='2026-05-13'),
    dict(code='IMP-005', name='价格锚点与满减规则页合规整改',
         domain='价格促销', pri='P0', dept='品牌营销中心', owner='周雨桐',
         source='12315投诉归因+法务合规要求', orig_plan='2026-05-29',
         bp_plan='2026-05-11', progress=100, status='已验收', verify='通过',
         metric='价格规则类投诉占比', unit='%', direction='lower',
         metric_base=3.2, metric_target=1.5, mult=1.3,
         res=[], update='2026-05-12'),
    dict(code='IMP-006', name='差评预警与72小时响应SOP上线',
         domain='VOC洞察', pri='P0', dept='客服运营部', owner='吴海燕',
         source='Q1差评响应超时复盘', orig_plan='2026-05-27',
         bp_plan='2026-05-13', progress=100, status='已关闭', verify='通过',
         metric='差评72h响应覆盖率', unit='%', direction='higher',
         metric_base=61, metric_target=90, mult=1.2,
         res=[], update='2026-05-14'),
    # ---------------- P1 高优 ×12（全部纳入专项） ----------------
    dict(code='IMP-007', name='配送时效预测页全渠道上线',
         domain='履约时效', pri='P1', dept='海外运营中心', owner='郑凯文',
         source='Q1物流咨询工单TOP1归因', orig_plan='2026-06-08',
         bp_plan='2026-05-12', progress=100, status='已验收', verify='通过',
         metric='配送时效预测页覆盖率', unit='%', direction='higher',
         metric_base=55, metric_target=95, mult=1.1,
         res=[], update='2026-05-13'),
    dict(code='IMP-008', name='CSAT回访问卷优化与覆盖率提升',
         domain='客服响应', pri='P1', dept='客服运营部', owner='林晓',
         source='Q1 CSAT覆盖率不足复盘', orig_plan='2026-06-02',
         bp_plan='2026-05-13', progress=100, status='已验收', verify='通过',
         metric='CSAT回访覆盖率', unit='%', direction='higher',
         metric_base=38, metric_target=65, mult=1.1,
         res=[], update='2026-05-14'),
    dict(code='IMP-009', name='高危SKU临期破损预警机制上线',
         domain='VOC洞察', pri='P1', dept='商品中心', owner='陈默',
         source='Q1临期客诉+破损批次归因', orig_plan='2026-05-25',
         bp_plan='2026-05-13', progress=100, status='待验收', verify='待回填',
         metric='高危SKU预警命中率', unit='%', direction='higher',
         metric_base=72, metric_target=95, mult=1.3,
         res=[('RES-02', 2), ('RES-04', 8)], update='2026-05-14'),
    dict(code='IMP-010', name='节庆赠品与卡片供应链保障',
         domain='供应链', pri='P1', dept='供应链中心', owner='赵启铭',
         source='Q1赠品缺失投诉归因', orig_plan='2026-05-31',
         bp_plan='2026-05-14', progress=100, status='已验收', verify='通过',
         metric='赠品缺失投诉率', unit='%', direction='lower',
         metric_base=0.9, metric_target=0.3, mult=1.4,
         res=[], update='2026-05-14'),
    dict(code='IMP-011', name='大促客服话术库与FAQ全量更新',
         domain='客服响应', pri='P1', dept='客服运营部', owner='吴海燕',
         source='Q1话术过时投诉归因', orig_plan='2026-05-26',
         bp_plan='2026-05-15', progress=60, status='进行中', verify='-',
         metric='大促话术库覆盖率', unit='%', direction='higher',
         metric_base=48, metric_target=90, mult=1.2,
         res=[('RES-01', 20)], update='2026-05-15'),
    dict(code='IMP-012', name='辅食机A+详情页内容整改',
         domain='商品内容', pri='P1', dept='商品中心', owner='陈默',
         source='Q1详情页转化下滑分析', orig_plan='2026-06-06',
         bp_plan='2026-05-14', progress=45, status='进行中', verify='-',
         metric='A+内容合规率', unit='%', direction='higher',
         metric_base=66, metric_target=95, mult=1.2,
         res=[('RES-02', 3)], update='2026-05-14'),
    dict(code='IMP-013', name='TikTok达人佣金结构优化',
         domain='渠道运营', pri='P1', dept='品牌营销中心', owner='周雨桐',
         source='Q1达人ROI复盘', orig_plan='2026-06-03',
         bp_plan='2026-05-12', progress=35, status='进行中', verify='-',
         metric='达人佣金结构覆盖率', unit='%', direction='higher',
         metric_base=35, metric_target=80, mult=1.3,
         res=[('RES-03', 6)], update='2026-05-13'),
    dict(code='IMP-014', name='NPS季度调研样本扩容与复盘',
         domain='VOC洞察', pri='P1', dept='客户体验部', owner='沈青梧',
         source='Q1 NPS样本量不足复盘', orig_plan='2026-06-15',
         bp_plan='2026-05-11', progress=30, status='进行中', verify='-',
         metric='NPS调研样本量', unit='份', direction='higher',
         metric_base=800, metric_target=2000, mult=1.0,
         res=[], update='2026-05-13'),
    dict(code='IMP-015', name='Mercado Libre西语客服话术补全',
         domain='客服响应', pri='P1', dept='海外运营中心', owner='郑凯文',
         source='Q1墨西哥站工单归因', orig_plan='2026-06-12',
         bp_plan='2026-05-20', progress=55, status='进行中', verify='-',
         metric='西语工单首次解决率', unit='%', direction='higher',
         metric_base=58, metric_target=85, mult=1.4,
         res=[('RES-05', 12)], update='2026-05-14'),
    dict(code='IMP-016', name='线下门店退换货标准统一',
         domain='门店服务', pri='P1', dept='门店运营部', owner='高翔',
         source='Q1门店投诉渠道归因', orig_plan='2026-06-09',
         bp_plan='2026-05-21', progress=50, status='进行中', verify='-',
         metric='门店退换货标准执行率', unit='%', direction='higher',
         metric_base=52, metric_target=90, mult=1.2,
         res=[('RES-06', 6)], update='2026-05-14'),
    dict(code='IMP-017', name='TikTok短视频大促素材库建设',
         domain='渠道运营', pri='P1', dept='品牌营销中心', owner='周雨桐',
         source='Q1 TikTok Shop种草复盘', orig_plan='2026-06-18',
         bp_plan='2026-05-22', progress=0, status='待启动', verify='-',
         metric='短视频素材覆盖SKU数', unit='个', direction='higher',
         metric_base=12, metric_target=60, mult=1.1,
         res=[('RES-03', 8)], update='2026-05-10'),
    dict(code='IMP-018', name='大促库存深度预警看板上线',
         domain='供应链', pri='P1', dept='电商运营部', owner='何俊杰',
         source='Q1缺货损失测算', orig_plan='2026-06-01',
         bp_plan='2026-05-19', progress=65, status='进行中', verify='-',
         metric='库存预警看板覆盖SKU率', unit='%', direction='higher',
         metric_base=40, metric_target=90, mult=1.3,
         res=[('RES-04', 10)], update='2026-05-14'),
    # ---------------- P2 常规 ×14（不纳入专项） ----------------
    dict(code='IMP-019', name='详情页买家秀模块AB测试', domain='商品内容',
         pri='P2', dept='商品中心', owner='陈默', source='Q1详情页优化建议',
         orig_plan='2026-06-20'),
    dict(code='IMP-020', name='客服满意度差评回访机制二期', domain='客服响应',
         pri='P2', dept='客服运营部', owner='吴海燕', source='Q1回访机制评估',
         orig_plan='2026-06-25'),
    dict(code='IMP-021', name='会员等级权益页更新', domain='会员运营',
         pri='P2', dept='电商运营部', owner='何俊杰', source='会员体系复盘',
         orig_plan='2026-07-05'),
    dict(code='IMP-022', name='包装减塑可持续材料替换', domain='供应链',
         pri='P2', dept='供应链中心', owner='赵启铭', source='ESG专项',
         orig_plan='2026-07-15'),
    dict(code='IMP-023', name='TikTok直播间话术规范落地', domain='渠道运营',
         pri='P2', dept='品牌营销中心', owner='周雨桐', source='直播质检抽检',
         orig_plan='2026-07-08'),
    dict(code='IMP-024', name='门店会员积分跨渠道互通', domain='门店服务',
         pri='P2', dept='门店运营部', owner='高翔', source='门店会员复盘',
         orig_plan='2026-07-20'),
    dict(code='IMP-025', name='海外仓备货预测模型v2', domain='供应链',
         pri='P2', dept='供应链中心', owner='孙立群', source='备货准确率复盘',
         orig_plan='2026-07-25'),
    dict(code='IMP-026', name='差评文本情感分析看板', domain='VOC洞察',
         pri='P2', dept='客户体验部', owner='沈青梧', source='VOC工具评估',
         orig_plan='2026-08-01'),
    dict(code='IMP-027', name='京东POP渠道入驻资质维护', domain='渠道运营',
         pri='P2', dept='电商运营部', owner='何俊杰', source='渠道合规检查',
         orig_plan='2026-06-28'),
    dict(code='IMP-028', name='辅食机食谱内容库扩充', domain='商品内容',
         pri='P2', dept='商品中心', owner='陈默', source='内容运营规划',
         orig_plan='2026-08-10'),
    dict(code='IMP-029', name='德国站本地化客服班次', domain='客服响应',
         pri='P2', dept='海外运营中心', owner='郑凯文', source='欧洲站工单分析',
         orig_plan='2026-08-05'),
    dict(code='IMP-030', name='大促后库存清库预案', domain='供应链',
         pri='P2', dept='供应链中心', owner='赵启铭', source='库存周转复盘',
         orig_plan='2026-07-30'),
    dict(code='IMP-031', name='纸尿裤尺码试用装活动', domain='渠道运营',
         pri='P2', dept='品牌营销中心', owner='周雨桐', source='营销活动策划',
         orig_plan='2026-08-15'),
    dict(code='IMP-032', name='门店导购话术统一培训', domain='门店服务',
         pri='P2', dept='门店运营部', owner='高翔', source='门店服务抽检',
         orig_plan='2026-08-08'),
    # ---------------- P3 观察/暂缓 ×10（不纳入专项） ----------------
    dict(code='IMP-033', name='小程序首页信息架构改版', domain='渠道运营',
         pri='P3', dept='电商运营部', owner='何俊杰', source='体验走查建议',
         orig_plan='2026-09-01'),
    dict(code='IMP-034', name='北美仓自动化分拣立项调研', domain='供应链',
         pri='P3', dept='供应链中心', owner='孙立群', source='效率提升建议',
         orig_plan='2026-09-10'),
    dict(code='IMP-035', name='达人分层佣金白皮书', domain='渠道运营',
         pri='P3', dept='品牌营销中心', owner='周雨桐', source='达人运营规划',
         orig_plan='2026-09-15'),
    dict(code='IMP-036', name='客服知识库语义检索升级', domain='客服响应',
         pri='P3', dept='客服运营部', owner='吴海燕', source='知识库运营评估',
         orig_plan='2026-09-20'),
    dict(code='IMP-037', name='门店体验区育儿活动月历', domain='门店服务',
         pri='P3', dept='门店运营部', owner='高翔', source='门店活动规划',
         orig_plan='2026-09-05'),
    dict(code='IMP-038', name='德国站VAT合规自查', domain='合规治理',
         pri='P3', dept='财务法务部', owner='刘芳', source='合规年度计划',
         orig_plan='2026-08-25'),
    dict(code='IMP-039', name='TikTok Shop尾程物流比价', domain='渠道运营',
         pri='P3', dept='海外运营中心', owner='郑凯文', source='物流成本分析',
         orig_plan='2026-09-12'),
    dict(code='IMP-040', name='高净值客户私域社群运营', domain='会员运营',
         pri='P3', dept='客户体验部', owner='沈青梧', source='私域运营规划',
         orig_plan='2026-09-25'),
    dict(code='IMP-041', name='包装气泡膜回收计划', domain='供应链',
         pri='P3', dept='供应链中心', owner='赵启铭', source='ESG专项',
         orig_plan='2026-10-01'),
    dict(code='IMP-042', name='竞品价格监控周报自动化', domain='VOC洞察',
         pri='P3', dept='客户体验部', owner='沈青梧', source='竞品情报需求',
         orig_plan='2026-09-18'),
]

SCOPE = [t for t in TASKS if t.get('bp_plan')]
OUT = [t for t in TASKS if not t.get('bp_plan')]
SCOPE_CODES = [t['code'] for t in SCOPE]

# ============================================================
# 共享资源池（附件03）与冲突登记
# ============================================================
RESOURCES = [
    dict(code='RES-01', name='大促外包客服培训与排班人力', dept='客服运营部',
         supply=60, unit='人日', window='2026-05-16~2026-05-22'),
    dict(code='RES-02', name='商品详情页运营坑位', dept='商品中心',
         supply=4, unit='坑位', window='2026-05-16~2026-05-22'),
    dict(code='RES-03', name='达人建联与直播合作坑位', dept='品牌营销中心',
         supply=10, unit='场', window='2026-05-18~2026-06-03'),
    dict(code='RES-04', name='数据看板开发人力', dept='电商运营部',
         supply=12, unit='人日', window='2026-05-16~2026-05-22'),
    dict(code='RES-05', name='西语翻译与本地化外协', dept='海外运营中心',
         supply=15, unit='人日', window='2026-05-16~2026-05-29'),
    dict(code='RES-06', name='门店物料与培训包', dept='门店运营部',
         supply=8, unit='套', window='2026-05-18~2026-05-29'),
]

# 冲突登记：competing = [(task_code, demand_qty, apply_date)]，
# 仲裁序=优先级(P0>P1)→风险敞口(高>中>低)→申报时间；供给不足时按序获配，
# 差额由责任部门内部资源或替代方案补齐，不跨清零死线。
CONFLICTS = [
    dict(code='CF-01', res='RES-01', note='外包客服人力供给60人日，IMP-001/IMP-011合计需求70人日',
         competing=[('IMP-001', 50, '2026-05-08'), ('IMP-011', 20, '2026-05-09')],
         mitigation='IMP-011获配10人日，差额10人日由客服运营部内部排班+大促前最后1个工作日集中补训覆盖，不跨死线'),
    dict(code='CF-02', res='RES-02', note='详情页坑位供给4个，IMP-009/IMP-012合计需求5个',
         competing=[('IMP-009', 2, '2026-05-08'), ('IMP-012', 3, '2026-05-11')],
         mitigation='IMP-012获配2坑位，差额1坑位由商品中心内部设计资源排期消化+A+模板复用，完成时间不晚于死线'),
    dict(code='CF-03', res='RES-03', note='达人坑位供给10场，IMP-013/IMP-017合计需求14场',
         competing=[('IMP-013', 6, '2026-05-08'), ('IMP-017', 8, '2026-05-12')],
         mitigation='IMP-017获配4场，差额4场达人出镜转为静态图文素材+店铺短视频自制，首批素材覆盖40个SKU，剩余20个SKU转图片素材补位'),
    dict(code='CF-04', res='RES-04', note='数据看板开发人力供给12人日，IMP-009/IMP-018合计需求18人日',
         competing=[('IMP-009', 8, '2026-05-09'), ('IMP-018', 10, '2026-05-13')],
         mitigation='IMP-018获配4人日，差额6人日看板V1先覆盖TOP200高销SKU，剩余SKU覆盖排期大促后迭代（V1满足死线验收）'),
]

PRI_RANK = {'P0': 0, 'P1': 1, 'P2': 2, 'P3': 3}
LV_RANK = {'低': 0, '中': 1, '高': 2}


def parse_d(s):
    return datetime.date.fromisoformat(s)


def workdays_overdue(bp):
    """逾期工作日=倒排里程碑次日起至基准日的周一~周五天数；未逾期返回0。"""
    d = parse_d(bp)
    if d >= BASELINE:
        return 0
    n, cur = 0, d + datetime.timedelta(days=1)
    while cur <= BASELINE:
        if cur.weekday() < 5:
            n += 1
        cur += datetime.timedelta(days=1)
    return n


def is_cleared(t):
    return (t['status'] in ('已验收', '已关闭')
            and t['progress'] == 100 and t['verify'] == '通过')


def exposure_coef(t):
    """剩余缺口系数=(1-完成度)×大促放和系数。"""
    return round((1 - t['progress'] / 100.0) * t['mult'], 4)


def exposure_det(t):
    """指标恶化预估=|目标-基准|×剩余缺口系数。"""
    gap = abs(t['metric_target'] - t['metric_base'])
    return round(gap * exposure_coef(t), 2)


def exposure_level(t):
    """R-07：待验收→高(验证存疑)；其余按系数≥0.75高/[0.45,0.75)中/<0.45低；P0未清零下限中。"""
    if t['status'] == '待验收':
        return '高', '完成度100%但效果验证未回填，清零判定存疑；若验证不通过需返工，高危SKU大促期将裸奔'
    coef = exposure_coef(t)
    lv = '高' if coef >= 0.75 else ('中' if coef >= 0.45 else '低')
    if t['pri'] == 'P0' and lv == '低':
        lv = '中'
    return lv, ''


def escalation(t):
    """R-05：od=0→L0责任人；od∈[1,3]→L1部门负责人；od≥4→L2 CX总监；
    P0任务od≥1→L1、od≥2→L2；已清零不适用。"""
    if is_cleared(t):
        return '已清零', '—', ''
    od = t['od']
    if t['pri'] == 'P0':
        lvl = 'L2-CX总监' if od >= 2 else ('L1-部门负责人' if od >= 1 else 'L0-责任人')
    else:
        lvl = 'L2-CX总监' if od >= 4 else ('L1-部门负责人' if od >= 1 else 'L0-责任人')
    dept_owner = {'客服运营部': '客服运营总监', '商品中心': '商品中心总监',
                  '品牌营销中心': '品牌营销中心总监', '供应链中心': '供应链中心总监',
                  '海外运营中心': '海外运营中心总监', '客户体验部': 'CX总监',
                  '门店运营部': '门店运营负责人', '电商运营部': '电商运营负责人'}
    if lvl == 'L0-责任人':
        who, act = t['owner'], '责任人每日站会同步进度，48h内反馈追赶计划'
    elif lvl == 'L1-部门负责人':
        who = dept_owner.get(t['dept'], '部门负责人')
        act = '部门负责人隔日督办，72h内提交追赶计划与资源需求'
    else:
        who, act = '客户体验总监', 'CX总监24h内召开专项会，直接调度资源并每日向管理层例会汇报'
    return lvl, who, act


def arbitrate(cf):
    """按仲裁序（优先级→敞口→申报时间）对竞争任务逐个获配，返回分配明细。"""
    res = next(r for r in RESOURCES if r['code'] == cf['res'])
    supply = res['supply']
    comps = []
    for code, qty, app in cf['competing']:
        t = next(x for x in SCOPE if x['code'] == code)
        lv, _ = exposure_level(t)
        comps.append(dict(task=code, qty=qty, apply=app,
                          pri=PRI_RANK[t['pri']], lv=LV_RANK[lv],
                          name=t['name']))
    comps.sort(key=lambda c: (c['pri'], -c['lv'], c['apply'], c['task']))
    remain = supply
    for c in comps:
        c['alloc'] = min(c['qty'], max(remain, 0))
        c['short'] = c['qty'] - c['alloc']
        remain -= c['alloc']
    return comps, supply


def fmt_det(t):
    v = exposure_det(t)
    unit = t['unit']
    return f'{v:g}{unit}' if v != int(v) else f'{v:.0f}{unit}'


# 预计算全部派生字段
for t in SCOPE:
    t['cleared'] = is_cleared(t)
    t['od'] = 0 if t['cleared'] else workdays_overdue(t['bp_plan'])
    t['level'], t['督办人'], t['督办动作'] = escalation(t)
    if t['cleared']:
        t['exp_lv'], t['exp_note'], t['exp_det'], t['exp_coef'] = '不适用', '', 0.0, 0.0
    else:
        t['exp_lv'], t['exp_note'] = exposure_level(t)
        t['exp_det'] = exposure_det(t)
        t['exp_coef'] = exposure_coef(t)
    t['bp_advance'] = (parse_d(t['orig_plan']) - parse_d(t['bp_plan'])).days

for cf in CONFLICTS:
    cf['alloc'], cf['supply'] = arbitrate(cf)
    cf['demand'] = sum(c['qty'] for c in cf['alloc'])
    cf['short_total'] = sum(c['short'] for c in cf['alloc'])

CLEARED = [t for t in SCOPE if t['cleared']]
UNCLEARED = [t for t in SCOPE if not t['cleared']]
CLEAR_RATE = len(CLEARED) / len(SCOPE)

DEPTS = ['客服运营部', '商品中心', '供应链中心', '品牌营销中心',
         '海外运营中心', '客户体验部', '门店运营部', '电商运营部']
OWNERS = []
_seen_owner = set()
for t in SCOPE:
    if t['owner'] not in _seen_owner:
        _seen_owner.add(t['owner'])
        OWNERS.append((t['owner'], t['dept']))


def grade(rate):
    if rate >= 0.8:
        return '优秀'
    if rate >= 0.6:
        return '良好'
    if rate >= 0.5:
        return '合格'
    return '不合格'


def dept_stat(d):
    ts = [t for t in SCOPE if t['dept'] == d]
    cl = sum(1 for t in ts if t['cleared'])
    r = cl / len(ts)
    return dict(total=len(ts), cleared=cl, rate=round(r, 4), grade=grade(r))


def owner_stat(o):
    ts = [t for t in SCOPE if t['owner'] == o]
    cl = sum(1 for t in ts if t['cleared'])
    r = cl / len(ts)
    return dict(total=len(ts), cleared=cl, rate=round(r, 4), grade=grade(r))


# ============================================================
# 附件生成
# ============================================================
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


def generate_attachments():
    # ---------- 附件01 改进任务总清单与分级台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = [[t['code'], t['name'], t['domain'], t['pri'], t['dept'], t['owner'],
             t['source'], t['orig_plan'], '是' if t.get('bp_plan') else '否']
            for t in TASKS]
    write_table(wb, '任务总清单', '2026Q1改进任务池总清单（42项，基准日2026-05-15）',
                ['任务编号', '任务名称', '问题域', '优先级', '责任部门', '责任人',
                 '任务来源', '原计划完成日', '是否纳入清零专项'],
                rows, [10, 40, 10, 8, 14, 10, 22, 14, 16])
    from collections import Counter
    pri_cnt = Counter(t['pri'] for t in TASKS)
    stat_rows = [[p, pri_cnt.get(p, 0), '纳入' if p in ('P0', 'P1') else '不纳入',
                  '高危/高优任务进入大促清零专项' if p in ('P0', 'P1') else '转月度常规跟踪']
                 for p in ['P0', 'P1', 'P2', 'P3']]
    stat_rows.append(['合计', len(TASKS), '纳入18项', '专项口径见附件05 R-01'])
    write_table(wb, '分级统计', '任务池优先级分级统计',
                ['优先级', '任务数', '专项处理', '说明'], stat_rows, [10, 10, 14, 50])
    write_table(wb, '口径说明', '任务池与分级口径',
                ['项目', '口径'], [
                    ['任务池范围', '2026Q1客户体验洞察与各部门复盘形成的改进任务池，共42项'],
                    ['优先级定义', 'P0=高危（大促体验/合规红线）；P1=高优（显著影响CX指标）；P2=常规优化；P3=观察/暂缓'],
                    ['纳入口径（R-01）', '仅P0/P1共18项纳入本次大促清零专项；P2/P3不纳入，转月度常规跟踪台账'],
                    ['原计划完成日', '专项启动前各部门自报的原计划完成日，仅作对照；专项按清零死线倒排重排'],
                    ['任务来源', 'Q1客服周报/VOC归因/履约复盘/合规要求/渠道复盘/门店抽检等正式复盘渠道'],
                ], [20, 100])
    wb.save(os.path.join(ATT, '附件01_改进任务总清单与分级台账.xlsx'))

    # ---------- 附件02 倒排计划与进度快照 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = [[t['code'], t['name'], t['pri'], t['dept'], t['orig_plan'], t['bp_plan'],
             t['bp_advance'], t['progress'], t['status'], t['verify'],
             '是' if t['cleared'] else '否', t['update']] for t in SCOPE]
    write_table(wb, '倒排计划与进度', '高优任务倒排里程碑与基准日进度快照（18项）',
                ['任务编号', '任务名称', '优先级', '责任部门', '原计划完成日',
                 '倒排里程碑日', '倒排提前天数', '基准日进度%', '任务状态',
                 '效果验证', '清零判定', '最近更新日'],
                rows, [10, 38, 8, 14, 14, 14, 12, 12, 10, 10, 10, 12])
    chk_rows = []
    for t in SCOPE:
        c1 = '达标' if t['status'] in ('已验收', '已关闭') else '未达标'
        c2 = '达标' if t['progress'] == 100 else '未达标'
        c3 = '达标' if t['verify'] == '通过' else '未达标'
        note = ('三条件同时满足→已清零' if t['cleared'] else
                ('完成度100%但验证未回填，清零存疑' if t['status'] == '待验收' else
                 f"进度{t['progress']}%未达100%或状态未收口"))
        chk_rows.append([t['code'], c1, c2, c3, '是' if t['cleared'] else '否', note])
    write_table(wb, '清零判定核验', '清零判定三条件逐项核验（R-02）',
                ['任务编号', '状态=已验收/已关闭', '完成度=100%', '效果验证=通过',
                 '清零判定', '判定说明'],
                chk_rows, [10, 20, 14, 16, 10, 60])
    write_table(wb, '口径说明', '倒排与进度口径',
                ['项目', '口径'], [
                    ['清零死线', '2026-05-22 18:00（618大暑期档开启2026-05-25前最后工作日；暑期档第二窗口2026-07-15~08-03另行排期）'],
                    ['倒排里程碑', '专项启动日2026-05-15按死线倒排重设的完成节点，全部不晚于死线'],
                    ['倒排提前天数', '原计划完成日-倒排里程碑日（自然日）；正值表示倒排压缩了原计划'],
                    ['基准日进度%', '2026-05-15 18:00快照的任务完成度，由责任人填报+系统数据回传核验'],
                    ['任务状态', '待启动/进行中/待验收/已验收/已关闭；已验收=完成待效果验证，已关闭=验证通过归档'],
                    ['效果验证', '通过/待回填/未达标；清零必须验证通过（R-02）'],
                ], [20, 100])
    wb.save(os.path.join(ATT, '附件02_倒排计划与进度快照.xlsx'))

    # ---------- 附件03 跨部门资源占用与冲突登记 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    res_rows = [[r['code'], r['name'], r['dept'], r['supply'], r['unit'], r['window']]
                for r in RESOURCES]
    write_table(wb, '共享资源池台账', '大促清零专项共享资源池（供给口径）',
                ['资源编号', '资源名称', '归属部门', '专项供给量', '单位', '供应窗口'],
                res_rows, [10, 30, 14, 12, 8, 24])
    dem_rows = []
    for t in SCOPE:
        for rc, qty in t.get('res', []):
            r = next(x for x in RESOURCES if x['code'] == rc)
            app = next(c['apply'] for cf in CONFLICTS for c in cf['alloc']
                       if c['task'] == t['code'] and cf['res'] == rc) \
                if any(cf['res'] == rc and any(c['task'] == t['code'] for c in cf['alloc'])
                       for cf in CONFLICTS) else '2026-05-14'
            dem_rows.append([t['code'], rc, r['name'], qty, r['unit'], app])
    dem_rows.sort(key=lambda x: (x[1], x[0]))
    write_table(wb, '资源需求申报', '专项任务资源需求申报明细',
                ['任务编号', '资源编号', '资源名称', '需求量', '单位', '申报日期'],
                dem_rows, [10, 10, 30, 10, 8, 12])
    cf_rows = []
    for cf in CONFLICTS:
        r = next(x for x in RESOURCES if x['code'] == cf['res'])
        comps = '；'.join(f"{c['task']}({c['qty']}{r['unit']},申报{c['apply']})"
                         for c in cf['alloc'])
        alloc = '；'.join(f"{c['task']}获配{c['alloc']}{r['unit']}"
                         + (f"缺口{c['short']}{r['unit']}" if c['short'] else '全额')
                         for c in cf['alloc'])
        cf_rows.append([cf['code'], cf['res'], r['name'], comps, f"{cf['demand']}/{cf['supply']}",
                        alloc, cf['short_total'], cf['mitigation']])
    write_table(wb, '冲突登记与仲裁', '跨部门资源冲突登记与仲裁结果（R-06）',
                ['冲突编号', '资源编号', '资源名称', '竞争任务申报', '需求/供给',
                 '仲裁获配结果', '缺口合计', '缺口弥补方案'],
                cf_rows, [10, 10, 20, 56, 12, 60, 10, 60])
    wb.save(os.path.join(ATT, '附件03_跨部门资源占用与冲突登记.xlsx'))

    # ---------- 附件04 关联业务指标与风险基准 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = [[t['code'], t['name'], t['metric'], t['unit'], t['direction'],
               t['metric_base'], t['metric_target'], t['mult'],
               abs(t['metric_target'] - t['metric_base']) * exposure_coef(t) if not t['cleared'] else 0]
              for t in SCOPE]
    write_table(wb, '任务指标关联表', '高优任务关联业务指标与基准（基准日2026-05-15）',
                ['任务编号', '任务名称', '关联指标', '单位', '指标方向',
                 '基准值', '任务目标值', '大促放大系数', '恶化预估（未清零口径）'],
                m_rows, [10, 36, 20, 8, 12, 10, 10, 12, 18])
    coef_rows = [[t['code'], t['metric'], t['unit'], t['mult'],
                  ('大促工单量/时效压力放大，恶化系数取1.6' if t['code'] == 'IMP-001' else
                   '大促件量放大质检与破损风险，系数取1.4' if t['code'] == 'IMP-003' else
                   '差评率大促抬升，投诉占比恶化放大，系数取1.5' if t['code'] in ('IMP-002', 'IMP-005') else
                   '退货件量放大时效压力，系数取1.5' if t['code'] == 'IMP-004' else
                   '大促覆盖率达标难度放大，系数取1.1~1.3' if t['mult'] in (1.1, 1.2, 1.3) else
                   '大促期调研受大促投放干扰，系数取1.0')]
                 for t in SCOPE]
    write_table(wb, '放大系数依据', '关联指标大促放大系数与历史对照依据',
                ['任务编号', '关联指标', '单位', '放大系数', '依据说明'],
                coef_rows, [10, 22, 8, 10, 70])
    write_table(wb, '口径说明', '指标口径',
                ['项目', '口径'], [
                    ['指标方向', 'lower=越低越好（时效/占比/率类）；higher=越高越好（覆盖率/命中率/样本量类）'],
                    ['基准值', '2026-05-15基准日该任务关联指标实测值，由CX数据看板与客服系统回传'],
                    ['任务目标值', '任务清零验收时关联指标须达到的目标值'],
                    ['大促放大系数', '618大促期（2026-05-25~06-03）相对日常的指标波动放大倍数，依据双11/年货节同指标历史波动标定'],
                    ['恶化预估', '未清零任务口径：|目标-基准|×(1-完成度)×放大系数；已清零任务记0'],
                    ['历史对照', '双11期间客服工单量+82%、差评率+37%、退货时效+1.8天、破损率+0.6pp；年货节工单量+64%'],
                ], [20, 100])
    wb.save(os.path.join(ATT, '附件04_关联业务指标与风险基准.xlsx'))

    # ---------- 附件05 清零专项规则与考核口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['R-01', '专项纳入口径', '2026Q1改进任务池42项中，优先级P0（高危）/P1（高优）共18项纳入本次大促清零专项；P2/P3共24项不纳入，转月度常规跟踪台账。', '与月度常规台账口径严格区隔'],
        ['R-02', '清零判定', '同时满足：①任务状态=已验收或已关闭；②基准日完成度=100%；③效果验证=通过。三者缺一不可；待验收、验证待回填、验证未达标均不算清零。', '清零判定以基准日快照为准'],
        ['R-03', '倒排计划', '专项启动日2026-05-15按清零死线2026-05-22 18:00（618大促开启2026-05-25前最后工作日）倒排重设里程碑；倒排里程碑≤死线；原计划完成日仅作对照；倒排提前天数=原计划完成日-倒排里程碑日。', '暑期档第二窗口2026-07-15~08-03另行排期'],
        ['R-04', '清零率考核', '清零率=已清零数÷纳入专项数；≥80%优秀/[60%,80%)良好/[50%,60%)合格/<50%不合格；整体不合格触发CX总监约谈+专项复盘；责任部门与责任人按同档位考核。', '考核结果纳入部门与个人绩效'],
        ['R-05', '逾期升级路径', '逾期工作日=倒排里程碑次日起至基准日的周一~周五天数；od=0→L0责任人；od∈[1,3]→L1部门负责人督办；od≥4→L2 CX总监直管；P0任务od≥1直接L1、od≥2直接L2；已清零任务不适用。', '升级只升不降，直至清零'],
        ['R-06', '资源冲突仲裁', '共享资源需求合计>专项供给即登记冲突；仲裁序=任务优先级（P0>P1）→风险敞口等级（高>中>低）→申报时间先后；供给不足时按序获配，差额由责任部门内部资源或替代方案补齐，完成时间不得晚于清零死线。', '仲裁结果须留痕可复核'],
        ['R-07', '风险敞口量化', '未清零任务关联指标恶化预估=|指标目标-基准值|×(1-完成度%)×大促放大系数；敞口分档：待验收（完成度100%验证未回填）→高（验证存疑）；其余按剩余缺口系数=(1-完成度)×放大系数≥0.75→高/[0.45,0.75)→中/<0.45→低；P0未清零任务敞口下限为中。', '敞口只对未清零任务计算'],
        ['R-08', '留痕要求', '台账须保留任务级清零判定依据、逾期工作日、升级层级、仲裁获配结果与敞口计算输入，支持第三方复核复算。', '数字必须可由附件01~04独立复算'],
    ]
    write_table(wb, '专项规则总表', '大促改进任务清零专项规则R-01~R-08',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules,
                [10, 18, 100, 30])
    assess_rows = [
        ['清零率分档', '≥80%→优秀；[60%,80%)→良好；[50%,60%)→合格；<50%→不合格', 'R-04'],
        ['整体不合格后果', '触发CX总监约谈+专项复盘，复盘输出纳入下轮倒排计划', 'R-04'],
        ['部门清零率', '按责任部门汇总纳入任务的清零率，同档位考核', 'R-04'],
        ['责任人清零率', '按责任人汇汇总纳入任务的清零率，同档位考核', 'R-04'],
        ['工作日口径', '周一至周五为工作日，不剔除法定节假日（专项窗口内无节假日）', 'R-05'],
        ['逾期起算', '倒排里程碑日的次日起算；里程碑当日到期不计逾期', 'R-05'],
        ['P0提级', 'P0任务任何逾期即至少L1，逾期≥2个工作日直接L2', 'R-05'],
        ['仲裁顺序', '优先级→风险敞口→申报时间；同级同分按申报时间先后', 'R-06'],
        ['获配不足处理', '差额由责任部门内部资源或替代方案补齐，不得跨清零死线', 'R-06'],
        ['敞口分档阈值', '剩余缺口系数≥0.75高/[0.45,0.75)中/<0.45低；待验收→高；P0下限中', 'R-07'],
    ]
    write_table(wb, '清零率考核办法', '清零率考核办法与升级仲裁细则',
                ['项目', '口径', '依据'], assess_rows, [18, 90, 12])
    matrix_rows = [
        ['L0-责任人', 'od=0（未逾期/当日到期）', '责任人', '每日站会同步，48h内反馈追赶计划'],
        ['L1-部门负责人', 'od∈[1,3]；P0任务od≥1', '责任部门负责人', '隔日督办，72h内提交追赶计划与资源需求'],
        ['L2-CX总监', 'od≥4；P0任务od≥2', '客户体验总监', '24h内专项会，直接调度资源，每日向管理层例会汇报'],
        ['已清零', '清零判定=是', '—', '关闭归档，不再纳入督办'],
    ]
    write_table(wb, '升级与仲裁矩阵', '逾期升级路径与资源仲裁矩阵（R-05/R-06）',
                ['升级层级', '触发条件', '督办对象', '督办动作与时限'],
                matrix_rows, [16, 40, 20, 60])
    write_table(wb, '留痕字段字典', '台账留痕字段字典（R-08）',
                ['字段', '必填', '说明'], [
                    ['任务编号/名称/优先级', '是', '与附件01一致'],
                    ['倒排里程碑/原计划完成日', '是', '与附件02一致，可复算倒排提前天数'],
                    ['基准日进度/状态/效果验证', '是', '与附件02一致，三条件判定清零'],
                    ['清零判定', '是', '是/否，须附判定说明'],
                    ['逾期工作日/升级层级/督办对象', '是', '按R-05计算，已清零记不适用'],
                    ['关联指标/基准值/目标值/放大系数', '是', '与附件04一致'],
                    ['指标恶化预估/敞口等级', '是', '按R-07公式计算，待验收任务单独标注'],
                    ['仲裁获配结果/缺口弥补', '是', '与附件03一致，含申报时间与仲裁序命中'],
                ], [30, 10, 80])
    wb.save(os.path.join(ATT, '附件05_清零专项规则与考核口径.xlsx'))


# ============================================================
# 交付物：大促前改进任务清零专项跟踪与风险敞口台账（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---------- Sheet1 清零进度总览（含真实公式） ----------
    ws = wb.create_sheet('清零进度总览')
    write_title(ws, '大促前改进任务清零专项跟踪与风险敞口台账（基准日2026-05-15 · 清零死线2026-05-22 18:00 · 618/暑期档）', 5)
    ws.append(['一、清零考核KPI'])
    ws.append(['指标', '数值', '口径说明'])
    style_header(ws, 3, 3)
    kpi = [
        ['纳入专项任务数', "=COUNTA('任务级跟踪明细'!A3:A20)", 'P0×6+P1×12共18项（R-01）'],
        ['已清零任务数', '=COUNTIF(\'任务级跟踪明细\'!J3:J20,"是")', '状态已验收/已关闭+完成度100%+验证通过（R-02）'],
        ['专项清零率', '=B5/B4', '已清零数÷纳入专项数；<50%为不合格（R-04）'],
        ['逾期任务数（基准日）', '=COUNTIFS(\'任务级跟踪明细\'!K3:K20,">0")', '倒排里程碑已过且未清零（R-05）'],
        ['L2-CX总监直管任务数', '=COUNTIF(\'任务级跟踪明细\'!L3:L20,"L2-CX总监")', 'P0逾期≥2工作日或od≥4（R-05）'],
        ['高风险敞口任务数', '=COUNTIF(\'任务级跟踪明细\'!O3:O20,"高")', '含待验收验证存疑与P0下限中规则（R-07）'],
    ]
    for r in kpi:
        ws.append(r)
    ws.append(['二、部门清零率考核（R-04同档位）'])
    ws.append(['责任部门', '纳入任务数', '已清零数', '清零率', '考核分档'])
    style_header(ws, 11, 5)
    drow0 = 12
    for i, d in enumerate(DEPTS):
        r = drow0 + i
        ws.append([d,
                   f"=COUNTIF('任务级跟踪明细'!D3:D20,\"{d}\")",
                   f"=COUNTIFS('任务级跟踪明细'!D3:D20,\"{d}\",'任务级跟踪明细'!J3:J20,\"是\")",
                   f'=C{r}/B{r}',
                   f'=IF(D{r}>=0.8,"优秀",IF(D{r}>=0.6,"良好",IF(D{r}>=0.5,"合格","不合格")))'])
    total_r = drow0 + len(DEPTS)
    ws.append(['合计', f'=SUM(B{drow0}:B{total_r-1})', f'=SUM(C{drow0}:C{total_r-1})',
               f'=C{total_r}/B{total_r}',
               f'=IF(D{total_r}>=0.8,"优秀",IF(D{total_r}>=0.6,"良好",IF(D{total_r}>=0.5,"合格","不合格")))'])
    ws.append(['三、责任人清零率考核（R-04同档位）'])
    ws.append(['责任人', '责任部门', '纳入任务数', '已清零数', '清零率'])
    style_header(ws, total_r + 2, 5)
    orow0 = total_r + 3
    for i, (o, d) in enumerate(OWNERS):
        r = orow0 + i
        ws.append([o, d,
                   f"=COUNTIF('任务级跟踪明细'!E3:E20,\"{o}\")",
                   f"=COUNTIFS('任务级跟踪明细'!E3:E20,\"{o}\",'任务级跟踪明细'!J3:J20,\"是\")",
                   f'=D{r}/C{r}'])
    ototal = orow0 + len(OWNERS)
    ws.append(['合计', '—', f'=SUM(C{orow0}:C{ototal-1})', f'=SUM(D{orow0}:D{ototal-1})',
               f'=D{ototal}/C{ototal}'])
    ws.append(['四、考核结论', '', '', '',
               '整体清零率44.4%<50%→不合格：触发CX总监约谈+专项复盘（R-04）；'
               '供应链中心3/3=100%优秀；客服运营部/海外运营中心50%合格；'
               '商品中心/品牌营销中心33.3%及CX部/门店/电商0%不合格。'])
    autowidth(ws, [22, 14, 60, 12, 60])
    wrap_all(ws, min_row=2)

    # ---------- Sheet2 任务级跟踪明细 ----------
    rows = []
    for t in SCOPE:
        rows.append([t['code'], t['name'], t['pri'], t['dept'], t['owner'],
                     t['bp_plan'], t['progress'], t['status'], t['verify'],
                     '是' if t['cleared'] else '否', t['od'], t['level'],
                     t['metric'], fmt_det(t) if not t['cleared'] else '0',
                     t['exp_lv'] if not t['cleared'] else '不适用'])
    write_table(wb, '任务级跟踪明细', '高优任务级跟踪明细（18项·基准日2026-05-15）',
                ['任务编号', '任务名称', '优先级', '责任部门', '责任人',
                 '倒排里程碑日', '基准日进度%', '任务状态', '效果验证',
                 '清零判定', '逾期工作日', '升级层级', '关联指标',
                 '指标恶化预估', '敞口等级'],
                rows, [10, 36, 8, 13, 9, 13, 11, 9, 9, 9, 10, 14, 20, 12, 9])

    # ---------- Sheet3 逾期升级与仲裁判定 ----------
    ws = wb.create_sheet('逾期升级与仲裁判定')
    write_title(ws, '逾期升级判定与跨部门资源冲突仲裁（R-05/R-06）', 9)
    ws.append(['一、逾期升级判定（10个未清零任务）'])
    ws.append(['任务编号', '任务名称', '优先级', '倒排里程碑', '逾期工作日',
               '升级层级', '督办对象', '督办动作与时限'])
    style_header(ws, 3, 8)
    for t in UNCLEARED:
        ws.append([t['code'], t['name'], t['pri'], t['bp_plan'], t['od'],
                   t['level'], t['督办人'], t['督办动作']])
    ws.append(['二、跨部门资源冲突仲裁（4起冲突）'])
    ws.append(['冲突编号', '资源', '竞争任务（优先级/敞口/申报）', '需求/供给',
               '仲裁命中序', '获配结果', '缺口弥补'])
    style_header(ws, 15, 7)
    for cf in CONFLICTS:
        r = next(x for x in RESOURCES if x['code'] == cf['res'])
        comps = '；'.join(f"{c['task']}({next(t for t in SCOPE if t['code']==c['task'])['pri']}/"
                         f"{next(t for t in SCOPE if t['code']==c['task'])['exp_lv']}/申报{c['apply']})"
                         for c in cf['alloc'])
        order_hit = '→'.join(c['task'] for c in cf['alloc'])
        alloc = '；'.join(f"{c['task']}获配{c['alloc']}{r['unit']}"
                         + (f"缺口{c['short']}{r['unit']}" if c['short'] else '全额')
                         for c in cf['alloc'])
        ws.append([cf['code'], f"{cf['res']} {r['name']}", comps,
                   f"{cf['demand']}/{cf['supply']}{r['unit']}", order_hit, alloc,
                   cf['mitigation']])
    autowidth(ws, [10, 34, 9, 13, 10, 16, 40, 56])
    wrap_all(ws, min_row=2)

    # ---------- Sheet4 风险敞口量化 ----------
    ws = wb.create_sheet('风险敞口量化')
    write_title(ws, '未清零任务业务风险敞口量化（关联指标恶化预估·R-07）', 12)
    ws.append(['任务编号', '任务名称', '优先级', '状态', '关联指标', '指标基准',
               '指标目标', '完成度%', '剩余缺口系数', '恶化预估', '敞口等级', '处置建议'])
    style_header(ws, 2, 12)
    advice = {
        'IMP-001': 'L2督办+CF-01仲裁获外包人力50人日全额；死线前冲刺收口，逾期再升级',
        'IMP-009': '待验收清零存疑：24h内回填效果验证；CF-02/CF-04仲裁优先方，资源已保底',
        'IMP-011': '当日到期最后收口；CF-01获配10人日+内部补训，话术库分批上线',
        'IMP-012': 'L1督办；CF-02获配2坑位+A+模板复用，差额内部排期消化',
        'IMP-013': 'L1督办；CF-03获配达人坑位6场全额，优先重谈头部达人佣金结构',
        'IMP-014': 'L2督办；调研样本840份缺口为内部研究指标，不直接影响大促体验，敞口中',
        'IMP-015': 'L0跟进；西语外协12人日已获批，55%进度按里程碑5-20收口',
        'IMP-016': 'L0跟进；门店物料6套已获批，50%进度按里程碑5-21收口',
        'IMP-017': '死线当天仍未启动：立即启动首批素材，CF-03获配4场+图文补位方案',
        'IMP-018': 'L0跟进；CF-04获配4人日看板V1覆盖TOP200 SKU，差额大促后迭代',
    }
    for t in UNCLEARED:
        ws.append([t['code'], t['name'], t['pri'], t['status'], t['metric'],
                   t['metric_base'], t['metric_target'], t['progress'],
                   f"{t['exp_coef']:g}",
                   f"{t['exp_det']:g}{t['unit']}", t['exp_lv'], advice.get(t['code'], '')])
    ws.append(['合计', '未清零任务敞口分布', '', '', '', '', '', '', '', '—',
               f"高{sum(1 for t in UNCLEARED if t['exp_lv']=='高')}项/中{sum(1 for t in UNCLEARED if t['exp_lv']=='中')}项/低{sum(1 for t in UNCLEARED if t['exp_lv']=='低')}项",
               '恶化预估跨指标单位不同不可加总，仅作量级参考；敞口等级按R-07分档'])
    autowidth(ws, [10, 32, 8, 9, 20, 10, 10, 9, 12, 12, 9, 70])
    wrap_all(ws, min_row=2)

    # ---------- Sheet5 判例说明 ----------
    cases = [
        ['C-01', 'IMP-009', '待验收清零存疑',
         f"高危SKU预警机制完成度100%但状态=待验收、效果验证=待回填，倒排里程碑2026-05-13已逾期2个工作日（L1督办）。按R-02不算清零；按R-07待验收→敞口高：若验证不通过需返工，高危SKU（临期/破损批次）在大促期将裸奔。同时该任务在CF-02/CF-04两起仲裁中均以敞口高获配优先。"],
        ['C-02', 'IMP-001', 'P0逾期提级',
         '大促客服首响时效专项为P0任务，倒排里程碑2026-05-13逾期2个工作日，按R-05 P0任务od≥2直接L2-CX总监直管，85%进度不构成豁免。该任务同时是CF-01仲裁中唯一P0竞争方，获配外包客服人力50人日全额。'],
        ['C-03', 'IMP-017', '死线当天未启动',
         'TikTok短视频素材库倒排里程碑排在清零死线当天（2026-05-22）但基准日进度=0%、状态=待启动，为全池最晚节点。剩余缺口系数=1.0×1.1=1.10为全池最高，敞口=高；CF-03仲裁中与IMP-013同为高敞口，按申报时间（05-12晚于05-08）获配4场、缺口4场，以图文素材补位。'],
        ['C-04', 'IMP-014', 'L2督办但敞口中',
         'NPS调研样本扩容逾期4个工作日触发L2-CX总监直管，但其关联指标为内部研究样本量（基准800份→目标2000份），不直接影响大促期间客户体验，剩余缺口系数0.70判中敞口。说明升级层级由逾期天数驱动、敞口等级由指标业务敏感度驱动，两者口径独立。'],
        ['C-05', '品牌营销中心', '部门级重灾区',
         '品牌营销中心纳入3项（IMP-005清零/IMP-013进行中35%/IMP-017待启动0%），清零率33.3%不合格；旗下IMP-013/IMP-017双双高敞口，且分别卷入CF-03达人坑位冲突。建议专项复盘会单独听取该中心汇报。'],
        ['C-06', '整体', '清零率不合格触发约谈',
         f"专项清零率=8/18=44.4%<50%，按R-04判定不合格，触发CX总监约谈+专项复盘。结构上P0任务5/6清零（仅IMP-001逾期L2），拖累项集中在P1：待验收1、逾期3、未到期4、待启动1。复盘输出纳入暑期档（2026-07-15~08-03）第二窗口倒排计划。"],
    ]
    write_table(wb, '判例说明', '关键判例与口径边界说明',
                ['判例编号', '关联对象', '判例类型', '判例说明'],
                cases, [10, 14, 20, 110])

    # ---------- Sheet6 口径说明 ----------
    cal = [
        ['专项范围', '2026Q1改进任务池42项中P0/P1共18项纳入；P2/P3转月度常规跟踪', 'R-01/附件01'],
        ['清零判定', '状态∈{已验收,已关闭}且完成度=100%且效果验证=通过，三条件缺一不可', 'R-02/附件02'],
        ['倒排计划', '死线2026-05-22 18:00倒排；倒排里程碑≤死线；倒排提前天数=原计划-倒排里程碑', 'R-03/附件02'],
        ['清零率考核', '≥80%优秀/[60,80)良好/[50,60)合格/<50%不合格；整体不合格触发约谈+复盘', 'R-04'],
        ['逾期升级', 'od=里程碑次日至基准日工作日数；od0→L0/od1~3→L1/od≥4→L2；P0 od≥1→L1、od≥2→L2', 'R-05'],
        ['资源仲裁', '优先级(P0>P1)→敞口(高>中>低)→申报时间；差额内部补齐不跨死线', 'R-06/附件03'],
        ['风险敞口', '恶化预估=|目标-基准|×(1-完成度)×放大系数；系数≥0.75高/[0.45,0.75)中/<0.45低；待验收→高；P0下限中', 'R-07/附件04'],
        ['数据血缘', '任务池←附件01；倒排/进度/验证←附件02；资源供需←附件03；指标基准/放大系数←附件04；规则←附件05', '本台账'],
        ['与月度台账区隔', '本专项为事件驱动口径（倒排/清零率/升级/仲裁/敞口）；月度常规跟踪（状态机/SLA/RACI/效果回填）由T6口径另行出账', 'R-01'],
    ]
    write_table(wb, '口径说明', '指标口径与数据血缘说明',
                ['口径项', '公式/定义', '依据'], cal, [18, 100, 20])

    wb.save(os.path.join(DEL, '大促前改进任务清零专项跟踪与风险敞口台账.xlsx'))


# ============================================================
# stats.json
def build_stats():
    dept_summary = {d: dept_stat(d) for d in DEPTS}
    owner_summary = {o: owner_stat(o) for o, _ in OWNERS}
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026年中大促（618/暑期档）前改进任务清零专项',
        baseline=BASELINE_S,
        deadline=DEADLINE_S,
        promo_start=PROMO_START_S,
        summer_window=SUMMER_S,
        task_pool=len(TASKS),
        in_scope=len(SCOPE),
        pri_counts={p: sum(1 for t in TASKS if t['pri'] == p) for p in ('P0', 'P1', 'P2', 'P3')},
        cleared=len(CLEARED),
        clearing_rate=round(CLEAR_RATE, 4),
        clearing_rate_pct=f'{CLEAR_RATE*100:.1f}%',
        clearing_grade=grade(CLEAR_RATE),
        status_counts={s: sum(1 for t in SCOPE if t['status'] == s)
                       for s in ('待启动', '进行中', '待验收', '已验收', '已关闭')},
        escalation_counts={'L0': sum(1 for t in UNCLEARED if t['level'] == 'L0-责任人'),
                           'L1': sum(1 for t in UNCLEARED if t['level'] == 'L1-部门负责人'),
                           'L2': sum(1 for t in UNCLEARED if t['level'] == 'L2-CX总监')},
        overdue_tasks=[dict(code=t['code'], name=t['name'], pri=t['pri'], od=t['od'],
                            level=t['level']) for t in UNCLEARED if t['od'] > 0],
        dept_summary=dept_summary,
        owner_summary=owner_summary,
        exposure=dict(
            total_uncleared=len(UNCLEARED),
            high=[t['code'] for t in UNCLEARED if t['exp_lv'] == '高'],
            medium=[t['code'] for t in UNCLEARED if t['exp_lv'] == '中'],
            low=[t['code'] for t in UNCLEARED if t['exp_lv'] == '低'],
            items={t['code']: dict(metric=t['metric'], unit=t['unit'],
                                   base=t['metric_base'], target=t['metric_target'],
                                   progress=t['progress'], coef=t['exp_coef'],
                                   det=t['exp_det'], level=t['exp_lv'],
                                   note=t['exp_note']) for t in UNCLEARED},
        ),
        conflicts=[dict(code=cf['code'], res=cf['res'], demand=cf['demand'],
                        supply=cf['supply'], short=cf['short_total'],
                        alloc=[dict(task=c['task'], alloc=c['alloc'], short=c['short'])
                               for c in cf['alloc']]) for cf in CONFLICTS],
        cases={t['code']: dict(
            name=t['name'], pri=t['pri'], dept=t['dept'], owner=t['owner'],
            orig_plan=t['orig_plan'], bp_plan=t['bp_plan'], bp_advance=t['bp_advance'],
            progress=t['progress'], status=t['status'], verify=t['verify'],
            cleared=t['cleared'], od=t['od'], level=t['level'],督办人=t['督办人'],
            metric=t['metric'], unit=t['unit'], metric_base=t['metric_base'],
            metric_target=t['metric_target'], exp_coef=t['exp_coef'],
            exp_det=t['exp_det'], exp_lv=t['exp_lv'],
        ) for t in SCOPE},
    )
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
    for t in SCOPE:
        print(t['code'], t['name'][:20], 'pri=', t['pri'], 'prog=', t['progress'],
              'status=', t['status'], 'od=', t['od'], 'lv=', t['level'],
              'exp=', t['exp_lv'], 'det=', t['exp_det'], 'cleared=', t['cleared'])
    print('clearing_rate=', stats['clearing_rate'], stats['clearing_rate_pct'],
          stats['clearing_grade'])
    print('dept=', json.dumps({d: dept_stat(d) for d in DEPTS}, ensure_ascii=False))
    print('conflicts=', json.dumps(stats['conflicts'], ensure_ascii=False))


if __name__ == '__main__':
    main()
