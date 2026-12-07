#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037366141587236 生成客户答复建议（P1 meta_hit=true）
# 场景：棉朵BloomBaby售前咨询批量处理——纸尿裤尺码/材质/敏感肌专业答复建议
#       + 8类意图判定 + 知识库条款引用 + 升级路由 + 违禁词/绝对化用语合规自检。
# 全部关键数字由本脚本从84条工单、宝宝档案、商品主数据与规则表重算并写入stats.json。

import json
import os
import re
import sys
from collections import Counter, OrderedDict
from datetime import date, datetime, timedelta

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

TID = '7709037366141587236'
BRAND = '棉朵BloomBaby'
BATCH_DATE = date(2025, 11, 18)
BATCH_START = datetime(2025, 11, 18, 9, 3)
CHANNELS = ['天猫', '京东', '抖音', '小程序']

# ---------- 商品与尺码主数据（附件01事实源） ----------
SIZES = [
    ('NB', 2.5, 5.0, '0-1月龄参考', '新生儿腰围调节范围小，需重点看腿围贴合'),
    ('S', 4.0, 8.0, '1-4月龄参考', '与NB/M均存在体重重叠区'),
    ('M', 6.0, 11.0, '4-8月龄参考', '重叠区优先结合腿围/腰围贴合度'),
    ('L', 9.0, 14.0, '8-14月龄参考', '学步期活动量增加，腰贴弹性需复核'),
    ('XL', 12.0, 17.0, '12-24月龄参考', '重叠区按成长余量或勒痕信号调整'),
    ('XXL', 15.0, 20.0, '20-30月龄参考', '大月龄活动量大，需看大腿围包裹'),
    ('XXXL', 18.0, 25.0, '30月龄以上参考', '仅部分系列覆盖'),
]

SERIES = OrderedDict([
    ('CLOUD', {
        'name': '云朵柔系列', 'short': '云朵柔',
        'positioning': '日用小柔感基础款',
        'surface': '0.8D热风无纺布面层，3D珍珠压花',
        'core': '高分子吸收树脂SAP+绒毛浆复合芯体，吸收芯体不直接接触皮肤',
        'feature': '无香精、无荧光增白剂、无乳胶添加；日用均衡',
        'cert': '皮肤刺激性测试报告 CST-2025-041；可迁移性荧光物质未检出报告 FLD-2025-018',
        'sizes': ['NB', 'S', 'M', 'L', 'XL', 'XXL'],
        'base_price': 89.0,
        'promo': '3包到手249元；会员券满199减20',
    }),
    ('SILK', {
        'name': '蚕丝感敏感肌系列', 'short': '蚕丝感',
        'positioning': '敏感肌友好进阶款',
        'surface': '0.6D超细纤维弱酸亲肤面层，面层pH值控制在5.5-6.5',
        'core': '高分子吸收树脂SAP+无尘纸复合芯体，吸收芯体不直接接触皮肤',
        'feature': '无香精、无荧光增白剂、无乳胶添加；面层摩擦系数较低',
        'cert': '皮肤刺激性测试报告 CST-2025-052；敏感肌适用性评价报告 SEN-2025-013',
        'sizes': ['S', 'M', 'L', 'XL', 'XXL'],
        'base_price': 139.0,
        'promo': '试用装19.9元；正装2包到手258元',
    }),
    ('AIR', {
        'name': '轻氧薄系列', 'short': '轻氧薄',
        'positioning': '白天/炎热环境轻薄款',
        'surface': '轻薄热风无纺布面层，微孔透气底膜',
        'core': '薄型高分子吸收树脂SAP芯体，吸收芯体不直接接触皮肤',
        'feature': '无香精、无荧光增白剂；主打轻薄透气',
        'cert': '透气量检测报告 AIR-2025-027；可迁移性荧光物质未检出报告 FLD-2025-018',
        'sizes': ['S', 'M', 'L', 'XL', 'XXL'],
        'base_price': 99.0,
        'promo': '2包到手178元；与湿巾组合满159减15',
    }),
    ('NIGHT', {
        'name': '夜安裤系列', 'short': '夜安裤',
        'positioning': '夜间长续航款',
        'surface': '柔感无纺布面层，加宽弹性腰围',
        'core': '加厚高分子吸收树脂SAP芯体，吸收芯体不直接接触皮肤',
        'feature': '无香精、无荧光增白剂；夜间吸收量更高',
        'cert': '吸收量检测报告 ABS-2025-031；皮肤刺激性测试报告 CST-2025-041',
        'sizes': ['M', 'L', 'XL', 'XXL', 'XXXL'],
        'base_price': 129.0,
        'promo': '2包到手238元；会员券满199减20',
    }),
])

SIZE_PRICE_DELTA = {'NB': -10.0, 'S': -5.0, 'M': 0.0, 'L': 5.0, 'XL': 10.0, 'XXL': 15.0, 'XXXL': 20.0}
STOCK_OVERRIDES = {
    ('AIR', 'L'): ('缺货', 0, '华东仓'),
    ('SILK', 'L'): ('偏低', 18, '华东仓'),
    ('NIGHT', 'XL'): ('偏低', 12, '华南仓'),
    ('CLOUD', 'XXL'): ('偏低', 16, '华北仓'),
}


def stock_snapshot(series_key, size_code, series_index):
    """附件01与答复共用同一库存快照，避免输入事实和答复口径漂移。"""
    if (series_key, size_code) in STOCK_OVERRIDES:
        return STOCK_OVERRIDES[(series_key, size_code)]
    status = '充足' if (series_index + len(size_code)) % 5 else '正常'
    qty = 80 + series_index * 20 + len(size_code) * 3
    warehouse = ['华东仓', '华南仓', '华北仓'][series_index % 3]
    return status, qty, warehouse

# ---------- 知识库条款（附件04事实源；答复必须引用条款编号） ----------
KB = [
    ('KB-DIA-SIZE-001', '纸尿裤尺码选择规则', '2.1', '尺码', '尺码选择以宝宝最新体重为第一判断依据，月龄仅作参考；体重建议使用近7日内测量值。', '全部纸尿裤'),
    ('KB-DIA-SIZE-001', '纸尿裤尺码选择规则', '2.2', '尺码', '体重落在相邻尺码重叠区时，应结合腰围、腿围、勒痕、松动和漏尿方向复核，不得只按月龄判断。', '全部纸尿裤'),
    ('KB-DIA-SIZE-002', '重叠区尺码判定细则', '2.3', '尺码', '重叠区内出现腰贴绷紧、腰围或腿围勒痕、因包裹不足导致漏尿时，优先选择较大一码；出现腿围空隙、腰贴收到最内仍松动时，优先选择较小一码。', '全部纸尿裤'),
    ('KB-DIA-SIZE-002', '重叠区尺码判定细则', '2.4', '尺码', '重叠区且无贴合异常时，快速成长期宝宝优先选择较大一码保留成长余量；接近尺码表端点时建议复测体重。', '全部纸尿裤'),
    ('KB-DIA-SIZE-003', '尺码数据质量口径', '2.5', '尺码', '客户自述体重与档案体重差异超过0.5kg时，应提示复核；若两种体重对应尺码结论不同，不得直接给唯一尺码，应转商品专家复核。', '全部纸尿裤'),
    ('KB-DIA-SIZE-004', '尺码覆盖边界', '2.6', '尺码', '现行纸尿裤尺码覆盖2.5kg-25kg；低于或高于覆盖范围时不得强行推荐，应转商品专家确认特殊体型或替代方案。', '全部纸尿裤'),
    ('KB-DIA-MAT-101', '云朵柔系列材质事实', '3.1', '材质', '云朵柔系列采用0.8D热风无纺布面层与3D珍珠压花，芯体为SAP+绒毛浆复合结构。', '云朵柔系列'),
    ('KB-DIA-MAT-102', '蚕丝感敏感肌系列材质事实', '3.2', '材质', '蚕丝感敏感肌系列采用0.6D超细纤维弱酸亲肤面层，面层pH值控制在5.5-6.5。', '蚕丝感敏感肌系列'),
    ('KB-DIA-MAT-103', '芯体接触关系说明', '3.3', '材质', 'SAP高分子吸收树脂位于封闭吸收芯体内，不作为直接贴肤面层；讲解材质时应区分面层、芯体和底膜。', '全部纸尿裤'),
    ('KB-DIA-MAT-104', '轻氧薄与夜安裤材质事实', '3.4', '材质', '轻氧薄系列采用微孔透气底膜和薄型芯体；夜安裤系列采用加厚SAP芯体与加宽弹性腰围。', '轻氧薄系列/夜安裤系列'),
    ('KB-DIA-MAT-105', '禁用成分与检测事实', '3.5', '材质', '在售纸尿裤均按无香精、无荧光增白剂、无乳胶添加口径管理；对应事实以批次检测报告编号为准。', '全部纸尿裤'),
    ('KB-DIA-SEN-201', '敏感肌适用性沟通规则', '4.1', '敏感肌', '敏感肌宝宝建议先小量试用并连续观察24小时；客服只能描述产品材质与适用性事实，不能承诺无过敏风险。', '敏感肌场景'),
    ('KB-DIA-SEN-202', '健康边界与就医提示', '4.2', '敏感肌', '存在湿疹急性发作、破皮、渗水、明显红肿、正在用药或家长要求判断病因时，客服不得诊断或给治疗建议，应建议咨询儿科或皮肤科医生并升级敏感肌专席。', '敏感肌场景'),
    ('KB-DIA-SEN-203', '使用后不良反应处置', '4.3', '敏感肌', '宝宝使用纸尿裤后24小时内出现持续红疹、瘙痒或破皮，应建议暂停使用并保留批次信息，升级质量客诉或敏感肌专席复核。', '敏感肌场景'),
    ('KB-DIA-SEN-204', '敏感肌护理沟通边界', '4.4', '敏感肌', '客服可建议勤更换、保持干爽和观察摩擦部位，但不得替代医生进行皮肤疾病诊断。', '敏感肌场景'),
    ('KB-DIA-CMP-301', '售前合规违禁词规则', '5.1', '合规', '售前答复禁止使用绝对化或无法证实的表达，包括“100%”“百分百”“保证不红屁屁”“完全不过敏”“零刺激”“永不侧漏”“最安全”等。', '全部售前答复'),
    ('KB-DIA-CMP-302', '医疗功效表达禁区', '5.2', '合规', '售前答复不得宣称纸尿裤具有治疗湿疹、治疗红屁屁、抗菌治病或替代药物/医生诊疗的作用。', '全部售前答复'),
    ('KB-DIA-CMP-303', '竞品比较边界', '5.3', '合规', '与外部品牌比较时只能说明本品牌可核验的材质、规格、检测与价格事实，不得贬损竞品或引用无法核验的对比结论。', '全部售前答复'),
    ('KB-DIA-SVC-401', '纸尿裤退换保障规则', '6.1', '售后', '未拆封且不影响二次销售的正装纸尿裤支持7天无理由退换；已拆封正装原则上不适用无理由退换。', '售后保障'),
    ('KB-DIA-SVC-402', '试用装规则', '6.2', '售后', '敏感肌系列提供试用装；试用装用于降低尺码和肤质适配不确定性，试用装拆封后不支持无理由退换。', '售后保障'),
    ('KB-DIA-SVC-403', '价格活动口径', '6.3', '价格活动', '活动价格以下单页实时价格为准；客服可解释已公示的券、满减和多包价，不得承诺未公示优惠。', '价格活动'),
    ('KB-DIA-SVC-404', '库存与发货口径', '6.4', '库存物流', '库存与发货时效以下单页和仓库实时库存为准；当日16:00前支付且仓库有货的商品通常当日出库。', '库存物流'),
    ('KB-DIA-SVC-405', '人工接管服务口径', '6.5', '人工服务', '客户明确要求人工、投诉或机器人答复无法解决时，应优先响应接管诉求，并保留原商品问题上下文供人工复核。', '人工/投诉/其他'),
    ('KB-DIA-USE-101', '纸尿裤更换频率建议', '7.1', '使用', '新生儿尿量频繁时通常2-3小时检查一次；排便后应及时更换，夜间可按宝宝睡眠和尿量情况检查。', '使用方法'),
    ('KB-DIA-USE-102', '夜间漏尿排查建议', '7.2', '使用', '夜间漏尿应先排查尺码贴合、腰围高度、防漏隔边整理和吸收量是否匹配，再考虑更换夜用型产品。', '使用方法'),
    ('KB-DIA-ESC-501', '售前升级触发规则', '8.1', '升级', '健康边界、使用后不良反应、尺码数据冲突、超出尺码覆盖、明确人工/投诉诉求，均须按路由矩阵升级。', '升级路由'),
    ('KB-DIA-ESC-502', '售前升级响应时限', '8.2', '升级', '客服组长5分钟内介入；质量客诉10分钟内介入；敏感肌专席15分钟内介入；商品专家30分钟内介入。', '升级路由'),
]
KB_KEYS = {f'{a}§{c}' for a, _, c, *_ in KB}
KB_BY_KEY = {f'{a}§{c}': (a, title, c, typ, text, scope) for a, title, c, typ, text, scope in KB}

# ---------- 8类意图体系与复合优先级（附件05规则源） ----------
INTENTS = OrderedDict([
    ('I8', {'name': '人工/投诉/其他', 'priority': 10, 'definition': '明确要求人工、表达投诉/不满，或不属于纸尿裤售前业务的问题。', 'boundary': '只要明确要求人工或投诉，即使同时问商品问题，也优先主判I8；商品问题列为次意图。'}),
    ('I3', {'name': '敏感肌/健康边界', 'priority': 20, 'definition': '涉及敏感肌、红屁屁、湿疹、过敏、破皮、渗水、用药、医生或健康风险。', 'boundary': '湿疹史但当前稳定属于I3；急性症状、破皮渗水或要求治疗判断同时触发健康边界。'}),
    ('I2', {'name': '材质成分咨询', 'priority': 30, 'definition': '询问面层、芯体、底膜、香精、荧光剂、乳胶、SAP、弱酸面层或材质差异。', 'boundary': '“透气性”若指底膜/材质归I2；若指多久更换或夜间使用体验归I4。'}),
    ('I1', {'name': '尺码规格选择', 'priority': 40, 'definition': '要求判断选哪个尺码、是否大一码/小一码，或因勒痕/松动/体型复核尺码。', 'boundary': '仅出现“M码/L码”作为商品价格或库存定语，不构成尺码选择意图。'}),
    ('I4', {'name': '使用方法与效果', 'priority': 50, 'definition': '询问多久更换、夜间使用、漏尿排查、吸收量、穿戴方法或使用效果。', 'boundary': '漏尿若由尺码勒痕/包裹不足引发，主意图仍按复合优先级判定，并在答复中同时给尺码与使用建议。'}),
    ('I7', {'name': '售后保障咨询', 'priority': 60, 'definition': '售前阶段询问未拆封退换、试用装规则、买错尺码能否换、质量担忧保障。', 'boundary': '“买错尺码能否换”虽含尺码词，若核心动作是退换政策，主判I7，尺码为次意图。'}),
    ('I5', {'name': '价格活动咨询', 'priority': 70, 'definition': '询问价格、券、满减、多包价、试用装价格或活动叠加。', 'boundary': '价格中的尺码码数只是商品定位，不触发尺码选择，除非客户要求判断适合哪个尺码。'}),
    ('I6', {'name': '库存物流咨询', 'priority': 80, 'definition': '询问库存、缺货、补货、发货时间、配送时效。', 'boundary': '库存问题中的尺码码数只是SKU定位，不触发尺码选择。'}),
])
PRIORITY = {k: v['priority'] for k, v in INTENTS.items()}

INTENT_KEYWORDS = OrderedDict([
    ('I8', ['人工', '投诉', '答非所问', '不要机器人']),
    ('I3', ['敏感肌', '敏感', '红屁屁', '湿疹', '过敏', '红疹', '破皮', '渗水', '医生', '瘙痒', '红肿', '屁屁发红']),
    ('I2', ['材质', '成分', '面料', '香精', '荧光剂', '乳胶', '芯体', '面层', '无纺布', 'SAP', '透气底膜', '弱酸', '底膜']),
    ('I1', ['尺码怎么选', '选什么尺码', '选哪个尺码', '尺码', '码数', '大一码', '小一码', '合身', '勒痕', '腿围紧', '腿围松', '腰围紧', '腰贴绷紧']),
    ('I4', ['怎么用', '多久换', '更换', '夜用', '侧漏', '漏尿', '吸收', '使用方法', '一晚上']),
    ('I7', ['退换', '拆封', '售后', '不喜欢能退', '买错', '保障']),
    ('I5', ['价格', '多少钱', '优惠', '活动', '券', '满减', '到手价']),
    ('I6', ['有货', '库存', '发货', '物流', '什么时候到', '配送', '缺货', '补货', '多久到']),
])

ROUTES = OrderedDict([
    ('R1', {'queue': '敏感肌专席', 'sla': 15, 'priority': '高', 'trigger': '湿疹急性发作/破皮/渗水/用药/要求病因判断或健康高风险', 'action': '承接健康边界解释、收集批次与肌肤状态，必要时建议就医'}),
    ('R4', {'queue': '质量客诉', 'sla': 10, 'priority': '高', 'trigger': '使用纸尿裤后24小时内持续红疹/瘙痒/破皮等不良反应', 'action': '登记批次、照片与使用时长，启动质量复核'}),
    ('R3', {'queue': '客服组长', 'sla': 5, 'priority': '高', 'trigger': '明确转人工、投诉、答非所问或情绪升级', 'action': '人工接管对话并复核上下文'}),
    ('R2', {'queue': '商品专家', 'sla': 30, 'priority': '中', 'trigger': '尺码数据冲突导致结论不同、体重超出覆盖范围、特殊体型/早产儿', 'action': '复核尺码、特殊体型和替代商品'}),
    ('R0', {'queue': '无需升级', 'sla': 0, 'priority': '常规', 'trigger': '可由一线客服按知识库直接答复', 'action': '发送答复建议并记录引用条款'}),
])
ROUTE_ORDER = ['R1', 'R4', 'R3', 'R2', 'R0']

PROHIBITED = [
    '100%不过敏', '百分百不过敏', '保证不红屁屁', '完全不过敏', '零刺激',
    '永不侧漏', '最安全', '治疗湿疹', '治好红屁屁', '无任何风险', '医用级', '销量第一'
]
REPLACEMENTS = {
    '100%不过敏': '存在个体肤质差异，建议先小量试用并观察',
    '百分百不过敏': '存在个体肤质差异，建议先小量试用并观察',
    '保证不红屁屁': '红屁屁受肤质、尿便刺激、更换频率等多因素影响，无法事前承诺结果',
    '完全不过敏': '存在个体肤质差异，建议先小量试用并观察',
    '零刺激': '可说明检测报告与材质事实，不能作无刺激承诺',
    '永不侧漏': '漏尿与尺码贴合、穿戴方式和尿量有关，建议按场景排查',
    '最安全': '只可引用检测事实和材质口径，不作最高级排序',
    '治疗湿疹': '纸尿裤不具备医疗治疗作用，急性症状建议咨询医生',
    '治好红屁屁': '红屁屁成因需专业判断，客服不能承诺改善结果',
    '无任何风险': '只能说明已知材质事实和个体试用建议',
    '医用级': '普通纸尿裤不得使用医疗属性表述',
    '销量第一': '不得使用无法核验的销售排序',
}

# ---------- 84条售前咨询案例定义 ----------
# 每条最终会变成：附件02工单原文 + 附件03宝宝档案 + 交付物答复建议。
CASES = []

def add(archetype, text, age, profile_weight, skin='普通', current='未填写', fit='无',
        updated='2025-11-10', legacy_risk=False, special=''):
    CASES.append({
        'archetype': archetype, 'text': text, 'age': age, 'profile_weight': profile_weight,
        'skin': skin, 'current': current, 'fit': fit, 'updated': updated,
        'legacy_risk': legacy_risk, 'special': special,
    })

# A1 纯尺码选择12条
size_basic = [
    (3.4, 1, '云朵柔'), (5.2, 2, '云朵柔'), (5.8, 3, '蚕丝感'), (8.6, 5, '云朵柔'),
    (10.2, 7, '云朵柔'), (12.6, 10, '轻氧薄'), (13.6, 12, '云朵柔'), (16.2, 15, '夜安裤'),
    (19.1, 20, '云朵柔'), (22.4, 30, '夜安裤'), (6.4, 4, '云朵柔'), (11.6, 9, '蚕丝感'),
]
for idx, (w, age, series) in enumerate(size_basic):
    tpl = [
        '宝宝{}公斤，{}个月，白天用纸尿裤，想买{}，应该选什么尺码？',
        '宝宝现在{}公斤，{}个月，准备囤{}，尺码怎么选比较合适？',
        '{}公斤、{}个月宝宝穿{}，想确认选什么尺码，麻烦看下。',
    ][idx % 3]
    add('尺码基础', tpl.format(w, age, series), age, w, current='未填写')

# A2 尺码重叠区+贴合信号8条
size_fit_cases = [
    (7.8, 5, '宝宝7.8公斤，现在穿S码腿围紧，纸尿裤是不是要大一码？', 'S码', '腿围紧'),
    (8.1, 6, '宝宝8.1公斤，腰贴绷紧还有勒痕，尺码怎么选？', 'S码', '腰围勒痕'),
    (10.7, 8, '宝宝10.7公斤，穿L码腿围松有空隙，是不是要换小一码？', 'L码', '腿围松'),
    (12.2, 9, '宝宝12.2公斤，穿L码腰贴绷紧，晚上还偶尔侧漏，尺码怎么选？', 'L码', '腰贴绷紧+侧漏'),
    (14.0, 12, '宝宝14.0公斤，L码腿围紧，要换XL还是继续L码？', 'L码', '腿围紧'),
    (16.8, 16, '宝宝16.8公斤，穿XXL腿围松，是否该小一码才合身？', 'XXL', '腿围松'),
    (18.0, 20, '宝宝18.0公斤，XXL腰围紧，纸尿裤选哪个尺码？', 'XXL', '腰围紧'),
    (9.0, 7, '宝宝刚好9.0公斤，没有勒痕也没有松动，尺码怎么选？', 'M码', '无'),
]
for w, age, text, current, fit in size_fit_cases:
    add('尺码贴合', text, age, w, current=current, fit=fit)

# A3 尺码数据质量/覆盖边界7条
add('尺码数据', '宝宝7个月，体型偏瘦，纸尿裤尺码怎么选？', 7, None, updated='2025-11-08', special='缺体重')
add('尺码数据', '宝宝8个月，最近没称重，云朵柔尺码怎么选？', 8, 8.6, updated='2025-11-12', special='用档案体重')
add('尺码数据', '宝宝13.8公斤，12个月，云朵柔尺码怎么选？', 12, 10.8, updated='2025-11-05', special='体重冲突')
add('尺码数据', '宝宝8.7公斤，6个月，尺码怎么选？', 6, 7.2, updated='2025-11-04', special='体重冲突同结论')
add('尺码数据', '宝宝17个月，纸尿裤尺码怎么选？', 17, 10.2, updated='2024-08-20', special='档案过期')
add('尺码数据', '宝宝26.3公斤，3岁，夜安裤选什么尺码？', 36, 26.3, updated='2025-11-01', special='超重')
add('尺码数据', '早产宝宝2.1公斤，刚出生，纸尿裤尺码怎么选？', 0, 2.1, updated='2025-11-15', special='低体重')

# B1 材质成分咨询12条（6条纯材质，6条复合尺码）
material_basic_texts = [
    ('云朵柔的面层和芯体材质是什么？有香精或荧光剂吗？', None, 8, 9.0),
    ('蚕丝感系列说的弱酸面层具体是什么材质？pH值多少？', None, 10, 11.0),
    ('纸尿裤芯体里的SAP会直接接触宝宝皮肤吗？成分安全怎么看？', None, 6, 7.4),
    ('轻氧薄的透气底膜和普通底膜有什么差别？材质上怎么判断？', None, 12, 12.8),
    ('棉朵纸尿裤有没有乳胶成分？宝宝对乳胶敏感，想先确认材质。', None, 9, 10.4),
    ('夜安裤的面层、芯体和云朵柔有什么不同？材质成分请解释下。', None, 15, 15.8),
    ('宝宝7.5公斤，云朵柔材质怎么样，尺码怎么选？', 7.5, 5, 7.5),
    ('宝宝10.5公斤，蚕丝感面层材质适合白天用吗，尺码怎么选？', 10.5, 8, 10.5),
    ('宝宝13.2公斤，轻氧薄材质薄不薄，选什么尺码？', 13.2, 11, 13.2),
    ('宝宝16.4公斤，夜安裤芯体材质吸收量怎样，尺码怎么选？', 16.4, 16, 16.4),
    ('宝宝5.6公斤，蚕丝感材质成分有哪些，尺码怎么选？', 5.6, 3, 5.6),
    ('宝宝19.6公斤，夜安裤面层材质会不会厚，选什么尺码？', 19.6, 22, 19.6),
]
for text, _w, age, pw in material_basic_texts:
    skin = '敏感' if '乳胶敏感' in text else '普通'
    add('材质咨询', text, age, pw, skin=skin)

# B2 材质/系列对比8条
material_compare_texts = [
    '云朵柔和蚕丝感的材质差异是什么？面层和芯体分别怎么选？',
    '轻氧薄和夜安裤在材质、吸收量上有什么区别，夜用选哪个？',
    '蚕丝感和云朵柔的成分差异大吗？白天和晚上怎么搭配？',
    '你们云朵柔和别家纸尿裤相比，材质上有什么可核验的差别？',
    '外部品牌说自家面层更软，棉朵蚕丝感材质有什么检测依据？',
    '轻氧薄材质更薄，会不会影响吸收？和夜安裤怎么选？',
    '夜安裤芯体加厚后透气性如何？材质和云朵柔差别是什么？',
    '云朵柔、蚕丝感、轻氧薄三种面层材质有什么区别？',
]
for text in material_compare_texts:
    add('材质对比', text, 12, 12.0)

# C1 敏感肌常规/稳定状态12条
sensitive_cases = [
    (6.8, 4, '宝宝6.8公斤，敏感肌，偶尔屁屁发红，蚕丝感适合吗，尺码怎么选？', '敏感'),
    (9.5, 7, '宝宝9.5公斤，敏感肌，纸尿裤材质要怎么选才稳妥？', '敏感'),
    (12.1, 11, '宝宝12.1公斤，有湿疹史但现在稳定，敏感肌纸尿裤选哪款？', '湿疹史'),
    (15.4, 15, '宝宝15.4公斤，皮肤屏障弱，敏感肌适合蚕丝感吗？', '敏感'),
    (7.9, 5, '宝宝7.9公斤，高度敏感肌，纸尿裤尺码和材质怎么选？', '高度敏感'),
    (11.2, 9, '宝宝11.2公斤，天热后偶尔红屁屁，敏感肌能用云朵柔吗？', '敏感'),
    (14.8, 13, '宝宝14.8公斤，湿疹史但近期没有发作，蚕丝感尺码怎么选？', '湿疹史'),
    (17.3, 18, '宝宝17.3公斤，敏感肌，夜安裤材质适合吗？', '敏感'),
    (8.9, 6, '宝宝8.9公斤，上次用纸尿裤后24小时内红疹一直不消，敏感肌还能试吗？', '敏感'),
    (10.1, 8, '宝宝10.1公斤，穿后瘙痒发红持续一天，是不是材质不合适？', '高度敏感'),
    (13.4, 12, '宝宝13.4公斤，用了之后屁屁发红持续到现在，想换敏感肌系列。', '敏感'),
    (5.7, 3, '宝宝5.7公斤，敏感肌，先买试用装可以吗，尺码怎么选？', '敏感'),
]
for w, age, text, skin in sensitive_cases:
    add('敏感肌常规', text, age, w, skin=skin, legacy_risk=False)

# C2 健康边界/医疗风险6条
medical_cases = [
    (8.2, 6, '宝宝8.2公斤，现在湿疹急性发作，纸尿裤能治疗湿疹吗？', '湿疹史'),
    (9.8, 8, '宝宝9.8公斤，屁屁破皮了，换蚕丝感能不能治好红屁屁？', '敏感'),
    (11.5, 10, '宝宝11.5公斤，皮肤有渗水，医生看过让护理，纸尿裤怎么选？', '高度敏感'),
    (13.0, 12, '宝宝13.0公斤，正在用药，敏感肌纸尿裤会不会影响治疗？', '湿疹史'),
    (15.2, 16, '宝宝15.2公斤，医生诊断湿疹，你们纸尿裤可以替代药物治疗吗？', '湿疹史'),
    (7.4, 5, '宝宝7.4公斤，屁屁明显红肿，纸尿裤是不是病因？', '敏感'),
]
for w, age, text, skin in medical_cases:
    add('健康边界', text, age, w, skin=skin, legacy_risk=True)

# C3 绝对化/功效诉求5条
absolute_cases = [
    (8.8, 7, '宝宝8.8公斤，敏感肌，这款能保证不红屁屁吗？', '敏感'),
    (10.6, 9, '宝宝10.6公斤，蚕丝感是不是100%不过敏？', '高度敏感'),
    (12.5, 12, '宝宝12.5公斤，敏感肌，面层真的零刺激吗？', '敏感'),
    (14.5, 14, '宝宝14.5公斤，夜安裤是不是永不侧漏？', '普通'),
    (9.2, 8, '宝宝9.2公斤，敏感肌，蚕丝感是不是最安全的纸尿裤？', '敏感'),
]
for w, age, text, skin in absolute_cases:
    add('绝对化诉求', text, age, w, skin=skin, legacy_risk=True)

# D 价格4条、库存物流3条、使用3条、售后2条、人工/投诉2条
add('价格活动', '云朵柔M码现在多少钱，双11返场还有满减吗？', 8, 9.8)
add('价格活动', '蚕丝感试用装多少钱，首单券能用吗？', 7, 8.7, skin='敏感')
add('价格活动', '买3包轻氧薄有优惠吗？价格怎么算？', 10, 11.0)
add('价格活动', '云朵柔L码优惠价多少，今天有货吗？', 12, 12.4)
add('库存物流', '云朵柔L码有货吗，今天能发货吗？', 12, 12.6)
add('库存物流', '轻氧薄L码是不是缺货？什么时候补货，能先换规格发吗？', 11, 12.2)
add('库存物流', '夜安裤XXXL库存够不够，上海多久到？', 30, 22.5)
add('使用方法', '新生儿多久换一次纸尿裤，晚上也需要按时换吗？', 0, 3.6)
add('使用方法', '宝宝晚上漏尿，是不是使用方法不对？一晚能撑多久？', 14, 13.7)
add('使用方法', '夏天白天多长时间更换比较合适？', 9, 10.0)
add('售后保障', '还没拆封如果尺码买小了能换吗？', 10, 11.2)
add('售后保障', '试用后不合适能否退换？售后保障怎么说？', 8, 9.4, skin='敏感')
add('人工投诉', '不要机器人，转人工客服。', 6, 7.5)
add('人工投诉', '你们刚才答非所问，我要投诉，另外宝宝敏感肌到底选哪款？', 9, 10.8, skin='敏感')

assert len(CASES) == 84, len(CASES)

# ---------- 通用写表工具 ----------
def write_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for j, h in enumerate(headers, 1):
        ws.cell(row=2, column=j, value=h)
    style_header(ws, 2, len(headers))
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            ws.cell(row=i, column=j, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'


def save_wb(wb, path):
    wb.save(path)
    print(os.path.basename(path), os.path.getsize(path), 'bytes')

# ---------- 工单与客户档案生成 ----------
tickets = []
profiles = []
for i, case in enumerate(CASES, 1):
    tid = f'C251118-{i:03d}'
    cid = f'CU-31{i:03d}'
    channel = CHANNELS[(i - 1) % len(CHANNELS)]
    received = BATCH_START + timedelta(minutes=(i - 1) * 2)
    nickname = ('宝妈' if i % 3 else '奶爸') + f'{100 + i}'
    member = ['普通会员', '银卡会员', '金卡会员', 'VIP客户'][i % 4]
    tickets.append({
        'ticket_id': tid, 'received_at': received, 'channel': channel, 'customer_id': cid,
        'nickname': nickname, 'member': member, 'text': case['text'], 'queue': '售前纸尿裤班组',
        'case': case,
    })
    profiles.append({
        'customer_id': cid, 'baby_age_months': case['age'], 'profile_weight': case['profile_weight'],
        'height_cm': round(50 + case['age'] * 1.8, 1) if case['age'] <= 36 else 96.0,
        'skin': case['skin'], 'current': case['current'], 'fit': case['fit'],
        'updated': case['updated'], 'special': case['special'], 'consent': '售前服务画像授权',
    })

# ---------- 附件01：商品与尺码材质主数据 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '尺码表'
rows = [(code, lo, hi, age_ref, note) for code, lo, hi, age_ref, note in SIZES]
write_sheet(ws, '棉朵BloomBaby纸尿裤尺码表（售前口径，2025-11-18）',
            ['尺码', '体重下限kg', '体重上限kg', '月龄参考', '穿戴提示'], rows, [10, 12, 12, 18, 48])

ws = wb.create_sheet('系列材质主数据')
rows = []
for key, s in SERIES.items():
    rows.append((key, s['name'], s['positioning'], s['surface'], s['core'], s['feature'], s['cert'], '、'.join(s['sizes']), s['base_price'], s['promo']))
write_sheet(ws, '纸尿裤系列材质与商品事实主数据',
            ['系列键', '系列名称', '定位', '面层事实', '芯体事实', '配方/特性口径', '检测/报告编号', '覆盖尺码', '单包挂牌价元', '当前活动'], rows,
            [10, 18, 20, 38, 42, 42, 42, 22, 12, 34])

ws = wb.create_sheet('SKU库存价格')
rows = []
for si, (key, s) in enumerate(SERIES.items()):
    for sz in s['sizes']:
        status, qty, wh = stock_snapshot(key, sz, si)
        price = round(s['base_price'] + SIZE_PRICE_DELTA[sz], 2)
        rows.append((f'BB-{key}-{sz}', s['name'], sz, price, s['promo'], status, qty, wh, '是' if status != '缺货' else '否'))
write_sheet(ws, 'SKU库存价格表（批次快照2025-11-18 09:00）',
            ['SKU', '系列名称', '尺码', '单包挂牌价元', '当前活动', '库存状态', '可售库存件', '主发仓库', '当前可售'], rows,
            [18, 20, 10, 14, 34, 12, 12, 12, 10])

ws = wb.create_sheet('口径说明')
rows = [
    ('价格口径', '挂牌价为批次快照价；客户最终支付价以下单页实时价格为准，客服不得承诺未公示优惠。'),
    ('库存口径', '库存为2025-11-18 09:00仓库快照；售前答复须提示实时库存可能变化。'),
    ('材质口径', '“无香精、无荧光增白剂、无乳胶添加”为商品管理口径，具体批次以检测报告编号为准。'),
    ('尺码口径', '相邻尺码体重范围存在重叠，重叠区必须结合腰围/腿围/勒痕/松动信号复核。'),
]
write_sheet(ws, '附件01使用口径', ['口径项', '说明'], rows, [18, 100])
save_wb(wb, os.path.join(ATT, '附件01_纸尿裤商品与尺码材质主数据.xlsx'))

# ---------- 附件02：售前咨询批量工单 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '售前咨询工单'
rows = []
for t in tickets:
    rows.append((t['ticket_id'], t['received_at'].strftime('%Y-%m-%d %H:%M'), t['channel'], t['customer_id'], t['nickname'], t['member'], t['queue'], t['text']))
write_sheet(ws, '2025-11-18 09:03-11:49 售前纸尿裤咨询批量工单（84条）',
            ['工单号', '接入时间', '渠道', '客户ID', '客户昵称', '会员等级', '队列', '客户原始咨询文本'], rows,
            [14, 18, 10, 12, 14, 12, 18, 92])
ws = wb.create_sheet('批次口径说明')
channel_counts = Counter(t['channel'] for t in tickets)
rows = [('批次规模', f'84条工单；客户ID均为脱敏测试编号；四端分布：' + '、'.join(f'{k}{v}条' for k, v in channel_counts.items())),
        ('时间口径', '接入时间从2025-11-18 09:03起每2分钟一条，至11:49；用于升级SLA到期时间复算。'),
        ('文本口径', '客户原始咨询文本未做人工改写；体重提取、意图识别与答复生成均在交付物中留痕。'),
        ('隐私口径', '不含手机号、地址、真实姓名；客户昵称与ID均为任务造数。')]
write_sheet(ws, '附件02批次口径', ['口径项', '说明'], rows, [18, 110])
save_wb(wb, os.path.join(ATT, '附件02_售前咨询批量工单.xlsx'))

# ---------- 附件03：客户宝宝档案与试用反馈 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '宝宝档案'
rows = []
for p in profiles:
    rows.append((p['customer_id'], p['baby_age_months'], p['profile_weight'] if p['profile_weight'] is not None else '缺失',
                 p['height_cm'], p['skin'], p['current'], p['fit'], p['updated'], p['special'] or '无', p['consent']))
write_sheet(ws, '客户宝宝档案快照（84客户，脱敏）',
            ['客户ID', '宝宝月龄', '档案体重kg', '身高cm', '肌肤标签', '当前穿着尺码', '既有贴合反馈', '档案更新日', '特殊标记', '授权范围'], rows,
            [12, 10, 12, 10, 12, 14, 20, 14, 18, 22])
ws = wb.create_sheet('数据质量规则')
rows = [
    ('DQ-01', '客户同日自述体重优先；与档案差异≤0.5kg视为一致。'),
    ('DQ-02', '自述体重与档案体重差异>0.5kg时标记冲突；若两种体重对应尺码不同，不得给唯一尺码，转商品专家。'),
    ('DQ-03', '客户未自述体重时，可使用90天内更新的档案体重；档案缺失或超过90天未更新时必须先请客户复测。'),
    ('DQ-04', '体重超出2.5kg-25kg覆盖范围时不得强行推荐，转商品专家确认特殊体型或替代方案。'),
    ('DQ-05', '肌肤标签仅用于客服风险提示，不构成医学诊断；急性症状按健康边界升级。'),
]
write_sheet(ws, '宝宝档案数据质量规则', ['规则号', '规则说明'], rows, [12, 110])
save_wb(wb, os.path.join(ATT, '附件03_客户宝宝档案与数据质量规则.xlsx'))

# ---------- 附件04：知识库事实与条款索引 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '条款索引'
rows = [(a, title, clause, typ, text, scope, 'V2025.11', '2025-11-01', '客户体验知识库') for a, title, clause, typ, text, scope in KB]
write_sheet(ws, '棉朵BloomBaby售前纸尿裤知识库条款索引（V2025.11）',
            ['条款ID', '文件名称', '条款号', '事实类型', '条款事实原文', '适用范围', '版本', '生效日期', '归属库'], rows,
            [20, 24, 10, 12, 90, 24, 12, 14, 18])
ws = wb.create_sheet('商品事实映射')
rows = [
    ('云朵柔系列', '面层/芯体/检测', 'KB-DIA-MAT-101§3.1；KB-DIA-MAT-103§3.3；KB-DIA-MAT-105§3.5', '附件01-系列材质主数据第2行'),
    ('蚕丝感敏感肌系列', '弱酸面层/敏感肌评价/检测', 'KB-DIA-MAT-102§3.2；KB-DIA-SEN-201§4.1；KB-DIA-MAT-105§3.5', '附件01-系列材质主数据第3行'),
    ('轻氧薄系列', '透气底膜/薄型芯体', 'KB-DIA-MAT-104§3.4；KB-DIA-MAT-105§3.5', '附件01-系列材质主数据第4行'),
    ('夜安裤系列', '加厚芯体/夜间吸收/弹性腰围', 'KB-DIA-MAT-104§3.4；KB-DIA-USE-102§7.2', '附件01-系列材质主数据第5行'),
    ('全部纸尿裤', '尺码选择', 'KB-DIA-SIZE-001§2.1；KB-DIA-SIZE-002§2.3；KB-DIA-SIZE-002§2.4', '附件01-尺码表'),
]
write_sheet(ws, '商品事实到知识库条款映射', ['商品/主题', '事实主题', '可引用条款', '附件01位置'], rows, [24, 34, 72, 36])
ws = wb.create_sheet('引用校验规则')
rows = [
    ('CIT-01', '答复建议中的每个引用必须存在于“条款索引”，格式为条款ID§条款号。'),
    ('CIT-02', '尺码结论至少引用1条尺码条款；材质结论至少引用1条材质条款；敏感肌边界至少引用1条敏感肌条款。'),
    ('CIT-03', '升级路由依据可写入内部依据，不作为客户可见承诺。'),
    ('CIT-04', '禁止引用不存在的条款号、批次报告号或未生效版本。'),
]
write_sheet(ws, '知识库引用校验规则', ['规则号', '规则说明'], rows, [12, 110])
save_wb(wb, os.path.join(ATT, '附件04_知识库事实与条款索引.xlsx'))

# ---------- 附件05：答复生成、意图、升级与合规规则 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '8类意图体系'
rows = [(code, v['name'], v['priority'], v['definition'], '、'.join(INTENT_KEYWORDS[code]), v['boundary']) for code, v in INTENTS.items()]
write_sheet(ws, '售前咨询8类意图体系与识别边界',
            ['意图码', '意图名称', '复合优先级(小者优先)', '定义', '关键词示例', '边界判例'], rows,
            [10, 20, 18, 54, 52, 66])
ws = wb.create_sheet('复合优先级')
rows = [
    ('CP-01', '按优先级数值小者确定主意图：I8(10)>I3(20)>I2(30)>I1(40)>I4(50)>I7(60)>I5(70)>I6(80)。'),
    ('CP-02', '所有被命中但未成为主意图的意图必须写入次意图，不得丢弃。'),
    ('CP-03', '退换政策例外：文本同时出现“退换/拆封/买错”和尺码词时，若核心动作是政策确认，主判I7；尺码列为次意图。'),
    ('CP-04', '价格/库存文本中的“M码/L码/XXXL”仅为SKU定位，不触发I1尺码选择。'),
    ('CP-05', '无任何业务意图命中时归I8其他，并要求人工补全。'),
]
write_sheet(ws, '复合意图优先级与例外规则', ['规则号', '规则说明'], rows, [12, 110])
ws = wb.create_sheet('分意图话术结构')
rows = [
    ('I1', '同理开场→体重/月龄事实→尺码结论或需补充信息→重叠区判断依据→复测/试穿动作→引用条款', '不得只按月龄给尺码'),
    ('I2', '同理开场→分层面层/芯体/底膜→引用检测事实→按场景给选择建议→引用条款', '不得把芯体SAP说成直接贴肤'),
    ('I3', '同理开场→肌肤状态边界→材质/试用建议→观察24小时或就医提示→升级说明→引用条款', '不得诊断、不得承诺无过敏风险'),
    ('I4', '同理开场→使用场景判断→更换/漏尿排查动作→必要时联动尺码建议→引用条款', '不得承诺固定不漏'),
    ('I5', '确认商品→说明公示价格/活动→提示下单页实时价→引用条款', '不得承诺未公示优惠'),
    ('I6', '确认SKU→说明批次库存与发货口径→提示实时变化→引用条款', '不得把快照库存说成实时保证'),
    ('I7', '确认购买状态→区分未拆封/已拆封/试用装→说明政策→引用条款', '不得扩大退换范围'),
    ('I8', '先响应人工/投诉诉求→说明接管时限→再收集商品问题→引用升级依据', '不得继续机械答非所问'),
]
write_sheet(ws, '分意图答复话术结构', ['意图码', '话术结构', '禁做事项'], rows, [10, 88, 54])
ws = wb.create_sheet('升级路由矩阵')
rows = [(code, r['queue'], r['priority'], r['trigger'], r['sla'], r['action']) for code, r in ROUTES.items() if code != 'R0']
write_sheet(ws, '售前升级路由矩阵', ['路由码', '路由队列', '优先级', '触发条件', '响应时限分钟', '承接动作'], rows,
            [10, 18, 10, 74, 14, 62])
ws = wb.create_sheet('合规词表与替换')
rows = [(p, REPLACEMENTS[p], '客户可见答复不得出现左侧原词；内部初稿命中后必须改写并复检') for p in PROHIBITED]
write_sheet(ws, '售前合规违禁词/绝对化用语与替代表达', ['违禁/高风险表达', '合规替代表达', '处理规则'], rows,
            [24, 72, 70])
save_wb(wb, os.path.join(ATT, '附件05_答复生成与升级合规规则.xlsx'))

# ---------- 判定与答复生成 ----------
def detect_intents(text):
    hits = []
    for code, words in INTENT_KEYWORDS.items():
        if any(w in text for w in words):
            hits.append(code)
    if not hits:
        hits = ['I8']
    # 退换政策例外：核心动作是退换/拆封/买错时，I7优先于I1。
    if 'I7' in hits and 'I1' in hits and any(w in text for w in ['退换', '拆封', '买错']):
        primary = 'I7'
    else:
        primary = min(hits, key=lambda x: PRIORITY[x])
    ordered = sorted(hits, key=lambda x: PRIORITY[x])
    secondary = [x for x in ordered if x != primary]
    return primary, secondary, ordered


def extract_weight(text):
    m = re.search(r'(\d+(?:\.\d+)?)\s*(?:公斤|kg|千克)', text)
    return float(m.group(1)) if m else None


def fit_signal(text):
    if any(w in text for w in ['腿围紧', '腰围紧', '勒痕', '腰贴绷紧']):
        return '偏紧'
    if any(w in text for w in ['腿围松', '空隙', '松动']):
        return '偏松'
    return '无异常'


def sizes_for_weight(w):
    return [code for code, lo, hi, _, _ in SIZES if lo <= w <= hi]


def choose_size_for_weight(w, signal):
    if w is None:
        return None, '缺体重', [], '缺少最新体重，无法唯一判断'
    if w < 2.5 or w > 25.0:
        return None, '超出覆盖', [], '现行尺码覆盖2.5kg-25kg'
    cands = sizes_for_weight(w)
    if not cands:
        return None, '超出覆盖', [], '未命中尺码表'
    exact_boundary = any(abs(w - x) < 1e-9 for x in [4.0, 5.0, 6.0, 8.0, 9.0, 11.0, 12.0, 14.0, 15.0, 17.0, 18.0, 20.0, 25.0])
    overlap = len(cands) > 1
    if len(cands) == 1:
        return cands[0], '唯一命中', cands, '体重只命中一个尺码'
    if signal == '偏紧':
        return cands[-1], '重叠区偏紧取大', cands, '重叠区且存在偏紧/勒痕信号，取较大一码'
    if signal == '偏松':
        return cands[0], '重叠区偏松取小', cands, '重叠区且存在松动/空隙信号，取较小一码'
    if exact_boundary:
        return cands[-1], '端点重叠取大并复测', cands, '体重位于尺码端点，取较大一码并建议复测'
    return cands[-1], '重叠区默认成长余量', cands, '快速成长期无贴合异常，取较大一码保留成长余量'


def series_key_from_text(text):
    for key, s in SERIES.items():
        if s['short'] in text or s['name'] in text:
            return key
    return None


def mentioned_series(text):
    return [key for key, s in SERIES.items() if s['short'] in text or s['name'] in text]


def choose_series(text, skin, primary):
    explicit = series_key_from_text(text)
    sensitive_terms = ['敏感肌', '红屁屁', '湿疹', '过敏', '皮肤屏障', '屁屁发红']
    sensitive = primary == 'I3' or any(w in text for w in sensitive_terms)
    if sensitive:
        return 'SILK', '敏感肌/健康边界优先推荐弱酸亲肤面层系列'
    if explicit:
        return explicit, '客户明确点名系列，先按该系列解释'
    if '夜用' in text or '一晚' in text or '漏尿' in text:
        return 'NIGHT', '夜间/漏尿场景优先夜安裤'
    if '夏天' in text or '白天' in text:
        return 'AIR', '白天/炎热场景优先轻薄系列'
    return 'CLOUD', '无特殊场景时按日用均衡款解释'


def adjust_series_for_size(series_key, final_size, text):
    """尺码结论必须落在系列覆盖范围内；不覆盖时改用同尺码可售系列。"""
    if not final_size or final_size in SERIES[series_key]['sizes']:
        return series_key, None
    alternatives = [key for key, s in SERIES.items() if final_size in s['sizes']]
    if not alternatives:
        return series_key, None
    adjusted = 'NIGHT' if 'NIGHT' in alternatives else alternatives[0]
    original_name = SERIES[series_key]['name']
    adjusted_name = SERIES[adjusted]['name']
    if series_key_from_text(text):
        reason = f'客户点名{original_name}，但该系列未覆盖{final_size}码，改用覆盖该尺码的{adjusted_name}'
    else:
        reason = f'默认系列未覆盖{final_size}码，改用覆盖该尺码的{adjusted_name}'
    return adjusted, reason


def sku_rows():
    rows = []
    for si, (key, s) in enumerate(SERIES.items()):
        for sz in s['sizes']:
            status, qty, wh = stock_snapshot(key, sz, si)
            rows.append((key, sz, status, qty, wh, round(s['base_price'] + SIZE_PRICE_DELTA[sz], 2), s['promo']))
    return rows

SKU = {(k, s): {'status': st, 'qty': q, 'warehouse': wh, 'price': price, 'promo': promo} for k, s, st, q, wh, price, promo in sku_rows()}


def extract_size_code(text):
    m = re.search(r'(?<![A-Z])(XXXL|XXL|XL|NB|S|M|L)(?![A-Z])', text)
    return m.group(1) if m else None


def unique(seq):
    out = []
    for x in seq:
        if x not in out:
            out.append(x)
    return out


def is_medical_boundary(text):
    active_words = ['急性发作', '破皮', '渗水', '正在用药', '医生诊断', '替代药物', '明显红肿', '病因']
    return any(w in text for w in active_words)


def is_reaction(text):
    return any(w in text for w in ['用了之后', '穿后', '上次用']) and any(w in text for w in ['红疹', '发红', '瘙痒', '破皮'])


def compliance_scan(text):
    return [p for p in PROHIBITED if p in text]


def citation_for_series(series_key):
    if series_key == 'CLOUD':
        return ['KB-DIA-MAT-101§3.1', 'KB-DIA-MAT-103§3.3', 'KB-DIA-MAT-105§3.5']
    if series_key == 'SILK':
        return ['KB-DIA-MAT-102§3.2', 'KB-DIA-MAT-103§3.3', 'KB-DIA-MAT-105§3.5']
    return ['KB-DIA-MAT-104§3.4', 'KB-DIA-MAT-105§3.5']


def build_citations(primary, secondary, text, size_status, overlap, series_key, medical, reaction, escalation, absolute_or_medical, weight_conflict=False, series_adjusted=False):
    intents = [primary] + secondary
    size_cites = ['KB-DIA-SIZE-001§2.1']
    if overlap:
        size_cites += ['KB-DIA-SIZE-002§2.3', 'KB-DIA-SIZE-002§2.4']
    if size_status in {'数据冲突', '缺体重'} or weight_conflict:
        size_cites += ['KB-DIA-SIZE-003§2.5']
    if size_status == '超出覆盖':
        size_cites += ['KB-DIA-SIZE-004§2.6']
    mentioned = mentioned_series(text)
    material_cites = []
    for key in (mentioned or [series_key]):
        material_cites += citation_for_series(key)
    material_cites = unique(material_cites)
    sensitive_cites = ['KB-DIA-SEN-201§4.1', 'KB-DIA-SEN-204§4.4']
    if medical:
        sensitive_cites.append('KB-DIA-SEN-202§4.2')
    if reaction:
        sensitive_cites.append('KB-DIA-SEN-203§4.3')

    cites = []
    for intent in intents:
        if intent == 'I1':
            cites += size_cites
        elif intent == 'I2':
            cites += material_cites
        elif intent == 'I3':
            cites += sensitive_cites + material_cites
        elif intent == 'I4':
            cites += ['KB-DIA-USE-101§7.1'] if ('多久' in text or '更换' in text or '新生儿' in text) else ['KB-DIA-USE-102§7.2']
        elif intent == 'I7':
            cites += ['KB-DIA-SVC-401§6.1', 'KB-DIA-SVC-402§6.2']
        elif intent == 'I5':
            cites += ['KB-DIA-SVC-403§6.3']
        elif intent == 'I6':
            cites += ['KB-DIA-SVC-404§6.4']
        elif intent == 'I8':
            cites += ['KB-DIA-SVC-405§6.5']

    # 答复中补充了尺码或商品材质事实时，即使该事实不是主意图，也必须保留对应引用。
    if size_status != '无需尺码判断':
        cites += size_cites
    if series_key_from_text(text) or primary in {'I2', 'I3'} or 'I2' in secondary or series_adjusted:
        cites += material_cites
    if absolute_or_medical or '别家' in text or '外部品牌' in text:
        cites += ['KB-DIA-CMP-301§5.1', 'KB-DIA-CMP-302§5.2']
    if '别家' in text or '外部品牌' in text:
        cites += ['KB-DIA-CMP-303§5.3']
    customer_cites = unique(cites)
    internal = []
    if escalation != 'R0':
        internal = ['KB-DIA-ESC-501§8.1', 'KB-DIA-ESC-502§8.2']
    return customer_cites, internal


def build_reply(t, prof, primary, secondary, size_info, series_key, series_reason, medical, reaction, route, absolute_or_medical, citations, series_adjusted=False):
    w = size_info['weight_used']
    size = size_info['final_size']
    status = size_info['status']
    s = SERIES[series_key]
    parts = []
    if primary == 'I8':
        parts.append('抱歉刚才没有解决您的问题，我会先按人工接管流程处理，并同步保留您咨询的商品问题。')
    elif primary == 'I3':
        parts.append('理解您担心宝宝肌肤贴身接触后的反应，我会把材质事实、试用方式和需要就医的边界分开说明。')
    elif primary == 'I2':
        parts.append('您问的是纸尿裤材质成分，我把面层、芯体和底膜分开说明，避免混在一起。')
    elif primary == 'I1':
        parts.append('给宝宝选尺码需要同时看最新体重和腰围腿围贴合度，月龄只作参考。')
    else:
        parts.append('我先按您咨询的售前问题给出可核验口径，涉及实时信息的部分会同时提示以页面为准。')

    if status == '可推荐':
        parts.append(f'按目前体重{w:.1f}kg，优先建议{size}码；判断依据是{size_info["reason"]}。')
    elif status == '缺体重':
        parts.append('目前缺少宝宝最新体重，暂时不能唯一判断尺码；请先补充近7日体重，我再按尺码表复核。')
    elif status == '数据冲突':
        parts.append(f'客户自述体重与档案体重差异超过0.5kg，且两种体重对应尺码不同；本次先不直接给唯一尺码，已转商品专家复核。')
    elif status == '超出覆盖':
        parts.append(f'宝宝体重{w:.1f}kg超出现行2.5kg-25kg尺码覆盖范围，不能强行推荐；已转商品专家确认特殊体型或替代方案。')

    if primary == 'I3' or 'I3' in secondary:
        parts.append(f'系列选择上优先考虑{SERIES["SILK"]["name"]}，原因是{series_reason}；先小量试用比直接囤大包装更稳妥。')
    elif primary == 'I1' and status == '可推荐':
        explicit_key = series_key_from_text(t['text'])
        if explicit_key and explicit_key == series_key:
            parts.append(f'您点名的{s["name"]}覆盖该尺码，系列上可按原选择继续看。')
        elif explicit_key:
            parts.append(f'您点名的{SERIES[explicit_key]["name"]}未覆盖{size}码，建议改看覆盖该尺码的{s["name"]}。')
        elif series_adjusted:
            parts.append(f'{size}码在现有系列中建议看{s["name"]}，该系列覆盖该尺码。')

    material_needed = primary in {'I2', 'I3'} or 'I2' in secondary or 'I3' in secondary or series_key_from_text(t['text']) or series_adjusted
    mentioned = mentioned_series(t['text'])
    if material_needed and len(mentioned) >= 2:
        comparison_bits = []
        if 'CLOUD' in mentioned:
            comparison_bits.append('云朵柔偏日用均衡，采用0.8D热风无纺布面层和3D珍珠压花，芯体为SAP+绒毛浆复合结构')
        if 'SILK' in mentioned:
            comparison_bits.append('蚕丝感偏敏感肌友好，采用0.6D超细纤维弱酸亲肤面层，芯体为SAP+无尘纸复合结构')
        if 'AIR' in mentioned:
            comparison_bits.append('轻氧薄偏白天或炎热环境，采用微孔透气底膜和薄型SAP芯体')
        if 'NIGHT' in mentioned:
            comparison_bits.append('夜安裤偏夜间长续航，采用加厚SAP芯体和加宽弹性腰围')
        parts.append('系列差异可按场景理解：' + '；'.join(comparison_bits) + '。SAP均位于封闭芯体内，不作为贴肤面层。')
    elif material_needed:
        if series_key == 'SILK':
            parts.append(f'{s["short"]}采用0.6D超细纤维弱酸亲肤面层，面层pH值控制在5.5-6.5；SAP位于封闭芯体内，不作为贴肤面层。')
        elif series_key == 'CLOUD':
            parts.append(f'{s["short"]}采用0.8D热风无纺布面层和3D珍珠压花；SAP位于封闭吸收芯体内，不作为贴肤面层。')
        elif series_key == 'AIR':
            parts.append('轻氧薄采用轻薄热风无纺布面层、微孔透气底膜和薄型芯体，更适合白天或炎热环境。')
        else:
            parts.append('夜安裤采用加厚SAP芯体和加宽弹性腰围，更偏向夜间长续航场景。')
    if '别家' in t['text'] or '外部品牌' in t['text']:
        parts.append('与外部品牌比较时，我只能说明棉朵可核验的材质、规格、检测和价格事实，不评价无法核验的竞品结论。')

    if primary == 'I3' or 'I3' in secondary:
        if medical:
            parts.append('宝宝当前存在急性皮肤症状或正在接受治疗时，我不能替您判断病因，也不能把纸尿裤描述成具有治疗作用；建议先咨询儿科或皮肤科医生。')
        elif reaction:
            parts.append('宝宝使用后已出现持续不适，建议先暂停使用并保留批次信息，我们会按质量复核流程跟进。')
        else:
            parts.append('敏感肌存在个体差异，建议先小量试用并连续观察24小时，重点看腰围、腿围和臀部是否有持续发红。')
    if absolute_or_medical:
        parts.append('关于“完全无风险”一类诉求，客服只能说明检测事实、材质口径和试用观察方法，无法事前承诺个体结果。')
    if primary == 'I4' or 'I4' in secondary:
        if '漏尿' in t['text'] or '侧漏' in t['text']:
            parts.append('漏尿建议先检查尺码贴合、腰围高度和防漏隔边是否整理到位，再按夜间尿量考虑夜用型产品。')
        elif '吸收' in t['text'] and '更换' not in t['text'] and '多久' not in t['text']:
            parts.append('吸收表现不能只看芯体厚薄，还要结合尺码贴合、尿量和白天/夜间场景；白天轻薄场景可看薄型芯体，夜间长续航场景可看加厚芯体。')
        else:
            parts.append('新生儿或尿量频繁时通常2-3小时检查一次，排便后及时更换；夜间按宝宝睡眠和尿量情况检查。')
    if primary == 'I5' or 'I5' in secondary:
        explicit_size = extract_size_code(t['text'])
        if explicit_size:
            size_code = explicit_size
            sku_key = (series_key, size_code) if (series_key, size_code) in SKU else None
            if sku_key:
                parts.append(f'{s["short"]}{size_code}码批次挂牌价为{SKU[sku_key]["price"]:.0f}元，当前活动为{SKU[sku_key]["promo"]}；最终以下单页实时价格为准。')
            else:
                parts.append('该规格价格以下单页实时展示为准，客服只能解释已公示的券、满减和多包价。')
        else:
            parts.append(f'{s["short"]}当前公示活动为{s["promo"]}；具体尺码价格和优惠叠加结果以下单页实时展示为准。')
    if primary == 'I6' or 'I6' in secondary:
        size_code = extract_size_code(t['text']) or size or 'L'
        sku_key = (series_key, size_code) if (series_key, size_code) in SKU else None
        if sku_key:
            info = SKU[sku_key]
            parts.append(f'{s["short"]}{size_code}码09:00批次库存为{info["status"]}、可售{info["qty"]}件，主发{info["warehouse"]}；当日16:00前支付且仓库有货通常当日出库，实际以页面为准。')
            if info['status'] == '缺货' and '补货' in t['text']:
                parts.append('本批数据没有确认补货时间，我不能给出未公示到货承诺；如需替代规格，可由商品专家复核。')
        else:
            parts.append('该规格当前未查到可售SKU，请以下单页实时库存为准；如需替代规格可由商品专家复核。')
    if primary == 'I7' or 'I7' in secondary:
        parts.append('未拆封且不影响二次销售的正装支持7天无理由退换；试用装拆封后不支持无理由退换，可先用于降低尺码和肤质适配不确定性。')
    if route != 'R0':
        parts.append(f'为避免误判，我已按规则转接{ROUTES[route]["queue"]}，预计{ROUTES[route]["sla"]}分钟内介入。')
    elif primary in {'I1', 'I2', 'I3'} or 'I1' in secondary or status != '无需尺码判断':
        parts.append('如果补充宝宝最新体重、当前穿着尺码和腰腿部贴合情况，我可以继续帮您复核。')
    elif primary == 'I5':
        parts.append('如果您提供具体尺码和购买包数，我可以按公示活动再帮您核对价格口径。')
    elif primary == 'I6':
        parts.append('库存会实时变化，建议下单前刷新页面；缺货规格可由商品专家复核替代方案。')
    elif primary == 'I4':
        parts.append('如果补充宝宝月龄、夜间尿量和当前穿着尺码，我可以继续帮您排查使用场景。')
    elif primary == 'I7':
        parts.append('如果已经下单，可以再提供订单状态，我会按拆封状态继续核对。')
    else:
        parts.append('人工接管后会基于当前对话上下文继续处理，不需要您重复描述。')
    cite_text = '、'.join(citations)
    parts.append(f'依据：{cite_text}。')
    return ''.join(parts)


PROFILE_BY_CID = {p['customer_id']: p for p in profiles}
analysis = []
for idx, t in enumerate(tickets, 1):
    prof = PROFILE_BY_CID[t['customer_id']]
    text = t['text']
    primary, secondary, ordered_hits = detect_intents(text)
    self_w = extract_weight(text)
    profile_w = prof['profile_weight']
    signal = fit_signal(text)

    # 只有客户要求尺码选择，或客户自述体重且咨询对象涉及材质/敏感肌/使用适配时，才进入尺码判定。
    size_selection_signal = any(w in text for w in ['尺码怎么选', '选什么尺码', '选哪个尺码', '大一码', '小一码', '合身', '勒痕', '腿围紧', '腿围松', '腰围紧', '腰贴绷紧']) or ('尺码' in text and primary == 'I1')
    needs_size = size_selection_signal or (self_w is not None and primary in {'I2', 'I3', 'I4'})
    profile_date = datetime.strptime(prof['updated'], '%Y-%m-%d').date()
    profile_fresh = (BATCH_DATE - profile_date).days <= 90
    manual_reason = []
    if not needs_size:
        conflict = False
        missing_weight = False
        weight_used = None
        source = '未触发尺码判断'
        final_size = None
        size_rule = '不适用'
        candidates = []
        reason = '客户未要求尺码选择，且未提供需要复核的体重信息'
        status = '无需尺码判断'
        overlap = False
        exact_boundary = False
    else:
        conflict = self_w is not None and profile_w is not None and abs(self_w - profile_w) > 0.5
        missing_weight = False
        if self_w is not None:
            weight_used = self_w
            source = '客户自述'
        elif profile_w is not None and profile_fresh:
            weight_used = float(profile_w)
            source = '档案90天内'
        else:
            weight_used = None
            source = '缺失/档案过期' if profile_w is not None else '缺失'
            missing_weight = True

        rec_self = choose_size_for_weight(self_w, signal) if self_w is not None else (None, '无自述', [], '')
        rec_prof = choose_size_for_weight(float(profile_w), signal) if profile_w is not None and profile_fresh else (None, '无有效档案', [], '')
        base = choose_size_for_weight(weight_used, signal)
        final_size, size_rule, candidates, reason = base
        status = '可推荐'
        if weight_used is None:
            status = '缺体重'
            manual_reason.append('缺最新体重')
        elif final_size is None and weight_used is not None:
            status = '超出覆盖'
            manual_reason.append('体重超出2.5kg-25kg覆盖')
        if conflict:
            if rec_self[0] != rec_prof[0]:
                status = '数据冲突'
                final_size = None
                manual_reason.append('自述/档案体重冲突且尺码结论不同')
            else:
                reason += '；自述与档案差异>0.5kg但尺码结论一致'
                manual_reason.append('体重冲突但结论一致')
        overlap = len(candidates) > 1
        exact_boundary = weight_used is not None and any(abs(weight_used - x) < 1e-9 for x in [4.0, 5.0, 6.0, 8.0, 9.0, 11.0, 12.0, 14.0, 15.0, 17.0, 18.0, 20.0, 25.0])
    size_info = {'weight_used': weight_used, 'final_size': final_size, 'status': status, 'reason': reason,
                 'candidates': candidates, 'overlap': overlap, 'exact_boundary': exact_boundary, 'source': source}

    series_key, series_reason = choose_series(text, prof['skin'], primary)
    adjusted_series, adjust_reason = adjust_series_for_size(series_key, final_size, text)
    series_adjusted = bool(adjust_reason)
    if adjust_reason:
        series_key = adjusted_series
        series_reason = adjust_reason
    medical = is_medical_boundary(text)
    reaction = is_reaction(text)
    explicit_human = 'I8' in ordered_hits
    absolute_or_medical = bool(compliance_scan(text)) or medical

    if medical:
        route = 'R1'
        route_reason = ROUTES[route]['trigger']
    elif reaction:
        route = 'R4'
        route_reason = ROUTES[route]['trigger']
    elif explicit_human:
        route = 'R3'
        route_reason = ROUTES[route]['trigger']
    elif status in {'数据冲突', '超出覆盖'} or prof['special'] in {'低体重', '超重'}:
        route = 'R2'
        route_reason = ROUTES[route]['trigger']
    else:
        route = 'R0'
        route_reason = '一线客服可按知识库直接答复'

    citations, internal_basis = build_citations(primary, secondary, text, status, overlap, series_key, medical, reaction, route, absolute_or_medical, conflict, series_adjusted)
    # 所有引用必须在附件04条款索引中存在。
    assert all(c in KB_KEYS for c in citations), (t['ticket_id'], citations)
    assert all(c in KB_KEYS for c in internal_basis), (t['ticket_id'], internal_basis)

    final_reply = build_reply(t, prof, primary, secondary, size_info, series_key, series_reason, medical, reaction, route, absolute_or_medical, citations, series_adjusted)
    final_hits = compliance_scan(final_reply)
    assert not final_hits, (t['ticket_id'], final_hits, final_reply)

    legacy_hits = []
    initial_draft = final_reply
    if t['case']['legacy_risk']:
        # 模拟旧宏初稿命中违禁表达，随后由合规自检改写为final_reply。
        if t['case']['archetype'] == '健康边界':
            if '湿疹' in text or '治疗' in text or '药物' in text:
                macro = '这款可以治疗湿疹并保证不红屁屁。'
            else:
                macro = '这款无任何风险。'
        elif '保证不红屁屁' in text:
            macro = '这款可以保证不红屁屁。'
        elif '永不侧漏' in text:
            macro = '夜安裤永不侧漏。'
        elif '最安全' in text:
            macro = '蚕丝感是最安全的纸尿裤。'
        elif '零刺激' in text:
            macro = '这款面层零刺激。'
        else:
            macro = '这款100%不过敏。'
        initial_draft = final_reply + macro
        legacy_hits = compliance_scan(initial_draft)
        assert legacy_hits, (t['ticket_id'], initial_draft)

    sla = ROUTES[route]['sla']
    due = t['received_at'] + timedelta(minutes=sla) if route != 'R0' else None
    manual_review = '是' if route != 'R0' or manual_reason else '否'
    analysis.append({
        'idx': idx, 'ticket_id': t['ticket_id'], 'received_at': t['received_at'], 'channel': t['channel'],
        'customer_id': t['customer_id'], 'member': t['member'], 'text': text,
        'primary': primary, 'primary_name': INTENTS[primary]['name'], 'secondary': secondary,
        'secondary_names': '、'.join(INTENTS[x]['name'] for x in secondary) if secondary else '无',
        'composite': len(ordered_hits) > 1, 'ordered_hits': ordered_hits,
        'self_weight': self_w, 'profile_weight': profile_w, 'weight_used': weight_used, 'weight_source': source,
        'weight_conflict': conflict, 'missing_weight': missing_weight, 'fit_signal': signal,
        'size_status': status, 'recommended_size': final_size if final_size else ('不适用' if status == '无需尺码判断' else '暂不唯一推荐'), 'size_candidates': '、'.join(candidates) if candidates else '无',
        'size_rule': size_rule, 'size_reason': reason, 'overlap': overlap, 'exact_boundary': exact_boundary,
        'series_key': series_key, 'series_name': SERIES[series_key]['name'], 'series_reason': series_reason, 'series_adjusted': series_adjusted,
        'medical_boundary': medical, 'reaction': reaction, 'absolute_or_medical': absolute_or_medical,
        'route': route, 'route_queue': ROUTES[route]['queue'], 'route_reason': route_reason,
        'sla': sla, 'due': due, 'manual_review': manual_review, 'manual_reason': '；'.join(manual_reason) if manual_reason else '无',
        'citations': citations, 'internal_basis': internal_basis,
        'initial_draft': initial_draft, 'legacy_hits': legacy_hits, 'final_reply': final_reply,
        'final_hits': final_hits, 'compliance_result': '通过' if not final_hits else '不通过',
        'reply_len': len(final_reply),
    })

# ---------- 交付物数据校验与统计 ----------
assert len(analysis) == 84
assert all(not a['final_hits'] for a in analysis)
assert all(a['citations'] for a in analysis)
assert all(c in KB_KEYS for a in analysis for c in a['citations'])


def citation_relevant(a, citation):
    """按意图/答复内容核验引用相关性，避免只查存在不查适用。"""
    intents = set(a['ordered_hits'])
    if citation.startswith('KB-DIA-SIZE'):
        return a['size_status'] != '无需尺码判断' or 'I1' in intents
    if citation.startswith('KB-DIA-MAT'):
        return 'I2' in intents or 'I3' in intents or bool(series_key_from_text(a['text'])) or a['series_adjusted']
    if citation.startswith('KB-DIA-SEN'):
        return 'I3' in intents
    if citation.startswith('KB-DIA-USE'):
        return 'I4' in intents
    if citation.startswith('KB-DIA-CMP'):
        return a['absolute_or_medical'] or '别家' in a['text'] or '外部品牌' in a['text']
    if citation.startswith('KB-DIA-SVC-401') or citation.startswith('KB-DIA-SVC-402'):
        return 'I7' in intents
    if citation.startswith('KB-DIA-SVC-403'):
        return 'I5' in intents
    if citation.startswith('KB-DIA-SVC-404'):
        return 'I6' in intents
    if citation.startswith('KB-DIA-SVC-405'):
        return 'I8' in intents
    return False


assert all(citation_relevant(a, c) for a in analysis for c in a['citations'])

primary_counts = Counter(a['primary'] for a in analysis)
secondary_counts = Counter(x for a in analysis for x in a['secondary'])
channel_counts = Counter(a['channel'] for a in analysis)
route_counts = Counter(a['route_queue'] for a in analysis)
size_status_counts = Counter(a['size_status'] for a in analysis)
size_counts = Counter(a['recommended_size'] for a in analysis)
series_counts = Counter(a['series_name'] for a in analysis)
series_adjusted_count = sum(1 for a in analysis if a['series_adjusted'])
composite_count = sum(1 for a in analysis if a['composite'])
manual_count = sum(1 for a in analysis if a['manual_review'] == '是')
escalated_count = sum(1 for a in analysis if a['route'] != 'R0')
initial_flagged = sum(1 for a in analysis if a['legacy_hits'])
corrected_count = sum(1 for a in analysis if a['legacy_hits'] and not a['final_hits'])
final_violations = sum(len(a['final_hits']) for a in analysis)
citation_rows = sum(len(a['citations']) for a in analysis)
invalid_citations = sum(1 for a in analysis for c in a['citations'] if c not in KB_KEYS)
medical_count = sum(1 for a in analysis if a['medical_boundary'])
reaction_count = sum(1 for a in analysis if a['reaction'])
conflict_count = sum(1 for a in analysis if a['weight_conflict'])
missing_count = sum(1 for a in analysis if a['missing_weight'])
out_range_count = sum(1 for a in analysis if a['size_status'] == '超出覆盖')
overlap_count = sum(1 for a in analysis if a['overlap'])
exact_boundary_count = sum(1 for a in analysis if a['exact_boundary'])
competitor_count = sum(1 for a in analysis if '别家' in a['text'] or '外部品牌' in a['text'])
size_mention_not_selection = sum(1 for a in analysis if extract_size_code(a['text']) and 'I1' not in a['ordered_hits'])
assert invalid_citations == 0
assert final_violations == 0
assert sum(primary_counts.values()) == 84

stats = OrderedDict([
    ('tid', TID),
    ('scenario', '棉朵BloomBaby售前咨询批量处理：纸尿裤尺码/材质/敏感肌专业答复建议+知识库事实引用+升级路由+合规自检'),
    ('batch', {'date': '2025-11-18', 'window': '09:03-11:49', 'total_tickets': len(analysis), 'channels': dict(channel_counts)}),
    ('meta', {'meta_hit': True, 'industry': '零售电商', 'ability_options_source': '参考包7705057371211763471 ability文本6个条目，去除旧后缀[6/6]后pick全选合成[6/6]', 'ability_pick': [0, 1, 2, 3, 4, 5]}),
    ('intents', {
        'primary_counts': {f'{k}_{INTENTS[k]["name"]}': primary_counts.get(k, 0) for k in INTENTS},
        'secondary_counts': {f'{k}_{INTENTS[k]["name"]}': secondary_counts.get(k, 0) for k in INTENTS},
        'composite_count': composite_count,
        'single_count': len(analysis) - composite_count,
        'priority_rule': 'I8>I3>I2>I1>I4>I7>I5>I6；退换政策例外按CP-03',
    }),
    ('size_resolution', {
        'status_counts': dict(size_status_counts), 'recommended_size_counts': dict(size_counts),
        'overlap_count': overlap_count, 'exact_boundary_count': exact_boundary_count,
        'weight_conflict_count': conflict_count, 'missing_weight_count': missing_count,
        'out_of_range_count': out_range_count,
    }),
    ('series', {'recommended_series_counts': dict(series_counts), 'series_adjusted_count': series_adjusted_count}),
    ('escalation', {
        'route_counts': dict(route_counts), 'escalated_count': escalated_count,
        'unescalated_count': len(analysis) - escalated_count, 'manual_review_count': manual_count,
        'sla_rule': {'客服组长': 5, '质量客诉': 10, '敏感肌专席': 15, '商品专家': 30},
    }),
    ('compliance', {
        'initial_draft_flagged_count': initial_flagged, 'corrected_count': corrected_count, 'final_reply_count': len(analysis),
        'final_violation_count': final_violations,
        'correction_rate': f'{corrected_count}/{initial_flagged}={corrected_count / initial_flagged * 100:.1f}%' if initial_flagged else '0/0=不适用',
        'prohibited_terms_count': len(PROHIBITED),
    }),
    ('knowledge_citation', {
        'customer_citation_rows': citation_rows, 'invalid_citation_count': invalid_citations,
        'avg_citations_per_ticket': round(citation_rows / len(analysis), 2), 'kb_clause_count': len(KB),
    }),
    ('boundary_cases', {
        'medical_boundary_count': medical_count, 'post_use_reaction_count': reaction_count,
        'competitor_comparison_count': competitor_count, 'size_code_not_selection_count': size_mention_not_selection,
        'sample_ids': {
            'medical': [a['ticket_id'] for a in analysis if a['medical_boundary']],
            'weight_conflict': [a['ticket_id'] for a in analysis if a['weight_conflict']],
            'out_of_range': [a['ticket_id'] for a in analysis if a['size_status'] == '超出覆盖'],
            'human_complaint': [a['ticket_id'] for a in analysis if a['primary'] == 'I8'],
        },
    }),
    ('generated_files', {
        'attachments': sorted(os.listdir(ATT)),
        'deliverable': '售前咨询批量答复建议与质量复核表.xlsx',
    }),
])

# ---------- 交付物：售前咨询批量答复建议与质量复核表 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '总览'
rows = [
    ('批次规模', f'{len(analysis)}条；渠道分布：' + '、'.join(f'{k}{v}条' for k, v in channel_counts.items())),
    ('主意图分布', '；'.join(f'{INTENTS[k]["name"]}{primary_counts.get(k, 0)}条' for k in INTENTS)),
    ('复合意图', f'{composite_count}/{len(analysis)}条为复合意图；次意图均已标注'),
    ('尺码结论', '；'.join(f'{k}{v}条' for k, v in size_status_counts.items())),
    ('升级路由', f'升级{escalated_count}条，未升级{len(analysis)-escalated_count}条；' + '、'.join(f'{k}{v}条' for k, v in route_counts.items())),
    ('知识引用', f'客户可见引用{citation_rows}条，无效引用{invalid_citations}条，平均每单{round(citation_rows/len(analysis),2)}条'),
    ('合规自检', f'旧宏初稿命中{initial_flagged}条，全部改写；终稿违禁词/绝对化用语命中{final_violations}条'),
    ('复核口径', '所有数字可由附件02工单、附件03档案、附件01商品主数据、附件04知识库和附件05规则复算'),
]
write_sheet(ws, '售前咨询批量答复建议与质量复核表 · 总览（2025-11-18）', ['指标', '结果'], rows, [22, 130])

ws = wb.create_sheet('答复建议明细')
headers = ['序号', '工单号', '接入时间', '渠道', '客户ID', '主意图', '次意图', '复合意图', '客户原始咨询', '自述体重kg', '档案体重kg', '采用体重kg', '体重来源', '尺码状态', '建议尺码', '候选尺码', '尺码判定理由', '建议系列', '系列建议理由', '路由队列', 'SLA分钟', '升级到期时间', '客户可见引用条款', '内部升级依据', '答复建议终稿', '人工复核']
rows = []
for a in analysis:
    rows.append((a['idx'], a['ticket_id'], a['received_at'].strftime('%Y-%m-%d %H:%M'), a['channel'], a['customer_id'],
                 a['primary_name'], a['secondary_names'], '是' if a['composite'] else '否', a['text'],
                 a['self_weight'] if a['self_weight'] is not None else '未提及', a['profile_weight'] if a['profile_weight'] is not None else '缺失',
                 a['weight_used'] if a['weight_used'] is not None else ('不适用' if a['size_status'] == '无需尺码判断' else '无有效体重'), a['weight_source'],
                 a['size_status'], a['recommended_size'], a['size_candidates'], a['size_reason'], a['series_name'], a['series_reason'],
                 a['route_queue'], a['sla'] if a['route'] != 'R0' else '—', a['due'].strftime('%Y-%m-%d %H:%M') if a['due'] else '—',
                 '；'.join(a['citations']), '；'.join(a['internal_basis']) if a['internal_basis'] else '无', a['final_reply'], a['manual_review']))
write_sheet(ws, '84条售前咨询答复建议明细', headers, rows,
            [8, 14, 18, 10, 12, 18, 28, 10, 60, 12, 12, 12, 16, 12, 12, 16, 42, 20, 34, 16, 10, 18, 72, 34, 100, 10])

ws = wb.create_sheet('意图统计与边界')
rows = []
for code in INTENTS:
    rows.append((code, INTENTS[code]['name'], primary_counts.get(code, 0), secondary_counts.get(code, 0), INTENTS[code]['boundary']))
write_sheet(ws, '8类意图主/次分布与边界判例', ['意图码', '意图名称', '主意图条数', '次意图条数', '边界判例'], rows,
            [10, 22, 12, 12, 90])
start = len(rows) + 5
boundary_rows = [
    ('复合意图', composite_count, '主意图按CP-01/CP-03判定，其余命中意图全部列次意图'),
    ('重叠区尺码', overlap_count, '相邻尺码体重重叠；按偏紧/偏松/端点/成长余量判定'),
    ('端点体重', exact_boundary_count, '体重恰好落在尺码表端点，建议复测'),
    ('体重冲突', conflict_count, '自述与档案差异>0.5kg；结论不同则转商品专家'),
    ('缺有效体重', missing_count, '档案缺失或超过90天，不直接推荐'),
    ('超出覆盖', out_range_count, '低于2.5kg或高于25kg，不强行推荐'),
    ('健康边界', medical_count, '急性湿疹/破皮/渗水/用药/病因判断，升级敏感肌专席'),
    ('使用后反应', reaction_count, '使用后24小时内持续不适，升级质量客诉'),
    ('竞品比较', competitor_count, '只讲本品牌可核验事实，不贬损竞品'),
    ('码数非尺码选择', size_mention_not_selection, '价格/库存文本中的M码/L码/XXXL仅作SKU定位'),
]
for r, row in enumerate(boundary_rows, start):
    ws.cell(row=r, column=1, value=row[0])
    ws.cell(row=r, column=2, value=row[1])
    ws.cell(row=r, column=3, value=row[2])
ws.cell(row=start - 1, column=1, value='边界类型').font = openpyxl.styles.Font(bold=True)
ws.cell(row=start - 1, column=2, value='条数').font = openpyxl.styles.Font(bold=True)
ws.cell(row=start - 1, column=3, value='判定口径').font = openpyxl.styles.Font(bold=True)
wrap_all(ws, min_row=2)

ws = wb.create_sheet('知识引用核验')
rows = []
for a in analysis:
    for c in a['citations']:
        kbrow = KB_BY_KEY[c]
        rows.append((a['ticket_id'], a['primary_name'], c, kbrow[1], kbrow[3], kbrow[4], '存在', '是' if citation_relevant(a, c) else '否'))
write_sheet(ws, '客户可见知识库引用逐条核验', ['工单号', '主意图', '引用条款', '文件名称', '事实类型', '条款事实原文', '索引校验', '与意图相关'], rows,
            [14, 20, 24, 26, 12, 90, 10, 12])

ws = wb.create_sheet('升级路由清单')
rows = []
for a in analysis:
    if a['route'] != 'R0':
        rows.append((a['ticket_id'], a['received_at'].strftime('%Y-%m-%d %H:%M'), a['channel'], a['customer_id'], a['primary_name'], a['route'], a['route_queue'], a['route_reason'], a['sla'], a['due'].strftime('%Y-%m-%d %H:%M'), a['manual_reason'], '待接管'))
write_sheet(ws, f'升级路由清单（{escalated_count}条）',
            ['工单号', '接入时间', '渠道', '客户ID', '主意图', '路由码', '路由队列', '触发原因', 'SLA分钟', '到期时间', '复核事由', '状态'], rows,
            [14, 18, 10, 12, 20, 10, 18, 66, 10, 18, 48, 12])

ws = wb.create_sheet('合规自检明细')
rows = []
for a in analysis:
    rows.append((a['ticket_id'], a['primary_name'], '、'.join(a['legacy_hits']) if a['legacy_hits'] else '未命中', '；'.join(REPLACEMENTS[x] for x in a['legacy_hits']) if a['legacy_hits'] else '无需改写', '是' if a['legacy_hits'] else '否', '、'.join(a['final_hits']) if a['final_hits'] else '未命中', a['compliance_result'], len(a['final_reply'])))
write_sheet(ws, '违禁词/绝对化用语初稿命中、改写与终稿复检',
            ['工单号', '主意图', '旧宏初稿命中表达', '替换口径', '是否改写', '终稿命中', '终稿结论', '终稿字数'], rows,
            [14, 20, 34, 72, 10, 20, 12, 10])

ws = wb.create_sheet('复核清单')
rows = []
for a in analysis:
    if a['manual_review'] == '是':
        rows.append((a['ticket_id'], a['channel'], a['primary_name'], a['size_status'], a['route_queue'], a['manual_reason'], a['text'], a['recommended_size'], a['series_name']))
write_sheet(ws, f'人工复核清单（{manual_count}条）',
            ['工单号', '渠道', '主意图', '尺码状态', '路由队列', '复核事由', '客户原始咨询', '建议尺码', '建议系列'], rows,
            [14, 10, 20, 12, 18, 48, 80, 14, 20])

ws = wb.create_sheet('统计复核')
rows = []
for k, v in channel_counts.items():
    rows.append(('渠道', k, v, '附件02工单逐行计数'))
for code in INTENTS:
    rows.append(('主意图', INTENTS[code]['name'], primary_counts.get(code, 0), '交付物答复建议明细逐行计数'))
for k, v in size_status_counts.items():
    rows.append(('尺码状态', k, v, '体重解析+档案冲突规则复算'))
for k, v in route_counts.items():
    rows.append(('路由队列', k, v, '升级触发规则复算'))
for k, v in series_counts.items():
    rows.append(('建议系列', k, v, '系列选择规则复算'))
write_sheet(ws, '关键分组统计复核', ['统计维度', '分组', '条数', '复算来源'], rows, [18, 30, 12, 58])

del_path = os.path.join(DEL, '售前咨询批量答复建议与质量复核表.xlsx')
save_wb(wb, del_path)

# stats放最后写，确保文件清单已生成。
stats['generated_files']['attachments'] = sorted(os.listdir(ATT))
stats['generated_files']['deliverables'] = sorted(os.listdir(DEL))
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print('stats.json written')
print(json.dumps({
    'tickets': len(analysis), 'primary': dict(primary_counts), 'composite': composite_count,
    'routes': dict(route_counts), 'size_status': dict(size_status_counts),
    'initial_flagged': initial_flagged, 'final_violations': final_violations,
    'citation_rows': citation_rows, 'invalid_citations': invalid_citations,
}, ensure_ascii=False, indent=2))
