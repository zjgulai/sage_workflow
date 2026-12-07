#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037473922682687 采集商品基础属性（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby新品建档，按类目差异化模板（必填/条件必填）采集24个新品SKU，
# 并按EV-01~08核验证据链存在性、有效性、范围、值一致性与影像完整性。
import json
import os
import sys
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

BASE_DATE = date(2026, 3, 2)
WAVES = {
    'W1': {'freeze': date(2026, 3, 6), 'launch': date(2026, 3, 16)},
    'W2': {'freeze': date(2026, 3, 13), 'launch': date(2026, 3, 23)},
    'W3': {'freeze': date(2026, 3, 20), 'launch': date(2026, 3, 30)},
}
for w in WAVES.values():
    w['evidence_valid_until'] = w['launch'] + timedelta(days=90)

ATTR_LABELS = {
    'item_name': '商品名称', 'sku': 'SKU编码', 'cat1': '一级类目', 'cat2': '二级类目',
    'brand': '品牌', 'model': '规格型号', 'origin': '产地', 'spec': '规格参数',
    'age': '适用月龄', 'cert_no': '认证编号', 'manual_ver': '说明书版本',
    'absorbency': '单片吸收量', 'core_material': '芯体材质', 'skin_test_no': '皮肤刺激报告编号',
    'hypoallergenic_report_no': '低敏测试报告编号',
    'food_contact_material': '食品接触材质', 'bpa_free': '是否BPA-free', 'food_contact_report_no': '食品接触检测报告编号',
    'rated_voltage': '额定电压', 'electrical_cert_no': '电气安全证书编号', 'thermal_shock_report_no': '耐热冲击报告编号',
    'ingredient_list': '成分表', 'cosmetic_filing_no': '化妆品备案编号', 'production_license_no': '生产许可证编号',
    'spf_test_report_no': 'SPF检测报告编号', 'origin_cert_no': '原产地证明编号', 'chinese_label_ver': '中文标签版本',
    'toy_material': '玩具主材质', 'small_parts': '是否含小零件', 'toy_test_report_no': '玩具检测报告编号',
    'small_parts_cylinder_report_no': '小零件筒测试报告编号', 'magnetic_flux_report_no': '磁通量测试报告编号',
    'fiber_composition': '纤维成分', 'safety_class': '纺织品安全类别', 'textile_test_report_no': '纺织品检测报告编号',
    'gots_cert_no': 'GOTS证书编号', 'cord_safety_report_no': '绳带安全报告编号',
    'device_type': '器械类型', 'accuracy': '测量精度', 'calibration_report_no': '校准报告编号',
    'device_registration_no': '医疗器械注册证编号', 'clinical_eval_no': '临床评价资料编号',
    'battery_type': '电池类型', 'battery_safety_report_no': '电池安全报告编号', 'radio_cert_no': '无线电证书编号',
}
CONTROL_LABELS = {
    'supplier': '供应商', 'wave': '计划波次', 'channels': '目标渠道', 'claim': '商品宣称',
    'power_source': '供电方式', 'imported': '是否跨境', 'age_min_month': '起始月龄(月)',
    'material_type': '材料类别', 'magnetic': '是否含磁体', 'medical_device': '是否医疗器械', 'connectivity': '连接方式',
}
BASE_REQ = ['item_name', 'sku', 'cat1', 'cat2', 'brand', 'model', 'origin', 'spec', 'age', 'cert_no', 'manual_ver']
CAT_REQ = {
    '消耗品': ['absorbency', 'core_material', 'skin_test_no'],
    '喂养': ['food_contact_material', 'bpa_free', 'food_contact_report_no'],
    '洗护': ['ingredient_list', 'cosmetic_filing_no', 'production_license_no'],
    '玩具': ['toy_material', 'small_parts', 'toy_test_report_no'],
    '服饰': ['fiber_composition', 'safety_class', 'textile_test_report_no'],
    '健康': ['device_type', 'accuracy', 'calibration_report_no'],
}
CONDS = {
    '消耗品': [
        ('hypoallergenic_report_no', '宣称含“敏感肌/低敏”', lambda r: '敏感肌' in r['claim'] or '低敏' in r['claim']),
    ],
    '喂养': [
        ('rated_voltage', '供电方式≠无', lambda r: r['power_source'] != '无'),
        ('electrical_cert_no', '供电方式≠无', lambda r: r['power_source'] != '无'),
        ('thermal_shock_report_no', '材料类别=玻璃', lambda r: r['material_type'] == '玻璃'),
    ],
    '洗护': [
        ('spf_test_report_no', '宣称含SPF/防晒', lambda r: 'SPF' in r['claim'] or '防晒' in r['claim']),
        ('origin_cert_no', '是否跨境=Y', lambda r: r['imported'] == 'Y'),
        ('chinese_label_ver', '是否跨境=Y', lambda r: r['imported'] == 'Y'),
    ],
    '玩具': [
        ('small_parts_cylinder_report_no', '起始月龄<36个月', lambda r: int(r['age_min_month']) < 36),
        ('magnetic_flux_report_no', '是否含磁体=Y', lambda r: r['magnetic'] == 'Y'),
    ],
    '服饰': [
        ('gots_cert_no', '宣称含“有机”', lambda r: '有机' in r['claim']),
        ('cord_safety_report_no', '起始月龄<36个月', lambda r: int(r['age_min_month']) < 36),
    ],
    '健康': [
        ('device_registration_no', '是否医疗器械=Y', lambda r: r['medical_device'] == 'Y'),
        ('clinical_eval_no', '是否医疗器械=Y', lambda r: r['medical_device'] == 'Y'),
        ('battery_type', '供电方式含电池', lambda r: '电池' in r['power_source']),
        ('battery_safety_report_no', '供电方式含电池', lambda r: '电池' in r['power_source']),
        ('radio_cert_no', '连接方式含蓝牙', lambda r: '蓝牙' in r['connectivity']),
    ],
}
NO_EVIDENCE = {'item_name', 'sku', 'cat1', 'cat2', 'brand'}
COND_DOC_ATTRS = {a for rules in CONDS.values() for a, _, _ in rules if a.endswith('_no')}
REGULATORY_ATTRS = {'cert_no'} | {a for a in ATTR_LABELS if a.endswith('_no')}


def active_template(row):
    out = [(a, '必填', '—') for a in BASE_REQ]
    out += [(a, '必填', '—') for a in CAT_REQ[row['cat1']]]
    for attr, desc, fn in CONDS[row['cat1']]:
        if fn(row):
            out.append((attr, '条件必填', desc))
    return out


def doc_group(attr):
    if attr == 'origin':
        return 'ORIGIN'
    if attr == 'cert_no':
        return 'CERT'
    if attr in COND_DOC_ATTRS:
        return 'COND'
    if attr.endswith('_no'):
        return 'TEST'
    return 'SPEC'


DOC_TYPE = {
    'SPEC': '产品规格书与说明书',
    'CERT': '产品认证证书',
    'TEST': '类目检测报告/备案',
    'ORIGIN': '产地与采购证明',
    'COND': '条件触发专项证据',
}
DOC_EXPIRY = {
    'SPEC': date(2027, 12, 31), 'CERT': date(2027, 6, 30), 'TEST': date(2027, 3, 31),
    'ORIGIN': date(2026, 12, 31), 'COND': date(2027, 6, 30),
}


def mk(sku, name, cat, sub, supplier, wave, model, spec, age, cert, **kw):
    row = {
        'item_name': name, 'sku': sku, 'cat1': cat, 'cat2': sub, 'supplier': supplier, 'wave': wave,
        'channels': 'Amazon US;Amazon EU;Shopify', 'brand': '棉朵BloomBaby', 'model': model,
        'origin': '中国', 'spec': spec, 'age': age, 'cert_no': cert, 'manual_ver': f'MB-{sku}-V1.0',
        'claim': '', 'power_source': '无', 'imported': 'N', 'age_min_month': 0,
        'material_type': '', 'magnetic': 'N', 'medical_device': 'N', 'connectivity': '无',
    }
    tag = sku.replace('-', '')
    if cat == '消耗品':
        row.update(absorbency='320ml', core_material='SAP复合芯体', skin_test_no=f'SKIN-{tag}-01')
    elif cat == '喂养':
        row.update(food_contact_material='PPSU', bpa_free='Y', food_contact_report_no=f'FCR-{tag}-01', material_type='PPSU')
    elif cat == '洗护':
        row.update(ingredient_list='水、甘油、角鲨烷、泛醇', cosmetic_filing_no=f'粤G妆网备字2026{tag[-4:]}',
                   production_license_no='粤妆20260018')
    elif cat == '玩具':
        row.update(toy_material='木质', small_parts='N', toy_test_report_no=f'TOY-{tag}-01')
    elif cat == '服饰':
        row.update(fiber_composition='棉95% 氨纶5%', safety_class='GB31701 A类', textile_test_report_no=f'TEX-{tag}-01',
                   cord_safety_report_no=f'CORD-{tag}-01')
    elif cat == '健康':
        row.update(device_type='家用监测器械', accuracy='±0.2℃', calibration_report_no=f'CAL-{tag}-01',
                   power_source='锂电池', medical_device='Y')
    row.update(kw)
    return row


SKU_ROWS = [
    mk('NB-D028', '柔薄纸尿裤NB28片', '消耗品', '纸尿裤', '泉州芯柔卫生用品有限公司', 'W1', 'NB28', '28片/包，吸收量320ml', '0-6月', 'CPC-2026-1101'),
    mk('NB-M052', '夜用纸尿裤M52片', '消耗品', '纸尿裤', '泉州芯柔卫生用品有限公司', 'W1', 'M52', '52片/包，吸收量450ml', '6-12月', 'CPC-2026-1102', age_min_month=6, skin_test_no=''),
    mk('FW-080P', '珍珠纹婴儿湿巾80抽', '消耗品', '湿巾', '宁波柔护纸业股份有限公司', 'W1', 'FW80P', '80抽/包', '0-24月', 'CPC-2026-1201', absorbency='含液量≥3.5倍', core_material='水刺无纺布'),
    mk('FW-120S', '敏感肌婴儿湿巾120抽', '消耗品', '湿巾', '宁波柔护纸业股份有限公司', 'W2', 'FW120S', '120抽/包', '0-24月', 'CPC-2026-1202', absorbency='含液量≥3.5倍', core_material='水刺无纺布', claim='敏感肌适用 低敏', hypoallergenic_report_no=''),
    mk('BF-G180', '玻璃奶瓶180ml', '喂养', '奶瓶', '苏州安哺母婴用品有限公司', 'W1', 'G180', '180ml', '0-6月', 'CPC-2026-2101', food_contact_material='玻璃', material_type='玻璃', thermal_shock_report_no='THS-BFG180-01'),
    mk('BF-P240', 'PPSU奶瓶240ml', '喂养', '奶瓶', '苏州安哺母婴用品有限公司', 'W2', 'P240', '240ml', '0-24月', 'CPC-2025-2099'),
    mk('SC-T300', '保温学饮杯300ml', '喂养', '学饮杯', '东莞贝饮科技有限公司', 'W2', 'T300', '300ml', '6-12月', 'CPC-2026-2201', food_contact_material='PP', material_type='PP', age_min_month=6),
    mk('FM-E150', '蒸煮搅拌辅食机1.5L', '喂养', '辅食电器', '佛山小厨电器有限公司', 'W3', 'FM150', '1.5L，220V', '6-12月', 'CPC-2026-2301', power_source='交流电', rated_voltage='220V', electrical_cert_no='', age_min_month=6),
    mk('WS-L200', '婴儿润肤乳200ml', '洗护', '护肤', '广州植护化妆品有限公司', 'W1', 'L200', '200ml', '全年龄', 'CPC-2026-3101', production_license_no=''),
    mk('WS-B500', '二合一洗发沐浴露500ml', '洗护', '洗护', '广州植护化妆品有限公司', 'W2', 'B500', '500ml', '全年龄', 'CPC-2026-3102'),
    mk('SS-S50', '婴儿防晒霜SPF50 50ml', '洗护', '护肤', '上海澄光化妆品有限公司', 'W2', 'S50', '50ml', '全年龄', 'CPC-2026-3201', claim='SPF50 防晒', spf_test_report_no=''),
    mk('WS-I300', '进口护臀膏300g', '洗护', '护臀', '上海澄光化妆品有限公司', 'W3', 'I300', '300g', '全年龄', 'CPC-2026-3202', imported='Y', origin='法国', origin_cert_no='FR-ORG-2026-118', chinese_label_ver=''),
    mk('TY-B108', '木质积木108粒', '玩具', '益智玩具', '云和启智玩具有限公司', 'W1', 'B108', '108粒', '12-24月', 'CPC-2026-4101', age_min_month=12, small_parts_cylinder_report_no='SPC-TYB108-01'),
    mk('TY-M060', '磁力片60片', '玩具', '益智玩具', '云和启智玩具有限公司', 'W2', 'M060', '60片', '24-36月', 'CPC-2026-4102', age_min_month=24, magnetic='Y', magnetic_flux_report_no='', small_parts_cylinder_report_no='SPC-TYM060-01'),
    mk('TY-T012', '硅胶牙胶12件套', '玩具', '牙胶', '深圳咬合科技有限公司', 'W3', 'T012', '12件套', '0-6月', 'CPC-2026-4201', toy_material='硅胶', small_parts_cylinder_report_no='SPC-TYT012-01'),
    mk('TY-R018', '布书套装3本', '玩具', '布书', '深圳咬合科技有限公司', 'W3', 'R018', '3本套', '0-24月', 'CPC-2026-4202', toy_material='棉', small_parts_cylinder_report_no='SPC-TYR018-01'),
    mk('CL-R066', '有机棉连体衣66码', '服饰', '连体衣', '湖州织里童装有限公司', 'W1', 'R066', '66码', '0-6月', 'CPC-2026-5101', claim='有机棉', gots_cert_no='', cord_safety_report_no='CORD-CLR066-01'),
    mk('CL-H002', '婴儿纯棉帽子2件装', '服饰', '帽子', '湖州织里童装有限公司', 'W2', 'H002', '均码2件装', '全年龄', 'CPC-2026-5102', textile_test_report_no=''),
    mk('CL-S003', '婴儿防滑袜3双装', '服饰', '袜子', '湖州织里童装有限公司', 'W3', 'S003', '3双装', '全年龄', 'CPC-2026-5103'),
    mk('CL-P080', '夹棉连体睡衣80码', '服饰', '连体睡衣', '湖州织里童装有限公司', 'W3', 'P080', '80码', '6-12月', 'CPC-2026-5104', age_min_month=6, cord_safety_report_no='CORD-CLP080-01'),
    mk('HT-T102', '红外额温枪T102', '健康', '监测', '深圳康测医疗器械有限公司', 'W1', 'T102', '额温/耳温双模式', '全年龄', 'CPC-2026-6101', device_registration_no='粤械注准20262070112', clinical_eval_no='', battery_type='CR2032纽扣电池', battery_safety_report_no='BAT-HTT102-01'),
    mk('HT-O201', '婴儿脉搏血氧仪O201', '健康', '监测', '深圳康测医疗器械有限公司', 'W2', 'O201', 'SpO2/PR显示', '全年龄', 'CPC-2026-6102', accuracy='SpO2±2%', device_registration_no='粤械注准20262070113', clinical_eval_no='CEV-HTO201-01', battery_type='AAA电池x2', battery_safety_report_no='BAT-HTO201-01'),
    mk('HT-G301', '智能体温贴G301', '健康', '监测', '杭州温感科技有限公司', 'W3', 'G301', '连续测温72h', '全年龄', 'CPC-2026-6201', connectivity='蓝牙BLE', device_registration_no='浙械注准20262070114', clinical_eval_no='CEV-HTG301-01', battery_type='可充锂电池', battery_safety_report_no='BAT-HTG301-01', radio_cert_no='SRRC-2026-7788'),
    mk('HT-B401', '婴儿体重秤B401', '健康', '监测', '杭州温感科技有限公司', 'W3', 'B401', '20kg量程，5g分度值', '全年龄', 'CPC-2026-6202', accuracy='±5g', device_registration_no='浙械注准20262070115', clinical_eval_no='CEV-HTB401-01', battery_type='AAA电池x2', battery_safety_report_no='BAT-HTB401-01'),
]
assert len(SKU_ROWS) == 24

# 证据映射：先按模板自动生成，再注入3个缺口/未登记缺陷。
for row in SKU_ROWS:
    evmap = {}
    for attr, level, trig in active_template(row):
        if attr not in NO_EVIDENCE and row.get(attr):
            evmap[attr] = f"EV-{row['sku'].replace('-', '')}-{doc_group(attr)}"
    row['evidence_map_dict'] = evmap
by_sku = {r['sku']: r for r in SKU_ROWS}
by_sku['BF-G180']['evidence_map_dict'].pop('food_contact_report_no')
by_sku['SC-T300']['evidence_map_dict']['cert_no'] = 'EV-SCT300-CERTX'
by_sku['HT-B401']['evidence_map_dict']['calibration_report_no'] = 'EV-HTB401-TESTX'

# 证据登记册：由证据映射汇总生成，保证附件01/03天然可互查。
DOCS = {}
for row in SKU_ROWS:
    grouped = {}
    for attr, eid in row['evidence_map_dict'].items():
        grouped.setdefault(eid, []).append(attr)
    for eid, attrs in sorted(grouped.items()):
        grp = eid.rsplit('-', 1)[-1]
        if grp not in DOC_TYPE:
            continue
        issue = date(2026, 1, 12) if grp in ('SPEC', 'ORIGIN') else date(2026, 1, 20)
        DOCS[eid] = {
            'eid': eid, 'supplier': row['supplier'], 'doc_type': DOC_TYPE[grp], 'grp': grp,
            'file': f"{row['sku']}_{DOC_TYPE[grp]}.pdf", 'covered_skus': [row['sku']],
            'covered_attrs': sorted(attrs), 'keyvals': {a: row[a] for a in attrs},
            'issue': issue, 'expiry': DOC_EXPIRY[grp], 'status': '有效',
            'issuer': {'SPEC': row['supplier'], 'CERT': 'Intertek天祥', 'TEST': 'SGS通标', 'ORIGIN': row['supplier'], 'COND': '华测检测'}[grp],
            'note': '供应商送审包V1',
        }


def patch_doc(eid, **kw):
    DOCS[eid].update(kw)


def patch_key(eid, attr, value):
    DOCS[eid]['keyvals'][attr] = value

# 值一致性P1：7个描述性字段不一致（监管编号类不放入P1）。
patch_key('EV-NBD028-SPEC', 'spec', '28片/包，吸收量300ml')
patch_key('EV-NBM052-SPEC', 'manual_ver', 'MB-NB-M052-V0.9')
patch_key('EV-FME150-SPEC', 'rated_voltage', '110-240V')
patch_key('EV-WSL200-SPEC', 'ingredient_list', '水、甘油、矿油、泛醇')
patch_key('EV-TYB108-SPEC', 'age', '12-36月')
patch_key('EV-CLH002-SPEC', 'fiber_composition', '棉100%')
patch_key('EV-HTG301-SPEC', 'battery_type', '锂聚合物电池')
# 有效性/范围/主体缺陷。
patch_doc('EV-BFP240-CERT', expiry=date(2026, 5, 31))
patch_doc('EV-BFP240-TEST', expiry=date(2026, 5, 31))
patch_doc('EV-BFP240-ORIGIN', supplier='苏州安哺母婴用品有限公司（旧主体）')
patch_doc('EV-TYB108-TEST', status='已撤销')
patch_doc('EV-TYT012-TEST', covered_skus=['TY-R018'])
# 签发时间与近效期/老旧证据P1/P2。
patch_doc('EV-CLP080-TEST', issue=date(2026, 3, 4))
patch_doc('EV-NBM052-ORIGIN', expiry=date(2026, 6, 20))
patch_doc('EV-HTG301-TEST', issue=date(2022, 10, 20))

SCAN = {eid: {'status': '完整', 'declared_pages': 12, 'scanned_pages': 12, 'hash': '一致'} for eid in DOCS}
for eid in ('EV-NBD028-SPEC', 'EV-HTT102-SPEC'):
    SCAN[eid].update(status='缺页', declared_pages=12, scanned_pages=10)
SCAN['EV-TYM060-CERT'].update(status='哈希不一致', hash='不一致')
SCAN['EV-CLP080-SPEC'].update(status='不可检索')


def norm_txt(x):
    return str(x or '').replace(' ', '').replace('，', ',').strip().lower()


def add_defect(rows, row, attr, level, rule, dtype, eid, issue, action):
    rows.append({
        'sku': row['sku'], 'cat1': row['cat1'], 'attr': attr, 'attr_label': ATTR_LABELS[attr],
        'level': level, 'rule': rule, 'type': dtype, 'eid': eid or '—',
        'value': row.get(attr, ''), 'issue': issue, 'action': action,
    })


def validate():
    defects = []
    coverage = []
    doc_once = set()
    for row in SKU_ROWS:
        required_until = WAVES[row['wave']]['evidence_valid_until']
        for attr, level, trig in active_template(row):
            val = row.get(attr, '')
            result = '通过'
            eid = row['evidence_map_dict'].get(attr, '')
            if not val:
                rule = 'EV-01' if level == '必填' else 'EV-02'
                dtype = '必填属性缺失' if level == '必填' else '条件必填缺失'
                add_defect(defects, row, attr, 'P0', rule, dtype, '', f'{level}属性为空；触发条件：{trig}', '补齐属性值并重新送审')
                result = 'P0缺失'
            elif attr not in NO_EVIDENCE:
                if not eid or eid not in DOCS:
                    add_defect(defects, row, attr, 'P0', 'EV-03', '证据缺失/未登记', eid,
                               '未提供证据ID或证据ID不在登记册', '补传证据并登记')
                    result = 'P0证据缺失'
                else:
                    doc = DOCS[eid]
                    if doc['status'] != '有效' or doc['expiry'] < required_until:
                        why = '证据状态为%s' % doc['status'] if doc['status'] != '有效' else '有效期%s早于要求%s' % (doc['expiry'], required_until)
                        add_defect(defects, row, attr, 'P0', 'EV-04', '证据失效/效期不足', eid, why, '更新有效证据')
                        result = 'P0证据失效'
                    elif row['sku'] not in doc['covered_skus'] or attr not in doc['covered_attrs']:
                        add_defect(defects, row, attr, 'P0', 'EV-05', '证据范围不覆盖', eid,
                                   '证据覆盖SKU或属性范围不包含本SKU/属性', '补充SKU/属性范围或换用正确证据')
                        result = 'P0范围不覆盖'
                    else:
                        kv = doc['keyvals'].get(attr, '')
                        if norm_txt(kv) != norm_txt(val):
                            lv = 'P0' if attr in REGULATORY_ATTRS else 'P1'
                            add_defect(defects, row, attr, lv, 'EV-06', '证据值不一致', eid,
                                       f'采集值「{val}」与证据关键值「{kv}」不一致', '以原证复核后修正采集值或证据')
                            result = lv + '值不一致'
                        if doc['supplier'] != row['supplier'] and (row['sku'], eid, 'supplier') not in doc_once:
                            doc_once.add((row['sku'], eid, 'supplier'))
                            add_defect(defects, row, attr, 'P1', 'EV-07', '证据主体不一致', eid,
                                       f'证据主体「{doc["supplier"]}」与供应商「{row["supplier"]}」不一致', '补充主体变更证明或重新盖章')
                            if result == '通过':
                                result = 'P1主体不一致'
                        if doc['issue'] > BASE_DATE and (row['sku'], eid, 'late') not in doc_once:
                            doc_once.add((row['sku'], eid, 'late'))
                            add_defect(defects, row, attr, 'P1', 'EV-07', '证据晚于送审日签发', eid,
                                       f'签发日{doc["issue"]}晚于批次送审日{BASE_DATE}', '说明补签原因并重走审批')
                            if result == '通过':
                                result = 'P1晚签发'
                        scan = SCAN[eid]
                        if scan['status'] in ('缺页', '哈希不一致') and (row['sku'], eid, 'scan') not in doc_once:
                            doc_once.add((row['sku'], eid, 'scan'))
                            add_defect(defects, row, attr, 'P1', 'EV-07', '影像包不完整', eid,
                                       f'影像抽检状态={scan["status"]}（{scan["scanned_pages"]}/{scan["declared_pages"]}页，哈希{scan["hash"]}）', '补扫缺页或修正文件哈希')
                            if result == '通过':
                                result = 'P1影像缺陷'
                        elif scan['status'] == '不可检索' and (row['sku'], eid, 'scanp2') not in doc_once:
                            doc_once.add((row['sku'], eid, 'scanp2'))
                            add_defect(defects, row, attr, 'P2', 'EV-07', '影像不可检索', eid,
                                       '影像为图片扫描件，无法全文检索', '后续补OCR版本')
                            if result == '通过':
                                result = 'P2不可检索'
                        margin = (doc['expiry'] - required_until).days
                        if 0 <= margin < 30 and (row['sku'], eid, 'margin') not in doc_once:
                            doc_once.add((row['sku'], eid, 'margin'))
                            add_defect(defects, row, attr, 'P2', 'EV-04', '证据近效期', eid,
                                       f'有效期仅高于要求{margin}天', '列入换证提醒')
                        if doc['grp'] in ('TEST', 'COND') and (BASE_DATE - doc['issue']).days > 365 * 3 and (row['sku'], eid, 'old') not in doc_once:
                            doc_once.add((row['sku'], eid, 'old'))
                            add_defect(defects, row, attr, 'P2', 'EV-07', '检测证据老旧', eid,
                                       f'签发日{doc["issue"]}距送审日超过3年', '下次换版时补新报告')
            coverage.append({'sku': row['sku'], 'cat1': row['cat1'], 'wave': row['wave'], 'attr': attr,
                             'attr_label': ATTR_LABELS[attr], 'level': level, 'trigger': trig,
                             'value': val, 'need_evidence': 'Y' if attr not in NO_EVIDENCE else 'N',
                             'eid': eid or '—', 'result': result})
    return defects, coverage


DEFECTS, COVERAGE = validate()
sku_def = {}
for d in DEFECTS:
    sku_def.setdefault(d['sku'], {'P0': 0, 'P1': 0, 'P2': 0})[d['level']] += 1
GATE = []
for row in SKU_ROWS:
    c = sku_def.get(row['sku'], {'P0': 0, 'P1': 0, 'P2': 0})
    decision = '阻断建档' if c['P0'] else ('条件放行' if c['P1'] or c['P2'] else '放行')
    GATE.append({**row, 'p0': c['P0'], 'p1': c['P1'], 'p2': c['P2'], 'decision': decision})

stats = {
    'base_date': str(BASE_DATE), 'sku_total': len(SKU_ROWS),
    'template_slots': len(COVERAGE),
    'evidence_required_slots': sum(1 for c in COVERAGE if c['need_evidence'] == 'Y'),
    'conditional_active_slots': sum(1 for c in COVERAGE if c['level'] == '条件必填'),
    'evidence_docs': len(DOCS),
    'defects_total': len(DEFECTS),
    'defects_by_level': {lv: sum(1 for d in DEFECTS if d['level'] == lv) for lv in ('P0', 'P1', 'P2')},
    'defects_by_rule': {r: sum(1 for d in DEFECTS if d['rule'] == r) for r in sorted({d['rule'] for d in DEFECTS})},
    'defects_by_type': {t: sum(1 for d in DEFECTS if d['type'] == t) for t in sorted({d['type'] for d in DEFECTS})},
    'defective_skus': len(sku_def),
    'zero_defect_skus': len(SKU_ROWS) - len(sku_def),
    'gate_counts': {g: sum(1 for x in GATE if x['decision'] == g) for g in ('放行', '条件放行', '阻断建档')},
    'wave_gate': {},
}
for w in WAVES:
    xs = [x for x in GATE if x['wave'] == w]
    stats['wave_gate'][w] = {g: sum(1 for x in xs if x['decision'] == g) for g in ('放行', '条件放行', '阻断建档')}
    stats['wave_gate'][w]['total'] = len(xs)
    stats['wave_gate'][w]['evidence_valid_until'] = str(WAVES[w]['evidence_valid_until'])
stats['gate_sku_lists'] = {
    g: [x['sku'] for x in GATE if x['decision'] == g] for g in ('放行', '条件放行', '阻断建档')
}
stats['conditional_trigger_breakdown'] = {
    cat: sum(1 for row in SKU_ROWS if row['cat1'] == cat for _, level, _ in active_template(row) if level == '条件必填')
    for cat in CAT_REQ
}
base_req_cnt = len(BASE_REQ) + len(CAT_REQ['消耗品'])
base_ev_cnt = sum(1 for a in BASE_REQ if a not in NO_EVIDENCE) + len(CAT_REQ['消耗品'])
stats['formulas'] = {
    'template_slots': f"{len(SKU_ROWS)}×({len(BASE_REQ)}基础必填+{len(CAT_REQ['消耗品'])}类目必填)+{stats['conditional_active_slots']}条件触发={stats['template_slots']}",
    'evidence_required_slots': f"{len(SKU_ROWS)}×({sum(1 for a in BASE_REQ if a not in NO_EVIDENCE)}基础证据属性+{len(CAT_REQ['消耗品'])}类目证据属性)+{stats['conditional_active_slots']}条件触发={stats['evidence_required_slots']}",
    'defects_total': f"P0 {stats['defects_by_level']['P0']}+P1 {stats['defects_by_level']['P1']}+P2 {stats['defects_by_level']['P2']}={stats['defects_total']}",
    'defective_sku_pct': f"{stats['defective_skus']}/{stats['sku_total']}={stats['defective_skus']/stats['sku_total']*100:.1f}%",
    'zero_defect_pct': f"{stats['zero_defect_skus']}/{stats['sku_total']}={stats['zero_defect_skus']/stats['sku_total']*100:.1f}%",
    'blocked_pct': f"{stats['gate_counts']['阻断建档']}/{stats['sku_total']}={stats['gate_counts']['阻断建档']/stats['sku_total']*100:.1f}%",
}
assert base_req_cnt * len(SKU_ROWS) + stats['conditional_active_slots'] == stats['template_slots']
assert base_ev_cnt * len(SKU_ROWS) + stats['conditional_active_slots'] == stats['evidence_required_slots']
assert sum(stats['defects_by_level'].values()) == stats['defects_total']
assert sum(stats['defects_by_rule'].values()) == stats['defects_total']
assert sum(stats['gate_counts'].values()) == stats['sku_total']
assert sum(x['total'] for x in stats['wave_gate'].values()) == stats['sku_total']

# ---------- 附件01：新品建档采集批次表 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '采集批次24SKU'
write_title(ws, '棉朵BloomBaby · 附件01 新品建档采集批次表（送审日2026-03-02，24个SKU）', 18)
ws.append([])
ctrl_order = ['supplier', 'wave', 'channels', 'claim', 'power_source', 'imported', 'age_min_month', 'material_type', 'magnetic', 'medical_device', 'connectivity']
attr_order = list(ATTR_LABELS.keys())
headers = [ATTR_LABELS[a] for a in attr_order] + [CONTROL_LABELS[c] for c in ctrl_order] + ['证据映射(attr:EID)']
ws.append(headers)
style_header(ws, ws.max_row, len(headers))
for row in SKU_ROWS:
    evs = ';'.join(f'{a}:{e}' for a, e in sorted(row['evidence_map_dict'].items()))
    ws.append([row.get(a, '') for a in attr_order] + [row.get(c, '') for c in ctrl_order] + [evs])
autowidth(ws, [22, 12, 10, 12, 16, 14, 10, 24, 12, 16, 16] + [18] * (len(attr_order) - 11) + [24, 10, 24, 20, 12, 10, 12, 12, 10, 12, 12, 70])
wrap_all(ws, 3)
wb.save(os.path.join(ATT, '附件01_新品建档采集批次表.xlsx'))

# ---------- 附件02：类目属性模板矩阵 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '类目属性模板'
write_title(ws, '棉朵BloomBaby · 附件02 类目属性模板矩阵（必填/条件必填/证据要求）', 9)
ws.append([])
hdr = ['模板编号', '一级类目', '属性编码', '属性名', '要求级别', '触发条件', '是否需证据', '建议证据组', '核验要点']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
tpl_rows = []
for cat in CAT_REQ:
    rows = [(a, '必填', '—') for a in BASE_REQ + CAT_REQ[cat]]
    rows += [(a, '条件必填', desc) for a, desc, _ in CONDS[cat]]
    for idx, (attr, level, trig) in enumerate(rows, 1):
        need = 'N' if attr in NO_EVIDENCE else 'Y'
        tpl_rows.append([f'TPL-{cat}-{idx:02d}', cat, attr, ATTR_LABELS[attr], level, trig, need, doc_group(attr) if need == 'Y' else '—',
                         '非空且与证据关键值一致' if need == 'Y' else '非空且符合主数据格式'])
for r in tpl_rows:
    ws.append(r)
autowidth(ws, [16, 10, 28, 20, 10, 24, 10, 12, 34])
wrap_all(ws, 3)
ws2 = wb.create_sheet('触发逻辑说明')
ws2.append(['一级类目', '条件必填触发逻辑', '说明'])
style_header(ws2, 1, 3)
for cat, rules in CONDS.items():
    txt = '；'.join(f'{ATTR_LABELS[a]} ← {desc}' for a, desc, _ in rules)
    ws2.append([cat, txt, '触发条件由附件01控制字段判定；触发后该属性与证据链均按必填处理'])
autowidth(ws2, [10, 90, 60])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_类目属性模板矩阵.xlsx'))

# ---------- 附件03：证据链登记册 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '证据登记册'
write_title(ws, '棉朵BloomBaby · 附件03 证据链登记册（按证据ID唯一登记）', 13)
ws.append([])
hdr = ['证据ID', '供应商', '证据类型', '文件名称', '覆盖SKU', '覆盖属性', '关键值(attr=value)', '签发日期', '到期日期', '状态', '发证/检测机构', '备注', '证据组']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for eid in sorted(DOCS):
    d = DOCS[eid]
    kv = ';'.join(f'{a}={d["keyvals"][a]}' for a in sorted(d['keyvals']))
    ws.append([eid, d['supplier'], d['doc_type'], d['file'], ';'.join(d['covered_skus']), ';'.join(d['covered_attrs']), kv,
               str(d['issue']), str(d['expiry']), d['status'], d['issuer'], d['note'], d['grp']])
autowidth(ws, [20, 30, 18, 30, 20, 55, 70, 12, 12, 10, 18, 18, 10])
wrap_all(ws, 3)
wb.save(os.path.join(ATT, '附件03_证据链登记册.xlsx'))

# ---------- 附件04：证据核验规则与门禁 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '核验规则EV-01~08'
write_title(ws, '棉朵BloomBaby · 附件04 证据核验规则与建档门禁（EV-01~08）', 5)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '缺陷级别', '处置要求']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
rules = [
    ['EV-01', '必填属性完整', '按附件02模板，基础必填与类目必填属性均须非空；空值判P0', 'P0', '补齐属性值后重新送审'],
    ['EV-02', '条件必填触发', '附件01控制字段触发附件02条件必填时，属性值与证据均按必填核验；缺失判P0', 'P0', '补传条件证据'],
    ['EV-03', '证据存在性', '每个“是否需证据=Y”的非空属性必须登记有效证据ID；未映射或ID不在附件03判P0', 'P0', '补传并登记证据'],
    ['EV-04', '证据有效性', '证据状态须为有效；到期日须≥附件05对应波次“证据有效要求日”（上架日+90天）；失效/效期不足判P0；超过要求日但缓冲<30天判P2提醒', 'P0/P2', '更新证据或列换证提醒'],
    ['EV-05', '证据范围一致', '证据覆盖SKU须包含本SKU，覆盖属性须包含被引用属性；否则判P0', 'P0', '补充范围或换用正确证据'],
    ['EV-06', '证据关键值一致', '采集值与证据关键值逐项一致；监管编号/报告编号类不一致判P0，描述性字段不一致判P1', 'P0/P1', '复核原证后修正采集值或证据'],
    ['EV-07', '证据链过程完整', '证据主体须与供应商一致；签发日不得晚于送审日2026-03-02；影像抽检按证据ID计1项，缺页/哈希不一致判P1；影像不可检索或检测证据签发超过3年判P2', 'P1/P2', '补主体证明/补扫/补OCR/到期换新'],
    ['EV-08', '建档门禁', '任一P0→阻断建档；无P0但有P1/P2→条件放行，须3个工作日内闭环；无缺陷→放行', '门禁', '按波次冻结前闭环'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 18, 95, 10, 30])
wrap_all(ws, 3)
wb.save(os.path.join(ATT, '附件04_证据核验规则与门禁.xlsx'))

# ---------- 附件05：建档排期与影像抽检 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '波次门禁'
write_title(ws, '棉朵BloomBaby · 附件05 建档排期与证据影像抽检', 7)
ws.append([])
hdr = ['波次', 'SKU数', '资料冻结日', '计划上架日', '证据有效要求日', '门禁口径', '责任团队']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for w, x in WAVES.items():
    n = sum(1 for r in SKU_ROWS if r['wave'] == w)
    ws.append([w, n, str(x['freeze']), str(x['launch']), str(x['evidence_valid_until']), '上架日+90天；冻结日前P0必须闭环', '商品主数据组/类目运营/合规'])
autowidth(ws, [8, 8, 14, 14, 16, 42, 34])
wrap_all(ws, 3)
ws2 = wb.create_sheet('影像抽检')
ws2.append(['证据ID', '抽检状态', '标称页数', '扫描页数', '哈希校验', '抽检结论'])
style_header(ws2, 1, 6)
for eid in sorted(SCAN):
    s = SCAN[eid]
    conclusion = {'完整': '通过', '缺页': 'P1补扫', '哈希不一致': 'P1重传', '不可检索': 'P2补OCR'}[s['status']]
    ws2.append([eid, s['status'], s['declared_pages'], s['scanned_pages'], s['hash'], conclusion])
autowidth(ws2, [22, 12, 10, 10, 10, 14])
wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_建档排期与影像抽检.xlsx'))

# ---------- 交付物：新品建档属性采集与证据链核验报告 ----------
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '建档判定总表'
write_title(ws, '棉朵BloomBaby · 新品建档属性采集与证据链核验报告（基准日2026-03-02）', 12)
ws.append([])
hdr = ['SKU编码', '商品名称', '一级类目', '二级类目', '供应商', '波次', '证据有效要求日', '模板槽位数', 'P0数', 'P1数', 'P2数', '建档判定']
ws.append(hdr)
style_header(ws, ws.max_row, len(hdr))
for g in GATE:
    nslot = sum(1 for c in COVERAGE if c['sku'] == g['sku'])
    ws.append([g['sku'], g['item_name'], g['cat1'], g['cat2'], g['supplier'], g['wave'], str(WAVES[g['wave']]['evidence_valid_until']), nslot, g['p0'], g['p1'], g['p2'], g['decision']])
autowidth(ws, [12, 24, 10, 12, 30, 8, 16, 10, 8, 8, 8, 12])
wrap_all(ws, 3)

ws = wb.create_sheet('缺陷与证据链明细')
ws.append(['SKU编码', '一级类目', '属性编码', '属性名', '缺陷级别', '规则', '缺陷类型', '证据ID', '采集值', '问题说明', '整改动作'])
style_header(ws, 1, 11)
for d in sorted(DEFECTS, key=lambda x: (x['sku'], x['level'], x['attr'], x['rule'])):
    ws.append([d['sku'], d['cat1'], d['attr'], d['attr_label'], d['level'], d['rule'], d['type'], d['eid'], d['value'], d['issue'], d['action']])
autowidth(ws, [12, 10, 28, 20, 10, 8, 20, 22, 34, 70, 34])
wrap_all(ws, 2)

ws = wb.create_sheet('模板覆盖矩阵')
hdr2 = ['SKU编码', '一级类目', '波次', '属性编码', '属性名', '要求级别', '触发条件', '采集值', '是否需证据', '证据ID', '核验结果']
ws.append(hdr2)
style_header(ws, 1, len(hdr2))
for c in COVERAGE:
    ws.append([c['sku'], c['cat1'], c['wave'], c['attr'], c['attr_label'], c['level'], c['trigger'], c['value'], c['need_evidence'], c['eid'], c['result']])
autowidth(ws, [12, 10, 8, 28, 20, 10, 24, 36, 10, 22, 16])
wrap_all(ws, 2)

ws = wb.create_sheet('门禁放行汇总')
hdr3 = ['波次', 'SKU数', '放行', '条件放行', '阻断建档', '阻断率', '证据有效要求日']
ws.append(hdr3)
style_header(ws, 1, len(hdr3))
for w in sorted(WAVES):
    xs = [g for g in GATE if g['wave'] == w]
    n = len(xs)
    passed = sum(1 for x in xs if x['decision'] == '放行')
    cond = sum(1 for x in xs if x['decision'] == '条件放行')
    blocked = sum(1 for x in xs if x['decision'] == '阻断建档')
    ws.append([w, n, passed, cond, blocked, f'{blocked}/{n}={blocked/n*100:.1f}%', str(WAVES[w]['evidence_valid_until'])])
ws.append(['合计', len(GATE), stats['gate_counts']['放行'], stats['gate_counts']['条件放行'], stats['gate_counts']['阻断建档'],
           f"{stats['gate_counts']['阻断建档']}/{len(GATE)}={stats['gate_counts']['阻断建档']/len(GATE)*100:.1f}%", '—'])
autowidth(ws, [8, 8, 8, 10, 10, 18, 16])
wrap_all(ws, 2)

ws = wb.create_sheet('统计与整改建议')
ws.append(['指标', '数值', '口径/整改建议'])
style_header(ws, 1, 3)
pct_rows = [
    ('SKU总数', stats['sku_total'], '附件01行数'),
    ('模板槽位数', stats['template_slots'], '基础必填+类目必填+已触发条件必填'),
    ('证据要求槽位数', stats['evidence_required_slots'], '模板槽位中“是否需证据=Y”'),
    ('已触发条件必填槽位', stats['conditional_active_slots'], '由附件01控制字段触发'),
    ('登记证据数', stats['evidence_docs'], '附件03有效登记行数（含被注入异常状态的登记）'),
    ('缺陷总数', stats['defects_total'], '缺陷明细行数'),
    ('P0/P1/P2', f"{stats['defects_by_level']['P0']}/{stats['defects_by_level']['P1']}/{stats['defects_by_level']['P2']}", 'P0阻断，P1/P2三日闭环'),
    ('放行/条件放行/阻断', f"{stats['gate_counts']['放行']}/{stats['gate_counts']['条件放行']}/{stats['gate_counts']['阻断建档']}", 'EV-08门禁'),
]
for r in pct_rows:
    ws.append(list(r))
ws.append(['整改优先级1', 'P0证据链闭环', '优先补齐7个条件必填缺失、3个必填缺失、3个证据缺失/未登记；冻结日前重审'])
ws.append(['整改优先级2', '效期与范围', '更新BF-P240两份过期证据、TY-B108撤销报告、TY-T012范围错误证据'])
ws.append(['整改优先级3', '值一致性', '7个描述性字段按原证复核，避免PIM展示值与证据不一致'])
ws.append(['流程建议', '模板前置', '供应商门户按类目模板强制必填，并按宣称/供电/跨境/月龄/磁体/器械/蓝牙字段自动触发条件必填'])
autowidth(ws, [24, 26, 95])
wrap_all(ws, 2)
wb.save(os.path.join(DEL, '新品建档属性采集与证据链核验报告.xlsx'))

with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)

print(json.dumps(stats, ensure_ascii=False, indent=2, default=str))
print('generated:', ATT, DEL)
