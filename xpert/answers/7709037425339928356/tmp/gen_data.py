#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037425339928356 收集供应商准入材料（P2 meta_hit=false）
# 场景：棉朵BloomBaby ONB-2026-03 常规新材料供应商清单化收集、字段级完整性门禁、缺失分级与补齐倒排；关键数字均机械重算。
import json
import os
import sys
import datetime as dt
from collections import OrderedDict, Counter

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

BRAND = '棉朵BloomBaby'
BATCH = 'ONB-2026-03'
AS_OF = dt.date(2025, 12, 22)
GATE = dt.date(2026, 1, 9)
HORIZON = GATE + dt.timedelta(days=90)  # 准入后90天有效期观察窗
HOLIDAYS = {dt.date(2026, 1, 1)}
SEV_NAME = {'fatal': '致命', 'general': '一般', 'prompt': '提示'}
SEV_ORDER = {'fatal': 3, 'general': 2, 'prompt': 1}

# ============ 12类材料 × 73个字段级规则 ============
MATERIALS = OrderedDict([
 ('M01', ('营业执照', [('credit_code', '统一社会信用代码', 'fatal'), ('legal_name', '企业名称', 'fatal'), ('legal_rep', '法定代表人', 'fatal'), ('registered_capital', '注册资本', 'general'), ('establishment_date', '成立日期', 'general'), ('business_term', '营业期限', 'general'), ('business_scope', '经营范围', 'fatal'), ('registry_status', '登记状态', 'fatal'), ('seal_copy', '盖章影像', 'prompt')], '营业执照营业期限须覆盖门禁日')),
 ('M02', ('法人身份证明', [('id_name', '法人姓名', 'fatal'), ('id_number', '身份证号', 'fatal'), ('id_valid_until', '身份证有效期', 'general'), ('front_back_image', '正反面影像', 'general'), ('signature_sample', '签字样本', 'prompt')], '身份证有效期须覆盖门禁日')),
 ('M03', ('生产许可或备案凭证', [('license_no', '许可证编号', 'fatal'), ('production_address', '生产地址', 'fatal'), ('licensed_scope', '许可范围', 'fatal'), ('valid_until', '有效期至', 'fatal'), ('issuing_authority', '发证机关', 'general')], '有效期早于门禁日为致命；门禁后90天内到期为一般')),
 ('M04', ('质量管理体系认证', [('cert_no', '证书编号', 'general'), ('standard', '认证标准', 'general'), ('certification_scope', '认证范围', 'general'), ('valid_until', '有效期至', 'general'), ('certification_body', '认证机构', 'prompt'), ('verification_screenshot', '查验截图', 'prompt')], '证书有效期低于门禁日为一般；门禁后90天内到期为提示')),
 ('M05', ('产品检测报告', [('report_no', '报告编号', 'fatal'), ('sample_model', '样品名称型号', 'fatal'), ('test_standard', '检测标准', 'fatal'), ('test_items', '检测项目', 'fatal'), ('conclusion', '检测结论', 'fatal'), ('issue_date', '签发日期', 'fatal'), ('lab_qualification', '实验室资质', 'general'), ('batch_link', '批次关联', 'prompt')], '报告签发日须在基准日前12个月内；标准版本须为2024版')),
 ('M06', ('环安合规声明', [('regulation_list', '适用法规清单', 'general'), ('substance_commitment', '有害物质承诺', 'fatal'), ('penalty_recall_statement', '处罚召回声明', 'general'), ('sign_date', '签署日期', 'general'), ('company_seal', '公司盖章', 'fatal')], '签署主体与盖章须同营业执照企业名称一致')),
 ('M07', ('银行开户或账户证明', [('account_name', '账户户名', 'fatal'), ('account_no', '银行账号', 'fatal'), ('bank_name', '开户银行', 'fatal'), ('bank_branch_code', '联行号', 'general'), ('account_type', '账户性质', 'general'), ('bank_seal_or_evid', '银行盖章或电子回单', 'prompt')], '账户户名须同营业执照企业名称一致')),
 ('M08', ('税务与开票信息', [('tax_id', '纳税人识别号', 'fatal'), ('taxpayer_type', '纳税人资格', 'general'), ('invoice_type', '发票类型', 'general'), ('tax_rate', '适用税率', 'general'), ('billing_address_phone', '开票地址电话', 'general'), ('recipient_info', '收票信息', 'prompt')], '纳税人识别号须与统一社会信用代码一致')),
 ('M09', ('厂房权属或租赁证明', [('site_address', '厂房地址', 'general'), ('ownership_or_lease', '权属或租赁类型', 'general'), ('lease_until', '租赁有效期', 'general'), ('area_sqm', '建筑面积', 'prompt'), ('usage', '用途', 'prompt')], '租赁有效期须覆盖门禁后90天')),
 ('M10', ('产能与设备清单', [('production_lines', '产线数量', 'general'), ('key_equipment', '关键设备', 'general'), ('monthly_capacity', '月产能', 'general'), ('shifts', '班次安排', 'prompt'), ('qc_equipment', '质检设备', 'prompt')], '月产能须按主要供货规格填写')),
 ('M11', ('合规承诺书', [('integrity_clause', '廉洁合规条款', 'fatal'), ('ip_clause', '知识产权条款', 'general'), ('confidentiality_clause', '保密条款', 'general'), ('sign_date', '签署日期', 'general'), ('company_seal', '公司盖章', 'fatal'), ('template_version', '模板版本', 'fatal')], '模板版本必须为V2025.2')),
 ('M12', ('授权委托与联系人', [('authorizer', '授权人', 'fatal'), ('authorized_person', '被授权人', 'general'), ('contact_phone', '联系电话', 'general'), ('contact_email', '联系邮箱', 'prompt'), ('auth_valid_until', '授权有效期', 'general'), ('template_version', '模板版本', 'general'), ('signature_or_seal', '签字或盖章', 'fatal')], '模板版本必须为V2025.1；授权期须覆盖收集周期')),
])

SUPPLIERS = [
 ('S01', '云柔无纺材料（湖州）有限公司', 'NB-DB01纸尿裤热风无纺布', '周衡'),
 ('S02', '澄净纸品（杭州）有限公司', 'FW-80湿巾水刺基材', '陈蔚'),
 ('S03', '蓓安硅胶制品（苏州）有限公司', 'BF-150奶瓶硅胶阀与奶嘴', '林岚'),
 ('S04', '优净日化材料（佛山）有限公司', 'BS-300洗护瓶身与泵头', '赵瑾'),
 ('S05', '初棉纺织科技（南通）有限公司', 'BS-4P婴童床品A类面料', '陈蔚'),
 ('S06', '安芯卫生材料（宁波）有限公司', 'NB-DB01吸水芯体包覆材料', '林岚'),
 ('S07', '启乐塑胶制品（东莞）有限公司', 'TK-100玩具塑胶粒料与注塑件', '赵瑾'),
 ('S08', '蓝珂包装新材料（上海）有限公司', 'FM-02辅食机食品接触包装内衬', '周衡'),
]

# 原始接收异常：空 missing 之外均为供应商实际缺口；submitted=False 表示整份材料未提交。
OVERRIDES = {
 ('S01', 'M04'): {'missing': ['certification_body', 'verification_screenshot']},
 ('S01', 'M10'): {'missing': ['shifts']},
 ('S01', 'M12'): {'missing': ['contact_email']},
 ('S02', 'M04'): {'missing': ['verification_screenshot']},
 ('S02', 'M08'): {'missing': ['invoice_type', 'billing_address_phone']},
 ('S02', 'M09'): {'submitted': False, 'note': '租赁合同原件尚在供应商法务流转'},
 ('S02', 'M06'): {'missing': ['sign_date']},
 ('S03', 'M05'): {'submitted': False, 'note': '食品接触硅胶全项检测报告未出具'},
 ('S03', 'M03'): {'missing': ['valid_until']},
 ('S03', 'M11'): {'missing': ['ip_clause'], 'template_version': 'V2025.1', 'note': '误用旧版承诺书'},
 ('S03', 'M02'): {'missing': ['signature_sample']},
 ('S04', 'M09'): {'missing': ['area_sqm', 'usage']},
 ('S04', 'M12'): {'missing': ['contact_email']},
 ('S04', 'M10'): {'missing': ['qc_equipment']},
 ('S05', 'M06'): {'missing': ['sign_date', 'penalty_recall_statement']},
 ('S05', 'M10'): {'submitted': False, 'note': '设备清单等待厂长签字'},
 ('S05', 'M04'): {'missing': ['valid_until']},
 ('S05', 'M01'): {'missing': ['seal_copy']},
 ('S06', 'M01'): {'submitted': False, 'note': '营业执照副本盖章件未回传'},
 ('S06', 'M05'): {'missing': ['batch_link'], 'issue_date': '2024-11-20', 'note': '报告签发日超过12个月'},
 ('S06', 'M03'): {'valid_until': '2025-12-31', 'note': '生产许可有效期早于门禁日'},
 ('S06', 'M07'): {'missing': ['bank_branch_code']},
 ('S07', 'M07'): {'missing': ['bank_branch_code', 'account_type']},
 ('S07', 'M09'): {'submitted': False, 'note': '厂房租赁证明未提交'},
 ('S07', 'M12'): {'missing': ['authorized_person', 'contact_phone']},
 ('S07', 'M05'): {'missing': ['batch_link']},
 ('S07', 'M03'): {'valid_until': '2026-02-15', 'note': '门禁后90天内到期'},
 ('S08', 'M05'): {'missing': ['batch_link']},
 ('S08', 'M08'): {'missing': ['recipient_info']},
 ('S08', 'M10'): {'missing': ['shifts']},
}

# ============ 工作日与日期口径 ============
def is_workday(d):
    return d.weekday() < 5 and d not in HOLIDAYS

def workday_before(end, n):
    d, c = end, 0
    while c < n:
        d -= dt.timedelta(days=1)
        if is_workday(d):
            c += 1
    return d

def bd_overdue(due, asof):
    c, d = 0, due
    while d < asof:
        d += dt.timedelta(days=1)
        if is_workday(d):
            c += 1
    return c

def bd_remaining(asof, due):
    c, d = 0, asof
    while d < due:
        d += dt.timedelta(days=1)
        if is_workday(d):
            c += 1
    return c

FIRST_DUE = workday_before(GATE, 20)
DUE = {'fatal': workday_before(GATE, 15), 'general': workday_before(GATE, 10), 'prompt': workday_before(GATE, 5)}
DUE_LABEL = {k: v.isoformat() for k, v in DUE.items()}

def ds(d):
    return d.isoformat() if d else ''

def parse(d):
    return dt.date.fromisoformat(d) if d else None

# ============ 生成96行材料接收台账并执行规则引擎 ============
FIELD_DEF = {}
for mc, (_, fields, _) in MATERIALS.items():
    for key, label, sev in fields:
        FIELD_DEF[(mc, key)] = {'label': label, 'severity': sev}
FIELDS_PER_SUPPLIER = sum(len(v[1]) for v in MATERIALS.values())
DEFAULT_VALID = {'M01': '2045-12-31', 'M02': '2031-12-31', 'M03': '2027-12-31', 'M04': '2027-06-30', 'M09': '2028-12-31', 'M12': '2026-03-31'}
DEFAULT_ISSUE = {'M05': '2025-09-18', 'M06': '2025-12-03', 'M07': '2025-12-05', 'M08': '2025-12-05', 'M10': '2025-11-28', 'M11': '2025-12-04'}

entries = []
for si, (sid, sname, product, owner) in enumerate(SUPPLIERS):
    for mi, (mc, (mname, fields, rule)) in enumerate(MATERIALS.items()):
        ov = dict(OVERRIDES.get((sid, mc), {}))
        submitted = ov.pop('submitted', True)
        missing = list(ov.pop('missing', []))
        unknown = [k for k in missing if (mc, k) not in FIELD_DEF]
        assert not unknown, f'未知字段 {sid}/{mc}: {unknown}'
        row = OrderedDict([
            ('supplier_id', sid), ('supplier_name', sname), ('product', product), ('owner', owner),
            ('material_code', mc), ('material_name', mname), ('submitted', submitted),
            ('submitted_date', ds(dt.date(2025, 12, 9) + dt.timedelta(days=(si * 2 + mi) % 9)) if submitted else ''),
            ('file_revision', 'R' + str(1 + (si + mi) % 2) if submitted else ''),
            ('valid_until', ov.pop('valid_until', DEFAULT_VALID.get(mc, ''))),
            ('issue_date', ov.pop('issue_date', DEFAULT_ISSUE.get(mc, ''))),
            ('template_version', ov.pop('template_version', {'M11': 'V2025.2', 'M12': 'V2025.1'}.get(mc, ''))),
            ('standard_version', ov.pop('standard_version', '2024版' if mc == 'M05' else '')),
            ('note', ov.pop('note', '')), ('missing_input', missing),
        ])
        assert not ov, f'未消费override {sid}/{mc}: {ov}'
        if not submitted:
            row['missing_keys'] = [k for k, _, _ in fields]
            row['submitted_date'] = row['file_revision'] = row['valid_until'] = row['issue_date'] = ''
            row['template_version'] = row['standard_version'] = ''
        else:
            row['missing_keys'] = missing
            if 'valid_until' in missing:
                row['valid_until'] = ''
            if 'issue_date' in missing:
                row['issue_date'] = ''
            if 'template_version' in missing:
                row['template_version'] = ''
        entries.append(row)

def validity_defects(row):
    """返回(severity, code, description)；仅对已提交且相应字段未缺失的证据做核验。"""
    out = []
    mc = row['material_code']
    vu, issue, tpl, std = parse(row['valid_until']), parse(row['issue_date']), row['template_version'], row['standard_version']
    miss = set(row['missing_keys'])
    if mc == 'M01' and 'business_term' not in miss and vu and vu < GATE:
        out.append(('fatal', 'M01_EXPIRED', '营业执照营业期限不覆盖门禁日'))
    if mc == 'M02' and 'id_valid_until' not in miss and vu and vu < GATE:
        out.append(('general', 'M02_EXPIRED', '法人身份证有效期不覆盖门禁日'))
    if mc == 'M03' and 'valid_until' not in miss and vu:
        if vu < GATE:
            out.append(('fatal', 'M03_EXPIRED', f'生产许可有效期{ds(vu)}早于门禁日{ds(GATE)}'))
        elif vu < HORIZON:
            out.append(('general', 'M03_NEAR_EXPIRY', f'生产许可有效期{ds(vu)}早于门禁后90天{ds(HORIZON)}'))
    if mc == 'M04' and 'valid_until' not in miss and vu:
        if vu < GATE:
            out.append(('general', 'M04_EXPIRED', '体系认证有效期不覆盖门禁日'))
        elif vu < HORIZON:
            out.append(('prompt', 'M04_NEAR_EXPIRY', '体系认证在门禁后90天内到期'))
    if mc == 'M05':
        if 'issue_date' not in miss and issue and issue < AS_OF - dt.timedelta(days=365):
            out.append(('fatal', 'M05_STALE', f'检测报告签发日{ds(issue)}超过12个月'))
        if 'test_standard' not in miss and std and std != '2024版':
            out.append(('fatal', 'M05_STD_VERSION', '检测标准版本不是2024版'))
    if mc == 'M09' and 'lease_until' not in miss and vu and vu < HORIZON:
        out.append(('general', 'M09_NEAR_EXPIRY', '厂房租赁有效期未覆盖门禁后90天'))
    if mc == 'M11' and 'template_version' not in miss and tpl and tpl != 'V2025.2':
        out.append(('fatal', 'M11_TEMPLATE', f'合规承诺书模板{tpl}，要求V2025.2'))
    if mc == 'M12' and 'template_version' not in miss and tpl and tpl != 'V2025.1':
        out.append(('general', 'M12_TEMPLATE', f'授权委托模板{tpl}，要求V2025.1'))
    return out

def max_sev(sevs):
    return max(sevs, key=lambda x: SEV_ORDER[x]) if sevs else ''

def time_status(sev):
    due = DUE[sev]
    od, rem = bd_overdue(due, AS_OF), bd_remaining(AS_OF, due)
    return ds(due), od, rem, ('已逾期' if od else '未逾期')

defects = []
for row in entries:
    missing_sevs = [FIELD_DEF[(row['material_code'], k)]['severity'] for k in row['missing_keys']]
    vdefs = validity_defects(row) if row['submitted'] else []
    row['validity_defects'] = vdefs
    all_sevs = missing_sevs + [x[0] for x in vdefs]
    row['missing_labels'] = '、'.join(FIELD_DEF[(row['material_code'], k)]['label'] for k in row['missing_keys'])
    row['required_fields'] = len(MATERIALS[row['material_code']][1])
    row['received_fields'] = row['required_fields'] - len(row['missing_keys'])
    row['severity'] = max_sev(all_sevs)
    row['status'] = {'': '完整通过', 'fatal': '致命缺口', 'general': '一般缺口', 'prompt': '提示缺口'}[row['severity']]
    for k in row['missing_keys']:
        fd = FIELD_DEF[(row['material_code'], k)]
        defects.append(OrderedDict([('supplier_id', row['supplier_id']), ('supplier_name', row['supplier_name']), ('material_code', row['material_code']), ('material_name', row['material_name']), ('defect_type', '字段缺失'), ('item', fd['label']), ('severity', fd['severity']), ('evidence', row['note'] or '接收台账字段为空')]))
    for sev, code, desc in vdefs:
        defects.append(OrderedDict([('supplier_id', row['supplier_id']), ('supplier_name', row['supplier_name']), ('material_code', row['material_code']), ('material_name', row['material_name']), ('defect_type', '版本/有效期'), ('item', code), ('severity', sev), ('evidence', desc)]))

# ============ 汇总 ============
TOTAL_INSTANCES = len(entries)
SUBMITTED = sum(1 for r in entries if r['submitted'])
UNSUBMITTED = TOTAL_INSTANCES - SUBMITTED
STATUS_COUNT = Counter(r['status'] for r in entries)
MISSING_BY_SEV = Counter(d['severity'] for d in defects if d['defect_type'] == '字段缺失')
VALID_BY_SEV = Counter(d['severity'] for d in defects if d['defect_type'] == '版本/有效期')
TOTAL_FIELD_CHECKS = len(SUPPLIERS) * FIELDS_PER_SUPPLIER
MISSING_FIELDS = sum(MISSING_BY_SEV.values())
RECEIVED_FIELDS = TOTAL_FIELD_CHECKS - MISSING_FIELDS
VALIDITY_DEFECTS = sum(VALID_BY_SEV.values())
OPEN_ROWS = TOTAL_INSTANCES - STATUS_COUNT['完整通过']

supplier_summary = []
for sid, sname, product, owner in SUPPLIERS:
    rows = [r for r in entries if r['supplier_id'] == sid]
    sc = Counter(r['status'] for r in rows)
    miss = sum(len(r['missing_keys']) for r in rows)
    req = sum(r['required_fields'] for r in rows)
    vd = sum(len(r['validity_defects']) for r in rows)
    gate = '红灯拦截' if sc['致命缺口'] else ('黄灯补正' if sc['一般缺口'] else '绿灯放行')
    supplier_summary.append(OrderedDict([
        ('supplier_id', sid), ('supplier_name', sname), ('product', product), ('owner', owner),
        ('submitted_rows', sum(1 for r in rows if r['submitted'])), ('unsubmitted_rows', sum(1 for r in rows if not r['submitted'])),
        ('complete_rows', sc['完整通过']), ('fatal_rows', sc['致命缺口']), ('general_rows', sc['一般缺口']), ('prompt_rows', sc['提示缺口']),
        ('required_fields', req), ('missing_fields', miss), ('received_fields', req - miss), ('field_completeness_pct', round((req - miss) / req * 100, 1)),
        ('validity_defects', vd), ('gate', gate),
    ]))
GATE_COUNT = Counter(s['gate'] for s in supplier_summary)

# 日期断言与数字勾稽断言
assert len(SUPPLIERS) == 8 and len(MATERIALS) == 12 and FIELDS_PER_SUPPLIER == 73
assert TOTAL_INSTANCES == 96 and TOTAL_FIELD_CHECKS == 584
assert FIRST_DUE.isoformat() == '2025-12-11' and DUE_LABEL == {'fatal': '2025-12-18', 'general': '2025-12-25', 'prompt': '2026-01-02'}
assert bd_overdue(FIRST_DUE, AS_OF) == 7 and bd_overdue(DUE['fatal'], AS_OF) == 2
assert bd_remaining(AS_OF, DUE['general']) == 3 and bd_remaining(AS_OF, DUE['prompt']) == 8 and bd_remaining(AS_OF, GATE) == 13
assert SUBMITTED == 91 and UNSUBMITTED == 5
assert STATUS_COUNT['完整通过'] == 66 and STATUS_COUNT['致命缺口'] == 6 and STATUS_COUNT['一般缺口'] == 11 and STATUS_COUNT['提示缺口'] == 13
assert sum(STATUS_COUNT.values()) == TOTAL_INSTANCES and OPEN_ROWS == 30
assert MISSING_BY_SEV == Counter({'general': 25, 'prompt': 24, 'fatal': 12}) and MISSING_FIELDS == 61
assert RECEIVED_FIELDS == 523 and RECEIVED_FIELDS + MISSING_FIELDS == TOTAL_FIELD_CHECKS
assert VALID_BY_SEV == Counter({'fatal': 3, 'general': 1}) and VALIDITY_DEFECTS == 4
assert GATE_COUNT == Counter({'绿灯放行': 3, '黄灯补正': 3, '红灯拦截': 2})
assert sum(s['missing_fields'] for s in supplier_summary) == MISSING_FIELDS

def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)

def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)

def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 118])

def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path

# ============ 附件01 批次范围与供应商清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '批次口径'
kv_sheet(ws, f'{BRAND} · {BATCH} 常规新材料供应商准入材料收集批次口径', [
    ('任务场景', '常规节奏、多家新材料供应商并行清单化收集；不适用紧急快速通道，也不涉及外文证照翻译公证'),
    ('基准日', ds(AS_OF)), ('材料齐套门禁日', ds(GATE)), ('有效期观察窗', f'{ds(GATE)}~{ds(HORIZON)}（门禁后90天）'),
    ('收集启动日', '2025-12-08'), ('工作日口径', '周一至周五；2026-01-01元旦不计工作日'),
    ('供应商范围', f'{len(SUPPLIERS)}家，全部适用同一套{len(MATERIALS)}类材料清单'),
    ('材料实例口径', f'{len(SUPPLIERS)}家×{len(MATERIALS)}类={TOTAL_INSTANCES}项；字段级校验{len(SUPPLIERS)}×{FIELDS_PER_SUPPLIER}={TOTAL_FIELD_CHECKS}个字段'),
])
ws = wb.create_sheet('供应商清单')
fill_sheet(ws, '8家新材料供应商清单', ['供应商ID', '供应商名称', '拟供材料/部件', '收集负责人'], SUPPLIERS, [10, 34, 36, 12])
ws = wb.create_sheet('并行责任矩阵')
fill_sheet(ws, '并行收集责任矩阵', ['负责人', '负责供应商', '供应商数', '日常动作', '升级路径'], [
    (o, '、'.join(s[0] for s in SUPPLIERS if s[3] == o), sum(1 for s in SUPPLIERS if s[3] == o), '每日17:00前更新接收台账；逾期项当日电话+邮件双通道催办', '致命逾期→供应链经理；连续2日无响应→品类负责人')
    for o in sorted(set(s[3] for s in SUPPLIERS))
], [12, 22, 10, 72, 62])
save(wb, ATT, '附件01_批次范围与供应商清单.xlsx')

# ============ 附件02 材料清单与字段级规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '材料清单'
mat_rows = []
for mc, (mn, fields, rule) in MATERIALS.items():
    c = Counter(f[2] for f in fields)
    mat_rows.append((mc, mn, len(fields), c['fatal'], c['general'], c['prompt'], '全部8家适用', rule))
fill_sheet(ws, '准入材料清单（12类，字段数与严重度）', ['材料代码', '材料名称', '字段数', '致命字段', '一般字段', '提示字段', '适用范围', '版本/有效期规则'], mat_rows, [9, 24, 8, 10, 10, 10, 14, 76])
ws = wb.create_sheet('字段级校验规则')
field_rows = [(mc, mn, key, label, SEV_NAME[sev], '缺失即按该严重度进入补齐清单；已提交但版本/有效期不符另计核验缺陷')
              for mc, (mn, fields, _) in MATERIALS.items() for key, label, sev in fields]
fill_sheet(ws, '字段级完整性校验规则（73个字段）', ['材料代码', '材料名称', '字段键', '字段名称', '缺失严重度', '校验口径'], field_rows, [9, 22, 22, 22, 11, 76])
ws = wb.create_sheet('门禁判定规则')
kv_sheet(ws, '完整性门禁判定规则', [
    ('材料项状态', '完整通过=无字段缺失且无版本/有效期缺陷；致命/一般/提示缺口按该项全部缺陷的最高严重度归类'),
    ('供应商红灯拦截', '任一材料项为致命缺口；不得进入资质初审，须每日升级'),
    ('供应商黄灯补正', '无致命缺口但任一材料项为一般缺口；可继续预审资料阅读，不得排正式审核'),
    ('供应商绿灯放行', '仅存在提示缺口或全部完整；可进入资质初审，提示项仍按T-5截止补齐'),
    ('分母口径', f'材料项分母={TOTAL_INSTANCES}；字段分母={TOTAL_FIELD_CHECKS}；供应商分母={len(SUPPLIERS)}'),
])
save(wb, ATT, '附件02_准入材料清单与字段规则.xlsx')

# ============ 附件03 材料收集台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '接收明细'
ledger_rows = []
for r in entries:
    ledger_rows.append((r['supplier_id'], r['supplier_name'], r['material_code'], r['material_name'], '已提交' if r['submitted'] else '未提交', r['submitted_date'], r['file_revision'], r['valid_until'], r['issue_date'], r['template_version'], r['standard_version'], r['required_fields'], r['received_fields'], len(r['missing_keys']), r['missing_labels'], r['note']))
fill_sheet(ws, f'材料收集台账（基准日{ds(AS_OF)}，96项原始接收记录）', ['供应商ID', '供应商名称', '材料代码', '材料名称', '提交状态', '提交日期', '文件修订', '有效期至', '签发/证据日期', '模板版本', '标准版本', '必填字段数', '已收字段数', '缺失字段数', '缺失字段', '原始备注'], ledger_rows, [9, 28, 9, 20, 9, 12, 9, 12, 13, 11, 10, 10, 10, 10, 48, 42])
ws = wb.create_sheet('口径说明')
kv_sheet(ws, '台账口径说明', [
    ('权威字段', '提交状态/提交日期/有效期至/签发或证据日期/模板版本/标准版本/缺失字段均为原始接收记录，不作为结论'),
    ('缺失字段', '未提交材料按该类材料全部必填字段缺失记录；部分提交材料按逐字段验收结果记录'),
    ('噪声说明', '原始备注只保留供应商反馈事实；门禁结论须由附件02规则与附件04核验规则重算'),
])
save(wb, ATT, '附件03_材料收集台账_20251222.xlsx')

# ============ 附件04 有效期与版本核验底册 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '核验规则'
ver_rows = [
    ('M01', '营业执照', '营业期限覆盖门禁日', '早于门禁日=致命', '国家企业信用信息公示系统截图'),
    ('M02', '法人身份证明', '身份证有效期覆盖门禁日', '早于门禁日=一般', '身份证正反面影像'),
    ('M03', '生产许可或备案凭证', f'有效期须覆盖{ds(GATE)}；覆盖门禁但早于{ds(HORIZON)}为临期', '过期=致命；临期=一般', '发证机关或许可公示平台'),
    ('M04', '质量管理体系认证', '有效期覆盖门禁日；门禁后90天内到期提示续证', '过期=一般；临期=提示', '认证机构官网查验'),
    ('M05', '产品检测报告', '签发日在基准日前12个月内；标准版本为2024版', '超期或版本不符=致命', 'CMA/CNAS实验室报告编号查验'),
    ('M09', '厂房权属或租赁证明', f'租赁有效期覆盖{ds(HORIZON)}', '未覆盖=一般', '产权证或租赁合同盖章件'),
    ('M11', '合规承诺书', '模板版本必须为V2025.2', '版本不符=致命', '法务模板库版本记录'),
    ('M12', '授权委托与联系人', '模板版本必须为V2025.1；授权期覆盖收集周期', '版本不符=一般', '法务模板库版本记录'),
]
fill_sheet(ws, '版本与有效期核验规则', ['材料代码', '材料名称', '核验规则', '缺陷分级', '核验证据'], ver_rows, [9, 24, 68, 34, 44])
ws = wb.create_sheet('模板版本登记')
fill_sheet(ws, '法务模板与检测标准版本登记', ['版本对象', '当前版本', '生效日期', '废止/前版', '权威来源'], [
    ('合规承诺书模板', 'V2025.2', '2025-10-01', 'V2025.1自2025-09-30后不得用于新批次', '法务模板库'),
    ('授权委托与联系人模板', 'V2025.1', '2025-09-15', '无', '法务模板库'),
    ('产品检测标准包', '2024版', '2025-01-01', '2023版报告不得作为新准入有效证据', '质量中心标准库'),
], [24, 14, 14, 54, 22])
ws = wb.create_sheet('外部核验口径')
kv_sheet(ws, '外部核验与留痕口径', [
    ('证照真实性', '营业执照/生产许可/体系认证均须保存查询日期、查询人、查询结果截图；本任务只判断材料收集完整性与证据有效性，不代替后续合规资质核验'),
    ('银行账户', '账户证明只核对户名一致性与字段完整性；打款验证属于创建供应商主数据环节'),
    ('边界', '本批次为境内常规新材料供应商；不采用紧急快速通道简化规则，不处理外文证照翻译公证'),
])
save(wb, ATT, '附件04_有效期与版本核验底册.xlsx')

# ============ 附件05 门禁与补齐时序规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '倒排日历'
fill_sheet(ws, '门禁倒排日历（工作日口径）', ['节点', '倒排口径', '日期', '基准日状态', '规则'], [
    ('首轮响应截止', '门禁日T-20工作日', ds(FIRST_DUE), f'已逾期{bd_overdue(FIRST_DUE, AS_OF)}个工作日', '未提交材料须在该日前至少提交首版'),
    ('致命项补齐截止', '门禁日T-15工作日', ds(DUE['fatal']), f'已逾期{bd_overdue(DUE["fatal"], AS_OF)}个工作日', '致命字段/版本/有效期缺陷不得带入正式审核'),
    ('一般项补齐截止', '门禁日T-10工作日', ds(DUE['general']), f'剩余{bd_remaining(AS_OF, DUE["general"])}个工作日', '一般缺陷补齐后才能排正式审核'),
    ('提示项补齐截止', '门禁日T-5工作日', ds(DUE['prompt']), f'剩余{bd_remaining(AS_OF, DUE["prompt"])}个工作日', '提示缺陷不阻塞初审但必须闭环'),
    ('材料齐套门禁', 'T0', ds(GATE), f'剩余{bd_remaining(AS_OF, GATE)}个工作日', '全量复核并冻结准入材料包'),
], [18, 20, 14, 22, 76])
ws = wb.create_sheet('分级补齐SLA')
fill_sheet(ws, '缺失项分级与补齐SLA', ['严重度', '定义', '补齐截止', '催办频率', '升级规则', '门禁影响'], [
    ('致命', '主体资格/生产许可/产品检测/账户主体/合规承诺等缺失或无效', ds(DUE['fatal']), '每日10:00+16:00', '基准日已逾期即升级供应链经理；连续2日无响应升级品类负责人', '红灯拦截，不得进入资质初审'),
    ('一般', '体系/税务/租赁/产能/联系人等影响审核排期的缺口', ds(DUE['general']), '每日17:00', '到期前2日未闭环升级供应链经理', '黄灯补正，不得排正式审核'),
    ('提示', '影像清晰度、辅助说明、非阻塞联系信息等瑕疵', ds(DUE['prompt']), '每2个工作日', '门禁日前未闭环升级质量专员', '不阻塞初审，但门禁前必须闭环'),
], [10, 68, 14, 20, 62, 46])
ws = wb.create_sheet('升级与会议节奏')
kv_sheet(ws, '并行收集升级与会议节奏', [
    ('每日例会', '工作日09:30，逐供应商过门禁矩阵；红灯项逐项给责任人、动作与下一时点'),
    ('计数口径', '剩余工作日按基准日次日起至截止日（含截止日）计数；逾期工作日按截止日次日起至基准日（含基准日）计数'),
    ('台账冻结', '每日18:00冻结当日接收台账；基准日之后新增材料只更新版本，不改写基准日快照'),
    ('升级门槛', '致命项逾期、首轮响应逾期、同一供应商一般项≥3项、同一材料跨2家以上共性缺失'),
    ('完成定义', '补齐不是收到文件即完成；必须通过字段级校验、版本/有效期核验并更新门禁矩阵'),
])
save(wb, ATT, '附件05_门禁与补齐时序规则.xlsx')

# ============ 交付物：材料收集门禁工作簿 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '收集结论总览'
kv_sheet(ws, f'{BRAND} · {BATCH} 供应商准入材料收集门禁结论（基准日{ds(AS_OF)}）', [
    ('总量', f'{len(SUPPLIERS)}家×{len(MATERIALS)}类={TOTAL_INSTANCES}项材料；字段级校验{TOTAL_FIELD_CHECKS}个字段'),
    ('提交进度', f'已提交{SUBMITTED}项（{pct1(SUBMITTED, TOTAL_INSTANCES)}%）；未提交{UNSUBMITTED}项（{pct1(UNSUBMITTED, TOTAL_INSTANCES)}%）'),
    ('完整度', f'完整通过{STATUS_COUNT["完整通过"]}项（{pct1(STATUS_COUNT["完整通过"], TOTAL_INSTANCES)}%）；开放缺口{OPEN_ROWS}项（致命{STATUS_COUNT["致命缺口"]}/一般{STATUS_COUNT["一般缺口"]}/提示{STATUS_COUNT["提示缺口"]}）'),
    ('字段完整性', f'已收{RECEIVED_FIELDS}/{TOTAL_FIELD_CHECKS}字段，完整率{pct1(RECEIVED_FIELDS, TOTAL_FIELD_CHECKS)}%；缺失{MISSING_FIELDS}字段（致命{MISSING_BY_SEV["fatal"]}/一般{MISSING_BY_SEV["general"]}/提示{MISSING_BY_SEV["prompt"]}）'),
    ('版本/有效期', f'{VALIDITY_DEFECTS}项缺陷：致命{VALID_BY_SEV["fatal"]}、一般{VALID_BY_SEV["general"]}'),
    ('供应商门禁', f'绿灯{GATE_COUNT["绿灯放行"]}家/黄灯{GATE_COUNT["黄灯补正"]}家/红灯{GATE_COUNT["红灯拦截"]}家'),
    ('门禁倒排', f'致命截止{ds(DUE["fatal"])}已逾期{bd_overdue(DUE["fatal"], AS_OF)}个工作日；一般截止{ds(DUE["general"])}剩余{bd_remaining(AS_OF, DUE["general"])}个工作日；提示截止{ds(DUE["prompt"])}剩余{bd_remaining(AS_OF, DUE["prompt"])}个工作日；门禁剩余{bd_remaining(AS_OF, GATE)}个工作日'),
])
ws = wb.create_sheet('供应商门禁矩阵')
sum_rows = [(s['supplier_id'], s['supplier_name'], s['product'], s['owner'], s['submitted_rows'], s['unsubmitted_rows'], s['complete_rows'], s['fatal_rows'], s['general_rows'], s['prompt_rows'], f"{s['received_fields']}/{s['required_fields']}={s['field_completeness_pct']}%", s['validity_defects'], s['gate']) for s in supplier_summary]
fill_sheet(ws, '多家供应商并行门禁矩阵', ['供应商ID', '供应商名称', '拟供材料/部件', '负责人', '已提交项', '未提交项', '完整通过项', '致命缺口项', '一般缺口项', '提示缺口项', '字段完整性', '版本/有效期缺陷', '门禁结论'], sum_rows, [9, 29, 31, 9, 9, 9, 10, 10, 10, 10, 20, 15, 12])
ws = wb.create_sheet('材料状态矩阵')
mark = {'完整通过': '通', '致命缺口': '致', '一般缺口': '一', '提示缺口': '提'}
mat_headers = ['材料代码', '材料名称'] + [s[0] for s in SUPPLIERS] + ['致命项', '一般项', '提示项', '完整项']
mat_matrix = []
for mc, (mn, _, _) in MATERIALS.items():
    rows = [r for r in entries if r['material_code'] == mc]
    cnt = Counter(r['status'] for r in rows)
    mat_matrix.append((mc, mn, *[mark[r['status']] for r in rows], cnt['致命缺口'], cnt['一般缺口'], cnt['提示缺口'], cnt['完整通过']))
fill_sheet(ws, '12类材料×8家供应商状态矩阵（通/提/一/致）', mat_headers, mat_matrix, [9, 24] + [7] * 8 + [8, 8, 8, 8])
ws = wb.create_sheet('字段完整性明细')
detail_rows = [(r['supplier_id'], r['material_code'], r['material_name'], '已提交' if r['submitted'] else '未提交', r['required_fields'], r['received_fields'], len(r['missing_keys']), r['missing_labels'] or '—', len(r['validity_defects']), r['status']) for r in entries]
fill_sheet(ws, '96项材料字段完整性明细', ['供应商ID', '材料代码', '材料名称', '提交状态', '必填字段', '已收字段', '缺失字段数', '缺失字段', '版本/有效期缺陷数', '材料项状态'], detail_rows, [9, 9, 22, 10, 9, 9, 10, 64, 16, 12])
ws = wb.create_sheet('缺失项分级清单')
def_rows = []
for i, d in enumerate(defects, 1):
    due, od, rem, ts = time_status(d['severity'])
    def_rows.append((i, d['supplier_id'], d['supplier_name'], d['material_code'], d['material_name'], d['defect_type'], d['item'], SEV_NAME[d['severity']], due, ts if od else f'剩余{rem}个工作日', d['evidence']))
fill_sheet(ws, f'字段缺失与版本/有效期缺陷清单（{len(defects)}个缺陷事件）', ['序号', '供应商ID', '供应商名称', '材料代码', '材料名称', '缺陷类型', '缺陷项', '严重度', '补齐截止', '基准日状态', '证据/说明'], def_rows, [7, 9, 28, 9, 21, 14, 24, 9, 12, 18, 64])
ws = wb.create_sheet('补齐时序倒排')
open_rows = [r for r in entries if r['status'] != '完整通过']
plan_rows = []
for r in sorted(open_rows, key=lambda x: (-SEV_ORDER[x['severity']], x['supplier_id'], x['material_code'])):
    due, od, rem, ts = time_status(r['severity'])
    first = f'首轮响应逾期{bd_overdue(FIRST_DUE, AS_OF)}个工作日；' if not r['submitted'] else ''
    action = {'fatal': '负责人每日双时段催办并升级供应链经理；补齐后当日复核', 'general': '负责人每日17:00催办；到期前2日未闭环升级', 'prompt': '每2个工作日提醒；门禁前闭环'}[r['severity']]
    plan_rows.append((r['supplier_id'], r['supplier_name'], r['material_code'], r['material_name'], SEV_NAME[r['severity']], first + (ts if od else f'剩余{rem}个工作日'), due, r['owner'], action, '补齐+复核通过后才可更新门禁状态'))
fill_sheet(ws, f'开放材料项补齐倒排（{len(open_rows)}项）', ['供应商ID', '供应商名称', '材料代码', '材料名称', '最高严重度', '基准日状态', '补齐截止', '负责人', '补齐动作', '闭环标准'], plan_rows, [9, 28, 9, 21, 10, 34, 12, 9, 70, 46])
ws = wb.create_sheet('并行进度矩阵')
prog_rows = []
for s in supplier_summary:
    total_rows = len(MATERIALS)
    prog_rows.append((s['supplier_id'], s['supplier_name'], s['owner'], f"{s['submitted_rows']}/{total_rows}={pct1(s['submitted_rows'], total_rows)}%", f"{s['complete_rows']}/{total_rows}={pct1(s['complete_rows'], total_rows)}%", s['fatal_rows'], s['general_rows'], s['prompt_rows'], s['gate'], '红灯每日升级' if s['gate'] == '红灯拦截' else ('黄灯逐日盯办' if s['gate'] == '黄灯补正' else '提示项门禁前闭环')))
fill_sheet(ws, '多家供应商并行收集进度矩阵', ['供应商ID', '供应商名称', '负责人', '提交率', '完整率', '致命项', '一般项', '提示项', '门禁灯', '管理动作'], prog_rows, [9, 29, 9, 16, 16, 8, 8, 8, 11, 40])
ws = wb.create_sheet('版本有效期核验')
ver_defect_rows = []
for d in defects:
    if d['defect_type'] == '版本/有效期':
        due, od, rem, ts = time_status(d['severity'])
        ver_defect_rows.append((d['supplier_id'], d['supplier_name'], d['material_code'], d['material_name'], d['item'], SEV_NAME[d['severity']], d['evidence'], due, ts if od else f'剩余{rem}个工作日'))
fill_sheet(ws, f'版本/有效期核验缺陷（{len(ver_defect_rows)}项）', ['供应商ID', '供应商名称', '材料代码', '材料名称', '规则编号', '严重度', '缺陷说明', '补齐截止', '基准日状态'], ver_defect_rows, [9, 28, 9, 22, 18, 9, 72, 12, 18])
ws = wb.create_sheet('验收与监控')
fill_sheet(ws, '验收标准与监控机制', ['类别', '检查点/KPI', '目标/阈值', '频率'], [
    ('验收', '总量口径复核', f'{len(SUPPLIERS)}×{len(MATERIALS)}={TOTAL_INSTANCES}项；{len(SUPPLIERS)}×{FIELDS_PER_SUPPLIER}={TOTAL_FIELD_CHECKS}字段', '每次更新'),
    ('验收', '门禁矩阵复核', '致命/一般/提示状态与字段明细、版本核验逐行一致', '每日'),
    ('监控', '提交率', f'基准日{SUBMITTED}/{TOTAL_INSTANCES}={pct1(SUBMITTED, TOTAL_INSTANCES)}%；门禁日目标100%', '每日'),
    ('监控', '字段完整率', f'基准日{RECEIVED_FIELDS}/{TOTAL_FIELD_CHECKS}={pct1(RECEIVED_FIELDS, TOTAL_FIELD_CHECKS)}%；门禁日目标100%', '每日'),
    ('监控', '红灯供应商数', f'基准日{GATE_COUNT["红灯拦截"]}家；{ds(DUE["fatal"])}后目标0家', '每日'),
    ('监控', '首轮响应逾期项', f'{UNSUBMITTED}项未提交均已逾期{bd_overdue(FIRST_DUE, AS_OF)}个工作日；目标0项', '每日'),
    ('场景边界', '常规批量收集口径', '不启用紧急快速通道简化材料；不纳入外文证照翻译公证任务', '每次评审'),
], [12, 28, 88, 14])
save(wb, DEL, 'ONB-2026-03供应商准入材料收集门禁工作簿.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('meta', OrderedDict([('brand', BRAND), ('batch', BATCH), ('as_of', ds(AS_OF)), ('gate_date', ds(GATE)), ('expiry_horizon', ds(HORIZON)), ('holidays', sorted(ds(x) for x in HOLIDAYS)), ('scenario', '常规新材料供应商清单化收集+完整性门禁+缺失项补齐时序')])),
    ('scope', OrderedDict([('suppliers', len(SUPPLIERS)), ('material_types', len(MATERIALS)), ('material_instances', TOTAL_INSTANCES), ('field_types_per_supplier', FIELDS_PER_SUPPLIER), ('field_checks_total', TOTAL_FIELD_CHECKS)])),
    ('collection', OrderedDict([('submitted_rows', SUBMITTED), ('unsubmitted_rows', UNSUBMITTED), ('submitted_pct', pct1(SUBMITTED, TOTAL_INSTANCES)), ('complete_rows', STATUS_COUNT['完整通过']), ('open_rows', OPEN_ROWS), ('complete_pct', pct1(STATUS_COUNT['完整通过'], TOTAL_INSTANCES)), ('row_status_counts', dict(STATUS_COUNT))])),
    ('fields', OrderedDict([('received', RECEIVED_FIELDS), ('missing', MISSING_FIELDS), ('completeness_pct', pct1(RECEIVED_FIELDS, TOTAL_FIELD_CHECKS)), ('missing_by_severity', dict(MISSING_BY_SEV))])),
    ('validity', OrderedDict([('defects', VALIDITY_DEFECTS), ('by_severity', dict(VALID_BY_SEV)), ('details', [{'supplier': d['supplier_id'], 'material': d['material_code'], 'item': d['item'], 'severity': d['severity'], 'evidence': d['evidence']} for d in defects if d['defect_type'] == '版本/有效期'])])),
    ('gate', OrderedDict([('counts', dict(GATE_COUNT)), ('suppliers', {s['supplier_id']: {'gate': s['gate'], 'complete_rows': s['complete_rows'], 'fatal_rows': s['fatal_rows'], 'general_rows': s['general_rows'], 'prompt_rows': s['prompt_rows'], 'field_completeness_pct': s['field_completeness_pct']} for s in supplier_summary})])),
    ('timeline', OrderedDict([('first_response_due', ds(FIRST_DUE)), ('first_response_overdue_workdays', bd_overdue(FIRST_DUE, AS_OF)), ('fatal_due', ds(DUE['fatal'])), ('fatal_overdue_workdays', bd_overdue(DUE['fatal'], AS_OF)), ('general_due', ds(DUE['general'])), ('general_remaining_workdays', bd_remaining(AS_OF, DUE['general'])), ('prompt_due', ds(DUE['prompt'])), ('prompt_remaining_workdays', bd_remaining(AS_OF, DUE['prompt'])), ('gate_remaining_workdays', bd_remaining(AS_OF, GATE))])),
    ('assertions', OrderedDict([('instance_check', '8×12=96'), ('field_check', '8×73=584'), ('field_balance', '523+61=584'), ('row_status_balance', '66+6+11+13=96'), ('gate_balance', '3+3+2=8'), ('missing_balance', '12+25+24=61'), ('validity_balance', '3+1=4')])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; rows', TOTAL_INSTANCES, 'fields', TOTAL_FIELD_CHECKS, 'missing', MISSING_FIELDS, 'gate', dict(GATE_COUNT))
