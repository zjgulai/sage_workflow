#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037497003560747 核验供应商合规资质（P1 meta_hit=true）
# 场景：棉朵BloomBaby喂养类目 BF-150奶瓶 / SC-250学饮杯食品接触材料供应商核验。
#       主线：生产许可证+检测报告双证勾稽、报告批次效期联动、CMA/CNAS资质核验、一票否决。
# 数字全部由本脚本重算并断言：证照天数、报告效期、分级名单、批次覆盖率、冻结/留置数量。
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

BRAND = '棉朵BloomBaby'
BASELINE = date(2026, 1, 15)
SUPPLY_START = date(2026, 2, 1)
SUPPLY_END = date(2026, 6, 30)
LICENSE_WARN_DAYS = 120
REPORT_WARN_DAYS = 90
REPORT_VALID_MONTHS = 24
CORRECTION_WORKDAYS = 15


def d(s):
    return date.fromisoformat(s)


def fmt(dt):
    return dt.isoformat() if isinstance(dt, date) else str(dt)


def add_months(day, months):
    month = day.month - 1 + months
    year = day.year + month // 12
    month = month % 12 + 1
    month_days = [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                  31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    return date(year, month, min(day.day, month_days[month - 1]))


def add_workdays(start, n):
    cur = start
    added = 0
    while added < n:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            added += 1
    return cur


CORRECTION_DEADLINE = add_workdays(BASELINE, CORRECTION_WORKDAYS)
assert CORRECTION_DEADLINE == date(2026, 2, 5)

PLASTIC_STANDARDS = ['GB 4806.1-2016', 'GB 4806.7-2023', 'GB 9685-2016']
SILICONE_STANDARDS = ['GB 4806.1-2016', 'GB 4806.11-2016', 'GB 9685-2016']
MATERIAL_GROUP = {
    'PP': '塑料',
    'PPSU': '塑料',
    'Tritan': '塑料',
    '硅橡胶': '硅橡胶',
}
REQUIRED_STANDARDS = {
    '塑料': PLASTIC_STANDARDS,
    '硅橡胶': SILICONE_STANDARDS,
}

# ============ 输入事实：供应商与生产许可证申报 ============
# license_products/license_materials 是附件02对证载范围的结构化摘录，不是结论。
SUPPLIERS = [
    dict(id='FCM-01', name='杭州晶哺新材料有限公司', supply_role='BF-150 PPSU瓶身+硅橡胶奶嘴', supplier_status='在供',
         products=['奶瓶'], materials=['PPSU', '硅橡胶'],
         license_no='(浙)XK16-204-31001', license_issue='2023-09-01', license_expiry='2028-08-31',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿奶瓶、学饮杯；接触食品层材质：PPSU/PP）；工具（硅橡胶奶嘴、吸嘴及密封件）',
         license_products=['奶瓶', '学饮杯'], license_materials=['PPSU', 'PP', '硅橡胶'],
         official_status='有效', official_note='登记状态有效，证载范围与申报一致'),
    dict(id='FCM-02', name='宁波安睿婴童用品有限公司', supply_role='BF-150 PP瓶身+旋盖', supplier_status='在供',
         products=['奶瓶'], materials=['PP'],
         license_no='(浙)XK16-204-32018', license_issue='2021-04-21', license_expiry='2026-04-20',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿奶瓶；接触食品层材质：PP）；工具（奶瓶旋盖及塑料配件）',
         license_products=['奶瓶'], license_materials=['PP'],
         official_status='有效', official_note='登记状态有效；2026-04-20到期'),
    dict(id='FCM-03', name='台州贝饮科技有限公司', supply_role='SC-250 Tritan杯身+PP杯盖', supplier_status='拟供',
         products=['学饮杯'], materials=['Tritan', 'PP'],
         license_no='(浙)XK16-204-33027', license_issue='2022-10-01', license_expiry='2027-09-30',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿学饮杯；接触食品层材质：Tritan/PP）',
         license_products=['学饮杯'], license_materials=['Tritan', 'PP'],
         official_status='有效', official_note='登记状态有效，证载范围与申报一致'),
    dict(id='FCM-04', name='苏州柔硅胶制品有限公司', supply_role='BF-150/SC-250硅橡胶奶嘴、吸嘴', supplier_status='在供',
         products=['奶瓶', '学饮杯'], materials=['硅橡胶'],
         license_no='(苏)XK16-204-41016', license_issue='2022-07-01', license_expiry='2027-06-30',
         license_scope_text='工具（食品接触用硅橡胶奶嘴、吸嘴、密封圈；适配婴幼儿奶瓶、学饮杯）',
         license_products=['奶瓶', '学饮杯'], license_materials=['硅橡胶'],
         official_status='有效', official_note='登记状态有效，证载范围与申报一致'),
    dict(id='FCM-05', name='东莞童安塑业有限公司', supply_role='BF-150 PP瓶身', supplier_status='拟供',
         products=['奶瓶'], materials=['PP'],
         license_no='(粤)XK16-204-51022', license_issue='2023-01-01', license_expiry='2027-12-31',
         license_scope_text='工具（食品接触用塑料餐饮具；接触食品层材质：PP）',
         license_products=['餐饮具'], license_materials=['PP'],
         official_status='有效', official_note='登记状态有效；证载范围为普通餐饮具'),
    dict(id='FCM-06', name='广州益杯轻工有限公司', supply_role='SC-250 PP杯身+杯盖', supplier_status='在供',
         products=['学饮杯'], materials=['PP'],
         license_no='(粤)XK16-204-52011', license_issue='2023-04-01', license_expiry='2028-03-31',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿学饮杯；接触食品层材质：PP）',
         license_products=['学饮杯'], license_materials=['PP'],
         official_status='有效', official_note='登记状态有效，证载范围与申报一致'),
    dict(id='FCM-07', name='上海淳材料技有限公司', supply_role='BF-150 PPSU瓶身', supplier_status='拟供',
         products=['奶瓶'], materials=['PPSU'],
         license_no='(沪)XK16-204-61009', license_issue='2022-06-01', license_expiry='2027-05-31',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿奶瓶；接触食品层材质：PPSU）',
         license_products=['奶瓶'], license_materials=['PPSU'],
         official_status='无此证号', official_note='许可登记库无此证号；申报件二维码跳转页面与官方模板不一致'),
    dict(id='FCM-08', name='青岛启萌制品有限公司', supply_role='SC-250 Tritan杯身', supplier_status='在供',
         products=['学饮杯'], materials=['Tritan'],
         license_no='(鲁)XK16-204-71014', license_issue='2022-11-01', license_expiry='2027-10-31',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿学饮杯；接触食品层材质：Tritan）',
         license_products=['学饮杯'], license_materials=['Tritan'],
         official_status='有效', official_note='登记状态有效，证载范围与申报一致'),
    dict(id='FCM-09', name='无锡卫源新材料有限公司', supply_role='BF-150 PP瓶身+硅橡胶奶嘴', supplier_status='拟供',
         products=['奶瓶'], materials=['PP', '硅橡胶'],
         license_no='(苏)XK16-204-42031', license_issue='2023-02-01', license_expiry='2028-01-31',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿奶瓶；接触食品层材质：PP）；工具（硅橡胶奶嘴及密封件）',
         license_products=['奶瓶'], license_materials=['PP', '硅橡胶'],
         official_status='有效', official_note='登记状态有效，证载范围与申报一致'),
    dict(id='FCM-10', name='佛山亲杯实业有限公司', supply_role='SC-250 PP杯身+硅橡胶吸嘴', supplier_status='在供',
         products=['学饮杯'], materials=['PP', '硅橡胶'],
         license_no='(粤)XK16-204-53008', license_issue='2022-12-01', license_expiry='2027-11-30',
         license_scope_text='容器（食品接触用特定塑料容器：婴幼儿学饮杯；接触食品层材质：PP）；工具（硅橡胶吸嘴及密封件）',
         license_products=['学饮杯'], license_materials=['PP', '硅橡胶'],
         official_status='有效', official_note='登记状态有效，证载范围与申报一致'),
]

# ============ 输入事实：检测报告 ============
# 内部效期不在原始报告上载明；由 issue_date + 24个月 - 1日 推导。
REPORTS = [
    dict(report_id='R0101', supplier_id='FCM-01', report_no='ZHJ-FCM-20240810-011', materials=['PPSU'], products=['奶瓶'],
         sample_desc='BF-150 PPSU瓶身', standards=PLASTIC_STANDARDS, issue_date='2024-08-10',
         lab='中杭食品接触材料检测中心', cma_no='202319110001', cma_status='有效', cnas_no='L18101', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0101']),
    dict(report_id='R0102', supplier_id='FCM-01', report_no='ZHJ-FCM-20240905-018', materials=['硅橡胶'], products=['奶瓶'],
         sample_desc='BF-150硅橡胶奶嘴', standards=SILICONE_STANDARDS, issue_date='2024-09-05',
         lab='中杭食品接触材料检测中心', cma_no='202319110001', cma_status='有效', cnas_no='L18101', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0102']),
    dict(report_id='R0201', supplier_id='FCM-02', report_no='YZ-FCM-20240406-006', materials=['PP'], products=['奶瓶'],
         sample_desc='BF-150 PP瓶身与旋盖', standards=PLASTIC_STANDARDS, issue_date='2024-04-06',
         lab='甬准婴童用品检测实验室', cma_no='202320220002', cma_status='有效', cnas_no='L19202', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0201', 'B0202']),
    dict(report_id='R0301', supplier_id='FCM-03', report_no='TZ-FCM-20241120-013', materials=['Tritan', 'PP'], products=['学饮杯'],
         sample_desc='SC-250 Tritan杯身与PP杯盖', standards=['GB 4806.1-2016', 'GB 4806.7-2016', 'GB 9685-2016'], issue_date='2024-11-20',
         lab='中杭食品接触材料检测中心', cma_no='202319110001', cma_status='有效', cnas_no='L18101', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0301', 'B0302']),
    dict(report_id='R0401', supplier_id='FCM-04', report_no='SJ-FCM-20241015-021', materials=['硅橡胶'], products=['奶瓶', '学饮杯'],
         sample_desc='硅橡胶奶嘴/吸嘴共用件', standards=SILICONE_STANDARDS, issue_date='2024-10-15',
         lab='苏洁材料安全检测中心', cma_no='202218330003', cma_status='有效', cnas_no='', cnas_status='未获认可',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0401', 'B0402']),
    dict(report_id='R0501', supplier_id='FCM-05', report_no='YX-FCM-20250301-009', materials=['PP'], products=['奶瓶'],
         sample_desc='BF-150 PP瓶身', standards=PLASTIC_STANDARDS, issue_date='2025-03-01',
         lab='粤信食品相关产品检测院', cma_no='202419440004', cma_status='有效', cnas_no='L20404', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0501']),
    dict(report_id='R0601', supplier_id='FCM-06', report_no='YX-FCM-20240910-016', materials=['PP'], products=['学饮杯'],
         sample_desc='SC-250 PP杯身与杯盖', standards=PLASTIC_STANDARDS, issue_date='2024-09-10',
         lab='粤信食品相关产品检测院', cma_no='202419440004', cma_status='有效', cnas_no='L20404', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0601', 'B0602']),
    dict(report_id='R0701', supplier_id='FCM-07', report_no='ZHJ-FCM-20250110-004', materials=['PPSU'], products=['奶瓶'],
         sample_desc='BF-150 PPSU瓶身', standards=PLASTIC_STANDARDS, issue_date='2025-01-10',
         lab='中杭食品接触材料检测中心', cma_no='202319110001', cma_status='有效', cnas_no='L18101', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0701']),
    dict(report_id='R0801', supplier_id='FCM-08', report_no='LD-FCM-20231221-019', materials=['Tritan'], products=['学饮杯'],
         sample_desc='SC-250 Tritan杯身', standards=PLASTIC_STANDARDS, issue_date='2023-12-21',
         lab='鲁东消费品检测中心', cma_no='202321550005', cma_status='有效', cnas_no='L21505', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0801', 'B0802']),
    dict(report_id='R0901', supplier_id='FCM-09', report_no='SJ-FCM-20241101-011', materials=['PP'], products=['奶瓶'],
         sample_desc='BF-150 PP瓶身', standards=PLASTIC_STANDARDS, issue_date='2024-11-01',
         lab='苏洁材料安全检测中心', cma_no='202218330003', cma_status='有效', cnas_no='L17303', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0901']),
    dict(report_id='R0902', supplier_id='FCM-09', report_no='SJ-FCM-20241205-026', materials=['硅橡胶'], products=['奶瓶'],
         sample_desc='BF-150硅橡胶奶嘴', standards=SILICONE_STANDARDS, issue_date='2024-12-05',
         lab='苏洁材料安全检测中心', cma_no='202218330003', cma_status='有效', cnas_no='L17303', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B0902']),
    dict(report_id='R1001', supplier_id='FCM-10', report_no='YX-FCM-20250215-008', materials=['PP'], products=['学饮杯'],
         sample_desc='SC-250 PP杯身', standards=PLASTIC_STANDARDS, issue_date='2025-02-15',
         lab='粤信食品相关产品检测院', cma_no='202419440004', cma_status='有效', cnas_no='L20404', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B1001']),
    dict(report_id='R1002', supplier_id='FCM-10', report_no='YX-FCM-20250120-014', materials=['硅橡胶'], products=['学饮杯'],
         sample_desc='SC-250硅橡胶吸嘴', standards=SILICONE_STANDARDS, issue_date='2025-01-20',
         lab='粤信食品相关产品检测院', cma_no='202419440004', cma_status='有效', cnas_no='L20404', cnas_status='有效',
         seal_match=True, authentic=True, conclusion='合格', covered_batches=['B1002']),
]

# ============ 输入事实：供货批次 ============
BATCHES = [
    dict(batch_id='B0101', supplier_id='FCM-01', sku='BF-150', product='奶瓶', component='瓶身', material='PPSU', production_date='2026-01-05', ship_date='2026-01-22', qty=6000, report_id='R0101', status='计划发货'),
    dict(batch_id='B0102', supplier_id='FCM-01', sku='BF-150', product='奶瓶', component='奶嘴', material='硅橡胶', production_date='2026-01-05', ship_date='2026-01-22', qty=6000, report_id='R0102', status='计划发货'),
    dict(batch_id='B0201', supplier_id='FCM-02', sku='BF-150', product='奶瓶', component='瓶身', material='PP', production_date='2026-01-08', ship_date='2026-01-25', qty=8000, report_id='R0201', status='计划发货'),
    dict(batch_id='B0202', supplier_id='FCM-02', sku='BF-150', product='奶瓶', component='旋盖', material='PP', production_date='2026-01-08', ship_date='2026-01-25', qty=8000, report_id='R0201', status='计划发货'),
    dict(batch_id='B0301', supplier_id='FCM-03', sku='SC-250', product='学饮杯', component='杯身', material='Tritan', production_date='2026-01-09', ship_date='2026-01-28', qty=7000, report_id='R0301', status='计划发货'),
    dict(batch_id='B0302', supplier_id='FCM-03', sku='SC-250', product='学饮杯', component='杯盖', material='PP', production_date='2026-01-09', ship_date='2026-01-28', qty=7000, report_id='R0301', status='计划发货'),
    dict(batch_id='B0401', supplier_id='FCM-04', sku='BF-150', product='奶瓶', component='奶嘴', material='硅橡胶', production_date='2026-01-06', ship_date='2026-01-24', qty=10000, report_id='R0401', status='计划发货'),
    dict(batch_id='B0402', supplier_id='FCM-04', sku='SC-250', product='学饮杯', component='吸嘴', material='硅橡胶', production_date='2026-01-06', ship_date='2026-01-24', qty=9000, report_id='R0401', status='计划发货'),
    dict(batch_id='B0501', supplier_id='FCM-05', sku='BF-150', product='奶瓶', component='瓶身', material='PP', production_date='2026-01-07', ship_date='2026-01-26', qty=12000, report_id='R0501', status='计划发货'),
    dict(batch_id='B0601', supplier_id='FCM-06', sku='SC-250', product='学饮杯', component='杯身', material='PP', production_date='2026-01-04', ship_date='2026-01-21', qty=9000, report_id='R0601', status='计划发货'),
    dict(batch_id='B0602', supplier_id='FCM-06', sku='SC-250', product='学饮杯', component='杯盖', material='PP', production_date='2026-01-04', ship_date='2026-01-21', qty=9000, report_id='R0601', status='计划发货'),
    dict(batch_id='B0701', supplier_id='FCM-07', sku='BF-150', product='奶瓶', component='瓶身', material='PPSU', production_date='2026-01-10', ship_date='2026-01-29', qty=8000, report_id='R0701', status='计划发货'),
    dict(batch_id='B0801', supplier_id='FCM-08', sku='SC-250', product='学饮杯', component='杯身', material='Tritan', production_date='2025-12-28', ship_date='2026-01-06', qty=5000, report_id='R0801', status='已入库'),
    dict(batch_id='B0802', supplier_id='FCM-08', sku='SC-250', product='学饮杯', component='杯身', material='Tritan', production_date='2026-01-08', ship_date='2026-01-13', qty=7000, report_id='R0801', status='在途'),
    dict(batch_id='B0901', supplier_id='FCM-09', sku='BF-150', product='奶瓶', component='瓶身', material='PP', production_date='2026-01-03', ship_date='2026-01-20', qty=6000, report_id='R0901', status='计划发货'),
    dict(batch_id='B0902', supplier_id='FCM-09', sku='BF-150', product='奶瓶', component='奶嘴', material='硅橡胶', production_date='2026-01-03', ship_date='2026-01-20', qty=6000, report_id='R0902', status='计划发货'),
    dict(batch_id='B0903', supplier_id='FCM-09', sku='BF-150', product='奶瓶', component='瓶身', material='PP', production_date='2026-01-12', ship_date='2026-01-30', qty=4000, report_id='R0901', status='计划发货'),
    dict(batch_id='B1001', supplier_id='FCM-10', sku='SC-250', product='学饮杯', component='杯身', material='PP', production_date='2026-01-06', ship_date='2026-01-23', qty=8000, report_id='R1001', status='计划发货'),
    dict(batch_id='B1002', supplier_id='FCM-10', sku='SC-250', product='学饮杯', component='吸嘴', material='硅橡胶', production_date='2026-01-06', ship_date='2026-01-23', qty=8000, report_id='R1002', status='计划发货'),
]

RECALLS = [
    dict(supplier_id='FCM-01', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-02', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-03', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-04', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-05', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-06', recall_status='有记录已闭环', detail='2024-09标签警示语缺失召回；2024-10-20完成整改并监管闭环；非食品接触迁移安全问题', unresolved=False),
    dict(supplier_id='FCM-07', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-08', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-09', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
    dict(supplier_id='FCM-10', recall_status='无记录', detail='近36个月无召回/行政处罚记录', unresolved=False),
]

SUP_BY_ID = {s['id']: s for s in SUPPLIERS}
REP_BY_ID = {r['report_id']: r for r in REPORTS}
BATCHES_BY_SUP = {}
for b in BATCHES:
    BATCHES_BY_SUP.setdefault(b['supplier_id'], []).append(b)
REPORTS_BY_SUP = {}
for r in REPORTS:
    REPORTS_BY_SUP.setdefault(r['supplier_id'], []).append(r)
RECALL_BY_SUP = {r['supplier_id']: r for r in RECALLS}

# ============ 重算：报告效期、标准适用与批次联动 ============
for r in REPORTS:
    r['issue'] = d(r['issue_date'])
    r['valid_until'] = add_months(r['issue'], REPORT_VALID_MONTHS) - timedelta(days=1)
    r['days_to_expiry'] = (r['valid_until'] - BASELINE).days
    required = sorted({std for m in r['materials'] for std in REQUIRED_STANDARDS[MATERIAL_GROUP[m]]})
    r['required_standards'] = required
    r['missing_standards'] = [x for x in required if x not in r['standards']]
    r['standard_ok'] = not r['missing_standards']
    r['cma_ok'] = r['cma_status'] == '有效'
    r['cnas_ok'] = r['cnas_status'] == '有效'
    r['report_authentic_ok'] = bool(r['authentic'] and r['seal_match'])
    r['expired_at_baseline'] = r['valid_until'] < BASELINE
    r['warning_at_baseline'] = (not r['expired_at_baseline']) and r['days_to_expiry'] <= REPORT_WARN_DAYS

for b in BATCHES:
    b['production'] = d(b['production_date'])
    b['ship'] = d(b['ship_date'])
    r = REP_BY_ID[b['report_id']]
    b['report'] = r
    b['coverage_linked'] = b['batch_id'] in r['covered_batches']
    b['material_match'] = b['material'] in r['materials']
    b['product_match'] = b['product'] in r['products']
    b['report_expired_at_ship'] = r['valid_until'] < b['ship']
    b['report_warning_at_ship'] = (not b['report_expired_at_ship']) and (r['valid_until'] - b['ship']).days <= REPORT_WARN_DAYS
    b['report_standard_ok'] = r['standard_ok']
    b['report_conclusion_ok'] = r['conclusion'] == '合格'
    b['batch_evidence_effective'] = (b['coverage_linked'] and b['material_match'] and b['product_match']
                                    and not b['report_expired_at_ship'] and b['report_standard_ok']
                                    and b['report_conclusion_ok'] and r['cma_ok'] and r['cnas_ok'] and r['report_authentic_ok'])

for s in SUPPLIERS:
    s['license_issue_dt'] = d(s['license_issue'])
    s['license_expiry_dt'] = d(s['license_expiry'])
    s['license_days_to_expiry'] = (s['license_expiry_dt'] - BASELINE).days
    s['license_expired'] = s['license_expiry_dt'] < BASELINE
    s['license_warning'] = (not s['license_expired']) and s['license_days_to_expiry'] <= LICENSE_WARN_DAYS
    s['missing_license_products'] = [p for p in s['products'] if p not in s['license_products']]
    s['missing_license_materials'] = [m for m in s['materials'] if m not in s['license_materials']]
    s['license_scope_ok'] = not s['missing_license_products'] and not s['missing_license_materials']

# ============ 重算：分级结论 ============
def add_issue(lst, code, text):
    if not any(x['code'] == code and x['text'] == text for x in lst):
        lst.append({'code': code, 'text': text})


RESULTS = {}
for s in SUPPLIERS:
    sid = s['id']
    veto, correction = [], []
    # 许可证真实性与有效期
    if s['official_status'] != '有效':
        add_issue(veto, 'V1', f"生产许可证官方查验为「{s['official_status']}」：{s['official_note']}")
    elif s['license_expired']:
        add_issue(veto, 'V1', f"生产许可证已于{s['license_expiry']}到期，基准日无效")
    # 证载范围覆盖
    if s['official_status'] == '有效' and not s['license_scope_ok']:
        miss = []
        if s['missing_license_products']:
            miss.append('产品=' + '/'.join(s['missing_license_products']))
        if s['missing_license_materials']:
            miss.append('材质=' + '/'.join(s['missing_license_materials']))
        add_issue(veto, 'V2', '证载范围未覆盖供货范围（' + '；'.join(miss) + '）仍申报供货')
    # 许可证临期补正
    if not veto and s['license_warning']:
        add_issue(correction, 'C-LIC-EXP', f"生产许可证{fmt(s['license_expiry_dt'])}到期，距基准日{s['license_days_to_expiry']}天≤{LICENSE_WARN_DAYS}天，须提交续证受理回执")
    # 报告资质、标准与效期
    for r in REPORTS_BY_SUP.get(sid, []):
        if not r['cma_ok'] or not r['report_authentic_ok']:
            add_issue(veto, 'V1', f"报告{r['report_id']} CMA/印章/真伪核验未通过")
        if r['missing_standards']:
            add_issue(correction, 'C-STD', f"报告{r['report_id']}缺现行标准{'/'.join(r['missing_standards'])}，须补测或换发报告")
        if not r['cnas_ok']:
            add_issue(correction, 'C-CNAS', f"报告{r['report_id']}实验室无CNAS认可，须补CNAS认可证明或换认可实验室复测")
        expired_ship_batches = [b for b in BATCHES_BY_SUP.get(sid, []) if b['report_id'] == r['report_id'] and b['report_expired_at_ship']]
        if expired_ship_batches:
            ids = '/'.join(b['batch_id'] for b in expired_ship_batches)
            add_issue(veto, 'V3', f"报告{r['report_id']}有效期至{fmt(r['valid_until'])}，批次{ids}仍在此后供货")
        elif r['expired_at_baseline']:
            add_issue(correction, 'C-RPT-EXP', f"报告{r['report_id']}已于{fmt(r['valid_until'])}过期，须补新报告")
        elif r['warning_at_baseline']:
            add_issue(correction, 'C-RPT-EXP', f"报告{r['report_id']}有效期至{fmt(r['valid_until'])}，距基准日{r['days_to_expiry']}天≤{REPORT_WARN_DAYS}天，须提交复测排期")
    # 批次证据链
    for b in BATCHES_BY_SUP.get(sid, []):
        if not b['coverage_linked']:
            add_issue(correction, 'C-BATCH-LINK', f"批次{b['batch_id']}未纳入报告{b['report_id']}批次覆盖声明，须补批次追溯页")
        if (not b['material_match']) or (not b['product_match']) or not b['report_conclusion_ok']:
            add_issue(veto, 'V4', f"批次{b['batch_id']}与报告适用范围或合格结论不一致")
    # 召回与监管记录
    rec = RECALL_BY_SUP[sid]
    if rec['unresolved']:
        add_issue(veto, 'V5', '近36个月存在未闭环食品接触安全召回或行政处罚')
    grade = '否决' if veto else ('限期补正' if correction else '通过')
    RESULTS[sid] = dict(supplier=s, veto=veto, correction=correction, grade=grade)

PASS_IDS = [sid for sid, r in RESULTS.items() if r['grade'] == '通过']
CORR_IDS = [sid for sid, r in RESULTS.items() if r['grade'] == '限期补正']
VETO_IDS = [sid for sid, r in RESULTS.items() if r['grade'] == '否决']
assert PASS_IDS == ['FCM-01', 'FCM-06', 'FCM-10']
assert CORR_IDS == ['FCM-02', 'FCM-03', 'FCM-04', 'FCM-09']
assert VETO_IDS == ['FCM-05', 'FCM-07', 'FCM-08']

# 处置数量：否决供应商全部批次冻结；补正供应商只留置受标准/批次链影响的批次。
def qty_for_supplier(sid):
    return sum(b['qty'] for b in BATCHES_BY_SUP.get(sid, []))


def affected_batches_for_supplier(sid):
    res = RESULTS[sid]
    if res['grade'] == '否决':
        return [b['batch_id'] for b in BATCHES_BY_SUP.get(sid, [])]
    affected = []
    for c in res['correction']:
        if c['code'] == 'C-STD':
            txt = c['text']
            rid = txt.split('报告', 1)[1].split('缺', 1)[0]
            affected += [b['batch_id'] for b in BATCHES_BY_SUP.get(sid, []) if b['report_id'] == rid]
        if c['code'] == 'C-BATCH-LINK':
            bid = txt_bid = c['text'].split('批次', 1)[1].split('未纳入', 1)[0]
            affected.append(bid)
    return sorted(set(affected))


AFFECTED_BATCHES = {sid: affected_batches_for_supplier(sid) for sid in RESULTS}
AFFECTED_QTY = {sid: sum(b['qty'] for b in BATCHES_BY_SUP.get(sid, []) if b['batch_id'] in AFFECTED_BATCHES[sid]) for sid in RESULTS}
VETO_FREEZE_QTY = sum(AFFECTED_QTY[sid] for sid in VETO_IDS)
CORR_HOLD_QTY = sum(AFFECTED_QTY[sid] for sid in CORR_IDS)
TOTAL_QTY = sum(b['qty'] for b in BATCHES)
TOTAL_BATCHES = len(BATCHES)
EXPIRED_REPORT_SHIP_BATCHES = [b for b in BATCHES if b['report_expired_at_ship']]
EXPIRED_REPORT_SHIP_QTY = sum(b['qty'] for b in EXPIRED_REPORT_SHIP_BATCHES)
MISSING_LINK_BATCHES = [b for b in BATCHES if not b['coverage_linked']]
LINKED_BATCH_COUNT = sum(1 for b in BATCHES if b['coverage_linked'])
EFFECTIVE_BATCH_COUNT = sum(1 for b in BATCHES if b['batch_evidence_effective'])
LICENSE_OFFICIAL_VALID = sum(1 for s in SUPPLIERS if s['official_status'] == '有效' and not s['license_expired'])
LICENSE_SCOPE_FULL = sum(1 for s in SUPPLIERS if s['license_scope_ok'])
LICENSE_VALID_SCOPE_FULL = sum(1 for s in SUPPLIERS if s['official_status'] == '有效' and not s['license_expired'] and s['license_scope_ok'])
LICENSE_WARNING_COUNT = sum(1 for s in SUPPLIERS if s['license_warning'] and RESULTS[s['id']]['grade'] != '否决')
REPORTS_VALID_COUNT = sum(1 for r in REPORTS if not r['expired_at_baseline'])
REPORTS_WARNING = [r for r in REPORTS if r['warning_at_baseline']]
REPORTS_EXPIRED = [r for r in REPORTS if r['expired_at_baseline']]
REPORTS_STD_OK = sum(1 for r in REPORTS if r['standard_ok'])
CMA_VALID_COUNT = sum(1 for r in REPORTS if r['cma_ok'])
CNAS_VALID_COUNT = sum(1 for r in REPORTS if r['cnas_ok'])
UNRESOLVED_RECALL_COUNT = sum(1 for r in RECALLS if r['unresolved'])
CLOSED_RECALL_COUNT = sum(1 for r in RECALLS if r['recall_status'] == '有记录已闭环')

assert TOTAL_BATCHES == 19 and TOTAL_QTY == 143000
assert PASS_IDS and sum(qty_for_supplier(x) for x in PASS_IDS) == 46000
assert sum(qty_for_supplier(x) for x in CORR_IDS) == 65000
assert sum(qty_for_supplier(x) for x in VETO_IDS) == 32000
assert [b['batch_id'] for b in EXPIRED_REPORT_SHIP_BATCHES] == ['B0801', 'B0802']
assert EXPIRED_REPORT_SHIP_QTY == 12000
assert [b['batch_id'] for b in MISSING_LINK_BATCHES] == ['B0903']
assert LINKED_BATCH_COUNT == 18 and EFFECTIVE_BATCH_COUNT == 12
assert LICENSE_OFFICIAL_VALID == 9 and LICENSE_SCOPE_FULL == 9 and LICENSE_VALID_SCOPE_FULL == 8 and LICENSE_WARNING_COUNT == 1
assert len(REPORTS) == 13 and REPORTS_VALID_COUNT == 12 and len(REPORTS_WARNING) == 1 and len(REPORTS_EXPIRED) == 1
assert REPORTS_STD_OK == 12 and CMA_VALID_COUNT == 13 and CNAS_VALID_COUNT == 12
assert UNRESOLVED_RECALL_COUNT == 0 and CLOSED_RECALL_COUNT == 1
assert AFFECTED_BATCHES['FCM-03'] == ['B0301', 'B0302'] and AFFECTED_QTY['FCM-03'] == 14000
assert AFFECTED_BATCHES['FCM-09'] == ['B0903'] and AFFECTED_QTY['FCM-09'] == 4000
assert VETO_FREEZE_QTY == 32000 and CORR_HOLD_QTY == 18000 and VETO_FREEZE_QTY + CORR_HOLD_QTY == 50000

# ============ xlsx 写入助手 ============
def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def pct(a, b):
    return f'{a}/{b}={a/b*100:.1f}%'


def joined(xs):
    return '、'.join(xs) if xs else '无'

# ============ 附件01 核验项目背景与分级规则 ============
def build_a1():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '核验范围'
    rows = [
        ('项目名称', '2026H1喂养类目食品接触材料供应商合规资质核验'),
        ('核验对象', 'BF-150防胀气奶瓶、SC-250学饮杯的10家在供/拟供供应商'),
        ('品牌与组织', f'{BRAND}供应链中心合规组；品类采购、质量、法务会签'),
        ('基准日', fmt(BASELINE)),
        ('拟供货窗口', f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}'),
        ('补正期限', f'基准日后{CORRECTION_WORKDAYS}个工作日，即{fmt(CORRECTION_DEADLINE)}（周末不计，未遇法定节假日）'),
        ('输入边界', '只核验附件02~04所列证照、报告、批次和官方查验记录；不得用供应商口头承诺替代证据'),
        ('输出要求', '输出通过/限期补正/否决分级、双证勾稽明细、批次效期联动、一票否决清单、补正清单与统计汇总'),
    ]
    write_table(ws, '附件01-1 核验项目背景与范围', ['项目', '内容'], rows, [18, 112])

    ws = wb.create_sheet('规则VQ-01-10')
    rows = [
        ('VQ-01', '品类与标准适用矩阵', '按供货材质确定强制标准：PP/PPSU/Tritan塑料件执行GB 4806.1-2016、GB 4806.7-2023、GB 9685-2016；硅橡胶件执行GB 4806.1-2016、GB 4806.11-2016、GB 9685-2016。GB 4806.7-2023自2024-09-06实施，塑料件不得仅提供GB 4806.7-2016报告。', '全部供应商'),
        ('VQ-02', '生产许可证真实性', '许可证须在市场监管登记库查验为有效；证号不存在、证载信息不一致、二维码/印章造假或许可证过期，触发V1一票否决。', '全部供应商'),
        ('VQ-03', '证载范围覆盖', '结构化比对证载产品范围与材质范围：供应商申报供货的每个产品类型、每种接触材质均须被许可证范围覆盖；未覆盖且仍申报供货，触发V2一票否决。', '全部供应商'),
        ('VQ-04', '许可证有效期联动', f'许可证到期日-基准日≤{LICENSE_WARN_DAYS}天且仍有效，触发补正；须提交续证受理回执。已过期不进入补正，直接按V1否决。', '全部供应商'),
        ('VQ-05', '实验室资质与印章', '检测报告必须由CMA资质有效实验室出具，报告印章、CMA编号与实验室主体一致；CMA无效、印章不匹配或报告伪造触发V1。CNAS认可为棉朵内部强制要求，缺失但CMA有效时触发补正。', '全部报告'),
        ('VQ-06', '检测标准现行性', '报告标准组合须完整覆盖VQ-01矩阵。缺现行标准、只提供旧版标准或标准与材质不匹配，触发补正；补正方式为补测/换发报告。', '全部报告'),
        ('VQ-07', '检测报告效期推导', f'内部有效期至=出具日期+{REPORT_VALID_MONTHS}个月-1日；距基准日天数=有效期至-基准日。≤{REPORT_WARN_DAYS}天且未过期触发补正；已过期且存在有效期后供货批次触发V3一票否决。', '全部报告'),
        ('VQ-08', '批次覆盖联动', '每个供货批次必须被对应报告的批次覆盖声明纳入，且产品、材质、合格结论一致。缺批次覆盖页触发补正；报告结论不合格或适用范围错配仍供货触发V4。', '全部批次'),
        ('VQ-09', '召回与监管记录', '近36个月存在未闭环食品接触安全召回或相关行政处罚，触发V5。已闭环且非食品接触安全问题的标签类召回只披露，不影响分级。', '全部供应商'),
        ('VQ-10', '分级规则', f'存在任一V1~V5→否决；无否决但存在任一补正触发→限期补正（期限{fmt(CORRECTION_DEADLINE)}）；无否决且无补正触发→通过。', '全部供应商'),
    ]
    write_table(ws, '附件01-2 合规核验规则（VQ-01~10，唯一判定依据）', ['规则编号', '规则主题', '权威口径', '适用范围'], rows, [10, 20, 106, 16])

    ws = wb.create_sheet('标准适用矩阵')
    rows = [
        ('PP', '塑料', '瓶身、杯身、杯盖、旋盖', 'GB 4806.1-2016；GB 4806.7-2023；GB 9685-2016', '总迁移量、高锰酸钾消耗量、重金属、脱色试验及添加剂使用须合格'),
        ('PPSU', '塑料', '奶瓶瓶身', 'GB 4806.1-2016；GB 4806.7-2023；GB 9685-2016', '同上；PPSU按塑料材料及制品管理'),
        ('Tritan', '塑料', '学饮杯杯身', 'GB 4806.1-2016；GB 4806.7-2023；GB 9685-2016', '同上；Tritan为共聚酯塑料，不按玻璃或金属管理'),
        ('硅橡胶', '硅橡胶', '奶嘴、吸嘴、密封圈', 'GB 4806.1-2016；GB 4806.11-2016；GB 9685-2016', '硅橡胶件沿用GB 4806.11-2016口径；挥发性物质等项目须合格'),
    ]
    write_table(ws, '附件01-3 食品接触材质与GB 4806系列标准适用矩阵', ['材质', '材质组', '典型部件', '强制标准组合', '说明'], rows, [12, 12, 24, 66, 78])

    ws = wb.create_sheet('一票否决清单')
    rows = [
        ('V1', '证件/报告伪造或官方查验无效', '许可证无登记、证载不一致、已过期；报告伪造、CMA无效、印章不匹配', '任一发生即否决'),
        ('V2', '超范围生产/供货', '许可证证载产品或材质范围未覆盖申报供货范围，且存在供货批次', '任一发生即否决'),
        ('V3', '检测报告过期仍供货', '报告内部有效期至早于批次发货日期', '任一批次发生即否决'),
        ('V4', '报告结论或适用范围错配仍供货', '报告结论不合格，或批次产品/材质与报告适用范围不一致', '任一批次发生即否决'),
        ('V5', '未闭环食品接触安全召回/处罚', '近36个月存在未闭环食品接触安全召回或相关行政处罚', '任一发生即否决'),
    ]
    write_table(ws, '附件01-4 一票否决项清单', ['否决编号', '否决项', '判定口径', '处置'], rows, [10, 28, 88, 26])
    save_wb(wb, os.path.join(ATT, '附件01_核验项目背景与分级规则.xlsx'))

# ============ 附件02 供应商生产许可证申报汇总 ============
def build_a2():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '供应商与证照'
    rows = []
    for s in SUPPLIERS:
        rows.append((s['id'], s['name'], s['supplier_status'], s['supply_role'], s['license_no'], s['license_issue'], s['license_expiry'], s['license_scope_text']))
    write_table(ws, '附件02-1 供应商生产许可证申报汇总',
                ['供应商编号', '供应商名称', '供货状态', '申报供货范围', '生产许可证编号', '发证日期', '有效期至', '供应商申报的证载范围原文摘录'],
                rows, [12, 24, 10, 34, 20, 14, 14, 92])

    ws = wb.create_sheet('供货范围明细')
    rows = []
    for s in SUPPLIERS:
        skus = sorted({b['sku'] for b in BATCHES_BY_SUP.get(s['id'], [])})
        rows.append((s['id'], s['name'], '、'.join(skus), '、'.join(s['products']), '、'.join(s['materials']), s['supply_role']))
    write_table(ws, '附件02-2 申报供货产品与食品接触材质',
                ['供应商编号', '供应商名称', '供货SKU', '申报产品类型', '申报接触材质', '申报部件范围'],
                rows, [12, 24, 16, 18, 22, 52])

    ws = wb.create_sheet('证载范围结构化')
    rows = []
    for s in SUPPLIERS:
        rows.append((s['id'], s['license_no'], '、'.join(s['license_products']), '、'.join(s['license_materials']), s['license_scope_text'],
                     '结构化字段由合规组按证书原文逐项摘录，未做覆盖结论'))
    write_table(ws, '附件02-3 许可证证载范围结构化摘录',
                ['供应商编号', '许可证编号', '证载产品范围标签', '证载材质范围标签', '证载范围原文摘录', '摘录口径'],
                rows, [12, 20, 22, 26, 92, 52])

    ws = wb.create_sheet('数据口径')
    rows = [
        ('许可证编号', '按供应商提交扫描件抄录；官方查验结果以附件04为准'),
        ('证载范围标签', '为便于机器比对，将证书原文中的产品类型与接触材质拆成分号标签；标签摘录不改变原文含义'),
        ('申报产品类型', '奶瓶、学饮杯按终产品用途归类；普通餐饮具不自动等同于婴幼儿奶瓶或学饮杯'),
        ('申报接触材质', '与食品或液体直接接触的部件材质；外包装、手柄非接触件不纳入本题'),
        ('供货状态', '在供=已有采购记录；拟供=准入评审候选。两种状态均须完成同一套核验'),
    ]
    write_table(ws, '附件02-4 申报数据口径', ['字段/主题', '口径说明'], rows, [22, 110])
    save_wb(wb, os.path.join(ATT, '附件02_供应商生产许可证申报汇总.xlsx'))

# ============ 附件03 检测报告与批次效期台账 ============
def build_a3():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '检测报告台账'
    rows = []
    for r in REPORTS:
        rows.append((r['report_id'], r['supplier_id'], r['report_no'], '、'.join(r['materials']), '、'.join(r['products']),
                     r['sample_desc'], '；'.join(r['standards']), r['issue_date'], r['lab'], r['conclusion'], '、'.join(r['covered_batches'])))
    write_table(ws, '附件03-1 供应商检测报告台账',
                ['报告内部ID', '供应商编号', '报告编号', '覆盖材质', '覆盖产品', '样品描述', '报告载明标准', '出具日期', '实验室', '检测结论', '供应商申报覆盖批次'],
                rows, [10, 12, 24, 16, 16, 32, 66, 14, 28, 10, 30])

    ws = wb.create_sheet('批次供货明细')
    rows = []
    for b in BATCHES:
        rows.append((b['batch_id'], b['supplier_id'], b['sku'], b['product'], b['component'], b['material'],
                     b['production_date'], b['ship_date'], b['qty'], b['report_id'], b['status']))
    write_table(ws, '附件03-2 食品接触物料供货批次明细',
                ['批次号', '供应商编号', 'SKU', '产品类型', '部件', '接触材质', '生产日期', '发货日期', '数量(件)', '供应商声明对应报告', '批次状态'],
                rows, [10, 12, 10, 12, 12, 12, 14, 14, 12, 12, 12])

    ws = wb.create_sheet('批次覆盖声明')
    rows = []
    for r in REPORTS:
        for bid in r['covered_batches']:
            b = next(x for x in BATCHES if x['batch_id'] == bid)
            rows.append((r['report_id'], r['report_no'], r['supplier_id'], bid, b['sku'], b['material'], b['ship_date'], '供应商批次追溯声明已提供'))
    write_table(ws, '附件03-3 报告-批次覆盖声明明细',
                ['报告内部ID', '报告编号', '供应商编号', '声明覆盖批次', 'SKU', '材质', '批次发货日期', '证据状态'],
                rows, [10, 24, 12, 14, 10, 12, 14, 34])

    ws = wb.create_sheet('效期推导口径')
    rows = [
        ('报告内部效期', f'有效期至=出具日期+{REPORT_VALID_MONTHS}个月-1日；该口径为{BRAND}供应商准入内部规则，不声称检测报告法定失效'),
        ('距基准日天数', '有效期至-2026-01-15；正数表示剩余天数，负数表示已过期天数'),
        ('预警阈值', f'0<距基准日天数≤{REPORT_WARN_DAYS}天→触发复测排期补正'),
        ('过期供货判定', '报告有效期至<批次发货日期→该批次为“报告过期仍供货”'),
        ('批次覆盖判定', '批次号须出现在附件03-3声明中；仅引用报告号但无批次覆盖页视为证据链缺口'),
        ('标准适用判定', '报告载明标准须覆盖附件01矩阵；旧版GB 4806.7-2016不替代现行GB 4806.7-2023'),
    ]
    write_table(ws, '附件03-4 报告批次效期推导口径', ['主题', '口径'], rows, [22, 112])
    save_wb(wb, os.path.join(ATT, '附件03_检测报告与批次效期台账.xlsx'))

# ============ 附件04 官方查验与实验室资质复核 ============
def build_a4():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '许可证官方查验'
    rows = []
    for s in SUPPLIERS:
        official_scope = s['license_scope_text'] if s['official_status'] == '有效' else '登记库无对应证载范围'
        rows.append((s['id'], s['license_no'], s['official_status'], s['license_expiry'], official_scope, '2026-01-14', s['official_note']))
    write_table(ws, '附件04-1 生产许可证官方查验记录',
                ['供应商编号', '许可证编号', '官方登记状态', '官方有效期至', '官方证载范围摘录', '查验日期', '查验备注'],
                rows, [12, 20, 16, 14, 86, 14, 60])

    ws = wb.create_sheet('实验室资质')
    lab_rows = {}
    for r in REPORTS:
        key = (r['lab'], r['cma_no'], r['cma_status'], r['cnas_no'] or '—', r['cnas_status'])
        lab_rows.setdefault(key, []).append(r['report_id'])
    rows = [(lab, cma, cstat, cnas, nstat, '、'.join(ids)) for (lab, cma, cstat, cnas, nstat), ids in lab_rows.items()]
    write_table(ws, '附件04-2 实验室CMA/CNAS资质复核',
                ['实验室名称', 'CMA证书号', 'CMA状态', 'CNAS认可号', 'CNAS状态', '涉及报告'],
                rows, [30, 18, 12, 16, 12, 44])

    ws = wb.create_sheet('报告真伪与印章')
    rows = []
    for r in REPORTS:
        rows.append((r['report_id'], r['supplier_id'], r['report_no'], r['lab'], r['cma_no'], r['cma_status'],
                     r['cnas_no'] or '—', r['cnas_status'], '一致' if r['seal_match'] else '不一致',
                     '通过' if r['authentic'] else '未通过', '2026-01-14'))
    write_table(ws, '附件04-3 检测报告真伪与印章复核',
                ['报告内部ID', '供应商编号', '报告编号', '实验室', 'CMA证书号', 'CMA状态', 'CNAS认可号', 'CNAS状态', '印章一致性', '真伪核验', '查验日期'],
                rows, [10, 12, 24, 30, 18, 12, 14, 12, 12, 12, 14])

    ws = wb.create_sheet('召回与监管记录')
    rows = []
    for s in SUPPLIERS:
        rec = RECALL_BY_SUP[s['id']]
        rows.append((s['id'], s['name'], rec['recall_status'], rec['detail'], '2026-01-14'))
    write_table(ws, '附件04-4 召回与市场监管记录复核',
                ['供应商编号', '供应商名称', '记录状态', '记录明细', '查询日期'],
                rows, [12, 24, 16, 92, 14])
    save_wb(wb, os.path.join(ATT, '附件04_官方查验与实验室资质复核.xlsx'))

# ============ 附件05 一票否决与补正处置要求 ============
def build_a5():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '处置规则'
    rows = [
        ('通过', '允许进入/继续商务与供货流程', '不设补正期限；证照、报告仍按季度监控'),
        ('限期补正', f'{fmt(CORRECTION_DEADLINE)}前提交补正证据', '补正期间不新增采购；受影响的批次按触发类型留置或暂停入库'),
        ('否决', '立即停止准入或供货', '冻结全部未入库/在途批次；已入库批次隔离并启动质量风险评估；12个月内不得重新申报同一范围'),
    ]
    write_table(ws, '附件05-1 核验结论处置规则', ['结论', '业务处置', '批次与准入联动'], rows, [14, 42, 92])

    ws = wb.create_sheet('补正材料要求')
    rows = [
        ('C-LIC-EXP', '许可证临期', '续证申请受理回执、续证评审排期、原证书扫描件', '受理回执须含证号与生产地址；仅承诺书不接受'),
        ('C-RPT-EXP', '报告临期/过期', '复测委托单、实验室排期确认、预计出报告日期；已过期时须补新报告', '新报告须满足现行标准与CMA/CNAS要求'),
        ('C-STD', '标准不适用或缺项', '按GB 4806.7-2023或适用现行标准补测的报告', '补测报告出具日期可晚于原报告；不得用旧标准报告替代'),
        ('C-CNAS', 'CNAS缺失', '实验室CNAS认可证书及认可范围页，或改送CNAS认可实验室复测', 'CMA有效可先补正；报告仍须真实有效'),
        ('C-BATCH-LINK', '批次覆盖缺失', '供应商批次追溯声明、报告覆盖批次页、批次COA与发货单交叉索引', '缺页批次在补齐前留置'),
    ]
    write_table(ws, '附件05-2 限期补正材料要求', ['触发码', '触发类型', '必须提交材料', '验收口径'], rows, [14, 20, 68, 66])

    ws = wb.create_sheet('冻结与留置规则')
    rows = [
        ('否决冻结', '供应商任一V1~V5成立', '该供应商全部批次冻结；数量按附件03-2逐批汇总'),
        ('标准补正留置', '报告缺现行标准', '受影响报告覆盖的全部批次留置，直至补测报告合格'),
        ('批次链补正留置', '批次未纳入覆盖声明', '仅该缺失批次留置；同供应商其他证据充分批次不受阻'),
        ('效期/资质补正监控', '许可证或报告临期、CNAS缺失', '不自动留置批次；逾期不补正则降级为否决并冻结后续批次'),
        ('召回联动', '未闭环食品接触安全召回/处罚', '立即否决并启动库存风险评估；已闭环标签类召回只披露'),
    ]
    write_table(ws, '附件05-3 批次冻结与留置联动规则', ['处置类型', '触发条件', '执行口径'], rows, [20, 46, 86])

    ws = wb.create_sheet('复核时序')
    rows = [
        ('T0', fmt(BASELINE), '完成官方查验、双证勾稽与批次效期计算'),
        ('T+1工作日', '2026-01-16', '向限期补正供应商发出补正通知；向否决供应商发出冻结通知'),
        ('T+5工作日', '2026-01-22', '采购确认冻结/留置批次状态；质量确认已入库批次隔离状态'),
        ('T+15工作日', fmt(CORRECTION_DEADLINE), '补正截止；逾期不补正或补正不合格→降级否决'),
        ('T+18工作日', '2026-02-10', '合规组复核补正证据并更新准入结论'),
    ]
    write_table(ws, '附件05-4 补正复核时序', ['节点', '日期', '动作'], rows, [16, 16, 100])
    save_wb(wb, os.path.join(ATT, '附件05_一票否决与补正处置要求.xlsx'))

# ============ 交付物 ============
def issue_text(issues):
    return '；'.join(x['text'] for x in issues) if issues else '无'


def primary_basis(res):
    if res['veto']:
        return res['veto'][0]['text']
    if res['correction']:
        return res['correction'][0]['text']
    return '双证真实有效、证载范围覆盖、报告标准/效期/批次链均满足'


def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '核验结论总表'
    rows = []
    for sid in sorted(RESULTS):
        res = RESULTS[sid]
        s = res['supplier']
        action = {'通过': '允许供货', '限期补正': f'{fmt(CORRECTION_DEADLINE)}前补正；受影响批次留置/监控', '否决': '立即冻结并停止准入/供货'}[res['grade']]
        rows.append((sid, s['name'], s['supply_role'], res['grade'], len(res['veto']), len(res['correction']),
                     primary_basis(res), '、'.join(AFFECTED_BATCHES[sid]) or '无', AFFECTED_QTY[sid], action))
    write_table(ws, '核验结论总表｜10家供应商分级',
                ['供应商编号', '供应商名称', '供货范围', '核验结论', '否决项数', '补正项数', '首要判定依据', '受影响批次', '受影响数量(件)', '处置动作'],
                rows, [12, 24, 34, 12, 10, 10, 82, 22, 14, 42])

    ws = wb.create_sheet('双证勾稽明细')
    rows = []
    for sid in sorted(RESULTS):
        res = RESULTS[sid]
        s = res['supplier']
        reports = REPORTS_BY_SUP.get(sid, [])
        license_result = '官方有效' if s['official_status'] == '有效' and not s['license_expired'] else '无效/伪造/过期'
        scope_result = '覆盖' if s['license_scope_ok'] else '未覆盖：' + '、'.join(s['missing_license_products'] + s['missing_license_materials'])
        if any(r['expired_at_baseline'] for r in reports):
            report_result = '存在过期报告'
        elif any((not r['standard_ok']) or (not r['cma_ok']) or (not r['cnas_ok']) for r in reports):
            report_result = '存在资质/标准缺口'
        elif any(r['warning_at_baseline'] for r in reports):
            report_result = '临期预警'
        else:
            report_result = '全部合格'
        if res['grade'] == '通过':
            cross = '双证一致'
        elif res['grade'] == '否决':
            cross = '双证勾稽触发否决'
        elif all(c['code'] == 'C-BATCH-LINK' for c in res['correction']):
            cross = '批次证据链需补正'
        else:
            cross = '许可证或报告需补正'
        rows.append((sid, s['license_no'], license_result, f"剩余{s['license_days_to_expiry']}天", scope_result,
                     len(reports), report_result, cross, issue_text(res['veto'] or res['correction'])))
    write_table(ws, '生产许可证×检测报告双证勾稽明细',
                ['供应商编号', '许可证编号', '许可证有效性', '许可证剩余天数', '证载范围判定', '报告数', '报告证据状态', '双证勾稽结论', '缺口/否决依据'],
                rows, [12, 20, 18, 14, 24, 8, 18, 20, 90])

    ws = wb.create_sheet('报告效期推导')
    rows = []
    for r in REPORTS:
        status = '已过期' if r['expired_at_baseline'] else ('临期预警' if r['warning_at_baseline'] else '有效')
        rows.append((r['report_id'], r['supplier_id'], r['report_no'], r['issue_date'], fmt(r['valid_until']), r['days_to_expiry'],
                     status, '完整' if r['standard_ok'] else '缺' + '/'.join(r['missing_standards']), r['cma_status'], r['cnas_status']))
    write_table(ws, '检测报告效期与资质推导（有效期至=出具日期+24个月-1日）',
                ['报告ID', '供应商编号', '报告编号', '出具日期', '推导有效期至', '距基准日天数', '效期状态', '标准完整性', 'CMA状态', 'CNAS状态'],
                rows, [10, 12, 24, 14, 14, 14, 12, 32, 12, 12])

    ws = wb.create_sheet('批次效期联动')
    rows = []
    for b in BATCHES:
        r = b['report']
        if b['report_expired_at_ship']:
            link_result = '否决：报告过期仍供货'
        elif not b['coverage_linked']:
            link_result = '补正：缺批次覆盖声明'
        elif not b['report_standard_ok']:
            link_result = '补正：报告标准缺项'
        elif not b['batch_evidence_effective']:
            link_result = '补正/异常：证据链不完整'
        else:
            link_result = '有效'
        supplier_grade = RESULTS[b['supplier_id']]['grade']
        if supplier_grade == '否决':
            final_action = '冻结（供应商否决）'
        elif b['batch_id'] in AFFECTED_BATCHES[b['supplier_id']]:
            final_action = '留置（补正）'
        elif supplier_grade == '限期补正':
            final_action = '监控（供应商补正）'
        else:
            final_action = '允许供货'
        rows.append((b['batch_id'], b['supplier_id'], b['sku'], b['component'], b['material'], b['production_date'], b['ship_date'], b['qty'],
                     b['report_id'], fmt(r['valid_until']), '是' if b['coverage_linked'] else '否', link_result, supplier_grade, final_action))
    write_table(ws, '供货批次×报告效期联动明细',
                ['批次号', '供应商编号', 'SKU', '部件', '材质', '生产日期', '发货日期', '数量(件)', '报告ID', '报告有效期至', '覆盖声明', '报告侧联动判定', '供应商结论', '最终批次处置'],
                rows, [10, 12, 10, 12, 12, 14, 14, 12, 10, 14, 10, 28, 12, 22])

    ws = wb.create_sheet('一票否决清单')
    rows = []
    for sid in VETO_IDS:
        res = RESULTS[sid]
        for v in res['veto']:
            rows.append((sid, res['supplier']['name'], v['code'], v['text'], '、'.join(AFFECTED_BATCHES[sid]), AFFECTED_QTY[sid], '冻结全部批次并停止准入/供货'))
    write_table(ws, '一票否决清单',
                ['供应商编号', '供应商名称', '否决编号', '否决依据', '冻结批次', '冻结数量(件)', '处置'],
                rows, [12, 24, 10, 92, 22, 14, 42])

    ws = wb.create_sheet('限期补正清单')
    rows = []
    for sid in CORR_IDS:
        res = RESULTS[sid]
        for c in res['correction']:
            hold = '、'.join(AFFECTED_BATCHES[sid]) if AFFECTED_BATCHES[sid] else '无即时留置批次'
            rows.append((sid, res['supplier']['name'], c['code'], c['text'], fmt(CORRECTION_DEADLINE), hold, AFFECTED_QTY[sid], '逾期不补正或补正不合格→否决'))
    write_table(ws, '限期补正清单',
                ['供应商编号', '供应商名称', '补正码', '补正要求', '截止日期', '留置批次', '留置数量(件)', '逾期处理'],
                rows, [12, 24, 14, 92, 14, 24, 14, 34])

    ws = wb.create_sheet('统计汇总')
    rows = [
        ('供应商分级', '通过', len(PASS_IDS), joined(PASS_IDS)),
        ('供应商分级', '限期补正', len(CORR_IDS), joined(CORR_IDS)),
        ('供应商分级', '否决', len(VETO_IDS), joined(VETO_IDS)),
        ('许可证', '官方有效', LICENSE_OFFICIAL_VALID, pct(LICENSE_OFFICIAL_VALID, len(SUPPLIERS))),
        ('许可证', '申报证载文本全覆盖', LICENSE_SCOPE_FULL, pct(LICENSE_SCOPE_FULL, len(SUPPLIERS)) + '；含FCM-07伪造证文本'),
        ('许可证', '官方有效且范围全覆盖', LICENSE_VALID_SCOPE_FULL, pct(LICENSE_VALID_SCOPE_FULL, len(SUPPLIERS)) + '；剔除FCM-07伪造证与FCM-05范围缺口'),
        ('许可证', '临期预警', LICENSE_WARNING_COUNT, f"FCM-02剩余{SUP_BY_ID['FCM-02']['license_days_to_expiry']}天"),
        ('检测报告', '报告总数', len(REPORTS), '13份'),
        ('检测报告', '基准日有效', REPORTS_VALID_COUNT, pct(REPORTS_VALID_COUNT, len(REPORTS))),
        ('检测报告', '临期预警', len(REPORTS_WARNING), f"R0201剩余{REP_BY_ID['R0201']['days_to_expiry']}天"),
        ('检测报告', '基准日已过期', len(REPORTS_EXPIRED), f"R0801有效期至{fmt(REP_BY_ID['R0801']['valid_until'])}"),
        ('检测报告', '标准完整', REPORTS_STD_OK, pct(REPORTS_STD_OK, len(REPORTS))),
        ('检测报告', 'CMA有效', CMA_VALID_COUNT, pct(CMA_VALID_COUNT, len(REPORTS))),
        ('检测报告', 'CNAS有效', CNAS_VALID_COUNT, pct(CNAS_VALID_COUNT, len(REPORTS))),
        ('批次联动', '供货批次总数', TOTAL_BATCHES, f'{TOTAL_QTY:,}件'),
        ('批次联动', '有批次覆盖声明', LINKED_BATCH_COUNT, pct(LINKED_BATCH_COUNT, TOTAL_BATCHES)),
        ('批次联动', '报告侧批次证据完整', EFFECTIVE_BATCH_COUNT, pct(EFFECTIVE_BATCH_COUNT, TOTAL_BATCHES) + '；含CMA/CNAS/标准/效期/批次链'),
        ('批次联动', '报告过期仍供货', len(EXPIRED_REPORT_SHIP_BATCHES), f"B0801/B0802，{EXPIRED_REPORT_SHIP_QTY:,}件"),
        ('处置数量', '否决冻结数量', VETO_FREEZE_QTY, 'FCM-05/07/08全部批次'),
        ('处置数量', '补正留置数量', CORR_HOLD_QTY, 'FCM-03两批14,000件+FCM-09一批4,000件'),
        ('处置数量', '立即管控合计', VETO_FREEZE_QTY + CORR_HOLD_QTY, f"{(VETO_FREEZE_QTY + CORR_HOLD_QTY) / TOTAL_QTY * 100:.1f}% of {TOTAL_QTY:,}件"),
        ('召回监管', '未闭环食品接触安全召回', UNRESOLVED_RECALL_COUNT, '0家'),
        ('召回监管', '已闭环非安全召回披露', CLOSED_RECALL_COUNT, 'FCM-06标签警示语召回已闭环'),
    ]
    write_table(ws, '核验统计汇总', ['主题', '指标', '数值', '口径/名单'], rows, [18, 28, 12, 82])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('基准日', fmt(BASELINE)),
        ('拟供货窗口', f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}'),
        ('许可证预警', f'到期日-基准日≤{LICENSE_WARN_DAYS}天且未过期→补正'),
        ('报告效期', f'有效期至=出具日期+{REPORT_VALID_MONTHS}个月-1日；距基准日=有效期至-基准日'),
        ('报告预警', f'0<距基准日≤{REPORT_WARN_DAYS}天→补正；报告有效期至<批次发货日期→V3否决'),
        ('双证勾稽', '许可证官方状态、证载范围、报告标准、实验室资质、批次覆盖五项共同决定结论'),
        ('补正期限', f'{CORRECTION_WORKDAYS}个工作日至{fmt(CORRECTION_DEADLINE)}；逾期或补正不合格降级否决'),
        ('数量口径', '数量为食品接触物料件数，不按终端奶瓶/学饮杯成品套数折算'),
    ]
    write_table(ws, '口径说明', ['项目', '口径声明'], rows, [20, 112])
    save_wb(wb, os.path.join(DEL, '奶瓶学饮杯食品接触材料供应商合规资质核验报告.xlsx'))


build_a1()
build_a2()
build_a3()
build_a4()
build_a5()
build_deliverable()

# ============ stats.json：全部关键数字留证 ============
stats = {
    'meta': {
        'tid': '7709037497003560747',
        'brand': BRAND,
        'baseline_date': fmt(BASELINE),
        'supply_window': f'{fmt(SUPPLY_START)}~{fmt(SUPPLY_END)}',
        'correction_deadline': fmt(CORRECTION_DEADLINE),
        'license_warn_days': LICENSE_WARN_DAYS,
        'report_warn_days': REPORT_WARN_DAYS,
        'report_valid_months': REPORT_VALID_MONTHS,
    },
    'suppliers': {
        'total': len(SUPPLIERS),
        'pass': PASS_IDS,
        'correction': CORR_IDS,
        'veto': VETO_IDS,
        'counts': {'pass': len(PASS_IDS), 'correction': len(CORR_IDS), 'veto': len(VETO_IDS)},
        'qty_by_grade': {
            'pass': sum(qty_for_supplier(x) for x in PASS_IDS),
            'correction': sum(qty_for_supplier(x) for x in CORR_IDS),
            'veto': sum(qty_for_supplier(x) for x in VETO_IDS),
        },
    },
    'license': {
        'official_valid_count': LICENSE_OFFICIAL_VALID,
        'scope_full_count': LICENSE_SCOPE_FULL,
        'valid_scope_full_count': LICENSE_VALID_SCOPE_FULL,
        'warning_count': LICENSE_WARNING_COUNT,
        'fcm02_days_to_expiry': SUP_BY_ID['FCM-02']['license_days_to_expiry'],
        'scope_violation': {'FCM-05': {'missing_products': SUP_BY_ID['FCM-05']['missing_license_products'], 'missing_materials': SUP_BY_ID['FCM-05']['missing_license_materials']}},
        'forged_or_invalid': ['FCM-07'],
    },
    'reports': {
        'total': len(REPORTS),
        'valid_at_baseline': REPORTS_VALID_COUNT,
        'expired_at_baseline': [r['report_id'] for r in REPORTS_EXPIRED],
        'warning': [{'report_id': r['report_id'], 'valid_until': fmt(r['valid_until']), 'days_to_expiry': r['days_to_expiry']} for r in REPORTS_WARNING],
        'standard_ok_count': REPORTS_STD_OK,
        'cma_valid_count': CMA_VALID_COUNT,
        'cnas_valid_count': CNAS_VALID_COUNT,
        'valid_until': {r['report_id']: fmt(r['valid_until']) for r in REPORTS},
        'r0801_days_to_expiry': REP_BY_ID['R0801']['days_to_expiry'],
    },
    'batches': {
        'total_batches': TOTAL_BATCHES,
        'total_qty': TOTAL_QTY,
        'linked_count': LINKED_BATCH_COUNT,
        'linked_rate_pct': round(LINKED_BATCH_COUNT / TOTAL_BATCHES * 100, 1),
        'effective_count': EFFECTIVE_BATCH_COUNT,
        'effective_rate_pct': round(EFFECTIVE_BATCH_COUNT / TOTAL_BATCHES * 100, 1),
        'missing_link': [b['batch_id'] for b in MISSING_LINK_BATCHES],
        'expired_report_still_supplied': [{'batch_id': b['batch_id'], 'supplier_id': b['supplier_id'], 'ship_date': b['ship_date'], 'qty': b['qty']} for b in EXPIRED_REPORT_SHIP_BATCHES],
        'expired_report_still_supplied_qty': EXPIRED_REPORT_SHIP_QTY,
    },
    'disposition': {
        'affected_batches': AFFECTED_BATCHES,
        'affected_qty': AFFECTED_QTY,
        'veto_freeze_qty': VETO_FREEZE_QTY,
        'correction_hold_qty': CORR_HOLD_QTY,
        'immediate_control_qty': VETO_FREEZE_QTY + CORR_HOLD_QTY,
        'immediate_control_rate_pct': round((VETO_FREEZE_QTY + CORR_HOLD_QTY) / TOTAL_QTY * 100, 1),
    },
    'recall': {
        'unresolved_count': UNRESOLVED_RECALL_COUNT,
        'closed_non_safety_count': CLOSED_RECALL_COUNT,
        'closed_cases': ['FCM-06'],
    },
    'correction_items': {sid: [x['code'] for x in RESULTS[sid]['correction']] for sid in CORR_IDS},
    'veto_items': {sid: [x['code'] for x in RESULTS[sid]['veto']] for sid in VETO_IDS},
}
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print('write stats.json', os.path.getsize(os.path.join(HERE, 'stats.json')))
print('grades:', len(PASS_IDS), len(CORR_IDS), len(VETO_IDS), PASS_IDS, CORR_IDS, VETO_IDS)
print('qty:', TOTAL_QTY, 'freeze:', VETO_FREEZE_QTY, 'hold:', CORR_HOLD_QTY, 'expired_report_qty:', EXPIRED_REPORT_SHIP_QTY)
print('report rates:', REPORTS_VALID_COUNT, REPORTS_STD_OK, CMA_VALID_COUNT, CNAS_VALID_COUNT, 'batch:', LINKED_BATCH_COUNT, EFFECTIVE_BATCH_COUNT)
