#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488170077988 编制零售数据目录：指标口径字典专项
# 场景：棉朵BloomBaby FY2026年终经营复盘与FY2027预算编制前，统一指标语义层目录。
# 产出：attachments×5 + deliverables×1（含真实Excel公式与OOXML缓存值）+ tmp/stats.json。
from __future__ import annotations

import io
import json
import os
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
import xml.etree.ElementTree as ET

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SCRIPT = Path(__file__).resolve()
BASE = SCRIPT.parents[1]
REPO = SCRIPT.parents[3]
sys.path.insert(0, str(REPO / 'tmp' / 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

TID = '7709037488170077988'
ATT = BASE / 'attachments'
DEL = BASE / 'deliverables'
TMP = BASE / 'tmp'
for d in (ATT, DEL, TMP):
    d.mkdir(parents=True, exist_ok=True)

BASE_DATE = '2026-11-20'
PERIOD = 'FY2026年终复盘与FY2027预算编制前'
SECT_FONT = Font(bold=True, size=11)
KEY_FILL = PatternFill('solid', fgColor='FFF2CC')
OK_FILL = PatternFill('solid', fgColor='E2F0D9')
BAD_FILL = PatternFill('solid', fgColor='FCE4D6')

# ============================================================
# 1) 正式指标语义层目录候选：12个原子指标 + 14个派生指标
# ============================================================

def metric(mid, name, kind, domain, definition, formula, unit, time_semantics,
           dimensions, filters, owner, version, status, effective, aliases, evidence):
    return {
        'id': mid, 'name': name, 'kind': kind, 'domain': domain,
        'definition': definition, 'formula': formula, 'unit': unit,
        'time_semantics': time_semantics, 'dimensions': dimensions,
        'filters': filters, 'owner': owner, 'version': version,
        'status': status, 'effective': effective, 'aliases': aliases,
        'evidence': evidence,
    }


CANONICAL_METRICS = [
    metric('AT001', '支付金额', '原子指标', '交易域',
           '支付成功流水中的商品实付金额合计；金额为不含税商品金额，不含运费、积分抵扣和平台券平台承担部分；测试、内部、作废等标记保留在语义标签中。',
           'SUM(支付流水实付金额)', '元', '支付成功时间', '渠道/店铺/类目/地区/订单类型',
           '无业务剔除；测试单、内部员工单、作废单、刷单嫌疑单仅以标签保留', '交易数据治理组',
           'v1.0', '已发布', '2025-01-01', '支付额；实付金额', 'BID-001/INV-001'),
    metric('AT002', '支付订单数', '原子指标', '交易域',
           '统计期内至少一笔支付成功的有效父订单去重计数；合并支付订单按父订单计数，拆单履约不改变订单计数。',
           'COUNT_DISTINCT(支付成功父订单)', '单', '支付成功时间', '渠道/店铺/类目/地区/订单类型',
           '无业务剔除；订单类型标签保留', '交易数据治理组',
           'v1.0', '已发布', '2025-01-01', '成交订单数；付款订单数', 'BID-002/INV-002'),
    metric('AT003', '支付买家数', '原子指标', '交易域',
           '统计期内至少一笔支付成功的买家去重计数；同一买家跨渠道按统一会员ID去重，游客订单按设备+收货手机号弱一致键去重。',
           'COUNT_DISTINCT(支付买家)', '人', '支付成功时间', '渠道/店铺/会员等级/新老客/地区',
           '无业务剔除；买家身份标签保留', '会员数据治理组',
           'v1.0', '已发布', '2025-01-01', '成交买家数；付款人数', 'BID-003/INV-003'),
    metric('AT004', '支付商品件数', '原子指标', '交易域',
           '支付成功订单中的商品件数合计；赠品按0金额但仍计件，套装按子件展开口径计件。',
           'SUM(支付商品件数)', '件', '支付成功时间', '渠道/店铺/类目/单品/套装类型',
           '无业务剔除；赠品与套装标签保留', '交易数据治理组',
           'v1.0', '已发布', '2025-01-01', '销售件数；付款件数', 'BID-004/INV-004'),
    metric('AT005', '退款金额', '原子指标', '交易域',
           '退款成功流水中实际退回消费者的商品金额合计；不含运费退回、平台赔付和积分返还；仅退款、退货退款、价保退款均计入但不重复计数。',
           'SUM(退款成功金额)', '元', '退款成功时间', '渠道/店铺/退款类型/类目/地区',
           '无业务剔除；退款类型标签保留', '交易数据治理组',
           'v1.0', '已发布', '2025-01-01', '退款额；资金退回金额', 'BID-005/INV-005'),
    metric('AT006', '退货商品金额', '原子指标', '售后域',
           '售后退货入库验收通过订单对应的商品成交金额合计；按退货完成时间归集，不回溯修改原销售期间。',
           'SUM(退货验收通过商品金额)', '元', '退货验收完成时间', '渠道/店铺/类目/退货原因/仓库',
           '无业务剔除；退货原因标签保留', '售后数据治理组',
           'v1.0', '已发布', '2025-01-01', '退货金额；退回商品金额', 'BID-006/INV-006'),
    metric('AT007', '销售成本', '原子指标', '财务域',
           '与收入确认同期间、同商品范围匹配的销售成本；包含采购成本、入库摊销和直接履约包装成本，不含期间费用。',
           'SUM(收入匹配销售成本)', '元', '收入确认期间', '渠道/店铺/类目/成本中心',
           '按财务结账范围；跨期调整以结账快照为准', '财务数据治理组',
           'v1.1', '已发布', '2026-03-01', '销售成本额；营业成本', 'BID-007/INV-007'),
    metric('AT008', '独立访客数', '原子指标', '流量域',
           '统计期内访问任一线上触点的去重访客数；同一会员跨设备登录后按会员ID合并，未登录访客按设备指纹去重。',
           'COUNT_DISTINCT(去重访客)', '人', '访问发生时间', '渠道/触点/落地页/地区/设备类型',
           '剔除爬虫与内部办公IP；其余流量标签保留', '增长数据治理组',
           'v1.0', '已发布', '2025-01-01', '访客数；UV', 'BID-008/INV-008'),
    metric('AT009', '复购买家数', '原子指标', '会员域',
           '统计截止日向前滚动365天内支付成功订单数≥2的买家去重计数；买家首单与复购单均须落在滚动窗口内。',
           'COUNT_DISTINCT(滚动365天支付订单数≥2的买家)', '人', '统计截止日滚动365天', '渠道/店铺/会员等级/类目/地区',
           '剔除测试与内部买家；订单类型标签保留', '会员数据治理组',
           'v2.0', '已发布', '2026-08-01', '滚动365日复购买家数', 'BID-009/INV-009'),
    metric('AT010', '履约及时订单数', '原子指标', '履约域',
           '在承诺发货截止时间前完成出库揽收的支付订单去重计数；预售订单按预售承诺时间计算。',
           'COUNT_DISTINCT(承诺时效内揽收订单)', '单', '支付成功时间', '渠道/店铺/仓库/配送方式/类目',
           '剔除测试单；预售与现货标签保留', '履约数据治理组',
           'v1.0', '已发布', '2025-01-01', '准时履约订单数', 'BID-010/INV-010'),
    metric('AT011', '平均库存成本', '原子指标', '供应链域',
           '统计期内每日期末库存成本快照的算术平均值；库存成本按移动加权成本法计量。',
           'AVG(每日期末库存成本快照)', '元', '库存快照日', '仓库/类目/单品/库存状态',
           '剔除报废锁定库存；在途与可用库存标签保留', '供应链数据治理组',
           'v1.0', '已发布', '2025-01-01', '日均库存成本', 'BID-011/INV-011'),
    metric('AT012', '下单金额', '原子指标', '交易域',
           '消费者提交订单时的订单商品金额合计；包含未支付、超时关闭和后续取消订单，不等同于成交口径GMV。',
           'SUM(订单提交商品金额)', '元', '订单提交时间', '渠道/店铺/类目/地区/订单类型',
           '无业务剔除；支付状态与关闭原因标签保留', '交易数据治理组',
           'v1.0', '已发布', '2025-01-01', '订单提交金额', 'BID-012/INV-012'),
    metric('D001', 'GMV', '派生指标', '交易域',
           '官方成交总额口径：统计期内有效零售订单的支付金额合计；剔除测试、内部员工、作废和刷单嫌疑订单；不扣退款、退货和折扣平台承担部分。',
           'GMV = SUM(支付金额)（有效零售订单过滤）', '元', '支付成功时间', '渠道/店铺/类目/地区/订单类型',
           '剔除测试单、内部员工单、作废单、刷单嫌疑单', '经营分析委员会',
           'v2.0', '已发布', '2026-07-01', '成交总额；支付GMV', 'BID-013/INV-013'),
    metric('D002', '营业收入', '派生指标', '财务域',
           '财务确认收入口径：GMV扣减退款金额后的净额；收入确认范围与销售成本匹配，不将下单未支付金额计入收入。',
           '营业收入 = GMV - 退款金额', '元', '收入确认期间', '渠道/店铺/类目/地区/成本中心',
           '同GMV过滤；退款按退款成功时间归集', '财务数据治理组',
           'v2.0', '已发布', '2026-07-01', '净销售收入；财务收入', 'BID-014/INV-014'),
    metric('D003', '毛利额', '派生指标', '财务域',
           '营业收入扣除销售成本后的利润额；不包含市场费用、仓储费用之外的期间费用。',
           '毛利额 = 营业收入 - 销售成本', '元', '收入确认期间', '渠道/店铺/类目/成本中心',
           '同营业收入与销售成本匹配范围', '财务数据治理组',
           'v1.0', '已发布', '2025-01-01', '商品毛利额', 'BID-015/INV-015'),
    metric('D004', '毛利率', '派生指标', '财务域',
           '毛利额占营业收入的比例；分母不得使用GMV，避免退款口径差异放大盈利表现。',
           '毛利率 = 毛利额 / 营业收入', '%', '收入确认期间', '渠道/店铺/类目/成本中心',
           '营业收入为0时输出空值，不做0替代', '财务数据治理组',
           'v2.0', '已发布', '2026-07-01', '销售毛利率', 'BID-016/INV-016'),
    metric('D005', '复购率', '派生指标', '会员域',
           '滚动365天复购买家数占同期支付买家数的比例；用于衡量稳定复购，不使用90天新客 cohort 口径替代。',
           '复购率 = 复购买家数 / 支付买家数', '%', '统计截止日滚动365天', '渠道/店铺/会员等级/类目/地区',
           '支付买家数与复购买家数使用同一会员去重键', '会员数据治理组',
           'v2.0', '已发布', '2026-08-01', '365天复购率；滚动复购率', 'BID-017/INV-017'),
    metric('D006', '退货率', '派生指标', '售后域',
           '退货商品金额占GMV的比例；用于衡量商品金额层面的退货损耗，不使用退货订单数口径替代。',
           '退货率 = 退货商品金额 / GMV', '%', '退货验收完成时间/支付成功时间', '渠道/店铺/类目/退货原因',
           'GMV为0时输出空值；不回溯修改原销售期间', '售后数据治理组',
           'v2.0', '已发布', '2026-07-01', '金额退货率', 'BID-018/INV-018'),
    metric('D007', '退款率', '派生指标', '交易域',
           '退款金额占GMV的比例；覆盖仅退款、退货退款和价保退款，用于衡量资金回退强度。',
           '退款率 = 退款金额 / GMV', '%', '退款成功时间/支付成功时间', '渠道/店铺/退款类型/类目/地区',
           'GMV为0时输出空值；退款类型不重复计数', '交易数据治理组',
           'v1.0', '已发布', '2025-01-01', '资金退回率', 'BID-019/INV-019'),
    metric('D008', '客单价', '派生指标', '交易域',
           '单笔支付订单平均成交金额：GMV除以支付订单数；不得使用支付买家数作为分母。',
           '客单价 = GMV / 支付订单数', '元/单', '支付成功时间', '渠道/店铺/类目/地区/订单类型',
           '支付订单数为0时输出空值', '经营分析委员会',
           'v2.0', '已发布', '2026-07-01', '订单客单价', 'BID-020/INV-020'),
    metric('D009', '人均消费金额', '派生指标', '会员域',
           '单个支付买家平均成交金额：GMV除以支付买家数；用于承接历史“人均客单价”误用场景。',
           '人均消费金额 = GMV / 支付买家数', '元/人', '支付成功时间', '渠道/店铺/会员等级/新老客/地区',
           '支付买家数为0时输出空值', '会员数据治理组',
           'v1.0', '已发布', '2025-01-01', '客均消费额', 'BID-021/INV-021'),
    metric('D010', '件单价', '派生指标', '商品域',
           '单件支付商品平均成交金额：GMV除以支付商品件数；赠品计入件数但金额为0，会摊薄件单价。',
           '件单价 = GMV / 支付商品件数', '元/件', '支付成功时间', '渠道/店铺/类目/单品/套装类型',
           '支付商品件数为0时输出空值', '商品数据治理组',
           'v1.0', '已发布', '2025-01-01', '平均商品成交价', 'BID-022/INV-022'),
    metric('D011', '转化率', '派生指标', '流量域',
           '支付买家数占独立访客数的比例；衡量访客到买家的人群转化，不使用订单数或访问会话数替代。',
           '转化率 = 支付买家数 / 独立访客数', '%', '支付成功时间/访问发生时间', '渠道/触点/落地页/地区/设备类型',
           '统一会员去重键；剔除爬虫与内部办公IP', '增长数据治理组',
           'v1.1', '已发布', '2026-04-01', '买家转化率；UV转化率', 'BID-023/INV-023'),
    metric('D012', '连带率', '派生指标', '商品域',
           '单笔支付订单平均购买件数：支付商品件数除以支付订单数；套装按子件展开。',
           '连带率 = 支付商品件数 / 支付订单数', '件/单', '支付成功时间', '渠道/店铺/类目/单品/套装类型',
           '支付订单数为0时输出空值', '商品数据治理组',
           'v1.0', '已发布', '2025-01-01', '件单比；客单件数', 'BID-024/INV-024'),
    metric('D013', '履约及时率', '派生指标', '履约域',
           '履约及时订单数占支付订单数的比例；预售订单按预售承诺时间计算，缺货延迟不豁免。',
           '履约及时率 = 履约及时订单数 / 支付订单数', '%', '支付成功时间', '渠道/店铺/仓库/配送方式/类目',
           '支付订单数为0时输出空值；预售与现货分标签展示', '履约数据治理组',
           'v1.0', '已发布', '2025-01-01', '准时发货率', 'BID-025/INV-025'),
    metric('D014', '存货周转天数', '派生指标', '供应链域',
           '平均库存成本除以销售成本再乘以365天；用于衡量库存资金占用周期，评审通过后进入FY2027预算看板。',
           '存货周转天数 = 平均库存成本 / 销售成本 × 365', '天', '收入确认期间/库存快照日', '仓库/类目/单品/库存状态',
           '销售成本为0时输出空值；剔除报废锁定库存', '供应链数据治理组',
           'v0.9', '评审中', '2026-12-01', '库存周转天数', 'BID-026/INV-026'),
]

M = {m['id']: m for m in CANONICAL_METRICS}
METRIC_BY_NAME = {m['name']: m for m in CANONICAL_METRICS}

# ============================================================
# 2) 语义资产盘点中的冲突/别名资产（不是物理表资产）
# ============================================================

def alias_asset(asset_key, name, kind, domain, definition, version, status,
                replacement, usage_count, owner, note):
    return {
        'asset_key': asset_key, 'name': name, 'kind': kind, 'domain': domain,
        'definition': definition, 'version': version, 'status': status,
        'replacement': replacement, 'usage_count': usage_count, 'owner': owner,
        'note': note,
    }


ALIAS_ASSETS = [
    alias_asset('INV-027', '下单GMV', '派生指标（非标准）', '交易运营BI',
                '按订单提交金额汇总，包含未支付和超时关闭订单。', 'v1.0', '待废弃',
                'AT012下单金额；GMV仅使用D001支付口径', 11, '交易运营部',
                '与GMV同名混用，FY2027预算看板迁移中'),
    alias_asset('INV-028', '毛GMV收入', '派生指标（非标准）', '渠道经营分析',
                '按支付金额直接记收入，未扣退款。', 'v1.0', '待废弃',
                'D002营业收入', 7, '渠道经营组',
                '与营业收入同名异义冲突'),
    alias_asset('INV-029', 'GMV毛利率', '派生指标（非标准）', '渠道经营分析',
                '毛利额除以GMV，分母未扣退款。', 'v1.1', '限制使用',
                'D004毛利率', 5, '渠道经营组',
                '仅允许渠道效率专题使用，禁止进入正式经营复盘'),
    alias_asset('INV-030', '90日复购率', '派生指标（非标准）', 'CRM语义模型',
                '90天内首购 cohort 中再次支付买家占比。', 'v1.0', '限制使用',
                'D005复购率', 9, 'CRM运营组',
                '可保留为专题指标，但不得简写为复购率'),
    alias_asset('INV-031', '退货订单率', '派生指标（非标准）', '售后工单看板',
                '退货订单数除以支付订单数。', 'v1.0', '限制使用',
                'D006退货率', 4, '售后服务组',
                '订单数维度用于工单压力，不进入财务损耗口径'),
    alias_asset('INV-032', '人均客单价', '派生指标（非标准）', 'CRM语义模型',
                'GMV除以支付买家数。', 'v1.0', '待废弃',
                'D009人均消费金额', 3, 'CRM运营组',
                '与客单价分母冲突'),
    alias_asset('INV-033', '订单转化率', '派生指标（非标准）', '广告效果分析',
                '支付订单数除以访问会话数。', 'v1.0', '限制使用',
                'D011转化率', 6, '增长投放组',
                '广告投放专题保留，正式经营复盘禁止使用'),
    alias_asset('INV-034', '净GMV', '派生指标（非标准）', '财务BI',
                '支付金额扣退款金额后的净额。', 'v1.0', '待合并',
                'D002营业收入', 8, '财务分析组',
                '异名同义，合并至营业收入'),
]

# 语义资产盘点：26个正式候选 + 8个别名/冲突资产
INVENTORY_ROWS = []
for i, m in enumerate(CANONICAL_METRICS, 1):
    usage = 18 - (i % 7) if m['kind'] == '原子指标' else 24 - (i % 9)
    INVENTORY_ROWS.append({
        'asset_key': f'INV-{i:03d}', 'name': m['name'], 'kind': m['kind'],
        'domain': m['domain'], 'definition': m['definition'], 'version': m['version'],
        'status': m['status'], 'replacement': '—', 'usage_count': usage,
        'owner': m['owner'], 'note': '正式候选语义资产',
    })
INVENTORY_ROWS.extend(ALIAS_ASSETS)

# ============================================================
# 3) 同名异义 / 异名同义冲突判例
# ============================================================

def conflict(cid, ctype, object_name, side_a, side_b, winner, decision, action,
             severity, linked_metrics, evidence):
    return {
        'id': cid, 'type': ctype, 'object': object_name,
        'side_a': side_a, 'side_b': side_b, 'winner': winner,
        'decision': decision, 'action': action, 'severity': severity,
        'linked_metrics': linked_metrics, 'evidence': evidence,
    }


CONFLICTS = [
    conflict('MC-001', '同名异义', 'GMV',
             {'name': 'GMV', 'definition': '订单提交金额合计，包含未支付和关闭订单', 'source': '交易运营BI/下单GMV'},
             {'name': 'GMV', 'definition': '有效零售订单支付金额合计，不含未支付订单', 'source': '经营分析委员会/D001'},
             '支付口径GMV',
             '同名但分母与业务事件不同。标准GMV采用支付口径；下单金额保留为独立原子指标AT012，不再简写为GMV。',
             '下单GMV资产待废弃；11个下游看板迁移至AT012或D001。', '高', 'D001/AT001/AT012', 'BID-013/INV-027'),
    conflict('MC-002', '同名异义', '营业收入',
             {'name': '营业收入', 'definition': '支付金额直接记收入，未扣退款', 'source': '渠道经营分析/毛GMV收入'},
             {'name': '营业收入', 'definition': 'GMV扣减退款金额后的财务确认净额', 'source': '财务数据治理组/D002'},
             '财务净额口径',
             '财务收入必须与退款和销售成本匹配；毛支付口径不得使用营业收入名称。',
             '毛GMV收入待废弃；7个下游引用迁移至D002。', '高', 'D002/D001/AT005', 'BID-014/INV-028'),
    conflict('MC-003', '同名异义', '毛利率',
             {'name': '毛利率', 'definition': '毛利额除以GMV', 'source': '渠道经营分析/GMV毛利率'},
             {'name': '毛利率', 'definition': '毛利额除以营业收入', 'source': '财务数据治理组/D004'},
             '营业收入分母口径',
             '毛利率衡量财务盈利能力，分母必须与收入确认口径一致；GMV分母只允许作为渠道效率专题指标并全称展示。',
             'GMV毛利率限制使用；正式复盘统一使用D004。', '高', 'D004/D003/D002/D001', 'BID-016/INV-029'),
    conflict('MC-004', '同名异义', '复购率',
             {'name': '复购率', 'definition': '90天首购cohort中再次支付买家占比', 'source': 'CRM语义模型/90日复购率'},
             {'name': '复购率', 'definition': '滚动365天复购买家数除以支付买家数', 'source': '会员数据治理组/D005'},
             '滚动365天口径',
             '正式复购率用于经营复盘和预算，采用稳定滚动365天口径；90天cohort为生命周期专题指标，须全称展示。',
             '90日复购率限制使用；CRM报表标题和字段说明补齐窗口。', '高', 'D005/AT009/AT003', 'BID-017/INV-030'),
    conflict('MC-005', '同名异义', '退货率',
             {'name': '退货率', 'definition': '退货订单数除以支付订单数', 'source': '售后工单看板/退货订单率'},
             {'name': '退货率', 'definition': '退货商品金额除以GMV', 'source': '售后数据治理组/D006'},
             '金额口径退货率',
             '经营损耗看金额，工单压力看订单数；二者不可共用退货率名称。',
             '退货订单率限制使用并全名展示；金额口径进入正式目录。', '高', 'D006/AT006/D001', 'BID-018/INV-031'),
    conflict('MC-006', '同名异义', '客单价',
             {'name': '客单价', 'definition': 'GMV除以支付买家数', 'source': 'CRM语义模型/人均客单价'},
             {'name': '客单价', 'definition': 'GMV除以支付订单数', 'source': '经营分析委员会/D008'},
             '订单分母口径',
             '客单价按订单计价；按买家计价的经济含义是人均消费金额。',
             '人均客单价待废弃；CRM引用迁移至D009。', '中', 'D008/D009/D001/AT002/AT003', 'BID-020/INV-032'),
    conflict('MC-007', '同名异义', '转化率',
             {'name': '转化率', 'definition': '支付订单数除以访问会话数', 'source': '广告效果分析/订单转化率'},
             {'name': '转化率', 'definition': '支付买家数除以独立访客数', 'source': '增长数据治理组/D011'},
             '人群转化口径',
             '正式转化率衡量访客到买家的转化；订单/会话口径用于广告效果专题，不得简写。',
             '订单转化率限制使用；增长报表统一D011。', '中', 'D011/AT003/AT008', 'BID-023/INV-033'),
    conflict('MC-008', '异名同义', '净销售收入',
             {'name': '净销售额', 'definition': '支付金额扣退款金额', 'source': '经营分析委员会'},
             {'name': '净GMV/实收销售额', 'definition': '支付金额扣退款金额', 'source': '财务BI/渠道分析'},
             '营业收入',
             '三个名称公式、时间口径和过滤条件一致，属于异名同义；为减少目录分叉，统一并入营业收入。',
             '净GMV待合并；8个下游引用迁移至D002；净销售额/实收销售额只保留为别名。', '中', 'D002/D001/AT005', 'INV-034'),
    conflict('MC-009', '异名同义', '连带率',
             {'name': '连带率', 'definition': '支付商品件数除以支付订单数', 'source': '商品数据治理组'},
             {'name': '件单比/客单件数', 'definition': '支付商品件数除以支付订单数', 'source': '门店运营/商品运营'},
             '连带率',
             '三者公式与维度一致，统一使用连带率；件单比和客单件数登记为别名。',
             '保留D012唯一标准名；别名进入字典别名列，不新增平行指标。', '低', 'D012/AT004/AT002', 'BID-024'),
    conflict('MC-010', '异名同义', '履约及时率',
             {'name': '履约及时率', 'definition': '承诺时效内揽收订单数除以支付订单数', 'source': '履约数据治理组'},
             {'name': '准时发货率', 'definition': '承诺时效内揽收订单数除以支付订单数', 'source': '仓储运营'},
             '履约及时率',
             '二者公式一致，统一为履约及时率；准时发货率保留为业务别名。',
             '不新增平行指标；仓储看板字段标题改为履约及时率。', '低', 'D013/AT010/AT002', 'BID-025'),
    conflict('MC-011', '异名同义', '件单价',
             {'name': '件单价', 'definition': 'GMV除以支付商品件数', 'source': '商品数据治理组'},
             {'name': '平均商品成交价', 'definition': 'GMV除以支付商品件数', 'source': '渠道经营分析'},
             '件单价',
             '二者公式一致，统一为件单价；平均商品成交价保留为解释性别名。',
             '不新增平行指标；商品报表统一D010。', '低', 'D010/D001/AT004', 'BID-022'),
    conflict('MC-012', '异名同义', '存货周转天数',
             {'name': '存货周转天数', 'definition': '平均库存成本除以销售成本再乘365天', 'source': '供应链数据治理组'},
             {'name': '库存周转天数', 'definition': '平均库存成本除以销售成本再乘365天', 'source': '财务分析组'},
             '存货周转天数',
             '二者公式一致，统一为存货周转天数；库存周转天数作为别名。',
             'D014维持评审中；预算看板启用前完成版本评审。', '中', 'D014/AT011/AT007', 'BID-026'),
]

# ============================================================
# 4) 派生指标血缘映射：27条采纳边 + 8条冲突申报拒绝边
# ============================================================

LINEAGE_SPECS = {
    'D001': [('AT001', '基础量', '+', 'SUM(支付金额)', '支付成功时间', '剔除测试/内部/作废/刷单嫌疑')],
    'D002': [('D001', '被减项', '+', 'GMV', '支付成功时间', '同GMV过滤'),
             ('AT005', '扣减项', '-', '退款金额', '退款成功时间', '退款类型不重复计数')],
    'D003': [('D002', '被减项', '+', '营业收入', '收入确认期间', '收入成本同期间匹配'),
             ('AT007', '扣减项', '-', '销售成本', '收入确认期间', '财务结账范围')],
    'D004': [('D003', '分子', '/', '毛利额', '收入确认期间', '营业收入为0输出空值'),
             ('D002', '分母', '/', '营业收入', '收入确认期间', '营业收入为0输出空值')],
    'D005': [('AT009', '分子', '/', '复购买家数', '滚动365天', '同一会员去重键'),
             ('AT003', '分母', '/', '支付买家数', '滚动365天', '同一会员去重键')],
    'D006': [('AT006', '分子', '/', '退货商品金额', '退货验收完成时间', '不回溯修改原销售期间'),
             ('D001', '分母', '/', 'GMV', '支付成功时间', 'GMV为0输出空值')],
    'D007': [('AT005', '分子', '/', '退款金额', '退款成功时间', '退款类型不重复计数'),
             ('D001', '分母', '/', 'GMV', '支付成功时间', 'GMV为0输出空值')],
    'D008': [('D001', '分子', '/', 'GMV', '支付成功时间', '支付订单数为0输出空值'),
             ('AT002', '分母', '/', '支付订单数', '支付成功时间', '支付订单数为0输出空值')],
    'D009': [('D001', '分子', '/', 'GMV', '支付成功时间', '支付买家数为0输出空值'),
             ('AT003', '分母', '/', '支付买家数', '支付成功时间', '支付买家数为0输出空值')],
    'D010': [('D001', '分子', '/', 'GMV', '支付成功时间', '支付商品件数为0输出空值'),
             ('AT004', '分母', '/', '支付商品件数', '支付成功时间', '支付商品件数为0输出空值')],
    'D011': [('AT003', '分子', '/', '支付买家数', '支付成功时间', '统一会员去重键'),
             ('AT008', '分母', '/', '独立访客数', '访问发生时间', '剔除爬虫与内部办公IP')],
    'D012': [('AT004', '分子', '/', '支付商品件数', '支付成功时间', '套装按子件展开'),
             ('AT002', '分母', '/', '支付订单数', '支付成功时间', '支付订单数为0输出空值')],
    'D013': [('AT010', '分子', '/', '履约及时订单数', '支付成功时间', '预售按承诺时效'),
             ('AT002', '分母', '/', '支付订单数', '支付成功时间', '支付订单数为0输出空值')],
    'D014': [('AT011', '分子', '/', '平均库存成本', '库存快照日', '剔除报废锁定库存'),
             ('AT007', '分母', '/', '销售成本', '收入确认期间', '销售成本为0输出空值')],
}


def input_display(input_key):
    if input_key in M:
        mm = M[input_key]
        return input_key, mm['name'], mm['kind']
    fallback = {
        'NA-90DBUYERS': ('NA-90DBUYERS', '90日复购买家数', '非标准候选'),
        'NA-RETORDERS': ('NA-RETORDERS', '退货订单数', '非标准候选'),
        'NA-SESSIONS': ('NA-SESSIONS', '访问会话数', '非标准候选'),
    }
    return fallback[input_key]


LINEAGE_ROWS = []
seq = 1
for did, inputs in LINEAGE_SPECS.items():
    for input_key, role, op, expr, time_sem, filt in inputs:
        iid, iname, ikind = input_display(input_key)
        LINEAGE_ROWS.append({
            'map_id': f'LM-{seq:03d}', 'derived_id': did, 'derived_name': M[did]['name'],
            'input_id': iid, 'input_name': iname, 'input_kind': ikind,
            'role': role, 'operator': op, 'expression': expr,
            'time_semantics': time_sem, 'dimensions': M[did]['dimensions'],
            'filters': filt, 'source': '标准申报/' + M[did]['owner'],
            'decision': '采纳', 'completeness': '完整',
            'rationale': '符合R-02分类、R-05血缘完整性和冲突裁决结果',
        })
        seq += 1

REJECTED_LINEAGE = [
    ('D001', 'AT012', '基础量', '+', '下单金额替代支付金额', '订单提交时间', '包含未支付/关闭订单', '交易运营BI冲突申报', '拒绝-非支付口径', 'MC-001裁决：下单金额保留为AT012，不进入GMV血缘'),
    ('D002', 'AT001', '唯一输入', '+', '支付金额直接计收入', '支付成功时间', '未扣退款', '渠道经营分析冲突申报', '拒绝-未扣退款', 'MC-002裁决：营业收入必须扣减退款金额'),
    ('D004', 'D001', '分母', '/', 'GMV替代营业收入作分母', '支付成功时间', '分母未扣退款', '渠道经营分析冲突申报', '拒绝-分母不符', 'MC-003裁决：毛利率分母必须为营业收入'),
    ('D005', 'NA-90DBUYERS', '分子', '/', '90日复购买家数替代滚动365天复购买家数', '90天cohort', '窗口不一致', 'CRM语义模型冲突申报', '拒绝-窗口不符', 'MC-004裁决：90天cohort须全称展示，不进入标准复购率血缘'),
    ('D006', 'NA-RETORDERS', '分子', '/', '退货订单数替代退货商品金额', '退货创建时间', '订单数与金额混用', '售后工单看板冲突申报', '拒绝-计量单位不符', 'MC-005裁决：退货率采用金额口径'),
    ('D008', 'AT003', '分母', '/', '支付买家数替代支付订单数', '支付成功时间', '买家与订单混用', 'CRM语义模型冲突申报', '拒绝-分母不符', 'MC-006裁决：买家分母归属人均消费金额'),
    ('D011', 'AT002', '分子', '/', '支付订单数替代支付买家数', '支付成功时间', '订单与买家混用', '广告效果分析冲突申报', '拒绝-分子不符', 'MC-007裁决：正式转化率为人群转化'),
    ('D011', 'NA-SESSIONS', '分母', '/', '访问会话数替代独立访客数', '访问会话时间', '会话与人群混用', '广告效果分析冲突申报', '拒绝-分母不符', 'MC-007裁决：订单/会话口径仅广告专题使用'),
]
for did, input_key, role, op, expr, time_sem, filt, source, decision, rationale in REJECTED_LINEAGE:
    iid, iname, ikind = input_display(input_key)
    LINEAGE_ROWS.append({
        'map_id': f'LM-{seq:03d}', 'derived_id': did, 'derived_name': M[did]['name'],
        'input_id': iid, 'input_name': iname, 'input_kind': ikind,
        'role': role, 'operator': op, 'expression': expr,
        'time_semantics': time_sem, 'dimensions': M[did]['dimensions'],
        'filters': filt, 'source': source, 'decision': decision,
        'completeness': '不适用', 'rationale': rationale,
    })
    seq += 1

# ============================================================
# 5) 版本记录：34个现行/评审资产 + 7个历史版本
# ============================================================

def make_current_version_record(seq, asset_key, name, version, status, owner, summary, approval):
    return {
        'record_id': f'VER-{seq:03d}', 'asset_key': asset_key, 'metric_name': name,
        'version': version, 'record_type': '评审中' if status == '评审中' else '现行',
        'change_level': 'major' if version.endswith('.0') else 'minor',
        'effective': '2026-12-01' if status == '评审中' else '2025-01-01',
        'status': status, 'change_summary': summary,
        'approval': approval, 'replacement': '—', 'compliance': '合规',
        'issue': '—', 'action': '纳入版本台帐例行复核',
    }


VERSION_ROWS = []
for i, row in enumerate(INVENTORY_ROWS, 1):
    summary = '正式候选语义资产当前版本' if row['asset_key'] <= 'INV-026' else '冲突/别名语义资产当前状态'
    VERSION_ROWS.append(make_current_version_record(
        i, row['asset_key'], row['name'], row['version'], row['status'], row['owner'],
        summary, f'DG-2026-{100 + i}'))
# 修正部分现行记录的生效日期，与指标字典保持一致
for rec in VERSION_ROWS:
    key = rec['asset_key']
    inv = next((x for x in INVENTORY_ROWS if x['asset_key'] == key), None)
    if inv and key <= 'INV-026':
        midx = int(key.split('-')[1])
        mm = CANONICAL_METRICS[midx - 1]
        rec['effective'] = mm['effective']
        rec['change_summary'] = f"{mm['name']} {mm['version']}现行口径"
    elif inv:
        rec['effective'] = '2026-07-01'
        rec['change_summary'] = inv['note']
        if inv['status'] in {'待废弃', '待合并'} and inv['usage_count'] > 0:
            rec['action'] = '冻结新增引用；按替代指标完成下游迁移'
        elif inv['status'] == '限制使用':
            rec['action'] = '限制在专题场景；正式经营复盘禁用'
# 历史版本：3个违规判例 + 4个合规迁移判例
HISTORICAL_VERSIONS = [
    ('D001', 'GMV', 'v1.0', '历史', 'major', '2024-06-01', '已废弃', '下单口径GMV初始发布，包含未支付订单', 'DG-2024-061', 'D001 v2.0', '合规', '—', '已完成迁移并冻结引用'),
    ('D002', '营业收入', 'v1.0', '历史', 'major', '2024-06-01', '已废弃', '支付金额直接计收入，未扣退款', 'DG-2024-062', 'D002 v2.0', '合规', '—', '已完成迁移并冻结引用'),
    ('D004', '毛利率', 'v1.1', '历史', 'minor', '2025-09-01', '已废弃', '分母由营业收入改为GMV，但只按minor升版', 'DG-2025-118', 'D004 v2.0', '违规', '分母变化属于major breaking change，违反R-06', '补记违规；正式目录只保留v2.0'),
    ('D005', '复购率', 'v1.0', '历史', 'major', '2024-09-01', '已废弃', '90天cohort复购率初始发布', 'DG-2024-104', 'D005 v2.0', '合规', '—', '更名为90日复购率并限制使用'),
    ('D006', '退货率', 'v1.1', '历史', 'minor', '2025-10-01', '已废弃', '分子由退货商品金额改为退货订单数，但只按minor升版', 'DG-2025-126', 'D006 v2.0', '违规', '分子计量单位变化属于major breaking change，违反R-06', '补记违规；售后看板改用退货订单率全称'),
    ('D008', '客单价', 'v1.0', '历史', 'major', '2024-06-01', '已废弃', 'GMV除以支付买家数', 'DG-2024-063', 'D008 v2.0/D009 v1.0', '合规', '—', '买家分母迁移至人均消费金额'),
    ('D011', '转化率', 'v1.0', '历史', 'patch', '2025-09-15', '已废弃', '未走审批即静默覆盖为订单/会话口径', '缺失', 'D011 v1.1', '违规', '静默覆盖且缺审批单，违反R-06/R-08', '冻结新增引用；补审计留痕'),
]
start = len(VERSION_ROWS) + 1
for j, vals in enumerate(HISTORICAL_VERSIONS, start):
    metric_key, name, ver, rec_type, lvl, eff, status, summary, approval, repl, compliance, issue, action = vals
    VERSION_ROWS.append({
        'record_id': f'VER-{j:03d}', 'asset_key': metric_key, 'metric_name': name,
        'version': ver, 'record_type': rec_type, 'change_level': lvl,
        'effective': eff, 'status': status, 'change_summary': summary,
        'approval': approval, 'replacement': repl, 'compliance': compliance,
        'issue': issue, 'action': action,
    })

# ============================================================
# 6) 自下而上计算全部关键统计
# ============================================================

kind_counts = Counter(m['kind'] for m in CANONICAL_METRICS)
status_counts = Counter(m['status'] for m in CANONICAL_METRICS)
conflict_type_counts = Counter(c['type'] for c in CONFLICTS)
conflict_severity_counts = Counter(c['severity'] for c in CONFLICTS)
lineage_decision_counts = Counter('accepted' if r['decision'] == '采纳' else 'rejected' for r in LINEAGE_ROWS)
accepted_edges = lineage_decision_counts['accepted']
rejected_edges = lineage_decision_counts['rejected']
expected_edge_counts = {k: len(v) for k, v in LINEAGE_SPECS.items()}
actual_accepted_counts = Counter(r['derived_id'] for r in LINEAGE_ROWS if r['decision'] == '采纳')
complete_derived = sorted([did for did, n in expected_edge_counts.items() if actual_accepted_counts[did] == n])
coverage_rate = len(complete_derived) / len(expected_edge_counts)
version_compliance_counts = Counter(v['compliance'] for v in VERSION_ROWS)
migration_incomplete = [a for a in ALIAS_ASSETS if a['status'] in {'待废弃', '待合并'} and a['usage_count'] > 0]
limited_assets = [a for a in ALIAS_ASSETS if a['status'] == '限制使用']

assert kind_counts['原子指标'] + kind_counts['派生指标'] == len(CANONICAL_METRICS)
assert conflict_type_counts['同名异义'] + conflict_type_counts['异名同义'] == len(CONFLICTS)
assert accepted_edges + rejected_edges == len(LINEAGE_ROWS)
assert len(complete_derived) == len(LINEAGE_SPECS)
assert version_compliance_counts['合规'] + version_compliance_counts['违规'] == len(VERSION_ROWS)

# ============================================================
# 7) Excel输出助手
# ============================================================

def write_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, 3)
    ws.freeze_panes = 'A3'


def save_wb(wb, path):
    wb.save(path)
    print('written:', path.name)


def write_note_sheet(ws, title, rows):
    write_title(ws, title, 2)
    ws.append(['说明项', '内容'])
    style_header(ws, 2, 2)
    for a, b in rows:
        ws.append([a, b])
    autowidth(ws, [18, 120])
    wrap_all(ws, 3)

# ============================================================
# 8) 附件01：业务指标口径申报台账
# ============================================================

wb = Workbook()
ws = wb.active
ws.title = '申报明细'
declaration_rows = []
for i, m in enumerate(CANONICAL_METRICS, 1):
    declaration_rows.append([
        f'BID-{i:03d}', m['name'], m['owner'].replace('数据治理组', '部').replace('经营分析委员会', '经营分析委员会'),
        'FY2026年终复盘/FY2027预算', m['kind'], m['definition'], m['formula'],
        m['time_semantics'], m['dimensions'], m['filters'], m['unit'], m['owner'],
        m['evidence'], '标准申报',
    ])
for j, a in enumerate(ALIAS_ASSETS, len(declaration_rows) + 1):
    declaration_rows.append([
        f'BID-{j:03d}', a['name'], a['owner'], '历史看板/专题分析', a['kind'],
        a['definition'], '见附件04冲突证据摘录', '按原资产口径', '渠道/店铺/类目',
        '原资产过滤条件', '按原资产', a['owner'], a['asset_key'], '冲突申报/别名单',
    ])
write_table(ws, '棉朵BloomBaby · 业务指标口径申报台账（截至2026-11-20）',
            ['申报编号', '指标名称', '申报部门', '使用场景', '申报类型', '业务定义', '计算口径', '时间口径', '维度要求', '过滤条件', '单位', '负责人', '证据来源', '申报关系'],
            declaration_rows,
            [10, 18, 20, 24, 16, 58, 46, 22, 34, 38, 10, 20, 18, 18])

ws2 = wb.create_sheet('核心指标覆盖')
coverage_rows = []
for did in sorted(LINEAGE_SPECS):
    m = M[did]
    declarations = sum(1 for r in declaration_rows if r[1] == m['name'])
    aliases = '；'.join(x['name'] for x in ALIAS_ASSETS if m['name'] in x['replacement'] or m['id'] in x['replacement']) or '—'
    coverage_rows.append([did, m['name'], m['formula'], declarations, aliases, m['owner'], m['version'], m['status']])
write_table(ws2, '核心派生指标申报覆盖摘要',
            ['指标ID', '标准指标', '标准公式', '标准申报数', '关联别名/冲突资产', '责任方', '当前版本', '状态'],
            coverage_rows, [10, 18, 46, 12, 36, 22, 12, 10])

ws3 = wb.create_sheet('填写口径')
write_note_sheet(ws3, '申报台账填写口径', [
    ('申报范围', f'{PERIOD}涉及的指标语义资产；申报对象为指标名称、业务定义、公式、时间口径、维度、过滤条件、负责人和证据来源。'),
    ('语义层边界', '本台账只登记指标语义层，不登记物理表、字段、库表owner、密级或存储位置；物理数据资产目录属于另一项盘点任务。'),
    ('标准申报', '标准申报不表示直接入库，仍需按附件02 R-01~R-08完成分类、命名、血缘、冲突和版本核验。'),
    ('冲突申报', '冲突申报保留原业务证据，不预设裁决结果；最终以交付物口径冲突判定表为准。'),
    ('时间锚点', f'基准日{BASE_DATE}；FY2026年终复盘与FY2027预算编制前统一口径。'),
])
save_wb(wb, ATT / '附件01_业务指标口径申报台账.xlsx')

# ============================================================
# 9) 附件02：指标语义治理规则与版本规范
# ============================================================

wb = Workbook()
ws = wb.active
ws.title = '治理规则R01-R08'
rules = [
    ('R-01', '语义层范围', '目录对象仅限指标名称、业务定义、计算公式、时间口径、维度、过滤条件、别名、负责人、版本、状态和下游使用；物理表、字段、库表owner、密级、存储位置不纳入本题目录。', '防止把指标语义目录误做成物理数据资产/表级目录。'),
    ('R-02', '原子/派生分类', '原子指标=可由事实事件直接聚合的基础度量；派生指标=由一个或多个指标经加减乘除、过滤、窗口或维度约束形成。比率指标不得标为原子指标。', '指标分类错误会导致血缘分母失真。'),
    ('R-03', '唯一标准名', '每个正式指标只有一个标准名；同义词进入别名列，不新增平行指标；非标准专题指标必须全称展示并标注限定场景。', '防止异名同义造成目录膨胀。'),
    ('R-04', '冲突仲裁', '财务确认口径优先于渠道运营口径；经营复盘口径优先于专题分析口径；同一公式不得因部门不同而重复建名。', '同名异义必须拆名或裁决唯一口径。'),
    ('R-05', '血缘完整性', '每个派生指标必须枚举全部直接输入指标、输入角色、运算符、时间口径、维度约束和过滤条件；比率指标必须同时登记分子和分母。', '血缘覆盖率必须达到100%。'),
    ('R-06', '版本分级', '输入指标、分子分母、过滤条件、时间窗口或计量单位变化=major；说明、别名、展示格式变化=minor；错别字或元数据修补=patch。major变更必须升主版本并列明迁移期。', '禁止major-as-minor和静默覆盖。'),
    ('R-07', '生命周期', '状态仅允许草稿/评审中/已发布/限制使用/待合并/待废弃/已废弃/已合并；待废弃和待合并必须有替代指标、迁移责任人和截止日期。', '未发布指标不得进入正式经营复盘。'),
    ('R-08', '证据与容差', '指标数量、冲突数量、血缘边数必须精确；比率展示容差±0.1个百分点；版本判定以审批单、生效日期和替代关系为证据。', '所有结论必须能从附件复算。'),
]
write_table(ws, '棉朵BloomBaby · 指标语义治理规则（R-01~R-08）',
            ['规则编号', '规则名称', '规则内容', '控制目的'], rules, [10, 18, 82, 48])

ws2 = wb.create_sheet('分类命名标准')
class_rows = [
    ('原子指标', '直接度量', '支付金额、支付订单数、退款金额、销售成本、独立访客数', '可由事实事件直接聚合；不得是比率或由多个指标派生'),
    ('派生指标', '组合/比率/过滤/窗口', 'GMV、营业收入、毛利率、复购率、退货率、客单价', '必须登记直接输入指标和完整血缘'),
    ('标准名', '唯一正式名称', 'GMV、营业收入、复购率、存货周转天数', '一个指标只有一个标准名'),
    ('别名', '可检索但非正式名称', '成交总额、净销售收入、准时发货率、库存周转天数', '进入别名列，不新增平行目录项'),
    ('专题限定名', '必须全称展示', '90日复购率、退货订单率、订单转化率', '不得简写为复购率/退货率/转化率'),
]
write_table(ws2, '指标分类与命名标准', ['类别', '判定标准', '示例', '控制要求'], class_rows, [16, 24, 62, 66])

ws3 = wb.create_sheet('版本管理矩阵')
version_rules = [
    ('major', '输入指标、分子/分母、过滤条件、时间窗口、计量单位、业务含义变化', '必须升主版本；列明替代关系、迁移期、下游影响', 'GMV由下单口径改支付口径；复购率由90天改365天'),
    ('minor', '新增展示维度、补充说明、增加别名但不改变数值含义', '升次版本；保留原版本行为', '转化率新增触点维度说明'),
    ('patch', '错别字、格式、 owner 联系方式等非数值含义修补', '修补版本；无须迁移', '修正指标描述错别字'),
    ('禁止事项', 'major-as-minor、静默覆盖、缺失审批单、缺失生效日期、废弃版本无替代指标', '判定版本违规并冻结新增引用', '毛利率v1.1、退货率v1.1、转化率v1.0为反面判例'),
]
write_table(ws3, '版本分级矩阵', ['版本级别', '触发条件', '治理要求', '示例/判例'], version_rules, [14, 58, 56, 62])

ws4 = wb.create_sheet('冲突仲裁优先级')
arb_rows = [
    ('P1', '财务确认口径', '涉及收入、毛利、成本、退款等财务确认指标', '财务数据治理组'),
    ('P2', '经营复盘统一口径', '涉及GMV、客单价、转化率、复购率等经营复盘指标', '经营分析委员会'),
    ('P3', '域内专题口径', '售后工单压力、广告投放效果、生命周期cohort等专题', '域owner+数据治理办公室'),
    ('P4', '历史习惯口径', '无明确业务必要性的历史名称', '不保留为标准名'),
]
write_table(ws4, '口径冲突仲裁优先级', ['优先级', '口径层级', '适用范围', '裁决责任'], arb_rows, [10, 24, 70, 34])

ws5 = wb.create_sheet('口径说明')
write_note_sheet(ws5, '治理规则适用口径', [
    ('本题范围', '指标语义层目录专项：原子/派生指标定义、派生血缘映射、同名异义/异名同义冲突判定、口径版本管理。'),
    ('明确排除', '物理数据资产盘点、表级目录、字段owner、密级、存储位置、系统清单不是本题交付对象。'),
    ('基准日', BASE_DATE),
    ('验收口径', '正式指标目录必须由附件申报、血缘、冲突证据和版本记录共同复算；不得只按申报数量汇总。'),
])
save_wb(wb, ATT / '附件02_指标语义治理规则与版本规范.xlsx')

# ============================================================
# 10) 附件03：派生指标血缘映射申报表
# ============================================================

wb = Workbook()
ws = wb.active
ws.title = '血缘申报明细'
lineage_rows_for_att = []
for r in LINEAGE_ROWS:
    lineage_rows_for_att.append([
        r['map_id'], r['derived_id'], r['derived_name'], r['input_id'], r['input_name'],
        r['input_kind'], r['role'], r['operator'], r['expression'], r['time_semantics'],
        r['dimensions'], r['filters'], r['source'],
        '标准申报' if r['decision'] == '采纳' else '冲突申报',
    ])
write_table(ws, '棉朵BloomBaby · 派生指标血缘映射申报表（截至2026-11-20）',
            ['映射编号', '派生指标ID', '派生指标', '输入ID', '输入指标', '输入类型', '输入角色', '运算符', '表达式片段', '时间口径', '维度约束', '过滤条件', '申报方', '申报类型'],
            lineage_rows_for_att,
            [10, 12, 16, 13, 20, 14, 12, 9, 46, 24, 34, 36, 26, 14])

ws2 = wb.create_sheet('派生覆盖摘要')
summary_rows = []
for did in sorted(LINEAGE_SPECS):
    std = [r for r in LINEAGE_ROWS if r['derived_id'] == did and r['decision'] == '采纳']
    alt = [r for r in LINEAGE_ROWS if r['derived_id'] == did and r['decision'] != '采纳']
    roles = Counter(r['role'] for r in std)
    summary_rows.append([
        did, M[did]['name'], len(std), len(alt),
        '；'.join(f'{k}×{v}' for k, v in sorted(roles.items())),
        M[did]['formula'], M[did]['owner'],
    ])
write_table(ws2, '派生指标血缘覆盖摘要',
            ['派生指标ID', '派生指标', '标准申报边数', '冲突申报边数', '标准输入角色构成', '标准公式', '责任方'],
            summary_rows, [12, 18, 14, 14, 38, 58, 24])

ws3 = wb.create_sheet('填写口径')
write_note_sheet(ws3, '血缘申报填写口径', [
    ('血缘粒度', '一行表示派生指标到一个直接输入指标的一条边；比率指标必须至少有分子和分母两条边。'),
    ('输入类型', '输入可以是原子指标，也可以是已登记的派生指标；非标准候选输入必须标注为冲突申报。'),
    ('裁决状态', '本附件仅为申报输入，不预设最终采纳结果；最终采纳/拒绝以交付物派生血缘映射表为准。'),
    ('完整性', '按R-05核验：每个派生指标的直接输入必须闭合，缺一不可。'),
])
save_wb(wb, ATT / '附件03_派生指标血缘映射申报表.xlsx')

# ============================================================
# 11) 附件04：口径冲突登记与证据表
# ============================================================

wb = Workbook()
ws = wb.active
ws.title = '冲突登记'
conflict_rows = []
for c in CONFLICTS:
    conflict_rows.append([
        c['id'], c['type'], c['object'], c['side_a']['name'], c['side_a']['definition'], c['side_a']['source'],
        c['side_b']['name'], c['side_b']['definition'], c['side_b']['source'],
        c['severity'], c['linked_metrics'], c['evidence'],
    ])
write_table(ws, '棉朵BloomBaby · 指标口径冲突登记表（截至2026-11-20）',
            ['冲突编号', '冲突类型', '冲突对象', '口径A名称', '口径A定义', '口径A来源', '口径B名称', '口径B定义', '口径B来源', '严重度', '关联指标', '证据编号'],
            conflict_rows,
            [10, 12, 16, 18, 54, 30, 20, 54, 30, 10, 28, 16])

ws2 = wb.create_sheet('证据摘录')
evidence_rows = []
for c in CONFLICTS:
    for side, label in ((c['side_a'], 'A'), (c['side_b'], 'B')):
        evidence_rows.append([
            c['id'], label, side['name'], side['definition'], side['source'],
            c['type'], c['severity'], '待裁决',
        ])
write_table(ws2, '冲突证据摘录（每个判例两侧口径）',
            ['冲突编号', '证据侧', '指标/资产名称', '定义摘录', '来源', '冲突类型', '严重度', '登记状态'],
            evidence_rows, [10, 8, 20, 70, 34, 12, 10, 12])

ws3 = wb.create_sheet('仲裁口径')
write_note_sheet(ws3, '冲突登记与仲裁口径', [
    ('同名异义', '名称相同但公式、分子分母、时间窗口、过滤条件或计量单位不同；必须裁决唯一标准口径或拆分为不同标准名。'),
    ('异名同义', '名称不同但公式、时间口径、过滤条件和业务含义一致；必须合并为一个标准名，其余进入别名或废弃。'),
    ('严重度', '高=影响FY2026复盘或FY2027预算核心财务/经营指标；中=影响跨部门解读但不改变利润口径；低=纯命名分叉。'),
    ('裁决边界', '本附件登记冲突与证据，不登记裁决结论；裁决结论以交付物口径冲突判定表为准。'),
])
save_wb(wb, ATT / '附件04_口径冲突登记与证据表.xlsx')

# ============================================================
# 12) 附件05：指标语义资产盘点与版本记录
# ============================================================

wb = Workbook()
ws = wb.active
ws.title = '语义资产盘点'
inventory_rows_for_att = []
for r in INVENTORY_ROWS:
    inventory_rows_for_att.append([
        r['asset_key'], r['name'], r['kind'], r['domain'], r['definition'], r['version'],
        r['status'], r['replacement'], r['usage_count'], r['owner'], r['note'],
    ])
write_table(ws, '棉朵BloomBaby · 指标语义资产盘点（不含物理表资产，截至2026-11-20）',
            ['资产编号', '指标/资产名称', '资产类型', '业务域', '定义摘要', '当前版本', '状态', '替代指标/版本', '下游使用数', '负责人', '备注'],
            inventory_rows_for_att,
            [10, 20, 18, 16, 66, 10, 12, 34, 12, 22, 42])

ws2 = wb.create_sheet('版本记录')
version_rows_for_att = []
for v in VERSION_ROWS:
    version_rows_for_att.append([
        v['record_id'], v['asset_key'], v['metric_name'], v['version'], v['record_type'],
        v['change_level'], v['effective'], v['status'], v['change_summary'], v['approval'],
        v['replacement'], v['compliance'], v['issue'],
    ])
write_table(ws2, '指标语义资产版本记录',
            ['记录编号', '资产/指标ID', '指标名称', '版本', '记录类型', '变更级别', '生效日期', '状态', '变更摘要', '审批单', '替代版本/指标', '合规判定', '违规/风险说明'],
            version_rows_for_att,
            [10, 12, 18, 9, 10, 10, 12, 10, 62, 16, 24, 10, 52])

ws3 = wb.create_sheet('下游使用热度')
domain_counter = Counter(r['domain'] for r in INVENTORY_ROWS)
usage_by_domain = defaultdict(int)
status_counter = Counter(r['status'] for r in INVENTORY_ROWS)
usage_by_status = defaultdict(int)
for r in INVENTORY_ROWS:
    usage_by_domain[r['domain']] += r['usage_count']
    usage_by_status[r['status']] += r['usage_count']
heat_rows = []
for k in sorted(domain_counter):
    heat_rows.append(['业务域', k, domain_counter[k], usage_by_domain[k]])
for k in sorted(status_counter):
    heat_rows.append(['状态', k, status_counter[k], usage_by_status[k]])
write_table(ws3, '语义资产下游使用热度汇总', ['统计维度', '取值', '资产数', '下游使用数合计'], heat_rows, [12, 18, 10, 16])

ws4 = wb.create_sheet('口径说明')
write_note_sheet(ws4, '语义资产盘点口径', [
    ('资产对象', '指标语义资产：指标名称、定义、公式、版本、状态、负责人、下游使用数。'),
    ('明确排除', '不登记物理表、字段、表owner、密级、存储路径或系统实例；这些是物理数据资产/表级目录的对象。'),
    ('下游使用数', '指BI语义模型、经营看板、预算模板和分析专题中的引用数量，用于迁移优先级排序，不代表物理表数量。'),
    ('版本证据', '版本记录以审批单、生效日期、替代关系和变更摘要为证据；历史违规记录保留用于审计。'),
])
save_wb(wb, ATT / '附件05_指标语义资产盘点与版本记录.xlsx')

# ============================================================
# 13) 交付物：指标口径字典与派生血缘治理台账
# ============================================================

FORMULA_CACHE = {}

def put(ws, row, col, value):
    cell = ws.cell(row=row, column=col)
    if isinstance(value, tuple) and isinstance(value[0], str) and value[0].startswith('='):
        cell.value = value[0]
        FORMULA_CACHE.setdefault(ws.title, {})[f'{get_column_letter(col)}{row}'] = value[1]
    else:
        cell.value = value


def put_row(ws, row, values, formats=None):
    for i, value in enumerate(values, 1):
        put(ws, row, i, value)
        if formats and i in formats:
            ws.cell(row=row, column=i).number_format = formats[i]


wb = Workbook()
ws = wb.active
ws.title = '指标口径字典'
dict_headers = ['指标ID', '标准指标名', '指标类型', '业务域', '业务定义', '标准公式', '单位', '时间口径', '维度约束', '过滤条件', '负责人', '版本', '状态', '生效日期', '别名', '证据来源']
write_title(ws, '棉朵BloomBaby · 指标口径字典（语义层正式目录，基准日2026-11-20）', len(dict_headers))
ws.append(dict_headers)
style_header(ws, 2, len(dict_headers))
for m in CANONICAL_METRICS:
    ws.append([m['id'], m['name'], m['kind'], m['domain'], m['definition'], m['formula'],
               m['unit'], m['time_semantics'], m['dimensions'], m['filters'], m['owner'],
               m['version'], m['status'], m['effective'], m['aliases'], m['evidence']])
autowidth(ws, [10, 18, 12, 12, 66, 46, 10, 24, 34, 38, 22, 10, 10, 12, 28, 18])
wrap_all(ws, 3)
ws.freeze_panes = 'A3'

ws_map = wb.create_sheet('派生血缘映射')
map_headers = ['映射编号', '派生指标ID', '派生指标', '输入ID', '输入指标', '输入类型', '输入角色', '运算符', '表达式片段', '时间口径', '维度约束', '过滤条件', '来源/申报方', '采纳状态', '完备性标记', '裁决说明']
write_title(ws_map, '派生指标血缘映射台账（直接输入边，含冲突申报裁决）', len(map_headers))
ws_map.append(map_headers)
style_header(ws_map, 2, len(map_headers))
for r in LINEAGE_ROWS:
    ws_map.append([r['map_id'], r['derived_id'], r['derived_name'], r['input_id'], r['input_name'],
                   r['input_kind'], r['role'], r['operator'], r['expression'], r['time_semantics'],
                   r['dimensions'], r['filters'], r['source'], r['decision'], r['completeness'], r['rationale']])
autowidth(ws_map, [10, 12, 16, 13, 20, 14, 12, 9, 48, 24, 34, 38, 28, 18, 12, 64])
wrap_all(ws_map, 3)
ws_map.freeze_panes = 'A3'

ws_cf = wb.create_sheet('口径冲突判定')
cf_headers = ['冲突编号', '冲突类型', '冲突对象', '口径A', '口径B', '裁决标准口径', '判定结论', '治理动作', '严重度', '关联指标', '证据来源']
write_title(ws_cf, '同名异义/异名同义冲突判定台账', len(cf_headers))
ws_cf.append(cf_headers)
style_header(ws_cf, 2, len(cf_headers))
for c in CONFLICTS:
    side_a_text = f"{c['side_a']['name']}：{c['side_a']['definition']}（{c['side_a']['source']}）"
    side_b_text = f"{c['side_b']['name']}：{c['side_b']['definition']}（{c['side_b']['source']}）"
    ws_cf.append([c['id'], c['type'], c['object'], side_a_text, side_b_text, c['winner'],
                  c['decision'], c['action'], c['severity'], c['linked_metrics'], c['evidence']])
autowidth(ws_cf, [10, 12, 16, 68, 68, 20, 72, 54, 10, 28, 16])
wrap_all(ws_cf, 3)
ws_cf.freeze_panes = 'A3'

ws_ver = wb.create_sheet('版本治理台账')
ver_headers = ['记录编号', '资产/指标ID', '指标名称', '版本', '记录类型', '变更级别', '生效日期', '状态', '变更摘要', '审批单', '替代版本/指标', '合规判定', '违规/风险说明', '治理动作']
write_title(ws_ver, '指标口径版本治理台账（含历史违规判例）', len(ver_headers))
ws_ver.append(ver_headers)
style_header(ws_ver, 2, len(ver_headers))
for v in VERSION_ROWS:
    ws_ver.append([v['record_id'], v['asset_key'], v['metric_name'], v['version'], v['record_type'],
                   v['change_level'], v['effective'], v['status'], v['change_summary'], v['approval'],
                   v['replacement'], v['compliance'], v['issue'], v['action']])
autowidth(ws_ver, [10, 12, 18, 9, 10, 10, 12, 10, 62, 16, 24, 10, 52, 46])
wrap_all(ws_ver, 3)
ws_ver.freeze_panes = 'A3'

ws_case = wb.create_sheet('口径说明与判例')
write_title(ws_case, '口径说明、关键判例与边界声明', 4)
ws_case.append(['类别', '编号/对象', '说明', '证据位置'])
style_header(ws_case, 2, 4)
case_rows = [
    ('范围边界', '语义层目录', '本题只编制指标语义层目录：指标定义、派生血缘、冲突裁决、版本治理；不编制物理数据资产、表级目录、字段owner、密级和存储位置。', '附件02 R-01'),
    ('分类判例', '原子/派生', f'正式目录{len(CANONICAL_METRICS)}个指标：原子{kind_counts["原子指标"]}个、派生{kind_counts["派生指标"]}个；比率类指标全部为派生指标。', '指标口径字典'),
    ('血缘判例', '派生血缘', f'血缘申报{len(LINEAGE_ROWS)}条边，其中采纳{accepted_edges}条、拒绝{rejected_edges}条；{len(complete_derived)}/{len(LINEAGE_SPECS)}个派生指标输入闭合，覆盖率{coverage_rate*100:.1f}%。', '派生血缘映射'),
    ('冲突判例', 'GMV/收入/毛利率/复购率/退货率', '同名异义集中在核心经营指标：GMV下单vs支付、营业收入毛支付vs净额、毛利率GMV分母vs收入分母、复购率90天vs365天、退货率订单数vs金额。', 'MC-001~MC-005'),
    ('冲突判例', '异名同义', '净销售额/净GMV/实收销售额并入营业收入；件单比/客单件数并入连带率；准时发货率并入履约及时率；库存周转天数并入存货周转天数。', 'MC-008~MC-012'),
    ('版本判例', 'major-as-minor', '毛利率v1.1、退货率v1.1把分子/分母 breaking change 错按minor升版；转化率v1.0存在静默覆盖和审批缺失。三条均判版本违规。', '/'.join(v['record_id'] for v in VERSION_ROWS if v['compliance'] == '违规')),
    ('迁移判例', '待废弃/待合并资产', f'{len(migration_incomplete)}个待废弃或待合并资产仍有下游引用：' + '、'.join(f"{a['name']}×{a['usage_count']}" for a in migration_incomplete) + '；须冻结新增引用并按替代指标迁移。', '版本治理台账'),
    ('限制使用', '专题指标', f'{len(limited_assets)}个冲突资产允许专题全称保留：' + '、'.join(a['name'] for a in limited_assets) + '；不得进入正式经营复盘。', '语义资产盘点'),
    ('容差', 'R-08', '指标数量、冲突数量、血缘边数和版本记录数精确；比率展示容差±0.1个百分点；公式语义等价可接受但不得改变分子分母。', '附件02 R-08'),
]
for r in case_rows:
    ws_case.append(list(r))
autowidth(ws_case, [14, 22, 100, 30])
wrap_all(ws_case, 3)

# 总览sheet放最前，包含真实Excel公式
ws_sum = wb.create_sheet('指标字典总览', 0)
write_title(ws_sum, '棉朵BloomBaby · 指标口径字典专项总览（基准日2026-11-20）', 5)
ws_sum.append(['核查项', '结果', '复算口径', '证据位置', '结论'])
style_header(ws_sum, 2, 5)
metric_rows = len(CANONICAL_METRICS)
lineage_rows = len(LINEAGE_ROWS)
conflict_rows_n = len(CONFLICTS)
version_rows_n = len(VERSION_ROWS)
metric_end = metric_rows + 2
map_end = lineage_rows + 2
cf_end = conflict_rows_n + 2
ver_end = version_rows_n + 2
summary_specs = [
    ('正式目录指标数', (f"=COUNTA('指标口径字典'!A3:A{metric_end})", metric_rows), '指标口径字典逐行计数', '指标口径字典', f'{metric_rows}个正式候选指标'),
    ('原子指标数', (f"=COUNTIF('指标口径字典'!C3:C{metric_end},\"原子指标\")", kind_counts['原子指标']), '指标类型=原子指标', '指标口径字典', '基础度量层'),
    ('派生指标数', (f"=COUNTIF('指标口径字典'!C3:C{metric_end},\"派生指标\")", kind_counts['派生指标']), '指标类型=派生指标', '指标口径字典', '语义派生层'),
    ('血缘申报边数', (f"=COUNTA('派生血缘映射'!A3:A{map_end})", lineage_rows), '血缘映射逐行计数', '派生血缘映射', '含标准与冲突申报'),
    ('采纳血缘边数', (f"=COUNTIF('派生血缘映射'!N3:N{map_end},\"采纳\")", accepted_edges), '采纳状态=采纳', '派生血缘映射', '标准血缘'),
    ('拒绝血缘边数', (f"=COUNTIF('派生血缘映射'!O3:O{map_end},\"不适用\")", rejected_edges), '完备性标记=不适用', '派生血缘映射', '冲突口径剔除'),
    ('血缘采纳率', ('=B7/B6', accepted_edges / lineage_rows), '采纳血缘边数/血缘申报边数', '指标字典总览', '冲突申报不入正式血缘'),
    ('冲突判例数', (f"=COUNTA('口径冲突判定'!A3:A{cf_end})", conflict_rows_n), '冲突判定逐行计数', '口径冲突判定', '全部完成裁决'),
    ('同名异义判例数', (f"=COUNTIF('口径冲突判定'!B3:B{cf_end},\"同名异义\")", conflict_type_counts['同名异义']), '冲突类型=同名异义', '口径冲突判定', '核心经营指标高风险'),
    ('异名同义判例数', (f"=COUNTIF('口径冲突判定'!B3:B{cf_end},\"异名同义\")", conflict_type_counts['异名同义']), '冲突类型=异名同义', '口径冲突判定', '合并别名'),
    ('版本记录数', (f"=COUNTA('版本治理台账'!A3:A{ver_end})", version_rows_n), '版本记录逐行计数', '版本治理台账', '含现行和历史'),
    ('版本违规数', (f"=COUNTIF('版本治理台账'!L3:L{ver_end},\"违规\")", version_compliance_counts['违规']), '合规判定=违规', '版本治理台账', '冻结新增引用并补审计'),
    ('迁移未完资产数', (f"=COUNTIF('版本治理台账'!H3:H{ver_end},\"待废弃\")+COUNTIF('版本治理台账'!H3:H{ver_end},\"待合并\")", len(migration_incomplete)), '状态=待废弃或待合并', '版本治理台账', '待废弃/待合并资产'),
]
for idx, row in enumerate(summary_specs, 3):
    put_row(ws_sum, idx, list(row), {2: '0.0%' if row[0] == '血缘采纳率' else '0'})
# 说明区
note_row = 3 + len(summary_specs) + 1
ws_sum.cell(note_row, 1, '关键结论').font = SECT_FONT
conclusions = [
    f'正式目录共{metric_rows}个指标：原子{kind_counts["原子指标"]}个、派生{kind_counts["派生指标"]}个；核心指标GMV、营业收入、毛利率、复购率、退货率均已完成唯一标准口径裁决。',
    f'派生血缘申报{lineage_rows}条边，采纳{accepted_edges}条、拒绝{rejected_edges}条；{len(complete_derived)}/{len(LINEAGE_SPECS)}个派生指标输入闭合，血缘覆盖率{coverage_rate*100:.1f}%。',
    f'冲突判例{conflict_rows_n}个：同名异义{conflict_type_counts["同名异义"]}个、异名同义{conflict_type_counts["异名同义"]}个；高严重度{conflict_severity_counts["高"]}个。',
    f'版本记录{version_rows_n}条，违规{version_compliance_counts["违规"]}条；{len(migration_incomplete)}个待废弃/待合并资产仍有下游引用，须冻结新增引用。',
]
for i, text in enumerate(conclusions, note_row + 1):
    ws_sum.cell(i, 1, f'{i - note_row}.')
    ws_sum.cell(i, 2, text)
    ws_sum.merge_cells(start_row=i, start_column=2, end_row=i, end_column=5)
autowidth(ws_sum, [20, 16, 44, 22, 34])
wrap_all(ws_sum, 3)
ws_sum.freeze_panes = 'A3'

# 高亮关键判定列
for row in ws_map.iter_rows(min_row=3, max_row=map_end, min_col=14, max_col=14):
    for cell in row:
        cell.fill = OK_FILL if cell.value == '采纳' else BAD_FILL
for row in ws_ver.iter_rows(min_row=3, max_row=ver_end, min_col=12, max_col=12):
    for cell in row:
        cell.fill = BAD_FILL if cell.value == '违规' else OK_FILL

dlv_path = DEL / '指标口径字典与派生血缘治理台账.xlsx'
wb.save(dlv_path)

# ============================================================
# 14) OOXML缓存值补丁与校验
# ============================================================

def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ET.register_namespace('', ns)
    raw_bytes = xlsx_path.read_bytes()
    zin = zipfile.ZipFile(io.BytesIO(raw_bytes), 'r')
    wb_root = ET.fromstring(zin.read('xl/workbook.xml'))
    rels_root = ET.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
    rid_to_target = {}
    for rel in rels_root:
        target = rel.attrib['Target'].lstrip('/')
        if not target.startswith('xl/'):
            target = 'xl/' + target
        rid_to_target[rel.attrib['Id']] = target
    target_to_sheet = {}
    for sh in wb_root.findall(f'.//{{{ns}}}sheet'):
        rid = sh.attrib[f'{{{rel_ns}}}id']
        target_to_sheet[rid_to_target[rid]] = sh.attrib['name']
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sheet_name = target_to_sheet.get(item.filename)
            if sheet_name and sheet_name in cache_by_sheet and cache_by_sheet[sheet_name]:
                sheet_cache = cache_by_sheet[sheet_name]
                root = ET.fromstring(data)
                for c_el in root.findall(f'.//{{{ns}}}c'):
                    ref = c_el.attrib.get('r')
                    if ref in sheet_cache:
                        value = sheet_cache[ref]
                        v_el = c_el.find(f'{{{ns}}}v')
                        if v_el is None:
                            v_el = ET.SubElement(c_el, f'{{{ns}}}v')
                        if isinstance(value, bool):
                            c_el.attrib['t'] = 'b'
                            v_el.text = '1' if value else '0'
                        elif isinstance(value, (int, float)):
                            c_el.attrib.pop('t', None)
                            v_el.text = str(value)
                        else:
                            c_el.attrib['t'] = 'str'
                            v_el.text = str(value)
                data = ET.tostring(root, encoding='utf-8', xml_declaration=True)
            zout.writestr(item, data)
    zin.close()
    xlsx_path.write_bytes(out_buf.getvalue())


def verify_cached_formulas(xlsx_path, cache_by_sheet):
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    zin = zipfile.ZipFile(xlsx_path, 'r')
    wb_root = ET.fromstring(zin.read('xl/workbook.xml'))
    rels_root = ET.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
    rid_to_target = {}
    for rel in rels_root:
        target = rel.attrib['Target'].lstrip('/')
        if not target.startswith('xl/'):
            target = 'xl/' + target
        rid_to_target[rel.attrib['Id']] = target
    sheet_to_target = {}
    for sh in wb_root.findall(f'.//{{{ns}}}sheet'):
        rid = sh.attrib[f'{{{rel_ns}}}id']
        sheet_to_target[sh.attrib['name']] = rid_to_target[rid]
    checked = 0
    for sheet_name, cells in cache_by_sheet.items():
        root = ET.fromstring(zin.read(sheet_to_target[sheet_name]))
        cell_map = {c.attrib.get('r'): c for c in root.findall(f'.//{{{ns}}}c')}
        for ref, expected in cells.items():
            c_el = cell_map[ref]
            f_el = c_el.find(f'{{{ns}}}f')
            v_el = c_el.find(f'{{{ns}}}v')
            assert f_el is not None and f_el.text, f'{sheet_name}!{ref} 缺公式'
            assert v_el is not None and v_el.text is not None, f'{sheet_name}!{ref} 缺缓存值'
            if isinstance(expected, float):
                assert abs(float(v_el.text) - expected) < 1e-12, f'{sheet_name}!{ref} 缓存值不符'
            else:
                assert v_el.text == str(expected), f'{sheet_name}!{ref} 缓存值不符'
            checked += 1
    zin.close()
    return checked


apply_cached_values_to_xlsx(dlv_path, FORMULA_CACHE)
formula_cells_checked = verify_cached_formulas(dlv_path, FORMULA_CACHE)

# ============================================================
# 15) stats.json：全部数字自下而上实算
# ============================================================

stats = {
    'tid': TID,
    'as_of': BASE_DATE,
    'scenario': PERIOD,
    'metric_catalog': {
        'total_metrics': len(CANONICAL_METRICS),
        'atomic_metrics': kind_counts['原子指标'],
        'derived_metrics': kind_counts['派生指标'],
        'published_metrics': status_counts['已发布'],
        'reviewing_metrics': status_counts['评审中'],
        'core_derived_metrics': len(LINEAGE_SPECS),
    },
    'semantic_inventory': {
        'semantic_assets_total': len(INVENTORY_ROWS),
        'business_declarations': len(declaration_rows),
        'canonical_assets': len(CANONICAL_METRICS),
        'alias_or_conflict_assets': len(ALIAS_ASSETS),
        'migration_incomplete_assets': len(migration_incomplete),
        'limited_use_assets': len(limited_assets),
        'downstream_usage_total': sum(r['usage_count'] for r in INVENTORY_ROWS),
    },
    'conflicts': {
        'total_cases': len(CONFLICTS),
        'same_name_different_meaning': conflict_type_counts['同名异义'],
        'different_name_same_meaning': conflict_type_counts['异名同义'],
        'high_severity': conflict_severity_counts['高'],
        'medium_severity': conflict_severity_counts['中'],
        'low_severity': conflict_severity_counts['低'],
    },
    'lineage': {
        'declared_edges': len(LINEAGE_ROWS),
        'accepted_edges': accepted_edges,
        'rejected_edges': rejected_edges,
        'adoption_rate_pct': round(accepted_edges / len(LINEAGE_ROWS) * 100, 1),
        'derived_metrics_total': len(LINEAGE_SPECS),
        'complete_derived_metrics': len(complete_derived),
        'coverage_pct': round(coverage_rate * 100, 1),
        'expected_edge_counts': dict(sorted(expected_edge_counts.items())),
        'accepted_edge_counts': dict(sorted(actual_accepted_counts.items())),
    },
    'versions': {
        'version_records_total': len(VERSION_ROWS),
        'compliant_records': version_compliance_counts['合规'],
        'violation_records': version_compliance_counts['违规'],
        'compliance_rate_pct': round(version_compliance_counts['合规'] / len(VERSION_ROWS) * 100, 1),
        'violation_ids': sorted(v['record_id'] for v in VERSION_ROWS if v['compliance'] == '违规'),
    },
    'artifacts': {
        'attachments_xlsx': len(list(ATT.glob('*.xlsx'))),
        'deliverables_xlsx': len(list(DEL.glob('*.xlsx'))),
        'deliverable_sheets': len(wb.sheetnames),
        'formula_cache_cells_checked': formula_cells_checked,
        'deliverable_file': dlv_path.name,
    },
    'self_checks': {
        'metric_type_sum_equals_total': kind_counts['原子指标'] + kind_counts['派生指标'] == len(CANONICAL_METRICS),
        'conflict_type_sum_equals_total': conflict_type_counts['同名异义'] + conflict_type_counts['异名同义'] == len(CONFLICTS),
        'lineage_decision_sum_equals_total': accepted_edges + rejected_edges == len(LINEAGE_ROWS),
        'all_derived_lineage_complete': len(complete_derived) == len(LINEAGE_SPECS),
        'version_compliance_sum_equals_total': version_compliance_counts['合规'] + version_compliance_counts['违规'] == len(VERSION_ROWS),
    },
}

stats_path = TMP / 'stats.json'
stats_path.write_text(json.dumps(stats, ensure_ascii=False, indent=2), encoding='utf-8')
print('generated attachments=', stats['artifacts']['attachments_xlsx'], 'deliverables=', stats['artifacts']['deliverables_xlsx'], 'stats=', stats_path)
print('metrics:', json.dumps(stats['metric_catalog'], ensure_ascii=False))
print('conflicts:', json.dumps(stats['conflicts'], ensure_ascii=False))
print('lineage:', json.dumps(stats['lineage'], ensure_ascii=False))
print('versions:', json.dumps(stats['versions'], ensure_ascii=False))
print('formula_cells_checked:', formula_cells_checked)
print('ALL DONE')
