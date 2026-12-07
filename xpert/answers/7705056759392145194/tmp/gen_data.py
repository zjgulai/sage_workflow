#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056759392145194 · 订单履约监控工作流/计算订单承诺时效
场景：OMS承诺时效引擎双11前暂停批处理，2025-10-30~11-01积压62单待承诺。
人工按规则补算T0/发运日/承诺送达日，判定渠道发货时限与送达承诺合规性。
产出：attachments 5份 + deliverables 1份 + tmp/derived.json
所有 golden 数字由 wave26_common 确定性计算，可由附件复算。
"""
import json, os, sys
from collections import Counter
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave20')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
from wave26_common import (build_universe, CH_NAME, CH_WH, WH_NAME, WH_CUTOFF,
                            ZONES, ZONE_NAME, TRANSIT, METHODS, METHOD_TIER,
                            CH_SHIPBY, CH_PROMISE, SKU, SKU_W, SKU_NAME,
                            PEAK_START, PEAK_END, D, DT)

BASE = '/Users/pray/project/xpert/answers/7705056759392145194'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

orders = build_universe()
BATCH = [o for o in orders if o['order_date'] <= D('2025-11-01')]
assert len(BATCH) == 62, len(BATCH)
SNAP_NOTE = '2025-11-01 20:00（UTC+8）OMS承诺引擎恢复前人工补算'

# ============ 附件01 待承诺订单清单 ============
def build_att01():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '待承诺订单'
    write_title(ws, '待承诺订单清单（下单窗口2025-10-30~11-01，UTC+8）', 12)
    ws.append([])
    ws.append(['数据口径', 'OMS渠道订单池中 status=待承诺时效 的订单；金额=ΣSKU建议零售价USD×数量（内部核算口径）', '', '', '', '', '', '', '', '', '', ''])
    ws.append([])
    hdr = ['订单号', '渠道', '国家/站点', '目的区域', '履约仓', '商品明细(SKU×数量)',
           '订单总重kg(待核)', '下单时间(UTC+8)', '订单金额USD', '币种', '买家备注', '包裹数']
    ws.append(hdr); style_header(ws, ws.max_row, 12)
    notes = {0: 'Prime会员-加急', 5: '两件尺寸差异大需分仓核对', 12: '直播间订单-催发货',
             20: '大件需预约送货上门', 33: '礼品订单-勿放露天', 47: '地址含门牌号需人工复核',
             55: '复购客户', 61: '双11预售尾款单'}
    for i, o in enumerate(BATCH):
        ws.append([o['order_no'], o['ch_name'], o['country'], o['zone_name'], o['wh_name'],
                   o['item_str'], '', o['order_dt'].strftime('%Y-%m-%d %H:%M'),
                   o['amount'], {'AMZ-US':'USD','AMZ-DE':'EUR','AMZ-UK':'GBP','TT-US':'USD',
                                 'TT-UK':'GBP','ML-MX':'MXN','SF-US':'USD','SF-EU':'EUR'}[o['ch']],
                   notes.get(i, ''), 1])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', round(sum(o['amount'] for o in BATCH), 2), '', '', len(BATCH)])
    autowidth(ws, [20, 14, 10, 14, 18, 34, 12, 18, 12, 8, 26, 8]); wrap_all(ws, 4)
    wb.save(os.path.join(ATT, '附件01_待承诺订单清单.xlsx'))

# ============ 附件02 仓库截单与处理规则 ============
def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '截单与处理规则'
    write_title(ws, '履约仓截单与拣货打包处理规则（WH-RULE-2025-11版）', 5)
    ws.append([]); ws.append(['规则编号', '规则内容', '权威参数', '适用范围', '备注'])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('WH-01', '仓库截单时间（已按仓所在地时区换算为UTC+8）；下单时间≤截单且当日为工作日→当日计入T0',
      'WH-US美西仓12:00；WH-EU欧洲仓15:00；WH-MX墨西哥仓11:00', '全部订单', '截单后下单顺延至下一工作日'),
     ('WH-02', '工作日定义：周一至周五；监控窗口2025-10-28~11-21内各仓所在地无法定假日',
      '周一~周五', '全部订单', '双11为平台大促非公共假日'),
     ('WH-03', 'T0截单日=最近一个满足「工作日且下单时间≤截单」的日期；下单日晚于截单或当天非工作日→T0=下一工作日',
      '见WH-01/02', '全部订单', 'T0为第0日，处理时效自T0后起算'),
     ('WH-04', '拣货打包处理时效（工作日）：小包经济/标准快递=1个工作日；大件货运=2个工作日',
      'E/S=1bd；D=2bd', '按附件05配送方式判定', '发运日=T0+N个工作日（T0为第0日）'),
     ('WH-05', '双11高峰处理加成：T0落在2025-11-08~11-21期间，发运日再顺延1个工作日',
      '窗口[11-08,11-21]', 'T0在窗口内订单', '三仓同步执行'),
     ('WH-06', '发运口径：发运日=承运商上门揽收日（EOD揽收）；承诺送达日=发运日+干线自然日数（含末端派送，不顺延周末）',
      '见附件03', '全部订单', '干线天数按发运仓×目的区域×配送方式取值'),
    ]: ws.append(list(r))
    autowidth(ws, [10, 62, 30, 16, 30]); wrap_all(ws, 3)

    ws2 = wb.create_sheet('业务日历')
    write_title(ws2, '2025-10-28~11-21 业务日速查（工作日=周一至周五）', 8)
    ws2.append([]); ws2.append(['日期', '星期', '是否工作日', '备注', '', '', '', ''])
    style_header(ws2, ws2.max_row, 8)
    import datetime as _dt
    wk = '一二三四五六日'
    for i in range(25):
        d = _dt.date(2025, 10, 28) + _dt.timedelta(days=i)
        note = ''
        if d == _dt.date(2025, 11, 1): note = '双11预热启动（周六）'
        if d == _dt.date(2025, 11, 8): note = '双11正式开售（周六）'
        if d == _dt.date(2025, 11, 11): note = '双11尖峰（周二）'
        ws2.append([d.isoformat(), '周' + wk[d.weekday()], '是' if d.weekday() < 5 else '否', note])
    autowidth(ws2, [12, 8, 10, 26, 4, 4, 4, 4]); wrap_all(ws2, 3)
    wb.save(os.path.join(ATT, '附件02_仓库截单与处理规则.xlsx'))

# ============ 附件03 干线运输时效矩阵 ============
def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '干线时效矩阵'
    write_title(ws, '干线+末端派送时效矩阵（自然日，2025-11版）', 8)
    ws.append([])
    ws.append(['口径', '发运仓×目的区域×配送方式 → 门到门自然日数（含干线+清关+末端派送）；大件货运含上门预约派送'])
    ws.append([])
    hdr = ['发运仓', '目的区域', '区域说明', '小包经济E(自然日)', '标准快递S(自然日)', '大件货运D(自然日)', '承运商组合', '备注']
    ws.append(hdr); style_header(ws, ws.max_row, 8)
    carriers = {'WH-US': 'USPS/UPS/FedEx经济线·UPS/FedEx标准·XPO货运',
                'WH-EU': 'DPD/GLS经济·DHL/DPD标准·DACHSER货运',
                'WH-MX': '99minutos/Estafeta经济·UPS标准·Fletes货运'}
    for wh in ['WH-US', 'WH-EU', 'WH-MX']:
        for z in ZONES:
            if z not in TRANSIT[wh]: continue
            e, s, d = TRANSIT[wh][z]
            ws.append([WH_NAME[wh], z, ZONE_NAME[z], e, s, d, carriers[wh],
                       '双11期间干线时效可能+0~1天，以实际轨迹为准' if wh != 'WH-MX' else ''])
    ws.append([])
    ws.append(['说明', '取值=发运日+N自然日=承诺送达日；周末照常派送不顺延；大件货运需预约派送时段', '', '', '', '', '', ''])
    autowidth(ws, [18, 10, 20, 14, 14, 14, 34, 34]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件03_干线运输时效矩阵.xlsx'))

# ============ 附件04 渠道承诺规则 ============
def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '渠道承诺规则'
    write_title(ws, '渠道发货时限与送达承诺规则（CH-RULE-2025-11版）', 7)
    ws.append([]); ws.append(['规则编号', '渠道', '发货时限(工作日)', '送达承诺上限-标准件(自然日)', '送达承诺上限-大件(自然日)', '判定口径', '违规处理'])
    style_header(ws, ws.max_row, 7)
    ch_full = {'AMZ-US':'Amazon US','AMZ-DE':'Amazon DE','AMZ-UK':'Amazon UK',
               'TT-US':'TikTok Shop US','TT-UK':'TikTok Shop UK','ML-MX':'MercadoLibre MX',
               'SF-US':'Shopify US','SF-EU':'Shopify EU'}
    for code, name in ch_full.items():
        k = CH_SHIPBY[code]; ls, ld = CH_PROMISE[code]
        ws.append([f'CH-{code}', name, f'下单后第{k}个工作日内须发货(发运日≤ship-by日)',
                   f'≤下单后{ls}个自然日送达', f'≤下单后{ld}个自然日送达',
                   '发运日>ship-by日→发货超时；承诺送达日>下单日+上限→承诺超期',
                   '发货超时：渠道考核VTR/延迟发货率；承诺超期：升级履约专员评估改派或改约'])
    ws.append([])
    ws.append(['口径说明', 'ship-by日=下单日起第K个工作日（不含下单日，周末顺延）；送达上限自下单日（自然日）起算；承诺送达日=发运日+干线天数', '', '', '', '', ''])
    autowidth(ws, [12, 18, 34, 26, 26, 40, 36]); wrap_all(ws, 3)
    wb.save(os.path.join(ATT, '附件04_渠道承诺规则.xlsx'))

# ============ 附件05 SKU属性与配送方式判定 ============
def build_att05():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '配送方式判定'
    write_title(ws, 'SKU重量属性与配送方式判定规则（SHIP-RULE-2025-11版）', 5)
    ws.append([]); ws.append(['规则编号', '规则内容', '权威参数', '适用范围', '备注'])
    style_header(ws, ws.max_row, 5)
    for r in [
     ('SHP-01', '配送方式判定：任一商品单件重量≥5.0kg 或 订单总重≥8.0kg → D大件货运；否则总重≥2.0kg → S标准快递；否则 → E小包经济',
      '单件≥5.0kg；总重≥8.0kg→D；总重≥2.0kg→S；其余→E', '全部订单', '重量=SKU主数据单件重量×数量合计'),
     ('SHP-02', '大件货运时效：处理2个工作日+干线按D档；需预约派送时段', 'N=2bd', 'D类订单', '见附件02/03'),
     ('SHP-03', '小包经济适用：总重<2.0kg且无单件≥5kg；时效E档', '—', 'E类订单', '—'),
    ]: ws.append(list(r))
    autowidth(ws, [10, 66, 34, 12, 20]); wrap_all(ws, 3)

    ws2 = wb.create_sheet('SKU重量表')
    write_title(ws2, 'SKU单件重量表（源自SKU总表2025-10-31快照）', 4)
    ws2.append([]); ws2.append(['SKU编码', '商品名称', '单件重量(kg)', '零售价USD(核算口径)'])
    style_header(ws2, ws2.max_row, 4)
    for code in sorted(SKU):
        name, w, p = SKU[code]
        ws2.append([code, name, w, p])
    autowidth(ws2, [12, 22, 14, 18]); wrap_all(ws2, 3)
    wb.save(os.path.join(ATT, '附件05_SKU属性与配送方式判定.xlsx'))

# ============ Deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '核算总表'
    write_title(ws, '待承诺订单时效核算表（62单，基准2025-11-01 20:00 UTC+8）', 13)
    ws.append([])
    hdr = ['订单号', '渠道', '目的区域', '配送方式', '订单总重kg', 'T0截单日', '发运日',
           '干线天数', '承诺送达日', '发货时限日', '送达上限(自然日)', '合规判定', '备注']
    ws.append(hdr); style_header(ws, ws.max_row, 13)
    ship_late_n = promise_over_n = both_n = 0
    for o in BATCH:
        verdict = []
        if o['ship_late']: verdict.append('发货超时'); ship_late_n += 1
        if o['promise_over']: verdict.append('承诺超期'); promise_over_n += 1
        if not verdict: verdict.append('合规')
        else: both_n += (o['ship_late'] and o['promise_over'])
        ws.append([o['order_no'], o['ch_name'], o['zone_name'], o['method_name'],
                   o['total_w'], o['t0'].isoformat(), o['dispatch'].isoformat(),
                   o['transit'], o['promised'].isoformat(), o['ship_by'].isoformat(),
                   o['promise_lim'], '；'.join(verdict),
                   f"T0={o['t0']}+{o['n_proc']}bd→发运{o['dispatch']}" if o['ship_late'] or o['promise_over'] else ''])
    ws.append([])
    ws.append(['合计', '', '', '', '', '', '', '', '', '', '', '',
               f'发货超时{ship_late_n}单/承诺超期{promise_over_n}单/双异常{both_n}单'])
    autowidth(ws, [20, 13, 16, 10, 10, 11, 11, 9, 11, 11, 14, 16, 30]); wrap_all(ws, 3)

    ws2 = wb.create_sheet('异常清单')
    write_title(ws2, '时效异常订单清单（发货超时或承诺超期）', 8)
    ws2.append([])
    ws2.append(['订单号', '渠道', '区域', '配送方式', '问题类型', '发运日', '发货时限日', '承诺送达日', '处置建议'])
    style_header(ws2, ws2.max_row, 8)
    for o in BATCH:
        if o['ship_late'] or o['promise_over']:
            probs = []
            if o['ship_late']: probs.append(f"发运{o['dispatch']}晚于时限{o['ship_by']}")
            if o['promise_over']: probs.append(f"承诺{o['promised']}超上限{(o['promised']-o['order_date']).days}>{o['promise_lim']}天")
            ws2.append([o['order_no'], o['ch_name'], o['zone_name'], o['method_name'],
                        '；'.join(probs), o['dispatch'].isoformat(), o['ship_by'].isoformat(),
                        o['promised'].isoformat(),
                        '升级履约专员：评估改派快运/拆单/与客户改约' if o['promise_over'] else '关注发运节点，防止连带承诺超期'])
    autowidth(ws2, [20, 13, 16, 10, 44, 11, 11, 11, 40]); wrap_all(ws2, 3)

    ws3 = wb.create_sheet('汇总统计')
    write_title(ws3, '核算汇总（分母=62单待承诺批次）', 4)
    ws3.append([]); ws3.append(['维度', '类别', '单量', '备注'])
    style_header(ws3, ws3.max_row, 4)
    rows = []
    for k, v in sorted(Counter(o['ch'] for o in BATCH).items()):
        rows.append(['渠道', CH_NAME[k], v, ''])
    for k, v in sorted(Counter(o['method'] for o in BATCH).items()):
        rows.append(['配送方式', METHODS[k], v, ''])
    for k, v in sorted(Counter(o['t0'].isoformat() for o in BATCH).items()):
        rows.append(['T0截单日', k, v, ''])
    rows.append(['合规判定', '双合规', sum(1 for o in BATCH if not o['ship_late'] and not o['promise_over']), ''])
    rows.append(['合规判定', '发货超时', ship_late_n, '发运日>ship-by日'])
    rows.append(['合规判定', '承诺超期', promise_over_n, '承诺送达日>下单日+上限'])
    rows.append(['合规判定', '双异常', both_n, '同时发货超时且承诺超期'])
    for r in rows: ws3.append(list(r))
    autowidth(ws3, [12, 30, 8, 30]); wrap_all(ws3, 3)
    wb.save(os.path.join(DEL, '待承诺订单时效核算表.xlsx'))

def main():
    build_att01(); build_att02(); build_att03(); build_att04(); build_att05()
    build_deliverable()
    stats = dict(
        batch=len(BATCH),
        by_ch=dict(Counter(o['ch'] for o in BATCH)),
        by_method=dict(Counter(o['method'] for o in BATCH)),
        by_t0=dict(Counter(o['t0'].isoformat() for o in BATCH)),
        ship_late=[o['order_no'] for o in BATCH if o['ship_late']],
        promise_over=[o['order_no'] for o in BATCH if o['promise_over']],
        both=[o['order_no'] for o in BATCH if o['ship_late'] and o['promise_over']],
        ok=sum(1 for o in BATCH if not o['ship_late'] and not o['promise_over']),
    )
    json.dump(stats, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
    print(json.dumps(stats, ensure_ascii=False, indent=1))

if __name__ == '__main__':
    main()
