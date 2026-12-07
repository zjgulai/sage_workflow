# -*- coding: utf-8 -*-
"""生成 simulation/attempt_deliverable.xlsx —— 《Q3客户体验指标仪表盘与口径说明》"""
import json
import pandas as pd

M = json.load(open('/Users/pray/project/xpert/answers/7705056353157861171/simulation/metrics.json', encoding='utf-8'))
OUT = '/Users/pray/project/xpert/answers/7705056353157861171/simulation/attempt_deliverable.xlsx'

# 历史基准（附件06-指标基准表，K-016：历史基准已按同口径预计算）
HIST = {
    '有效工单量': (6860, 4920, '单'),
    'FRT均值_h': (4.82, 6.95, '小时'),
    'FRT中位数_h': (3.95, 5.2, '小时'),
    '首次响应达标率_pct': (94.2, 82.6, '%'),
    '解决时长均值_h': (16.4, 27.8, '小时'),
    '解决时长中位数_h': (14.2, 23.5, '小时'),
    '工单解决率_pct': (90.1, 85.4, '%'),
    'NPS': (45, 32, '分'),
    'CSAT_工单结案回访': (4.21, 3.94, '分/5'),
    'CSAT_妥投回访': (4.33, 4.08, '分/5'),
    '准时妥投率_pct': (91.6, 84.9, '%'),
    '妥投异常率_pct': (1.8, 3.1, '%'),
    '退货率_pct': (4.3, 6.4, '%'),
    '换货率_pct': (1.2, 2.1, '%'),
    '退款金额_CNY': (968000, 742000, 'CNY元'),
}

def delta(cur, prev):
    if cur is None or prev is None:
        return None
    return round(cur - prev, 4)

t = M['ticket']
rows = [
    # 指标, Q3本期(复算), 2025Q2, 2024Q3, 环比, 同比, 单位, 数据源/口径
    ['有效工单量（剔除测试单110+垃圾邮件71后）', t['有效工单量'], *HIST['有效工单量'][:2],
     delta(t['有效工单量'], HIST['有效工单量'][0]), delta(t['有效工单量'], HIST['有效工单量'][1]), '单',
     '附件01，K-002'],
    ['FRT首次响应时长均值', round(t['FRT均值_h'], 2), *HIST['FRT均值_h'][:2],
     delta(round(t['FRT均值_h'], 2), HIST['FRT均值_h'][0]), delta(round(t['FRT均值_h'], 2), HIST['FRT均值_h'][1]), '小时',
     '附件01，K-004'],
    ['FRT首次响应时长中位数', round(t['FRT中位数_h'], 2), *HIST['FRT中位数_h'][:2],
     delta(round(t['FRT中位数_h'], 2), HIST['FRT中位数_h'][0]), delta(round(t['FRT中位数_h'], 2), HIST['FRT中位数_h'][1]), '小时',
     '附件01，K-004'],
    ['首次响应达标率（FRT≤渠道SLA）', round(t['首次响应达标率_pct'], 1), *HIST['首次响应达标率_pct'][:2],
     delta(round(t['首次响应达标率_pct'], 1), HIST['首次响应达标率_pct'][0]), delta(round(t['首次响应达标率_pct'], 1), HIST['首次响应达标率_pct'][1]), '%',
     '附件01，K-005+渠道SLA表'],
    ['解决时长均值（已解决工单）', round(t['解决时长均值_h'], 2), *HIST['解决时长均值_h'][:2],
     delta(round(t['解决时长均值_h'], 2), HIST['解决时长均值_h'][0]), delta(round(t['解决时长均值_h'], 2), HIST['解决时长均值_h'][1]), '小时',
     '附件01，K-006'],
    ['解决时长中位数', round(t['解决时长中位数_h'], 2), *HIST['解决时长中位数_h'][:2],
     delta(round(t['解决时长中位数_h'], 2), HIST['解决时长中位数_h'][0]), delta(round(t['解决时长中位数_h'], 2), HIST['解决时长中位数_h'][1]), '小时',
     '附件01，K-006'],
    ['工单解决率', round(t['工单解决率_pct'], 1), *HIST['工单解决率_pct'][:2],
     delta(round(t['工单解决率_pct'], 1), HIST['工单解决率_pct'][0]), delta(round(t['工单解决率_pct'], 1), HIST['工单解决率_pct'][1]), '%',
     '附件01，K-007'],
    ['NPS', M['nps']['2025Q3']['NPS'], *HIST['NPS'][:2],
     delta(M['nps']['2025Q3']['NPS'], HIST['NPS'][0]), delta(M['nps']['2025Q3']['NPS'], HIST['NPS'][1]), '分',
     '附件02，K-008'],
    ['CSAT·工单结案回访均值', round(M['csat']['工单结案回访']['mean'], 3), *HIST['CSAT_工单结案回访'][:2],
     delta(round(M['csat']['工单结案回访']['mean'], 3), HIST['CSAT_工单结案回访'][0]), delta(round(M['csat']['工单结案回访']['mean'], 3), HIST['CSAT_工单结案回访'][1]), '分/5',
     '附件03，K-009'],
    ['CSAT·妥投回访均值', round(M['csat']['妥投回访']['mean'], 3), *HIST['CSAT_妥投回访'][:2],
     delta(round(M['csat']['妥投回访']['mean'], 3), HIST['CSAT_妥投回访'][0]), delta(round(M['csat']['妥投回访']['mean'], 3), HIST['CSAT_妥投回访'][1]), '分/5',
     '附件03，K-009'],
    ['准时妥投率', round(M['order']['准时妥投率_pct'], 2), *HIST['准时妥投率_pct'][:2],
     delta(round(M['order']['准时妥投率_pct'], 2), HIST['准时妥投率_pct'][0]), delta(round(M['order']['准时妥投率_pct'], 2), HIST['准时妥投率_pct'][1]), '%',
     '附件04，K-010'],
    ['妥投异常率', round(M['order']['妥投异常率_pct'], 2), *HIST['妥投异常率_pct'][:2],
     delta(round(M['order']['妥投异常率_pct'], 2), HIST['妥投异常率_pct'][0]), delta(round(M['order']['妥投异常率_pct'], 2), HIST['妥投异常率_pct'][1]), '%',
     '附件04，K-011'],
    ['退货率', round(M['return']['退货率_pct'], 2), *HIST['退货率_pct'][:2],
     delta(round(M['return']['退货率_pct'], 2), HIST['退货率_pct'][0]), delta(round(M['return']['退货率_pct'], 2), HIST['退货率_pct'][1]), '%',
     '附件05，K-012'],
    ['换货率', round(M['return']['换货率_pct'], 2), *HIST['换货率_pct'][:2],
     delta(round(M['return']['换货率_pct'], 2), HIST['换货率_pct'][0]), delta(round(M['return']['换货率_pct'], 2), HIST['换货率_pct'][1]), '%',
     '附件05，K-013'],
    ['退款金额（折CNY）', int(round(M['return']['退款金额_CNY'])), *HIST['退款金额_CNY'][:2],
     int(round(M['return']['退款金额_CNY'])) - HIST['退款金额_CNY'][0], int(round(M['return']['退款金额_CNY'])) - HIST['退款金额_CNY'][1], 'CNY元',
     '附件05，K-014'],
]
df_main = pd.DataFrame(rows, columns=['指标', '2025Q3本期值', '2025Q2', '2024Q3', '环比(Q3-Q2)', '同比(Q3-2024Q3)', '单位', '数据源/口径'])

# ---- 分层-渠道 ----
ch_rows = []
for ch in ['Amazon-US', 'Amazon-EU', '独立站Shopify', 'TikTok-Shop', 'MercadoLibre', '天猫国际/京东']:
    tkc = M['ticket_by_channel'].get(ch, {})
    odc = M['order_by_channel'].get(ch, {})
    rtc = M['return_by_channel'].get(ch, {})
    csc = M['csat_by_channel'].get(ch, {})
    ch_rows.append([
        ch, tkc.get('有效工单量'), tkc.get('FRT均值_h'), tkc.get('首次响应达标率_pct'),
        tkc.get('解决时长均值_h'), tkc.get('工单解决率_pct'),
        odc.get('准时妥投率_pct'), odc.get('妥投异常率_pct'),
        rtc.get('退货率_pct'), rtc.get('换货率_pct'),
        csc.get('工单结案回访'), csc.get('妥投回访'),
    ])
df_ch = pd.DataFrame(ch_rows, columns=[
    '渠道', '有效工单量', 'FRT均值_h', '首次响应达标率_%', '解决时长均值_h', '工单解决率_%',
    '准时妥投率_%', '妥投异常率_%', '退货率_%(分母=渠道订单数)', '换货率_%(分母=渠道订单数)', 'CSAT工单回访', 'CSAT妥投回访'])

# NPS 无系统渠道字段，按触达渠道单列
df_nps_ch = pd.DataFrame([[k, M['nps_by_channel'][k]] for k in M['nps_by_channel']],
                         columns=['触达渠道', 'NPS'])

# ---- 分层-品类 ----
cat_rows = []
for c in ['尿裤湿巾', '早教玩具', '喂养瓶具', '床品家居', '洗护个护', '大件出行', '—(非商品类工单)']:
    tkc = M['ticket_by_category'].get(c)
    odc = M['order_by_category'].get(c)
    rtc = M['return_by_category'].get(c)
    if tkc or odc or rtc:
        cat_rows.append([
            c,
            (tkc or {}).get('有效工单量'), (tkc or {}).get('FRT均值_h'), (tkc or {}).get('首次响应达标率_pct'),
            (tkc or {}).get('解决时长均值_h'), (tkc or {}).get('工单解决率_pct'),
            (odc or {}).get('准时妥投率_pct'), (odc or {}).get('妥投异常率_pct'),
            (rtc or {}).get('退货率_pct'), (rtc or {}).get('换货率_pct'),
        ])
df_cat = pd.DataFrame(cat_rows, columns=[
    '品类', '有效工单量', 'FRT均值_h', '首次响应达标率_%', '解决时长均值_h', '工单解决率_%',
    '准时妥投率_%', '妥投异常率_%', '退货率_%(分母=品类订单数)', '换货率_%(分母=品类订单数)'])

# ---- 分层-周度 ----
wk_rows = []
for w in [f'W{i}' for i in range(1, 14)]:
    tkc = M['ticket_by_week'].get(w, {})
    odc = M['order_by_week'].get(w, {})
    rtc = M['return_by_week'].get(w, {})
    npc = M['nps_by_week'].get(w, {})
    csc = M['csat_by_week'].get(w, {})
    wk_rows.append([
        w, tkc.get('有效工单量'), tkc.get('FRT均值_h'), tkc.get('首次响应达标率_pct'),
        tkc.get('解决时长均值_h'), tkc.get('工单解决率_pct'),
        odc.get('已妥投数'), odc.get('准时妥投率_pct'), odc.get('妥投异常率_pct'),
        rtc.get('退货率_pct'), rtc.get('换货率_pct'), int(rtc.get('退款金额_CNY', 0)),
        npc.get('n'), npc.get('NPS'), csc.get('工单结案回访'), csc.get('妥投回访'),
    ])
df_wk = pd.DataFrame(wk_rows, columns=[
    '周', '有效工单量', 'FRT均值_h', '首次响应达标率_%', '解决时长均值_h', '工单解决率_%',
    '已妥投数', '准时妥投率_%', '妥投异常率_%',
    '退货率_%(分母=当周订单数)', '换货率_%(分母=当周订单数)', '退款金额_CNY',
    'NPS样本', 'NPS', 'CSAT工单回访', 'CSAT妥投回访'])

# ---- 分层-月度 ----
mo_rows = []
for m in ['2025-07', '2025-08', '2025-09']:
    tkc = M['ticket_by_month'].get(m, {})
    odc = M['order_by_month'].get(m, {})
    npc = M['nps_by_month'].get(m, {})
    csc = M['csat_by_month'].get(m, {})
    mo_rows.append([
        m, tkc.get('有效工单量'), tkc.get('FRT均值_h'), tkc.get('首次响应达标率_pct'),
        tkc.get('解决时长均值_h'), tkc.get('工单解决率_pct'),
        odc.get('已妥投数'), odc.get('准时妥投率_pct'), odc.get('妥投异常率_pct'),
        npc.get('n'), npc.get('NPS'), csc.get('工单结案回访'), csc.get('妥投回访'),
    ])
df_mo = pd.DataFrame(mo_rows, columns=[
    '月份', '有效工单量', 'FRT均值_h', '首次响应达标率_%', '解决时长均值_h', '工单解决率_%',
    '已妥投数', '准时妥投率_%', '妥投异常率_%', 'NPS样本', 'NPS', 'CSAT工单回访', 'CSAT妥投回访'])

# ---- 口径说明 ----
cal_rows = [
    ['K-001', '统计窗口', '2025-07-01 00:00:00 ~ 2025-09-30 23:59:59（UTC，自然日含首尾）；周度W1=07-01~07-07…W13=09-23~09-30（W13含8天）'],
    ['K-002', '工单范围', f"附件01共7,400条；剔除测试单{t['剔除测试单']}条、垃圾邮件{t['剔除垃圾邮件']}条后有效工单{t['有效工单量']}条；测试/垃圾单不计入任何工单指标"],
    ['K-003', '时间戳口径', '工单时间戳未标时区；MercadoLibre渠道为墨西哥城时间(UTC-6)，已统一+6h换算UTC后再分桶/判断；FRT与解决时长为差值不受影响'],
    ['K-004', 'FRT首次响应时长', f"首次响应-创建，单位小时；分母=有首次响应时间的有效工单（处理中未响应不计）；剔除时间戳倒置{t['剔除时间戳倒置']}条；渠道上报FRT字段单位混用(分钟/小时)仅供参考未采用；本期分母{t['FRT样本量']}"],
    ['K-005', '首次响应达标率', 'FRT≤该渠道首次响应时限（AMZ-US/EU=12h，SHOP/TIKTOK/CN=8h，MELI=24h），按渠道分别判定，不用统一阈值；分母同K-004'],
    ['K-006', '解决时长', f"解决-创建，单位小时；仅状态='已解决'；'已关闭'=超时未解决自动关闭不计入；时间戳倒置不计入；本期分母{t['解决时长样本量']}"],
    ['K-007', '工单解决率', "状态='已解决'工单数/有效工单数；'已关闭'与'处理中'不计入分子；时间戳倒置工单不计入分子"],
    ['K-008', 'NPS', f"NPS=%Promoters-%Detractors；Promoters=9-10，Detractors=0-6，Passive=7-8；有效样本=0-10整数，剔除超界/非整数/空值；同一客户ID同期多次提交仅保留首次（按日期最早）；本期有效{M['nps']['2025Q3']['有效样本']}，Promoters={M['nps']['2025Q3']['Promoters']}，Detractors={M['nps']['2025Q3']['Detractors']}，Passive={M['nps']['2025Q3']['Passive']}"],
    ['K-009', 'CSAT', "评分均值(1-5)；'工单结案回访'与'妥投回访'分开统计不混合；有效样本=1-5整数；同一来源+同一关联单号多次评价仅保留最新一次；按评价日期落Q3内；本期工单回访n=" + str(M['csat']['工单结案回访']['n']) + "，妥投回访n=" + str(M['csat']['妥投回访']['n'])],
    ['K-010', '准时妥投率', "实际时效≤承诺时效的已妥投订单/已妥投订单；MELI时效以'天'记录×24换算小时后比较；'运输中''已取消'无实际时效不计入；'签收异常'不计入分母"],
    ['K-011', '妥投异常率', "签收异常订单数/(已妥投+签收异常)；异常类型∈{运输破损,丢件,短少缺件}"],
    ['K-012', '退货率', "Q3内'退货退款'类型且状态≠'已拒绝'的去重订单数/附件04全部订单30,000单；按申请日期过滤（剔除107条Q4初申请）；'换货''仅退款'不计入；同一订单多条明细按订单号去重"],
    ['K-013', '换货率', "Q3内'换货'类型且状态≠'已拒绝'的去重订单数/30,000单；换货不产生退款"],
    ['K-014', '退款金额', "状态='已完成'记录的实际退款金额合计，按币种×折算汇率折CNY（USD7.1/EUR7.8/GBP9.2/MXN0.41/CNY1）；范围=Q3申请全部类型；'审核中'为预计金额不计入，'已拒绝'不计入"],
    ['K-015', '分层维度', '渠道=各系统渠道口径；品类=商品品类(6大类)；周=W1~W13；工单按创建时间、订单按下单时间、退货按申请日期、NPS/CSAT按各自日期字段分桶；分层退货率/换货率分母=对应渠道/品类/周的Q3窗口订单数（周度退货率受申请滞后与季末右删失影响，W1-W2近零、W13偏低属口径预期）'],
    ['K-016', '环比/同比', '环比=2025Q3 vs 2025Q2；同比=2025Q3 vs 2024Q3；历史基准值按同口径预计算（附件06-指标基准表）；NPS历史值已由附件02对应周期sheet复算验证（Q2=44.84→45，2024Q3=32.33→32，与基准表一致）'],
]
df_cal = pd.DataFrame(cal_rows, columns=['口径编号', '指标/规则', '口径要点与本期处理'])

with pd.ExcelWriter(OUT, engine='openpyxl') as w:
    df_main.to_excel(w, sheet_name='指标总览', index=False)
    df_ch.to_excel(w, sheet_name='分层-渠道', index=False)
    df_nps_ch.to_excel(w, sheet_name='分层-NPS触达渠道', index=False)
    df_cat.to_excel(w, sheet_name='分层-品类', index=False)
    df_wk.to_excel(w, sheet_name='分层-周度', index=False)
    df_mo.to_excel(w, sheet_name='分层-月度', index=False)
    df_cal.to_excel(w, sheet_name='口径说明', index=False)

# 列宽美化
from openpyxl import load_workbook
wb = load_workbook(OUT)
for ws in wb.worksheets:
    for col in ws.columns:
        ml = max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[col[0].column_letter].width = min(max(ml + 2, 10), 60)
wb.save(OUT)
print('written:', OUT)
print(df_main.to_string())
