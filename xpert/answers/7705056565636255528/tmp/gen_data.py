#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056565636255528 · 品牌定位与传播规划工作流/规划品牌传播渠道
场景：棉朵BloomBaby品牌营销中心，圣诞季品牌传播「棉朵·圣诞安心季」
编制基准日2025-11-10，传播窗口2025-12-01~12-25，总预算550,000 USD。
结构：固定渠道先行（达人合作+线下KA）→ 可分配预算按4目标拆分 →
      6个线上渠道按受众匹配分得分分配（35%单渠道上限+空间占比再分配）。
产出：attachments 5份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
from decimal import Decimal, ROUND_HALF_UP
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W

BASE = '/Users/pray/project/xpert/answers/7705056565636255528'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)


def rhu(x):
    """四舍五入取整（ROUND_HALF_UP）"""
    return int(Decimal(str(x)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


# ============================================================
# 预算结构（附件01/03 CP-001/003/006）
# ============================================================
TOTAL_BUDGET = 550_000            # CP-001 圣诞季传播总预算 USD
KOL_CAP = TOTAL_BUDGET * 0.25     # CP-006 达人预算上限=总预算25%=137,500
OFFLINE_BUDGET = 40_000           # CP-006 线下KA固定预算（附件05方案合计）
OBJ_SHARES = [('O1', '品牌认知', 0.30), ('O2', '内容种草', 0.25),
              ('O3', '效果转化', 0.35), ('O4', '会员复购', 0.10)]  # CP-003
OBJ_CAP_RATE = 0.35               # CP-005 单渠道占目标预算上限35%
KOL_PROMO = 1.5                   # CP-006 达人GMV预测系数=9月基线×1.5

# ============================================================
# 达人合作候选（附件04）：10位，入选=类目匹配=是 且 报价<=20,000
# ============================================================
KOLS = [
    ('KOL-01', 'TikTok US', '母婴育儿', '@lily.xmas', 520000, 18000, '是', 268000, 0.046),
    ('KOL-02', 'TikTok US', '家居生活', '@homewithmia', 380000, 16000, '是', 214000, 0.039),
    ('KOL-03', 'Instagram', '母婴育儿', '@emma.nursery', 210000, 15000, '是', 132000, 0.055),
    ('KOL-04', 'TikTok UK', '母婴育儿', '@sophie.tots', 290000, 14000, '是', 186000, 0.037),
    ('KOL-05', 'YouTube', '亲子教育', '@parentlab', 430000, 13000, '是', 148000, 0.028),
    ('KOL-06', 'TikTok US', '婴儿辅食', '@tiny.tastes', 175000, 12000, '是', 96000, 0.048),
    ('KOL-07', 'Instagram', '孕产期', '@bump.bloom', 240000, 11000, '是', 88000, 0.043),
    ('KOL-08', 'TikTok US', '早教玩具', '@play.bloom', 150000, 11000, '是', 62000, 0.052),
    ('KOL-09', 'TikTok US', '母婴育儿', '@deals.hunter', 540000, 22000, '是', 305000, 0.019),
    ('KOL-10', 'Instagram', '美妆护肤', '@glow.mom', 400000, 16000, '否', 142000, 0.033),
]
KOL_FEE_CAP = 20_000
KOL_SEL = [k for k in KOLS if k[6] == '是' and k[5] <= KOL_FEE_CAP]
KOL_SEL.sort(key=lambda k: -k[5])
KOL_FEE = sum(k[5] for k in KOL_SEL)          # 110,000
assert KOL_FEE <= KOL_CAP, '达人预算超上限'
KOL_EXC = [k for k in KOLS if k not in KOL_SEL]
KOL_BASE_GMV = 300_000                        # 附件04 达人9月GMV基线
KOL_PROJ_GMV = KOL_BASE_GMV * KOL_PROMO       # 450,000

ALLOC = TOTAL_BUDGET - KOL_FEE - OFFLINE_BUDGET   # 400,000
pools = {oid: rhu(ALLOC * share) for oid, _, share in OBJ_SHARES}
# 120,000/100,000/140,000/40,000 精确（400,000×0.30=120,000等，均整除）
assert sum(pools.values()) == ALLOC

# ============================================================
# 线上渠道能力矩阵（附件02）：6渠道 × 4目标受众匹配分 + CPM + ROAS
# ============================================================
# ch -> dict(name, ctype, cpm, roas, scores{oid:score or None})
CHANNELS = {
    'CH1': dict(name='Amazon Ads US', ctype='付费广告', cpm=8.5, roas=3.2,
                scores={'O3': 92, 'O4': 88}),
    'CH2': dict(name='Amazon Ads EU', ctype='付费广告', cpm=7.9, roas=2.6,
                scores={'O3': 76}),
    'CH3': dict(name='TikTok Ads US/UK', ctype='付费广告', cpm=6.8, roas=2.4,
                scores={'O1': 90, 'O2': 96, 'O3': 82}),
    'CH4': dict(name='Meta/Instagram', ctype='付费广告', cpm=9.4, roas=1.9,
                scores={'O1': 84, 'O2': 88, 'O4': 82}),
    'CH5': dict(name='Google Ads（独立站）', ctype='付费广告', cpm=7.6, roas=2.8,
                scores={'O3': 86, 'O4': 78}),
    'CH6': dict(name='YouTube/Shorts', ctype='付费广告', cpm=11.2, roas=2.2,
                scores={'O1': 80, 'O2': 74}),
    'CH7': dict(name='独立站邮件+联盟', ctype='自有流量', cpm=1.8, roas=3.5,
                scores={'O3': 70, 'O4': 95}),
}
OBJ_NAME = {oid: n for oid, n, _ in OBJ_SHARES}

# ============================================================
# 分配算法（CP-005）：初分→尾差→35%上限→空间占比再分配
# ============================================================
alloc = {}          # (ch, oid) -> budget
detail = {}         # per objective audit trail
for oid, oname, _ in OBJ_SHARES:
    pool = pools[oid]
    elig = {ch: d['scores'][oid] for ch, d in CHANNELS.items() if oid in d['scores']}
    cap = rhu(pool * OBJ_CAP_RATE)
    s_total = sum(elig.values())
    # Step1 初分：四舍五入取整
    a0 = {ch: rhu(pool * s / s_total) for ch, s in elig.items()}
    # Step2 尾差计入score最大渠道
    diff = pool - sum(a0.values())
    top = max(elig, key=lambda c: elig[c])
    a0[top] += diff
    # Step3 上限封顶
    capped = {}
    excess = 0
    for ch in elig:
        if a0[ch] > cap:
            capped[ch] = cap
            excess += a0[ch] - cap
        else:
            capped[ch] = a0[ch]
    # Step4 再分配：超出额按未封顶渠道距上限空间占比
    headroom = {ch: (cap - capped[ch]) for ch in elig if capped[ch] < cap}
    hr_total = sum(headroom.values())
    realloc = {ch: 0 for ch in elig}
    if excess > 0:
        for ch in headroom:
            realloc[ch] = rhu(excess * headroom[ch] / hr_total) if hr_total else 0
        # 尾差计入空间最大渠道
        dd = excess - sum(realloc.values())
        if dd != 0:
            realloc[max(headroom, key=lambda c: headroom[c])] += dd
        # 防超发断言
        for ch in headroom:
            assert capped[ch] + realloc[ch] <= cap, f'{oid}/{ch} 超上限'
    final = {ch: capped[ch] + realloc[ch] for ch in elig}
    assert sum(final.values()) == pool, f'{oid} 合计{sum(final.values())}!={pool}'
    detail[oid] = dict(pool=pool, cap=cap, elig=elig, s_total=s_total,
                       a0=a0, capped=capped, excess=excess,
                       headroom=headroom, hr_total=hr_total,
                       realloc=realloc, final=final)
    for ch, v in final.items():
        alloc[(ch, oid)] = v

# 渠道合计预算与触达/GMV
ch_total = {ch: sum(alloc.get((ch, oid), 0) for oid, _, _ in OBJ_SHARES)
            for ch in CHANNELS}
reach = {ch: ch_total[ch] / CHANNELS[ch]['cpm'] * 1000 for ch in CHANNELS}
# GMV测算口径（CP-007）：O3/O4预算×渠道ROAS；O1/O2为品牌间接贡献不计直接GMV
gmv_o3 = sum(alloc[(ch, 'O3')] * CHANNELS[ch]['roas'] for ch in CHANNELS if ('O3' in CHANNELS[ch]['scores']))
gmv_o4 = sum(alloc[(ch, 'O4')] * CHANNELS[ch]['roas'] for ch in CHANNELS if ('O4' in CHANNELS[ch]['scores']))
TOTAL_PROJ_GMV = gmv_o3 + gmv_o4 + KOL_PROJ_GMV
KPI_GMV_TARGET = 950_000   # 附件01 KPI目标（广告归因+达人直接GMV口径）

stats = dict(total=TOTAL_BUDGET, kol_fee=KOL_FEE, kol_cap=KOL_CAP,
             offline=OFFLINE_BUDGET, alloc_pool=ALLOC, pools=pools,
             detail={oid: {k: (v if not isinstance(v, dict) else v)
                          for k, v in d.items()} for oid, d in detail.items()},
             alloc_matrix={(f'{ch}|{oid}'): v for (ch, oid), v in alloc.items()},
             ch_total=ch_total, reach=reach,
             gmv_o3=gmv_o3, gmv_o4=gmv_o4,
             kol_proj_gmv=KOL_PROJ_GMV, total_proj_gmv=TOTAL_PROJ_GMV,
             kol_selected=[{'id': k[0], 'platform': k[1], 'cat': k[2], 'handle': k[3],
                            'fans': k[4], 'fee': k[5], 'match': k[6],
                            'base_gmv': k[7]} for k in KOL_SEL],
             kol_excluded=[{'id': k[0], 'handle': k[3], 'fee': k[5], 'cat': k[2],
                            'match': k[6],
                            'reason': ('报价超过单人20,000上限' if k[5] > KOL_FEE_CAP
                                       else '类目不匹配（非母婴/家居/亲子/孕产/早教主类目）')}
                           for k in KOL_EXC])
json.dump(stats, open(os.path.join(TMP, 'derived.json'), 'w'),
          ensure_ascii=False, indent=1, default=str)
print('== 预算结构 ==')
print(f"总预算{TOTAL_BUDGET:,} = 达人{KOL_FEE:,} + 线下{OFFLINE_BUDGET:,} + 可分配{ALLOC:,}")
print(f"pools={pools}  GMV投影: O3={gmv_o3:,.0f} O4={gmv_o4:,.0f} 达人={KOL_PROJ_GMV:,} 合计={TOTAL_PROJ_GMV:,.0f} vs 目标{KPI_GMV_TARGET:,}")
print('== 分配结果（渠道×目标） ==')
for ch, d in CHANNELS.items():
    parts = ' '.join(f"{oid}:{alloc.get((ch, oid), 0):,}" for oid in ['O1','O2','O3','O4'])
    print(f"{d['name']:22s} {parts}  合计{ch_total[ch]:,}  reach={reach[ch]:,.0f}")

# ============================================================
# 附件01 传播目标与预算
# ============================================================
from openpyxl import Workbook
wb = Workbook(); ws = wb.active; ws.title = '预算与目标'
W.style_sheet(ws, ['项目', '数值/口径', '说明'], [
    ['品牌', '棉朵BloomBaby'],
    ['活动', '圣诞季品牌传播「棉朵·圣诞安心季」'],
    ['编制基准日', '2025-11-10'],
    ['传播窗口', '2025-12-01 ~ 2025-12-25（圣诞季25天）'],
    ['传播总预算(USD)', '550,000', '币种USD；CP-001'],
    ['达人合作预算', '110,000', '固定先行：入选8位达人场次费合计（CP-006），上限=总预算25%=137,500'],
    ['线下KA固定预算', '40,000', '固定先行：北美3连锁陈列+国内2体验店活动（CP-006，附件05）'],
    ['可分配预算', '400,000', '=550,000-110,000-40,000；CP-003按目标拆分'],
], [20, 40, 70], '棉朵BloomBaby · 圣诞季品牌传播预算与目标（2025-11-10编制）', freeze=4)
ws2 = wb.create_sheet('传播目标')
W.style_sheet(ws2, ['目标', '预算占比', '目标池(USD)', '核心KPI', 'KPI目标值'], [
    ['O1 品牌认知', '30%', '120,000', ' aided知晓度（母婴人群）', '环比+8pct（基线42%→50%）'],
    ['O2 内容种草', '25%', '100,000', ' 种草内容互动率', '≥4.5%（近90天基线3.8%）'],
    ['O3 效果转化', '35%', '140,000', ' 广告归因GMV', '含O4合计直接GMV目标950,000（见KPI表）'],
    ['O4 会员复购', '10%', '40,000', ' 复购订单占比', '≥22%（基线18.5%）'],
], [14, 10, 12, 30, 46], '四大传播目标与预算拆分（CP-003）', freeze=4)
ws3 = wb.create_sheet('KPI目标')
W.style_sheet(ws3, ['KPI项', '目标值', '分母/口径', '说明'], [
    ['直接GMV目标', '950,000 USD', '分母=可分配预算400,000+达人预算110,000；口径=O3/O4渠道预算×ROAS+达人GMV预测', '品牌营销中心圣诞季经营目标'],
    ['综合触达目标', '≥55,000千次', '分母=各渠道预算/CPM×1000合计（不含达人/线下）', 'CP-007测算口径'],
    ['达人合作GMV', '450,000 USD', '=9月达人GMV基线300,000×圣诞系数1.5（CP-006）', '达人专属链接/优惠码归因'],
    ['新增会员数', '≥12,000', '分母=独立站+Amazon品牌旗舰店新注册', 'O4复购目标配套'],
], [18, 18, 52, 40], '圣诞季传播KPI目标', freeze=4)
ws4 = wb.create_sheet('口径说明')
W.style_sheet(ws4, ['说明项', '内容'], [
    ['预算口径', '全部预算与GMV以USD计；Amazon EU/Google欧洲投放已按EUR/USD=0.91折算（wave36 FX口径）'],
    ['GMV测算口径', '直接GMV=O3/O4渠道预算×渠道ROAS基准+达人GMV预测；O1认知/O2种草为品牌间接贡献，不计入直接GMV（CP-007）'],
    ['触达口径', '预期触达=渠道总预算/千次曝光成本(CPM)×1000；CPM为折算触达成本，邮件/联盟按千次触达折算'],
    ['达人口径', '达人预算=场次费口径；佣金=GMV×15%计销售成本不占预算（CP-006）'],
    ['线下口径', '线下KA为固定预算渠道，不参与受众分打分分配；其GMV为间接贡献不计入直接GMV测算'],
], [14, 110], '口径说明', freeze=4)
wb.save(os.path.join(ATT, '附件01_传播目标与预算.xlsx')); print('att01')

# ============================================================
# 附件02 渠道能力矩阵
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = '渠道能力矩阵'
W.style_sheet(ws, ['渠道编码', '渠道名称', '渠道类型', '适配目标', 'O1认知匹配分', 'O2种草匹配分',
                   'O3转化匹配分', 'O4复购匹配分', '千次曝光成本CPM(USD)', 'ROAS基准',
                   '备注'], [
    [ch, CHANNELS[ch]['name'], CHANNELS[ch]['ctype'],
     '/'.join(oid for oid in ['O1', 'O2', 'O3', 'O4'] if oid in CHANNELS[ch]['scores']),
     CHANNELS[ch]['scores'].get('O1', '—'), CHANNELS[ch]['scores'].get('O2', '—'),
     CHANNELS[ch]['scores'].get('O3', '—'), CHANNELS[ch]['scores'].get('O4', '—'),
     CHANNELS[ch]['cpm'], CHANNELS[ch]['roas'],
     '仅转化/复购' if set(CHANNELS[ch]['scores']) <= {'O3', 'O4'} else
     ('仅复购' if set(CHANNELS[ch]['scores']) == {'O4'} else '')]
    for ch in CHANNELS], [10, 20, 10, 16, 13, 13, 13, 13, 18, 10, 30],
    '棉朵BloomBaby · 线上渠道能力矩阵（2025-11-10）',
    notes=['受众匹配分(0-100)=目标人群重合度×内容适配度，由品牌人群画像与渠道人群数据核定；'
           '适配目标=渠道可承接的传播目标（CP-002）；CPM为折算千次触达成本；'
           'ROAS基准=该渠道近90天广告归因GMV/花费（仅转化/复购目标渠道给出）。'],
    freeze=4)
ws2 = wb.create_sheet('口径说明')
W.style_sheet(ws2, ['说明项', '内容'], [
    ['匹配分口径', '受众匹配分=目标人群重合度(50%)×内容形式适配度(50%)，0-100分；仅对适配目标给出分值'],
    ['CPM口径', 'CPM=折算千次触达成本(USD)：付费广告=近90天花费/曝光×1000；邮件/联盟按触达人数折算'],
    ['ROAS口径', 'ROAS基准=近90天广告归因GMV/广告花费；用于O3/O4预算的直接GMV测算（CP-007）'],
    ['数据时点', '2025-11-10；渠道数据来自品牌营销中心渠道管理台账'],
], [14, 110], '口径说明', freeze=4)
wb.save(os.path.join(ATT, '附件02_渠道能力矩阵.xlsx')); print('att02')

# ============================================================
# 附件03 分配规则 CP-001~008
# ============================================================
RULES = [
    ('CP-001', '预算总额与窗口', '圣诞季品牌传播总预算=550,000 USD，窗口2025-12-01~12-25；币种USD；编制基准日2025-11-10'),
    ('CP-002', '渠道资格', '渠道须在附件02"适配目标"列包含该传播目标才可承接；不适配渠道在该目标下预算=0，不得分配'),
    ('CP-003', '目标预算拆分', '可分配预算=总预算-达人合作预算-线下KA固定预算；按 O1品牌认知30%/O2内容种草25%/O3效果转化35%/O4会员复购10% 拆分为四个目标预算池'),
    ('CP-004', '渠道评分', '渠道在某目标下的分配权重=附件02该目标受众匹配分(0-100)；匹配分仅对适配目标给出'),
    ('CP-005', '分配算法与上限', '①初分：目标池按各合格渠道匹配分占比分配，金额四舍五入取整，尾差计入匹配分最大渠道；②上限：单渠道占该目标池≤35%（CP-005上限率）；③超限再分配：超出额合计按未封顶渠道"距上限空间"(=上限-当前分配)占比分配，四舍五入取整，尾差计入空间最大渠道；再分配后须复检全部渠道<=上限且目标池分完'),
    ('CP-006', '固定渠道先行', '①达人合作预算=入选达人场次费合计，须<=总预算25%=137,500；入选条件=类目匹配=是且单人报价<=20,000；佣金=GMV×15%计销售成本不占预算；达人GMV预测=9月达人GMV基线300,000×圣诞系数1.5=450,000；②线下KA固定预算=附件05方案合计40,000，不参与得分分配'),
    ('CP-007', '触达与GMV测算', '渠道预期触达=渠道总预算/CPM×1000；直接GMV=O3/O4渠道预算×渠道ROAS基准+达人GMV预测450,000；O1认知/O2种草为品牌间接贡献不计直接GMV；线下KA GMV为间接贡献不计入'),
    ('CP-008', '输出校验', '交付物须含：渠道×目标分配总表（预算/占比/匹配分/上限校验）、固定渠道明细、触达与GMV测算、KPI可达性判定、口径说明；各目标池分配合计=目标池、渠道合计=可分配预算、总预算勾稽=550,000'),
]
wb = Workbook(); ws = wb.active; ws.title = '渠道规划规则'
W.style_sheet(ws, ['规则编号', '规则名称', '规则内容'], RULES,
              [10, 18, 120],
              '棉朵BloomBaby · 圣诞季品牌传播渠道规划规则（CP-RULE，2025-11-10版）',
              notes=['受众匹配分权重仅在CP-005初分使用；上限率35%对所有目标统一适用；'
                     '再分配只执行一轮，执行后复检CP-005③。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_渠道规划规则与约束.xlsx')); print('att03')

# ============================================================
# 附件04 达人合作报价清单
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = '达人报价清单'
W.style_sheet(ws, ['达人ID', '平台', '内容类目', '账号', '粉丝数', '报价(场次费USD)',
                   '类目匹配', '9月合作GMV(USD)', '9月内容互动率'], [
    [k[0], k[1], k[2], k[3], k[4], k[5], k[6], k[7], f"{k[8]*100:.1f}%"] for k in KOLS],
    [10, 12, 12, 18, 10, 18, 10, 16, 14],
    '棉朵BloomBaby · 圣诞季达人合作候选报价清单（2025-11-08更新）',
    notes=['报价=单场直播/短视频合作场次费(USD)，不含GMV佣金；佣金=GMV×15%计销售成本（CP-006）；'
           '类目匹配=是：母婴育儿/家居生活/亲子教育/孕产期/早教玩具/婴儿辅食；游戏3C、美妆护肤=否；'
           '入选条件=类目匹配=是且报价<=20,000，合计<=137,500（25%上限）。'], freeze=4)
ws2 = wb.create_sheet('达人合作基线')
W.style_sheet(ws2, ['项目', '数值/说明'], [
    ['9月达人合作GMV合计(USD)', '300,000（8位在播达人归因GMV合计）'],
    ['9月达人合作费(USD)', '96,000（场次费+样品费）'],
    ['9月达人ROAS', '3.13（=300,000/96,000）'],
    ['圣诞季预测系数', '1.5（大促系数，CP-006）'],
    ['圣诞季达人GMV预测', '450,000（=300,000×1.5）'],
], [26, 70], '达人合作基线（CP-006测算输入）', freeze=4)
wb.save(os.path.join(ATT, '附件04_达人合作报价清单.xlsx')); print('att04')

# ============================================================
# 附件05 线下KA投放方案
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = '线下KA方案'
W.style_sheet(ws, ['项目', '内容', '预算(USD)', '说明'], [
    ['渠道', '线下KA（北美母婴连锁+国内体验店）'],
    ['北美3家母婴连锁陈列', 'Walmart Baby中心/Buy Buy Baby/当地母婴连锁圣诞陈列位+堆头', 30000,
     '含陈列物料费+KA返点预提；12-01~12-25陈列期'],
    ['国内2家体验店圣诞活动', '上海/成都体验店圣诞亲子活动+新品试用装发放', 10000,
     '活动物料+达人到场费用；12-06/12-13两场'],
    ['合计', '线下KA固定预算', 40000, 'CP-006②：固定预算渠道，不参与得分分配；GMV为间接贡献'],
], [24, 56, 12, 60], '棉朵BloomBaby · 线下KA圣诞季投放方案（2025-11-10）', freeze=4)
ws2 = wb.create_sheet('口径说明')
W.style_sheet(ws2, ['说明项', '内容'], [
    ['固定预算口径', '线下KA为固定预算渠道：预算=方案明细合计40,000，不参与CP-005得分分配'],
    ['触达口径', '线下触达=到店客流+陈列曝光，无法折算CPM，不参与CP-007触达测算合计'],
    ['GMV口径', '线下GMV为间接贡献（无专属链接归因），不计入CP-007直接GMV测算'],
], [14, 110], '口径说明', freeze=4)
wb.save(os.path.join(ATT, '附件05_线下KA投放方案.xlsx')); print('att05')

# ============================================================
# deliverable《圣诞季品牌传播渠道规划方案.xlsx》
# ============================================================
wb = Workbook()
# Sheet1 渠道×目标分配总表
ws = wb.active; ws.title = '渠道×目标分配总表'
W.style_sheet(ws, ['渠道', '类型', 'O1认知预算', 'O2种草预算', 'O3转化预算', 'O4复购预算',
                   '渠道合计(USD)', '占可分配400,000比', '预期触达(千次)', '备注'], [
    [CHANNELS[ch]['name'], CHANNELS[ch]['ctype']] +
    [f"{alloc.get((ch, oid), 0):,}" for oid in ['O1', 'O2', 'O3', 'O4']] +
    [f"{ch_total[ch]:,}", f"{ch_total[ch]/ALLOC*100:.1f}%", f"{reach[ch]/1000:,.0f}", '']
    for ch in CHANNELS], [22, 10, 13, 13, 13, 13, 13, 16, 15, 20],
    '棉朵BloomBaby · 圣诞季品牌传播渠道×目标分配总表（基准日2025-11-10）',
    notes=['分配算法CP-005：匹配分初分→35%上限→空间占比再分配；金额USD取整；'
           '预期触达=渠道合计预算/CPM×1000（CP-007）。'], freeze=4)
ws.append(['达人合作（8位入选）', '达人', '—', '—', '—', '—', f'{KOL_FEE:,}',
           f'{KOL_FEE/ALLOC*100:.1f}%', '—', '固定预算（CP-006①），场次费口径'])
ws.append(['线下KA', '线下', '—', '—', '—', '—', f'{OFFLINE_BUDGET:,}',
           f'{OFFLINE_BUDGET/ALLOC*100:.1f}%', '—', '固定预算（CP-006②），不参与得分分配'])
ws.append(['可分配小计', '—', f"{pools['O1']:,}", f"{pools['O2']:,}", f"{pools['O3']:,}",
           f"{pools['O4']:,}", f'{ALLOC:,}', '100%', f'{sum(reach.values())/1000:,.0f}', ''])
ws.append(['总预算', '—', '—', '—', '—', '—', f'{TOTAL_BUDGET:,}', '—', '—',
           '=可分配400,000+达人110,000+线下40,000'])
W.style_header(ws, ws.max_row, 10)
# Sheet2 分配明细与上限校验
ws2 = wb.create_sheet('分配明细与上限校验')
W.style_sheet(ws2, ['目标', '渠道', '匹配分', '初分额', '上限(35%)', '是否封顶', '超出额',
                    '再分配额', '最终预算', '复检'], [
    [OID, CHANNELS[ch]['name'], detail[OID]['elig'][ch], f"{detail[OID]['a0'][ch]:,}",
     f"{detail[OID]['cap']:,}", '是' if detail[OID]['a0'][ch] > detail[OID]['cap'] else '否',
     f"{max(0, detail[OID]['a0'][ch]-detail[OID]['cap']):,}",
     f"{detail[OID]['realloc'][ch]:,}", f"{detail[OID]['final'][ch]:,}",
     '通过' if detail[OID]['final'][ch] <= detail[OID]['cap'] else '未通过']
    for OID in ['O1', 'O2', 'O3', 'O4'] for ch in detail[OID]['elig']],
    [8, 22, 9, 11, 11, 9, 10, 11, 11, 8],
    '渠道×目标分配明细与上限校验（CP-005）', freeze=4)
# Sheet3 固定渠道明细
ws3 = wb.create_sheet('固定渠道明细')
W.style_sheet(ws3, ['达人ID', '平台', '类目', '账号', '粉丝数', '场次费(USD)', '入选理由'], [
    [k['id'], k['platform'], k['cat'], k['handle'], f"{k['fans']:,}", f"{k['fee']:,}",
     '类目匹配=是且报价<=20,000'] for k in stats['kol_selected']],
    [10, 12, 12, 18, 10, 14, 30],
    '达人合作入选明细（8位，合计110,000<=137,500上限）', freeze=4)
ws3.append([])
W.style_header(ws3, ws3.max_row, 2)
ws3.append(['排除候选', '原因'])
for e in stats['kol_excluded']:
    ws3.append([f"{e['id']} {e['handle']}（{e['cat']}，报价{e['fee']:,}）", e['reason']])
W.style_header(ws3, ws3.max_row - len(stats['kol_excluded']), 2)
ws3.append([])
W.style_sheet(ws3, ['线下KA项目', '预算(USD)'], [
    ['北美3家母婴连锁陈列', '30,000'], ['国内2家体验店圣诞活动', '10,000'],
    ['线下KA合计', '40,000']], [30, 12], '线下KA固定预算明细（附件05）', freeze=4)
# Sheet4 触达与GMV测算
ws4 = wb.create_sheet('触达与GMV测算')
W.style_sheet(ws4, ['渠道', '渠道合计预算', 'CPM', '预期触达(千次)', 'O3预算', 'O3预期GMV', 'O4预算', 'O4预期GMV'], [
    [CHANNELS[ch]['name'], f"{ch_total[ch]:,}", CHANNELS[ch]['cpm'], f"{reach[ch]/1000:,.0f}",
     f"{alloc.get((ch,'O3'),0):,}", f"{alloc.get((ch,'O3'),0)*CHANNELS[ch]['roas']:,.0f}",
     f"{alloc.get((ch,'O4'),0):,}", f"{alloc.get((ch,'O4'),0)*CHANNELS[ch]['roas']:,.0f}"]
    for ch in CHANNELS], [22, 14, 8, 15, 11, 13, 11, 13],
    '触达与直接GMV测算（CP-007：O3/O4预算×ROAS；O1/O2不计直接GMV）', freeze=4)
ws4.append(['达人合作', f'{KOL_FEE:,}', '—', '—', '—', '—', '—', f'{KOL_PROJ_GMV:,.0f}'])
ws4.append(['直接GMV合计', '—', '—', '—', '—', f'{gmv_o3+gmv_o4:,.0f}', '—', '—'])
ws4.append(['总投影GMV(O3+O4+达人)', '—', '—', '—', '—', '—', '—', f'{TOTAL_PROJ_GMV:,.0f}'])
ws4.append(['KPI目标', '—', '—', '—', '—', '—', '—', f'{KPI_GMV_TARGET:,}'])
ws4.append(['可达性判定', '—', '—', '—', '—', '—', '—',
            f"{'可达' if TOTAL_PROJ_GMV>=KPI_GMV_TARGET else '不可达'}（余量{TOTAL_PROJ_GMV-KPI_GMV_TARGET:+,.0f}，{(TOTAL_PROJ_GMV/KPI_GMV_TARGET-1)*100:+.1f}%）"])
W.style_header(ws4, ws4.max_row - 5, 8)
# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['说明项', '内容'], [
    ['分配算法', 'CP-005：匹配分初分→尾差→35%上限→空间占比再分配（单轮）；金额USD四舍五入取整'],
    ['固定渠道', '达人合作110,000（8位入选场次费）+线下KA 40,000先行划拨，不参与CP-005分配'],
    ['目标池', '可分配400,000按CP-003拆分：O1 120,000/O2 100,000/O3 140,000/O4 40,000'],
    ['GMV测算', '直接GMV=O3/O4预算×ROAS+达人GMV预测450,000；O1/O2/线下为间接贡献'],
    ['数据来源', '附件01~05；规则CP-001~008；基线=2025-11-10'],
], [16, 110], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '圣诞季品牌传播渠道规划方案.xlsx')); print('deliverable done')
print('DONE')
