#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037448731692843 监控品牌舆情信号（P2 meta_hit=false）
场景：棉朵BloomBaby 2026 Q3 欧美与拉美跨境多语种平台
（Amazon US/DE/UK、TikTok Shop US/UK、Reddit、Trustpilot、Mercado Libre MX，英/德/西三语）
跨境品牌舆情信号监控、合规/头程物流/质量弱信号早期捕获与跨时区值班预警路由。
货币：USD 主口径 + USD/CNY=7.10 / EUR/CNY=7.80 / MXN/CNY=0.41；
线下联动：北美合作门店 LA-P01 / NY-P01 / SEA-P01。
与 T3（7709037448730611499 国内 618 单语种 CNY 监控）形成实质区隔。
产出：attachments/ 5份 + deliverables/ 1份（6个Sheet，含真实Excel公式）+ tmp/stats.json。
"""
import datetime
import json
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037448731692843'
SNAPSHOT_DATE = '2026-09-30'
BASELINE_START = '2026-08-18'
BASELINE_END = '2026-09-16'
OBS_START = '2026-09-17'
PREV7_END = '2026-09-23'
REC7_START = '2026-09-24'
OBS_END = '2026-09-30'

# 固定汇率锚点（严格对齐 BRAND_BIBLE.md 与 MON-01）
FX_TO_CNY = {'USD': 7.10, 'EUR': 7.80, 'MXN': 0.41}
FX_USD_CNY = 7.10
FX_EUR_CNY = 7.80
FX_MXN_CNY = 0.41


def xround(val, ndigits=2):
    """与 Excel ROUND() 一致的四舍五入（ROUND_HALF_UP），确保 Python 与 Excel 公式零尾差。"""
    q = Decimal('1') if ndigits == 0 else Decimal('1.' + '0' * ndigits)
    res = Decimal(str(val)).quantize(q, rounding=ROUND_HALF_UP)
    return int(res) if ndigits == 0 else float(res)


def to_usd(amount, curr):
    """原币折算 USD：原币 × (本币对CNY汇率) / 7.10。"""
    return xround(amount * FX_TO_CNY[curr] / FX_USD_CNY, 2)


# ============================================================
# 1. 8大跨境多语种平台配置（英/德/西三语）
# ============================================================
PLATFORMS = [
    dict(pid='PLT-01', name='Amazon US', lang='EN', curr='USD', tz='America/New_York', utc_off=-4,
         tz_label='EDT(UTC-4)', region='北美', hub='HUB-NA',
         base_valid=42, base_neg_rate=0.115, base_noise_rate=0.12,
         prev7_valid=43, prev7_neg=5, rec7_valid=45, rec7_neg=6,
         note='美国主站电商评价与Q&A；盘子大，局部弱信号易被日均大盘声量稀释'),
    dict(pid='PLT-02', name='Amazon DE', lang='DE', curr='EUR', tz='Europe/Berlin', utc_off=2,
         tz_label='CEST(UTC+2)', region='欧洲', hub='HUB-EU',
         base_valid=18, base_neg_rate=0.100, base_noise_rate=0.10,
         prev7_valid=18, prev7_neg=2, rec7_valid=19, rec7_neg=2,
         note='德国站德语评价/客服消息，EUR结算；重点监控LFGB食品接触与德语说明书合规词'),
    dict(pid='PLT-03', name='Amazon UK', lang='EN', curr='USD', tz='Europe/London', utc_off=1,
         tz_label='BST(UTC+1)', region='欧洲', hub='HUB-EU',
         base_valid=14, base_neg_rate=0.105, base_noise_rate=0.10,
         prev7_valid=14, prev7_neg=1, rec7_valid=19, rec7_neg=4,
         note='英国站评价（集团USD统一结算口径记账），重点监控UKCA及婴儿车/提篮质量异响'),
    dict(pid='PLT-04', name='TikTok Shop US', lang='EN', curr='USD', tz='America/Los_Angeles', utc_off=-7,
         tz_label='PDT(UTC-7)', region='北美', hub='HUB-NA',
         base_valid=24, base_neg_rate=0.095, base_noise_rate=0.16,
         prev7_valid=25, prev7_neg=3, rec7_valid=34, rec7_neg=6,
         note='美国达人短视频与直播评论区；易受水军/机器刷屏干扰，亦是安全词爆发高危口'),
    dict(pid='PLT-05', name='TikTok Shop UK', lang='EN', curr='USD', tz='Europe/London', utc_off=1,
         tz_label='BST(UTC+1)', region='欧洲', hub='HUB-EU',
         base_valid=10, base_neg_rate=0.100, base_noise_rate=0.14,
         prev7_valid=10, prev7_neg=1, rec7_valid=13, rec7_neg=2,
         note='英国短视频直播评价与达人带货售后评论（集团USD统一结算口径）'),
    dict(pid='PLT-06', name='Reddit', lang='EN', curr='USD', tz='America/New_York', utc_off=-4,
         tz_label='EDT(UTC-4)', region='北美', hub='HUB-NA',
         base_valid=4, base_neg_rate=0.180, base_noise_rate=0.15,
         prev7_valid=5, prev7_neg=1, rec7_valid=7, rec7_neg=2,
         note='r/beyondthebump与r/BabyBumps母婴深度讨论区；权重高但小基数易放大环比波动'),
    dict(pid='PLT-07', name='Trustpilot', lang='EN/DE', curr='EUR', tz='Europe/Berlin', utc_off=2,
         tz_label='CEST(UTC+2)', region='欧洲', hub='HUB-EU',
         base_valid=6, base_neg_rate=0.140, base_noise_rate=0.12,
         prev7_valid=6, prev7_neg=1, rec7_valid=7, rec7_neg=2,
         note='独立站及欧洲全站信任评价汇总口（EUR口径）；常作为Amazon DE合规预警交叉印证口'),
    dict(pid='PLT-08', name='Mercado Libre MX', lang='ES', curr='MXN', tz='America/Mexico_City', utc_off=-6,
         tz_label='CST-MX(UTC-6)', region='北美拉美', hub='HUB-NA',
         base_valid=8, base_neg_rate=0.120, base_noise_rate=0.14,
         prev7_valid=8, prev7_neg=1, rec7_valid=14, rec7_neg=4,
         note='墨西哥站西语评价与买家问答（MXN结算）；重点监控MTY1头程清关延误与破损词'),
]
PLAT_MAP = {p['pid']: p for p in PLATFORMS}
PLAT_BY_NAME = {p['name']: p for p in PLATFORMS}

# ============================================================
# 2. 8个信号簇元数据 & 68条原始多语种采集明细（58有效 + 10噪声）
# ============================================================
CLUSTERS = [
    dict(cid='CLU-01', sku='CS-200', sku_name='提篮式安全座椅', main_plat='Amazon US',
         # 注：主触发爆发平台取 TikTok Shop US
         trigger_plat='TikTok Shop US', langs='EN', theme='合规与安全', curr='USD',
         desc='安全座椅底座卡扣偏紧+卡滞风险（CPSC/pinch敏感词）与美西门店误装联动'),
    dict(cid='CLU-02', sku='BB-1000', sku_name='轻便婴儿车', main_plat='Mercado Libre MX',
         trigger_plat='Mercado Libre MX', langs='ES', theme='头程物流与履约', curr='MXN',
         desc='墨西哥MTY1海外仓头程清关延误12天叠加外箱受压异响差评爆发'),
    dict(cid='CLU-03', sku='FM-02', sku_name='辅食料理机', main_plat='Amazon DE',
         trigger_plat='Amazon DE', langs='DE', theme='合规与安全', curr='EUR',
         desc='德语站点LFGB食品接触密封圈气味担忧与法定德语说明书缺失（弱信号前兆）'),
    dict(cid='CLU-04', sku='CM-90', sku_name='护脊婴儿床垫90×190', main_plat='Amazon US',
         trigger_plat='Amazon US', langs='EN', theme='头程物流与履约', curr='USD',
         desc='美东海运柜受潮破损隐匿于Amazon US大盘，由NY-P01/LA-P01到店退换联动捕获'),
    dict(cid='CLU-05', sku='MB-300', sku_name='新生儿提篮', main_plat='Amazon UK',
         trigger_plat='Amazon UK', langs='EN', theme='商品质量', curr='USD',
         desc='英国站提篮遮阳棚支架塑料件开合异响与松动（跨Amazon UK/TikTok UK爆发）'),
    dict(cid='CLU-06', sku='BS-300', sku_name='二类婴儿洗发沐浴', main_plat='Trustpilot',
         trigger_plat='Trustpilot', langs='EN/DE', theme='商品质量', curr='EUR',
         desc='欧洲按压泵头运输渗液与封口松动（非过敏/无安全成分争议）'),
    dict(cid='CLU-07', sku='BF-150', sku_name='防胀气奶瓶150ml', main_plat='Amazon US',
         trigger_plat='Amazon US', langs='EN', theme='服务价格', curr='USD',
         desc='美国大促前套装满减券叠加口径误解及客服退换回复略慢'),
    dict(cid='CLU-08', sku='TK-100', sku_name='早教积木100pcs', main_plat='Reddit',
         trigger_plat='Reddit', langs='EN', theme='服务价格', curr='USD',
         desc='Reddit零散3条帖吐槽积木收纳袋偏小与运费门槛（小基数表面+100%降噪示例）'),
]
CLU_MAP = {c['cid']: c for c in CLUSTERS}
CLUSTER_IDS = [c['cid'] for c in CLUSTERS]

# 68条原始多语种捕获明细：
# (sig_id, utc_dt, plat, lang, sku, theme, cid, status, is_comp_kw, sent, inter, orig_text, zh_text)
SIGNALS_RAW = [
    # ---------- CLU-01 (12条: TikTok Shop US×5 + Reddit×4 + Amazon US×3) ----------
    # 前7天(09-17~09-23): 3条
    ('SIG-001', '2026-09-19 15:10', 'TikTok Shop US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-首报', '否', -0.76, 195,
     'CS-200 chest clip feels way too stiff when releasing in a hurry.', 'CS-200胸扣在紧急解开时感觉过紧难按。'),
    ('SIG-002', '2026-09-21 17:40', 'Amazon US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '否', -0.74, 140,
     'Base latch jammed once during installation; needed strong force to unclip.', '底座安装时卡扣卡顿一次，需要很大力气才能解开。'),
    ('SIG-003', '2026-09-23 19:25', 'Reddit', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '是', -0.82, 230,
     '[r/beyondthebump] Anyone else notice CS-200 buckle pinch hazard? Checking CPSC alerts.', '在beyondthebump询问CS-200卡扣是否存在夹手隐患并核查CPSC通报。'),
    # 近7天(09-24~09-30): 9条 (9 vs 3 = +200%)
    ('SIG-004', '2026-09-25 16:05', 'TikTok Shop US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '否', -0.79, 260,
     'Commenters under viral stroller video say CS-200 latch sticks after angled dock.', '爆款视频评论区多名用户反馈CS-200斜向入槽后锁扣卡滞。'),
    ('SIG-005', '2026-09-26 20:15', 'Reddit', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '是', -0.85, 310,
     'My finger got pinched snapping the BloomBaby CS-200 buckle; CPSC report filed?', '扣合BloomBaby CS-200卡扣时夹伤手指，询问是否应向CPSC上报。'),
    ('SIG-006', '2026-09-27 14:50', 'TikTok Shop US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '否', -0.81, 290,
     'Tried releasing CS-200 base in parking lot and had to pull twice hard.', '在停车场拆卸CS-200底座卡扣拉拽两次才解锁。'),
    ('SIG-007', '2026-09-27 19:30', 'Amazon US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '是', -0.84, 215,
     '1-star safety concern: buckle release button sticks, serious pinch hazard for parents.', '1星安全差评：卡扣解锁按钮卡顿，存在明显夹手安全隐患。'),
    ('SIG-008', '2026-09-28 15:40', 'TikTok Shop US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '否', -0.80, 275,
     'Creator live Q&A flooded with questions about CS-200 stiff latch tutorial.', '达人直播问答被大量CS-200卡扣过紧与错误示范疑问刷屏。'),
    ('SIG-009', '2026-09-28 21:05', 'Reddit', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '是', -0.86, 285,
     'Update: 4 parents in our LA mom group saw same CS-200 latch bind; CPSC check needed.', '更新：洛杉矶宝妈群4位家长反馈CS-200卡扣卡滞，呼吁核查CPSC标准。'),
    ('SIG-010', '2026-09-29 14:15', 'Reddit', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '否', -0.83, 190,
     'Misleading TikTok clip made me force the base latch backwards—now it clicks unevenly.', '被TikTok误导视频引导反向硬插底座，现出现解锁异响。'),
    ('SIG-011', '2026-09-29 16:50', 'TikTok Shop US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '否', -0.84, 240,
     'Returning CS-200 today; latch tension feels unsafe for newborn transfer.', '今日退回CS-200，卡扣拉力过紧导致新生儿转移体验不安全。'),
    ('SIG-012', '2026-09-29 18:20', 'Amazon US', 'EN', 'CS-200', '合规与安全', 'CLU-01', '有效-跟帖', '是', -0.90, 210,
     'Safety warning: latch jammed with baby inside, potential CPSC recall risk if unchecked.', '安全警告：婴儿在内时锁扣短暂卡死，若不核查恐引发CPSC合规风险。'),

    # ---------- CLU-02 (11条: Mercado Libre MX×11, 西语ES) ----------
    # 前7天: 3条
    ('SIG-013', '2026-09-18 16:20', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-首报', '否', -0.74, 95,
     'Pedido de carriola BB-1000 lleva 10 días detenido en aduana de Monterrey.', 'BB-1000婴儿车订单在蒙特雷清关已滞留10天未放行。'),
    ('SIG-014', '2026-09-20 18:10', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.75, 110,
     'La fecha de entrega cambió tres veces por retraso en almacén MTY1.', '因MTY1海外仓头程到港延迟，预计送达时间已改期三次。'),
    ('SIG-015', '2026-09-22 15:45', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.77, 105,
     'Caja llegó aplastada después de tanta demora y una rueda suena raro.', '久等后到货外箱受压变形，且一只车轮转动有异响。'),
    # 近7天: 8条 (8 vs 3 = +166.7%)
    ('SIG-016', '2026-09-24 17:00', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.78, 120,
     'Sin guía actualizada desde hace una semana; pésima logística de importación.', '一周未更新物流单号，跨境进口头程履约体验极差。'),
    ('SIG-017', '2026-09-25 19:20', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.79, 130,
     'Llegó la BB-1000 con el empaque roto y polvo por retención aduanal.', 'BB-1000因清关久置送达时包装破损且布满灰尘。'),
    ('SIG-018', '2026-09-26 15:30', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.80, 145,
     'Varios compradores en Q&A preguntando por qué todos los envíos MX están trabados.', '问答区多名买家追问为何墨西哥站BB-1000发货集体卡顿。'),
    ('SIG-019', '2026-09-27 16:15', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.77, 135,
     'Cancelaré la compra si no liberan el lote en Monterrey esta semana.', '若本周蒙特雷批次仍未放行清关我将申请取消订单。'),
    ('SIG-020', '2026-09-27 20:05', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.79, 125,
     'El chasis hace ruido al plegar tras recibir caja golpeada en tránsito.', '收货纸箱在运输中撞瘪，折叠车架时出现卡顿异响。'),
    ('SIG-021', '2026-09-28 14:25', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.80, 140,
     'Reclamo abierto en Mercado Libre por retraso mayor a 12 días.', '已在美客多平台因头程延误超12天发起正式纠纷申诉。'),
    ('SIG-022', '2026-09-28 15:50', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.78, 135,
     'Necesito factura y fecha real de entrega para BB-1000, soporte no responde.', '急需BB-1000真实发货日与票据，客服未能给出明确节点。'),
    ('SIG-023', '2026-09-28 16:45', 'Mercado Libre MX', 'ES', 'BB-1000', '头程物流与履约', 'CLU-02', '有效-跟帖', '否', -0.81, 140,
     'Otro envío demorado en ruta fronteriza; reputación del vendedor en riesgo.', '又一单在边境头程路线延误，店铺履约评分面临下降风险。'),

    # ---------- CLU-03 (6条: Amazon DE×4 + Trustpilot×2, 德语DE, WS-01弱信号提级) ----------
    # 前7天: 3条
    ('SIG-024', '2026-09-18 10:20', 'Amazon DE', 'DE', 'FM-02', '合规与安全', 'CLU-03', '有效-首报', '否', -0.44, 48,
     'FM-02 Dampfgarer hat leichten Gummigeruch beim ersten Aufheizen.', 'FM-02辅食机首次加热时密封圈有轻微橡胶气味。'),
    ('SIG-025', '2026-09-20 12:15', 'Amazon DE', 'DE', 'FM-02', '合规与安全', 'CLU-03', '有效-跟帖', '是', -0.52, 62,
     'Keine vollständige deutsche Bedienungsanleitung; fehlt LFGB Hinweis für Dichtung?', '包装内缺少完整德语说明书，密封圈是否符合LFGB食品接触标注？'),
    ('SIG-026', '2026-09-22 09:40', 'Trustpilot', 'DE', 'FM-02', '合规与安全', 'CLU-03', '有效-跟帖', '否', -0.42, 40,
     'Lieferung schnell, aber Sicherheitshinweise nur auf Englisch beigelegt.', '发货很快，但安全警示页仅附英文未见德语版本。'),
    # 近7天: 3条 (3 vs 3 = 0.0% 增速)
    ('SIG-027', '2026-09-25 11:30', 'Amazon DE', 'DE', 'FM-02', '合规与安全', 'CLU-03', '有效-跟帖', '否', -0.46, 52,
     'Silikonring riecht nach zwei Spülgängen immer noch leicht chemisch.', '清洗两次后硅胶圈仍残留轻微化工气味。'),
    ('SIG-028', '2026-09-27 13:05', 'Trustpilot', 'DE', 'FM-02', '合规与安全', 'CLU-03', '有效-跟帖', '是', -0.51, 50,
     'Rückfrage wegen LFGB Zertifikat und fehlendem deutschen Warnhinweis bei FM-02.', '针对FM-02询问LFGB食品级认证文件及法定德语安全提示缺失问题。'),
    ('SIG-029', '2026-09-29 10:15', 'Amazon DE', 'DE', 'FM-02', '合规与安全', 'CLU-03', '有效-跟帖', '是', -0.53, 58,
     'Achtung: Produktsicherheitsgesetz verlangt deutsche Anleitung & LFGB Nachweis.', '提醒：德国产品安全法要求随附德语说明书及LFGB合规证明。'),

    # ---------- CLU-04 (5条: Amazon US×5, 英语EN, WS-02门店联动弱信号提级) ----------
    # 前7天: 3条
    ('SIG-030', '2026-09-18 17:10', 'Amazon US', 'EN', 'CM-90', '头程物流与履约', 'CLU-04', '有效-首报', '否', -0.62, 55,
     'Mattress carton arrived damp at corners; inner polybag had condensation.', '床垫外箱边角到货受潮，内袋有水汽凝结。'),
    ('SIG-031', '2026-09-20 19:45', 'Amazon US', 'EN', 'CM-90', '头程物流与履约', 'CLU-04', '有效-跟帖', '否', -0.65, 60,
     'Musty smell from damp East Coast warehouse shipping box on CM-90.', '美东仓发出的CM-90纸箱潮湿且有轻微霉味。'),
    ('SIG-032', '2026-09-23 15:20', 'Amazon US', 'EN', 'CM-90', '头程物流与履约', 'CLU-04', '有效-跟帖', '否', -0.64, 52,
     'Outer packaging torn and wet along seam; worried about mattress foam.', '外箱接缝处湿透撕裂，担心内部记忆棉受潮。'),
    # 近7天: 2条 (2 vs 3 = -33.3% 增速)
    ('SIG-033', '2026-09-26 16:30', 'Amazon US', 'EN', 'CM-90', '头程物流与履约', 'CLU-04', '有效-跟帖', '否', -0.63, 58,
     'Second delivery also came in a softened damp carton from ABE8 fulfillment.', '补发单仍出现ABE8仓发出的软化受潮纸箱问题。'),
    ('SIG-034', '2026-09-30 01:30', 'Amazon US', 'EN', 'CM-90', '头程物流与履约', 'CLU-04', '有效-跟帖', '否', -0.66, 55,
     'Found faint water stain on CM-90 outer sleeve after sea-freight container delivery.', '海运批次CM-90外包装套发现水渍痕迹，申请换货。'),

    # ---------- CLU-05 (8条: Amazon UK×5 + TikTok Shop UK×3, 英语EN) ----------
    # 前7天: 2条
    ('SIG-035', '2026-09-19 11:20', 'Amazon UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-首报', '否', -0.58, 45,
     'Canopy hinge clicks loudly when folding the MB-300 carrycot.', 'MB-300提篮遮阳棚铰链折叠时发出较大异响。'),
    ('SIG-036', '2026-09-22 14:10', 'TikTok Shop UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-跟帖', '否', -0.59, 55,
     'Side bracket on the hood feels slightly loose after one week of walks.', '使用一周后遮阳棚侧边支架塑料件感觉略微松动。'),
    # 近7天: 6条 (6 vs 2 = +200%)
    ('SIG-037', '2026-09-24 10:40', 'Amazon UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-跟帖', '否', -0.61, 52,
     'Plastic canopy stay slips out of notch on bumpy UK pavements.', '在英国石板路推行时塑料遮阳棚卡位易脱槽。'),
    ('SIG-038', '2026-09-25 13:55', 'Amazon UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-跟帖', '否', -0.63, 58,
     'Rattling hood joint makes newborn wake up; build quality below expectations.', '遮阳棚连接处晃动异响易惊醒宝宝，做工低于预期。'),
    ('SIG-039', '2026-09-26 16:25', 'TikTok Shop UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-跟帖', '否', -0.60, 62,
     'Live viewers asking if MB-300 hood hinge was updated—mine rattles too.', '直播间观众追问MB-300棚架是否改款，同款也存在异响。'),
    ('SIG-040', '2026-09-27 12:15', 'Amazon UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-跟帖', '否', -0.62, 48,
     'One side of the canopy arm won’t stay upright without tightening screw.', '遮阳棚单侧支臂需反复拧紧螺丝才能直立固定。'),
    ('SIG-041', '2026-09-28 15:05', 'TikTok Shop UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-跟帖', '否', -0.61, 50,
     'Nice fabric on MB-300, shame about the creaky plastic canopy hinge.', 'MB-300面料不错，但塑料遮阳棚铰链异响影响体验。'),
    ('SIG-042', '2026-09-29 22:40', 'Amazon UK', 'EN', 'MB-300', '商品质量', 'CLU-05', '有效-跟帖', '否', -0.64, 50,
     'Requested replacement canopy bracket via UK support due to joint rattle.', '因关节异响松动已联系英国客服申请更换遮阳棚支架。'),

    # ---------- CLU-06 (7条: Trustpilot×4 + Amazon DE×3, EN/DE) ----------
    # 前7天: 3条
    ('SIG-043', '2026-09-17 09:50', 'Trustpilot', 'EN', 'BS-300', '商品质量', 'CLU-06', '有效-首报', '否', -0.44, 34,
     'Baby wash pump leaked slightly inside courier pouch; formula itself is mild.', '洗发沐浴液泵头在快递袋内轻微渗液，液体本身温和。'),
    ('SIG-044', '2026-09-20 11:30', 'Amazon DE', 'DE', 'BS-300', '商品质量', 'CLU-06', '有效-跟帖', '否', -0.47, 38,
     'Pumpspender war nicht fest zugeschraubt, etwas Duschgel ausgelaufen.', '按压泵头未完全旋紧，运输途中有少量沐浴液漏出。'),
    ('SIG-045', '2026-09-22 13:15', 'Trustpilot', 'DE', 'BS-300', '商品质量', 'CLU-06', '有效-跟帖', '否', -0.45, 32,
     'Siegel am Flaschenhals locker; bitte besser verpacken.', '瓶口封膜松动导致漏液，建议加强防漏包装。'),
    # 近7天: 4条 (4 vs 3 = +33.3%)
    ('SIG-046', '2026-09-24 10:25', 'Trustpilot', 'DE', 'BS-300', '商品质量', 'CLU-06', '有效-跟帖', '否', -0.46, 36,
     'Zweite Bestellung kam trocken an, erste hatte klebrige Kappe.', '第二单干燥完好，首单瓶盖处略有渗漏黏腻。'),
    ('SIG-047', '2026-09-25 12:40', 'Amazon DE', 'DE', 'BS-300', '商品质量', 'CLU-06', '有效-跟帖', '否', -0.48, 42,
     'Flasche verliert beim Transport Tropfen am Pumpgewinde.', '瓶身在派送途中从泵头螺纹处出现渗滴。'),
    ('SIG-048', '2026-09-26 09:55', 'Trustpilot', 'EN', 'BS-300', '商品质量', 'CLU-06', '有效-跟帖', '否', -0.45, 38,
     'Love the scent, just wish the BS-300 pump locked tighter for shipping.', '喜欢洗护香味，仅希望BS-300泵头物流锁扣更牢固。'),
    ('SIG-049', '2026-09-27 11:10', 'Amazon DE', 'DE', 'BS-300', '商品质量', 'CLU-06', '有效-跟帖', '否', -0.47, 40,
     'Schutzclip am Spender fehlt bei dieser Lieferung, leicht ausgelaufen.', '本单缺少泵头防压卡扣，导致轻微漏液。'),

    # ---------- CLU-07 (6条: Amazon US×6, EN) ----------
    # 前7天: 2条
    ('SIG-050', '2026-09-19 16:40', 'Amazon US', 'EN', 'BF-150', '服务价格', 'CLU-07', '有效-首报', '否', -0.40, 48,
     'Promo bundle coupon did not stack at checkout on BF-150 4-pack.', 'BF-150四只装结账时套装满减券未能正常叠加。'),
    ('SIG-051', '2026-09-22 18:20', 'Amazon US', 'EN', 'BF-150', '服务价格', 'CLU-07', '有效-跟帖', '否', -0.42, 46,
     'Waiting 36 hours for return label reply on wrong bottle size order.', '拍错奶瓶容量申请退换标签已等待36小时未收到回复。'),
    # 近7天: 4条 (4 vs 2 = +100%)
    ('SIG-052', '2026-09-24 15:10', 'Amazon US', 'EN', 'BF-150', '服务价格', 'CLU-07', '有效-跟帖', '否', -0.43, 54,
     'Bundle price changed $3 after adding extra nipple pack; confusing terms.', '加购奶嘴包后套装价格变动3美元，活动规则说明不够清晰。'),
    ('SIG-053', '2026-09-25 17:35', 'Amazon US', 'EN', 'BF-150', '服务价格', 'CLU-07', '有效-跟帖', '否', -0.41, 50,
     'Exchange process took two follow-up emails for unopened BF-150.', '未拆封BF-150换货流程需发两次催促邮件才获响应。'),
    ('SIG-054', '2026-09-26 14:45', 'Amazon US', 'EN', 'BF-150', '服务价格', 'CLU-07', '有效-跟帖', '否', -0.44, 56,
     'Expected partial refund for promo gap; customer support cited strict cutoff.', '就促销差价申请部分退差，客服以活动截止口径拒绝。'),
    ('SIG-055', '2026-09-26 19:05', 'Amazon US', 'EN', 'BF-150', '服务价格', 'CLU-07', '有效-跟帖', '否', -0.42, 56,
     'Bottles are great, only docking one star for slow weekend exchange response.', '奶瓶本身很好，仅因周末换货响应偏慢扣一颗星。'),

    # ---------- CLU-08 (3条: Reddit×3, EN, 小基数降噪示例) ----------
    # 前7天: 1条
    ('SIG-056', '2026-09-21 16:00', 'Reddit', 'EN', 'TK-100', '服务价格', 'CLU-08', '有效-首报', '否', -0.44, 25,
     'Wish the storage pouch included with TK-100 wooden blocks was slightly wider.', '希望TK-100木质积木附带的收纳布袋能再宽一点。'),
    # 近7天: 2条 (2 vs 1 = +100% 表面高环比但仅3条小基数)
    ('SIG-057', '2026-09-25 18:10', 'Reddit', 'EN', 'TK-100', '服务价格', 'CLU-08', '有效-跟帖', '否', -0.46, 32,
     'Free shipping threshold feels a bit high if only grabbing one TK-100 set.', '单买一套TK-100积木时免邮门槛略高。'),
    ('SIG-058', '2026-09-28 15:10', 'Reddit', 'EN', 'TK-100', '服务价格', 'CLU-08', '有效-跟帖', '否', -0.45, 28,
     'Same thought—blocks are smooth and safe, just tight fit in the drawstring bag.', '同感，积木打磨很光滑安全，只是束口袋装起来偏紧。'),

    # ---------- 10条 噪声与异常边界剔除样本 (不计入有效信号簇) ----------
    ('SIG-059', '2026-09-24 14:05', 'TikTok Shop US', 'EN', 'UNKNOWN', '噪声', '已剔除', '剔除-Bot水军', '否', -0.95, 12,
     'CLICK BIO LINK FREE GIFT CARD $$$ BloomBaby promo spam bot.', '水军机器人刷屏垃圾外链推广（同模板高频发送）。'),
    ('SIG-060', '2026-09-25 15:12', 'TikTok Shop US', 'EN', 'UNKNOWN', '噪声', '已剔除', '剔除-Bot水军', '否', -0.95, 8,
     'CLICK BIO LINK FREE GIFT CARD $$$ BloomBaby promo spam bot #2.', '同源水军机器号重复垃圾广告评论。'),
    ('SIG-061', '2026-09-26 16:40', 'Amazon US', 'EN', 'CS-200', '噪声', '已剔除', '剔除-Bot水军', '否', -0.90, 5,
     'Buy cheap knockoff link in external site!! repeated 12x by new accounts.', '新建小号高频重复粘贴站外引流广告链接。'),
    ('SIG-062', '2026-09-27 17:20', 'Amazon US', 'EN', 'UNKNOWN', '噪声', '已剔除', '剔除-Bot水军', '否', -0.88, 4,
     'Discount voucher telegram spam comment under Q&A section.', '问答区站外电报群优惠券刷屏垃圾评论。'),
    ('SIG-063', '2026-09-22 18:30', 'Amazon US', 'EN', 'UNKNOWN', '噪声', '已剔除', '剔除-词义歧义', '否', -0.60, 15,
     'Bloom baby roses arrived wilted from local florist—wrong brand keyword match.', '花店“Bloom baby roses”鲜花枯萎差评，属英文品牌词误抓。'),
    ('SIG-064', '2026-09-23 11:05', 'Amazon DE', 'DE', 'UNKNOWN', '噪声', '已剔除', '剔除-词义歧义', '否', -0.55, 11,
     'Blume Vase für Kinderzimmer kam leider zerbrochen an.', '德国站“Blume”花瓶破损评价，非棉朵BloomBaby母婴品。'),
    ('SIG-065', '2026-09-26 17:50', 'Mercado Libre MX', 'ES', 'UNKNOWN', '噪声', '已剔除', '剔除-词义歧义', '否', -0.50, 9,
     'Sudadera de algodón talla chica—matched cotton keyword wrongly.', '墨西哥站“algodón”成人卫衣尺码差评，属西班牙语关键词歧义误抓。'),
    ('SIG-066', '2026-09-28 21:06', 'Reddit', 'EN', 'CS-200', '噪声', '已剔除', '剔除-同源重复', '否', -0.86, 20,
     '[Cross-post] Update: 4 parents in LA mom group saw CS-200 latch bind...', '同一作者1分钟内跨版块一键转发完全一致长帖，保留SIG-009剔除重复。'),
    ('SIG-067', '2026-09-27 13:06', 'Trustpilot', 'DE', 'FM-02', '噪声', '已剔除', '剔除-同源重复', '否', -0.51, 6,
     'Identische Kopie der Bewertung zu LFGB Zertifikat FM-02.', '同邮箱账号重复提交一模一样德语评价，保留SIG-028剔除重复。'),
    ('SIG-068', '2026-09-29 03:15', 'Amazon DE', 'DE', 'FM-02', '噪声', '已剔除', '剔除-内部测试', '否', -0.10, 1,
     '[QA-TEST-0929] Internal monitor probe keyword check LFGB DE.', '舆情监控系统内部词库探测测试留痕，按MON-02剔除。'),
]

# ============================================================
# 3. 北美合作门店联动反馈（LA-P01 / NY-P01 / SEA-P01）与头程/渠道参数
# ============================================================
STORE_FEEDBACK = [
    ('STF-01', '2026-09-25', 'LA-P01', '洛杉矶合作门店', 'PDT(UTC-7)', 'CS-200', '提篮式安全座椅', 'CLU-01',
     '顾客携底座到店试装反馈受TikTok视频误导反向插扣致卡滞，门店演示正确角度后缓解', '是'),
    ('STF-02', '2026-09-28', 'LA-P01', '洛杉矶合作门店', 'PDT(UTC-7)', 'CS-200', '提篮式安全座椅', 'CLU-01',
     '顾客到店退换CS-200并反映卡扣解锁力道偏大，已封存样品留检', '是'),
    ('STF-03', '2026-09-29', 'SEA-P01', '西雅图合作门店', 'PDT(UTC-7)', 'CS-200', '提篮式安全座椅', 'CLU-01',
     '门店导购试装展品发现2个批次底座解锁按钮回弹偏紧，已同步报备北美区管', '是'),
    ('STF-04', '2026-09-22', 'NY-P01', '纽约合作门店', 'EDT(UTC-4)', 'CM-90', '护脊婴儿床垫90×190', 'CLU-04',
     '顾客持美东线上订单到店自提/换货，反映CM-90外箱边角受潮软化', '是'),
    ('STF-05', '2026-09-26', 'NY-P01', '纽约合作门店', 'EDT(UTC-4)', 'CM-90', '护脊婴儿床垫90×190', 'CLU-04',
     '门店仓库抽检美东ABE8调拨的4件CM-90中发现1件外箱水渍破损', '是'),
    ('STF-06', '2026-09-29', 'LA-P01', '洛杉矶合作门店', 'PDT(UTC-7)', 'CM-90', '护脊婴儿床垫90×190', 'CLU-04',
     '顾客退回1件CM-90称包装塑封袋有水汽潮味，门店已做隔离', '是'),
    ('STF-07', '2026-09-21', 'SEA-P01', '西雅图合作门店', 'PDT(UTC-7)', 'BB-1000', '轻便婴儿车', '无关联异常',
     '常规车轮润滑保养咨询1起，非质量缺陷亦无头程延误', '否'),
    ('STF-08', '2026-09-24', 'LA-P01', '洛杉矶合作门店', 'PDT(UTC-7)', 'BF-150', '防胀气奶瓶150ml', '无关联异常',
     '顾客咨询门店与Amazon US促销价差，属常规价格口径解释', '否'),
]

# 头程批次与合规台账（附件03 Sheet 2）
BATCH_LEDGER = [
    ('LOT-US-CS200-09A', 'CS-200', '提篮式安全座椅', 'FBA美西ONT8+合作店调拨', 'USD', 28400.00, '正常在库',
     '已持ASTM F2050/FMVSS213报告，卡扣公差与误装视频待复核', 'CLU-01'),
    ('LOT-MX-BB1000-09M', 'BB-1000', '轻便婴儿车', '墨西哥海外仓MTY1头程海卡', 'MXN', 412000.00, '清关滞留12天',
     '蒙特雷口岸查验积压，导致Mercado Libre MX预售大面积延期与箱损', 'CLU-02'),
    ('LOT-DE-FM02-09E', 'FM-02', '辅食料理机', 'FBA德国FRA7', 'EUR', 14200.00, '说明书贴标滞后',
     '已具备CE/LFGB实验室底稿但首批漏夹德语合规附页与警示贴', 'CLU-03'),
    ('LOT-US-CM90-09E', 'CM-90', '护脊婴儿床垫90×190', 'FBA美东ABE8+NY-P01直发', 'USD', 12800.00, '海运柜局部受潮',
     '美东港雨季拆柜致部分外箱受潮（单批货值12,800 USD < 15,000 USD红线，靠WS-02捕获）', 'CLU-04'),
    ('LOT-UK-MB300-09U', 'MB-300', '新生儿提篮', 'FBA英国BHX4', 'USD', 16500.00, '支架塑料件公差波动',
     'UKCA证书有效；模具03号穴遮阳棚卡扣公差偏紧引发异响退货', 'CLU-05'),
    ('LOT-DE-BS300-09D', 'BS-300', '二类婴儿洗发沐浴', 'FBA德国FRA7+独立站EU', 'EUR', 9600.00, '封口卡扣漏装',
     '批次成分质检全合格，仅20%货箱漏套泵头防压卡扣引发渗液', 'CLU-06'),
]

# 渠道SKU暴露GMV与逆向拦截成本参数（附件03 Sheet 3 & 交付物 Sheet 4 引用）
# avg7_gmv_orig 为簇覆盖平台合计的7天日均GMV（原币）
EXPOSURE_PARAMS = [
    dict(cid='CLU-01', curr='USD', avg7_gmv_orig=4200.00, est_units=48, unit_ret_usd=18.50, has_comp_res='是',
         basis='Amazon US+TikTok Shop US+合作店联动CS-200日均GMV $4,200；预估拦截48台(单台逆向质检$18.50)+CPSC法务核检金$2,500'),
    dict(cid='CLU-02', curr='MXN', avg7_gmv_orig=28400.00, est_units=32, unit_ret_usd=14.50, has_comp_res='否',
         basis='Mercado Libre MX BB-1000日均GMV MXN 28,400(=$1,640 USD)；清关滞留折损25%×14天+32台箱损退换($14.50/台)'),
    dict(cid='CLU-03', curr='EUR', avg7_gmv_orig=1650.00, est_units=45, unit_ret_usd=4.20, has_comp_res='是',
         basis='Amazon DE+独立站DE FM-02日均GMV EUR 1,650(=$1,812.68 USD)；P1折损12%×14天+45台贴标拦截($4.20)+LFGB合规复核金$2,500'),
    dict(cid='CLU-04', curr='USD', avg7_gmv_orig=1450.00, est_units=22, unit_ret_usd=16.00, has_comp_res='否',
         basis='Amazon US+NY-P01 CM-90日均GMV $1,450；P1折损12%×14天+22件受潮换货头程/处理($16.00/件)'),
    dict(cid='CLU-05', curr='USD', avg7_gmv_orig=1900.00, est_units=26, unit_ret_usd=12.00, has_comp_res='否',
         basis='Amazon UK+TikTok Shop UK MB-300日均GMV $1,900(集团USD结算)；P1折损12%×14天+26件提篮换支架处理($12.00/件)'),
    dict(cid='CLU-06', curr='EUR', avg7_gmv_orig=980.00, est_units=18, unit_ret_usd=3.50, has_comp_res='否',
         basis='Amazon DE+Trustpilot BS-300日均GMV EUR 980(=$1,076.62 USD)；P2折损5%×14天+18瓶渗液补发($3.50/件)'),
    dict(cid='CLU-07', curr='USD', avg7_gmv_orig=1250.00, est_units=15, unit_ret_usd=2.80, has_comp_res='否',
         basis='Amazon US BF-150日均GMV $1,250；P2折损5%×14天+15单差价/换货客服处理($2.80/件)'),
    dict(cid='CLU-08', curr='USD', avg7_gmv_orig=680.00, est_units=0, unit_ret_usd=0.00, has_comp_res='否',
         basis='TK-100经MON-06降噪锁定P3蓝观察，折损率0%、无需拦截动作，财务敞口计$0.00'),
]
EXP_MAP = {e['cid']: e for e in EXPOSURE_PARAMS}


# ============================================================
# 4. 生成确定性 44天 × 8平台 日度声量流水（严格勾稽附件02有效信号）
# ============================================================
def date_range(start_str, end_str):
    d0 = datetime.date.fromisoformat(start_str)
    d1 = datetime.date.fromisoformat(end_str)
    out = []
    while d0 <= d1:
        out.append(d0.isoformat())
        d0 += datetime.timedelta(days=1)
    return out


BASE_DATES = date_range(BASELINE_START, BASELINE_END)   # 30天
PREV7_DATES = date_range(OBS_START, PREV7_END)          # 7天
REC7_DATES = date_range(REC7_START, OBS_END)            # 7天
ALL_DATES = BASE_DATES + PREV7_DATES + REC7_DATES       # 44天

# 按 (date, plat) 统计附件02中的有效信号数和噪声记录数
ATT02_VALID_BY_DAY_PLAT = {}
ATT02_NOISE_BY_DAY_PLAT = {}
for row in SIGNALS_RAW:
    dt_day = row[1][:10]
    plat = row[2]
    st = row[7]
    if st.startswith('有效'):
        ATT02_VALID_BY_DAY_PLAT[(dt_day, plat)] = ATT02_VALID_BY_DAY_PLAT.get((dt_day, plat), 0) + 1
    else:
        ATT02_NOISE_BY_DAY_PLAT[(dt_day, plat)] = ATT02_NOISE_BY_DAY_PLAT.get((dt_day, plat), 0) + 1


def build_exact_series(total_target, length, offsets):
    """生成均值精确对齐、具温和自然波动的整数序列。"""
    base = total_target // length
    rem = total_target % length
    arr = [base + (1 if i < rem else 0) for i in range(length)]
    # 施加零和整数波动
    for i in range(length // 2):
        delta = offsets[i % len(offsets)]
        if arr[i] + delta >= 0 and arr[length - 1 - i] - delta >= 0:
            arr[i] += delta
            arr[length - 1 - i] -= delta
    return arr


# 精确设计30天基准期标准差与均值，使8平台呈现出真实分化
BASE_TARGET_PROFILES = {
    # (30天有效总和, 30天负面总和, 波动振幅序列) -> μ = sum/30
    'Amazon US':        (1260, 145, [5, -6, 7, -4, 6, -5, 4, -7, 5, -3, 6, -6, 4, -5, 3]),
    'Amazon DE':        (540,   54, [3, -3, 2, -4, 3, -2, 3, -3, 2, -2, 4, -3, 2, -2, 1]),
    'Amazon UK':        (420,   44, [2, -3, 2, -2, 3, -2, 2, -3, 2, -1, 3, -2, 2, -2, 1]),
    'TikTok Shop US':   (720,   68, [4, -3, 3, -4, 4, -3, 2, -4, 3, -3, 4, -3, 2, -3, 2]),
    'TikTok Shop UK':   (285,   29, [2, -2, 1, -2, 2, -1, 2, -2, 1, -2, 2, -1, 2, -1, 1]),
    'Reddit':           (126,   23, [1, -1, 1, -2, 1, -1, 1, -1, 2, -1, 1, -1, 1, -1, 0]),
    'Trustpilot':       (165,   23, [1, -1, 2, -1, 1, -2, 1, -1, 1, -1, 2, -1, 1, -1, 1]),
    'Mercado Libre MX': (234,   28, [2, -1, 2, -2, 1, -2, 2, -1, 2, -2, 1, -1, 2, -1, 1]),
}

# 观测期14天(前7天 + 近7天)目标有效声量与负面有效声量
OBS_TARGET_PROFILES = {
    # (prev7_valid_sum, prev7_neg_sum, rec7_valid_sum, rec7_neg_sum)
    'Amazon US':        (298, 36, 319, 44),   # μ=42.0, rec7=45.57 -> Z≈0.67 (<0.8), ΔNeg=+2.3pct -> 正常
    'Amazon DE':        (127, 13, 137, 18),   # μ=18.0, rec7=19.57 -> Z≈0.58 (<0.8), ΔNeg=+3.1pct -> 正常
    'Amazon UK':        (100, 11, 132, 26),   # μ=14.0, rec7=18.86 -> Z≈2.18 (>=2.0), ΔNeg=+9.2pct -> 异常
    'TikTok Shop US':   (174, 17, 237, 44),   # μ=24.0, rec7=33.86 -> Z≈2.95 (>=2.5), ΔNeg=+9.1pct -> 异常
    'TikTok Shop UK':   (68,   7,  88, 18),   # μ=9.5,  rec7=12.57 -> Z≈1.69, ΔNeg=+10.3pct -> 异常(负面率跃升)
    'Reddit':           (32,   6,  51, 15),   # μ=4.2,  rec7=7.29  -> Z≈2.69 (>=2.5), WoW=+59.4% -> 异常
    'Trustpilot':       (40,   6,  47, 10),   # μ=5.5,  rec7=6.71  -> Z≈0.90 (<1.5), ΔNeg=+7.3pct (<8%) -> 正常
    'Mercado Libre MX': (57,   7,  95, 27),   # μ=7.8,  rec7=13.57 -> Z≈3.40 (>=2.5), WoW=+66.7% -> 异常
}

DAILY_ROWS = []
for p in PLATFORMS:
    pname = p['name']
    pid = p['pid']
    v_sum, n_sum, amps = BASE_TARGET_PROFILES[pname]
    b_val = build_exact_series(v_sum, 30, amps)
    b_neg = build_exact_series(n_sum, 30, [1, 0, -1, 1, 0, -1, 1])

    p7v, p7n, r7v, r7n = OBS_TARGET_PROFILES[pname]
    o_p7_val = build_exact_series(p7v, 7, [2, -1, 1])
    o_p7_neg = build_exact_series(p7n, 7, [1, 0, -1])
    o_r7_val = build_exact_series(r7v, 7, [2, -1, 1])
    o_r7_neg = build_exact_series(r7n, 7, [1, 0, -1])

    # 确保每一天 负面有效声量 >= 附件02当天该平台风险词有效捕获数
    for idx_d, d_str in enumerate(ALL_DATES):
        if idx_d < 30:
            win = '基线期'
            val = b_val[idx_d]
            neg = min(val, b_neg[idx_d])
            risk_cap = min(neg, 1 if (idx_d % 4 == 0 and neg > 0) else 0)
            noise = max(1, xround(val * p['base_noise_rate'], 0))
        elif idx_d < 37:
            win = '观测-前7天'
            j = idx_d - 30
            val = o_p7_val[j]
            risk_cap = ATT02_VALID_BY_DAY_PLAT.get((d_str, pname), 0)
            neg = max(o_p7_neg[j], risk_cap)
            noise = max(ATT02_NOISE_BY_DAY_PLAT.get((d_str, pname), 0), max(1, xround(val * p['base_noise_rate'], 0)))
        else:
            win = '观测-近7天'
            j = idx_d - 37
            val = o_r7_val[j]
            risk_cap = ATT02_VALID_BY_DAY_PLAT.get((d_str, pname), 0)
            neg = max(o_r7_neg[j], risk_cap)
            noise = max(ATT02_NOISE_BY_DAY_PLAT.get((d_str, pname), 0), max(1, xround(val * p['base_noise_rate'], 0)))

        raw_total = val + noise
        DAILY_ROWS.append(dict(
            date=d_str, window=win, pid=pid, plat=pname, lang=p['lang'],
            raw_total=raw_total, noise=noise, valid=val, neg=neg, risk_cap=risk_cap,
        ))

    # 微调保证观测期前7天和近7天负面总数精确等于 target（同时每单日 neg >= risk_cap）
    # 先校验是否存在当天 neg 被抬高导致总和微增，并在未超标的同窗口日期上扣减保持严格对齐
    for w_name, target_neg in [('观测-前7天', p7n), ('观测-近7天', r7n)]:
        sub = [r for r in DAILY_ROWS if r['plat'] == pname and r['window'] == w_name]
        cur_sum = sum(r['neg'] for r in sub)
        diff = cur_sum - target_neg
        if diff > 0:
            for r in sub:
                slack = r['neg'] - r['risk_cap']
                take = min(slack, diff)
                if take > 0:
                    r['neg'] -= take
                    diff -= take
                if diff == 0:
                    break
        elif diff < 0:
            sub[0]['neg'] += (-diff)


# ============================================================
# 5. Python 侧全模型自下而上重算引擎（用于校验 & stats.json）
# ============================================================
def calc_platform_metrics():
    res = {}
    for p in PLATFORMS:
        pname = p['name']
        b_rows = [r for r in DAILY_ROWS if r['plat'] == pname and r['window'] == '基线期']
        p7_rows = [r for r in DAILY_ROWS if r['plat'] == pname and r['window'] == '观测-前7天']
        r7_rows = [r for r in DAILY_ROWS if r['plat'] == pname and r['window'] == '观测-近7天']

        b_vals = [r['valid'] for r in b_rows]
        mu = sum(b_vals) / len(b_vals)
        var = sum((x - mu) ** 2 for x in b_vals) / (len(b_vals) - 1)
        sigma = math.sqrt(var)

        b_neg_rate = sum(r['neg'] for r in b_rows) / sum(b_vals)
        p7_mean = sum(r['valid'] for r in p7_rows) / 7.0
        r7_mean = sum(r['valid'] for r in r7_rows) / 7.0
        z_score = (r7_mean - mu) / sigma if sigma > 0 else 0.0
        wow = (r7_mean - p7_mean) / p7_mean if p7_mean > 0 else 0.0
        r7_neg_rate = sum(r['neg'] for r in r7_rows) / sum(r['valid'] for r in r7_rows)
        d_neg = r7_neg_rate - b_neg_rate

        trigger = (
            z_score >= 2.0
            or (wow >= 0.50 and r7_mean >= 10.0)
            or d_neg >= 0.08
        )
        reasons = []
        if z_score >= 2.0:
            reasons.append(f'Z={xround(z_score, 2)}≥2.0')
        if wow >= 0.50 and r7_mean >= 10.0:
            reasons.append(f'WoW={xround(wow*100, 1)}%≥50%')
        if d_neg >= 0.08:
            reasons.append(f'ΔNeg=+{xround(d_neg*100, 1)}pct≥8pct')

        res[pname] = dict(
            pid=p['pid'], lang=p['lang'], curr=p['curr'],
            base_mu=xround(mu, 2), base_sigma=xround(sigma, 2),
            base_neg_rate=xround(b_neg_rate, 4),
            p7_sum=sum(r['valid'] for r in p7_rows), p7_mean=xround(p7_mean, 2),
            r7_sum=sum(r['valid'] for r in r7_rows), r7_mean=xround(r7_mean, 2),
            obs14_raw=sum(r['raw_total'] for r in p7_rows + r7_rows),
            obs14_noise=sum(r['noise'] for r in p7_rows + r7_rows),
            obs14_valid=sum(r['valid'] for r in p7_rows + r7_rows),
            obs14_neg=sum(r['neg'] for r in p7_rows + r7_rows),
            obs14_risk_cap=sum(r['risk_cap'] for r in p7_rows + r7_rows),
            z_score=xround(z_score, 2),
            wow=xround(wow, 4),
            r7_neg_rate=xround(r7_neg_rate, 4),
            d_neg=xround(d_neg, 4),
            macro_trigger=trigger,
            trigger_desc=' / '.join(reasons) if reasons else '宏观正常',
        )
    return res


PLAT_STATS = calc_platform_metrics()


def utc_to_local(utc_str, utc_off):
    dt = datetime.datetime.strptime(utc_str, '%Y-%m-%d %H:%M')
    local = dt + datetime.timedelta(hours=utc_off)
    return local.strftime('%Y-%m-%d %H:%M')


def route_cluster(utc_str, region, final_tier):
    """严格实现 MON-08 跨时区值班预警路由规则。"""
    if final_tier == 'P3':
        return '系统归档→日报队列(HUB-HZ)', 'HUB-HZ 日报追踪', '24小时日报汇总'
    hr = int(utc_str[11:13])
    is_eu = region == '欧洲'
    if hr < 8:
        # UTC [00:00, 08:00): 杭州总控值班台接警初判
        primary = 'HUB-HZ 杭州总控值班台'
        handoff = 'HUB-EU 欧洲值班组(UTC 08:00接力)' if is_eu else 'HUB-NA 北美值班组(UTC 14:00复核)'
    elif hr < 14:
        # UTC [08:00, 14:00): 欧洲白班；美拉由杭州晚班先行接警
        if is_eu:
            primary = 'HUB-EU 欧洲值班组'
            handoff = 'HUB-HZ 杭州合规/品控中心'
        else:
            primary = 'HUB-HZ 杭州晚班值班台'
            handoff = 'HUB-NA 北美值班组(UTC 14:00接力)'
    elif hr < 22:
        # UTC [14:00, 22:00): 北美白班；欧洲夜间转由北美组兜底P0/P1
        if is_eu:
            primary = 'HUB-NA 北美值班组(跨区兜底)'
            handoff = 'HUB-EU 欧洲次晨值班组(UTC 08:00)'
        else:
            primary = 'HUB-NA 北美值班组'
            handoff = 'HUB-HZ 杭州总控(UTC 00:00接力)'
    else:
        # UTC [22:00, 24:00): 美西晚班负责美拉，杭州早班预备组负责欧洲
        if is_eu:
            primary = 'HUB-HZ 杭州早班预备组'
            handoff = 'HUB-EU 欧洲值班组(UTC 08:00接力)'
        else:
            primary = 'HUB-NA 北美美西晚班'
            handoff = 'HUB-HZ 杭州早班(UTC 00:00接力)'

    sla_map = {
        'P0': '1小时接警/4小时止血',
        'P1': '4小时接警/12小时闭环',
        'P2': '12小时接警/48小时跟进',
        'P3': '24小时日报汇总',
    }
    return primary, handoff, sla_map[final_tier]


def calc_clusters():
    out = {}
    for c in CLUSTERS:
        cid = c['cid']
        sigs = [r for r in SIGNALS_RAW if r[6] == cid and r[7].startswith('有效')]
        p7_cnt = sum(1 for r in sigs if r[1][:10] <= PREV7_END)
        r7_cnt = sum(1 for r in sigs if r[1][:10] >= REC7_START)
        growth = (r7_cnt - p7_cnt) / p7_cnt if p7_cnt > 0 else 0.0
        avg_sent = xround(sum(r[9] for r in sigs) / len(sigs), 3)
        tot_inter = sum(r[10] for r in sigs)
        plats = sorted(set(r[2] for r in sigs))
        n_plats = len(plats)
        comp_hits = sum(1 for r in sigs if r[8] == '是')
        store_rows = [s for s in STORE_FEEDBACK if s[7] == cid]
        n_stores = len(store_rows)
        store_ids = sorted(set(s[2] for s in store_rows))
        latest_utc = max(r[1] for r in sigs)
        latest_plat = max(sigs, key=lambda r: r[1])[2]
        p_info = PLAT_BY_NAME[c['trigger_plat']]
        plat_z = PLAT_STATS[c['trigger_plat']]['z_score']

        # S1 (25)
        if plat_z >= 2.50 or growth >= 1.00:
            s1 = 25
        elif plat_z >= 1.50 or growth >= 0.50:
            s1 = 16
        elif plat_z >= 0.80 or growth >= 0.20:
            s1 = 8
        else:
            s1 = 3

        # S2 (25)
        if avg_sent <= -0.75:
            s2 = 25
        elif avg_sent <= -0.55:
            s2 = 18
        elif avg_sent <= -0.35:
            s2 = 10
        else:
            s2 = 4

        # S3 (30)
        if c['theme'] == '合规与安全' and comp_hits > 0:
            s3 = 30
        elif c['theme'] == '头程物流与履约':
            s3 = 20
        elif c['theme'] == '商品质量':
            s3 = 15
        else:
            s3 = 6

        # S4 (20)
        cross_or_store = (n_plats >= 2 or n_stores >= 1)
        if cross_or_store and tot_inter >= 500:
            s4 = 20
        elif (cross_or_store and tot_inter < 500) or (not cross_or_store and tot_inter >= 1000):
            s4 = 14
        elif tot_inter >= 200:
            s4 = 8
        else:
            s4 = 3

        total = s1 + s2 + s3 + s4
        init_tier = 'P0' if total >= 80 else ('P1' if total >= 60 else ('P2' if total >= 40 else 'P3'))

        # MON-05 弱信号早期捕获 & MON-06 小基数降噪
        ws_rules = []
        if comp_hits >= 1 and (len(sigs) >= 3 or n_plats >= 2):
            ws_rules.append('WS-01合规前兆')
        if len(sigs) >= 3 and n_stores >= 2:
            ws_rules.append('WS-02跨端实物印证')
        lot_rows = [b for b in BATCH_LEDGER if b[8] == cid]
        lot_usd = sum(to_usd(b[5], b[4]) for b in lot_rows)
        if c['theme'] == '头程物流与履约' and len(sigs) >= 4 and lot_usd >= 15000.0:
            ws_rules.append('WS-03头程批量隐患')

        final_tier = init_tier
        rule_path = '分数分档直判'
        if ws_rules and init_tier in ('P2', 'P3'):
            final_tier = 'P1'
            rule_path = '+'.join(ws_rules) + '→提级P1'
        elif ws_rules:
            rule_path = '分数直判(兼触发' + '+'.join(ws_rules) + ')'

        # MON-06 小基数降噪守卫
        if len(sigs) < 5 and not ws_rules and comp_hits == 0 and n_stores == 0:
            if final_tier != 'P3':
                final_tier = 'P3'
                rule_path = 'MON-06小基数降噪(<5条无合规/门店印证)→锁定P3'

        # MON-07 风险敞口测算
        ep = EXP_MAP[cid]
        gmv7_usd = to_usd(ep['avg7_gmv_orig'], ep['curr'])
        disc_rate = {'P0': 0.25, 'P1': 0.12, 'P2': 0.05, 'P3': 0.00}[final_tier]
        sales_loss_usd = xround(gmv7_usd * 14 * disc_rate, 2)
        ret_cost_usd = xround(ep['est_units'] * ep['unit_ret_usd'], 2)
        comp_res_usd = (1200.00 if ep['curr'] == 'MXN' else 2500.00) if (final_tier in ('P0', 'P1') and ep['has_comp_res'] == '是') else 0.00
        total_exp_usd = xround(sales_loss_usd + ret_cost_usd + comp_res_usd, 2)
        total_exp_cny = xround(total_exp_usd * FX_USD_CNY, 2)

        # MON-08 跨时区路由
        primary_hub, handoff_hub, sla = route_cluster(latest_utc, p_info['region'], final_tier)
        lp_info = PLAT_BY_NAME[latest_plat]
        local_dt = utc_to_local(latest_utc, lp_info['utc_off'])

        out[cid] = dict(
            cid=cid, sku=c['sku'], sku_name=c['sku_name'], theme=c['theme'],
            trigger_plat=c['trigger_plat'], langs=c['langs'], curr=ep['curr'],
            valid_count=len(sigs), p7_count=p7_cnt, r7_count=r7_cnt,
            growth=xround(growth, 4), avg_sent=avg_sent, tot_inter=tot_inter,
            plats=plats, n_plats=n_plats, comp_hits=comp_hits,
            n_stores=n_stores, store_ids=store_ids, plat_z=plat_z,
            s1=s1, s2=s2, s3=s3, s4=s4, total=total,
            init_tier=init_tier, ws_rules=ws_rules, final_tier=final_tier, rule_path=rule_path,
            avg7_gmv_orig=ep['avg7_gmv_orig'], gmv7_usd=gmv7_usd, disc_rate=disc_rate,
            sales_loss_usd=sales_loss_usd, est_units=ep['est_units'],
            unit_ret_usd=ep['unit_ret_usd'], ret_cost_usd=ret_cost_usd,
            comp_res_usd=comp_res_usd, total_exp_usd=total_exp_usd, total_exp_cny=total_exp_cny,
            latest_utc=latest_utc, latest_plat=latest_plat,
            local_dt=f"{local_dt} {lp_info['tz_label']}",
            primary_hub=primary_hub, handoff_hub=handoff_hub, sla=sla,
            store_action=('+'.join(store_ids) + ' 门店联动自查') if n_stores > 0 else '无需门店联动',
        )
    return out


CLU_STATS = calc_clusters()
RANK_ORDER = sorted(CLUSTER_IDS, key=lambda k: (['P0', 'P1', 'P2', 'P3'].index(CLU_STATS[k]['final_tier']), -CLU_STATS[k]['total'], k))
RANK_MAP = {k: i + 1 for i, k in enumerate(RANK_ORDER)}


# ============================================================
# 6. 写表辅助工具（带样式与行列位置追踪）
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


class SheetWriter:
    def __init__(self, ws):
        self.ws = ws
        self.r = 0

    def title(self, text, ncol):
        self.r += 1
        c = self.ws.cell(row=self.r, column=1, value=text)
        c.font = TITLE_FONT
        self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=ncol)
        return self.r

    def subtitle(self, text, ncol=10):
        self.r += 1
        c = self.ws.cell(row=self.r, column=1, value=text)
        c.font = Font(bold=True, size=10, color='1F4E78')
        self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=ncol)
        return self.r

    def header(self, headers):
        self.r += 1
        for i, h in enumerate(headers, 1):
            c = self.ws.cell(row=self.r, column=i, value=h)
            c.font = HDR_FONT
            c.fill = HDR_FILL
            c.alignment = WRAP
        return self.r

    def row(self, vals, bold=False, fill_hex=None):
        self.r += 1
        fill = PatternFill('solid', fgColor=fill_hex) if fill_hex else None
        for i, v in enumerate(vals, 1):
            c = self.ws.cell(row=self.r, column=i, value=v)
            c.alignment = WRAP
            if bold:
                c.font = Font(bold=True)
            if fill:
                c.fill = fill
        return self.r

    def blank(self):
        self.r += 1
        return self.r


# ============================================================
# 7. 生成 5 个附件工作簿
# ============================================================
def generate_attachments():
    # ---------- 附件01：跨境多语种平台监测配置与日度声量流水 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    cfg_rows = [[p['pid'], p['name'], p['lang'], p['curr'], p['tz_label'],
                 p['region'], p['hub'], FX_TO_CNY[p['curr']],
                 PLAT_STATS[p['name']]['base_mu'], PLAT_STATS[p['name']]['base_sigma'],
                 f"{PLAT_STATS[p['name']]['base_neg_rate']*100:.1f}%", p['note']]
                for p in PLATFORMS]
    write_table(wb, '平台监测台账', f'棉朵BloomBaby 2026 Q3 8大跨境多语种平台监测配置（基准窗{BASELINE_START}~{BASELINE_END}）',
                ['平台ID', '平台名称', '主要语种', '结算/暴露币种', '本地主时区', '所属区域',
                 '主责值班中心', '对CNY锚定汇率', '基线日均声量μ', '基线标准差σ', '基线负面率', '平台监控说明'],
                cfg_rows, [10, 18, 10, 14, 16, 12, 12, 14, 14, 14, 12, 54])

    daily_rows = [[r['date'], r['window'], r['pid'], r['plat'], r['lang'],
                   r['raw_total'], r['noise'], r['valid'], r['neg'], r['risk_cap']]
                  for r in DAILY_ROWS]
    write_table(wb, '日度声量流水', f'8平台44天日度声量监控流水（{BASELINE_START}~{OBS_END}，共{len(daily_rows)}行）',
                ['日期', '窗口归属', '平台ID', '平台名称', '语种',
                 '抓取总声量', '噪声剔除数', '有效总声量', '负面有效声量', '风险词有效捕获数'],
                daily_rows, [12, 12, 10, 18, 10, 12, 12, 12, 14, 16])

    write_table(wb, '口径说明', '日度声量与基线口径说明',
                ['口径项', '定义与血缘'], [
                    ['基线窗口', f'{BASELINE_START}~{BASELINE_END}（30天），用于计算日均均值μ、样本标准差σ与基线负面率'],
                    ['观测窗口', f'{OBS_START}~{OBS_END}（14天），拆分为前7天（{OBS_START}~{PREV7_END}）与近7天（{REC7_START}~{OBS_END}）'],
                    ['有效总声量', '抓取总声量 - 噪声剔除数；含正面/中性/负面全部品牌有效声量'],
                    ['风险词有效捕获数', '命中三语风险词库或低分负面阈值被抽提进入附件02审计明细的记录数，14天分平台合计与附件02严格相等'],
                    ['货币锚点', 'USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41；UK站按集团USD统一结算口径记账'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件01_跨境多语种平台监测配置与日度基线.xlsx'))

    # ---------- 附件02：多语种舆情信号采集与噪声标注明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sig_rows = []
    for r in SIGNALS_RAW:
        p = PLAT_BY_NAME[r[2]]
        win_tag = '前7天' if r[1][:10] <= PREV7_END else '近7天'
        loc = f"{utc_to_local(r[1], p['utc_off'])} {p['tz_label']}"
        sig_rows.append([r[0], r[1], win_tag, loc, r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12]])
    write_table(wb, '多语种采集明细', f'2026 Q3收官14天（{OBS_START}~{OBS_END}）多语种风险信号原始采集清单（共{len(sig_rows)}条）',
                ['信号ID', '捕获UTC时间', '观测子窗', '本地时间(含时区)', '平台名称', '语种', '关联SKU',
                 '一级风险域', '归属信号簇', '清洗与去重状态', '强合规词命中', '情感极性分', '互动量', '多语种原文摘要', '中文译文摘要'],
                sig_rows, [10, 18, 10, 22, 18, 8, 10, 16, 12, 14, 12, 12, 10, 48, 48])

    noise_summary = {}
    for r in SIGNALS_RAW:
        if not r[7].startswith('有效'):
            noise_summary[r[7]] = noise_summary.get(r[7], 0) + 1
    ns_rows = [[k, v, '按MON-02剔除，不计入信号簇得分与宏观有效声量'] for k, v in noise_summary.items()]
    write_table(wb, '噪声清洗台账', '噪声过滤与去重分类统计（10条审计留痕样本）',
                ['噪声类型', '剔除条数', '处理原则'], ns_rows, [20, 12, 72])
    wb.save(os.path.join(ATT, '附件02_多语种舆情信号采集与噪声标注明细.xlsx'))

    # ---------- 附件03：合作门店联动反馈与头程物流质量底稿 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_table(wb, '北美合作店反馈', f'北美合作门店（LA-P01/NY-P01/SEA-P01）2026-09-17~09-30联动反馈（共{len(STORE_FEEDBACK)}条）',
                ['门店记录ID', '反馈日期', '门店编码', '门店名称', '本地时区', '关联SKU', '商品名称',
                 '关联信号簇', '门店实物排查/客诉摘要', '是否计入跨端印证'],
                [list(s) for s in STORE_FEEDBACK], [12, 12, 10, 16, 14, 10, 18, 12, 54, 16])

    lot_rows = [[b[0], b[1], b[2], b[3], b[4], b[5], to_usd(b[5], b[4]), b[6], b[7], b[8]] for b in BATCH_LEDGER]
    write_table(wb, '头程批次台账', '跨境头程在途/入仓异常与合规证书台账（USD折算按7.10/7.80/0.41）',
                ['批次号', 'SKU', '商品名称', '目的仓与通道', '原币币种', '批次货值原币',
                 '折算货值USD', '异常状态', '品控/合规核查备注', '关联信号簇'],
                lot_rows, [18, 10, 18, 26, 10, 14, 14, 16, 48, 12])

    exp_rows = [[e['cid'], CLU_MAP[e['cid']]['sku'], e['curr'], e['avg7_gmv_orig'],
                 FX_TO_CNY[e['curr']], to_usd(e['avg7_gmv_orig'], e['curr']),
                 e['est_units'], e['unit_ret_usd'], e['has_comp_res'], e['basis']]
                for e in EXPOSURE_PARAMS]
    write_table(wb, '渠道暴露GMV参数', '信号簇对应渠道SKU 7天日均GMV与逆向处理成本参数',
                ['信号簇ID', 'SKU', '结算币种', '7天日均GMV原币', '对CNY汇率', '折算日均GMV_USD',
                 '预估退货拦截件数', '单件处理成本USD', '是否含合规核检金', '敞口参数依据'],
                exp_rows, [10, 10, 10, 16, 12, 16, 16, 16, 16, 62])
    wb.save(os.path.join(ATT, '附件03_合作门店联动反馈与头程物流质量底稿.xlsx'))

    # ---------- 附件04：跨时区值班排班表与多语种关键词词库 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    shift_rows = [
        ['UTC [00:00, 08:00)', '北京时间 08:00-16:00', '全部区域(US/EU/MX)', 'HUB-HZ 杭州总控值班台',
         'EU/NA 同步抄送，UTC 08:00/14:00 接力', '杭州总部白班全员在岗，承担亚太白天全区总控首发'],
        ['UTC [08:00, 14:00)', '欧洲 10:00-16:00 CEST / 北京 16:00-22:00', '欧洲(DE/UK/Trustpilot)', 'HUB-EU 欧洲值班组',
         'HUB-HZ 杭州合规/品控中心', '欧洲工作时段，由德国/英国团队第一时间响应德语及UK投诉'],
        ['UTC [08:00, 14:00)', '美东 04:00-10:00 EDT / 北京 16:00-22:00', '北美与拉美(US/MX)', 'HUB-HZ 杭州晚班值班台',
         'HUB-NA 北美值班组(UTC 14:00接力)', '北美凌晨时段由杭州晚班先行接警拦截，14:00准时交接美东团队'],
        ['UTC [14:00, 22:00)', '美东 10:00-18:00 EDT / 美西 07:00-15:00 PDT', '北美与拉美(US/MX)', 'HUB-NA 北美值班组',
         'HUB-HZ 杭州总控(UTC 00:00接力)', '北美+墨西哥工作时段，直连LA-P01/NY-P01/SEA-P01合作店自查'],
        ['UTC [14:00, 22:00)', '欧洲 16:00-24:00 CEST / 美东 10:00-18:00', '欧洲(DE/UK/Trustpilot)', 'HUB-NA 北美值班组(跨区兜底)',
         'HUB-EU 欧洲次晨值班组(UTC 08:00)', '欧洲晚间P0/P1由北美值班组跨区兜底防漏警，P2入次晨队列'],
        ['UTC [22:00, 24:00)', '美西 15:00-17:00 PDT / 北京 次日06:00-08:00', '北美与拉美(US/MX)', 'HUB-NA 北美美西晚班',
         'HUB-HZ 杭州早班(UTC 00:00接力)', '美西/西海岸合作店LA-P01与SEA-P01仍在岗，负责晚班收口'],
        ['UTC [22:00, 24:00)', '欧洲 次日00:00-02:00 / 北京 次日06:00-08:00', '欧洲(DE/UK/Trustpilot)', 'HUB-HZ 杭州早班预备组',
         'HUB-EU 欧洲值班组(UTC 08:00接力)', '欧洲深夜P0/P1由杭州早班预备组接管，保证1h/4h SLA不超时'],
    ]
    write_table(wb, '跨时区值班排班表', '棉朵BloomBaby Follow-the-Sun 跨时区值班与交接矩阵',
                ['UTC触发时段', '主要本地/北京对照时间', '适用目标市场', '首发接警值班中心', '接力交接中心', '排班执行说明'],
                shift_rows, [20, 32, 24, 24, 28, 48])

    kw_rows = [
        ['EN', '合规与安全', 'CPSC / recall / pinch hazard / buckle jam / choking / ASTM', '是', '触发WS-01强合规词库'],
        ['DE', '合规与安全', 'LFGB / Produktsicherheitsgesetz / deutsche Bedienungsanleitung fehlt / Schadstoff', '是', '触发WS-01强合规词库'],
        ['ES', '合规与安全', 'NOM / retiro / peligro asfixia / broche trabado', '是', '触发WS-01强合规词库'],
        ['EN', '头程物流与履约', 'damp carton / water stain / ABE8 / customs hold / sea-freight delay', '否', '关联WS-02/WS-03物流链路'],
        ['ES', '头程物流与履约', 'aduana / Monterrey / MTY1 / envío demorado / caja aplastada / retraso', '否', '墨西哥站头程延误监控核心词'],
        ['EN', '商品质量', 'canopy rattle / loose bracket / creaky hinge / leaking pump', '否', '商品质量词库'],
        ['DE', '商品质量', 'Pumpspender ausgelaufen / Siegel locker / Schutzclip fehlt / Klappern', '否', '德语质量词库'],
        ['EN/DE/ES', '排除歧义词(噪声)', 'Bloom flower / roses / Blume Vase / algodón sudadera / FREE GIFT CARD spam', '否', '命中即标为剔除-词义歧义或Bot水军'],
    ]
    write_table(wb, '三语关键词词库', '英/德/西三语舆情风险关键词与噪声排除词库',
                ['语种', '所属分类', '关键词表达式', '是否强合规词', '词库使用说明'],
                kw_rows, [12, 18, 62, 14, 38])
    wb.save(os.path.join(ATT, '附件04_跨时区值班排班表与多语种关键词词库.xlsx'))

    # ---------- 附件05：舆情信号监控与预警路由规则手册 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['MON-01', '时间窗与汇率锚点',
         f'基线窗={BASELINE_START}~{BASELINE_END}(30天)；观测窗={OBS_START}~{OBS_END}(前7天{OBS_START}~{PREV7_END}/近7天{REC7_START}~{OBS_END})。主口径USD；固定汇率锚：USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41，原币折USD=ROUND(原币×本币对CNY汇率÷7.10,2)；UK站按集团USD统一结算口径记账。',
         '禁止自创第四币种汇率'],
        ['MON-02', '多语种清洗与去重',
         '原始抓取信号须剔除4类噪声（剔除-Bot水军/剔除-词义歧义/剔除-同源重复/剔除-内部测试）后方计入有效信号；同一信号簇内的有效-首报与有效-跟帖均计入有效条数与情感均值。',
         '噪声不计入分数与敞口'],
        ['MON-03', '平台宏观突变检测',
         '基于基线30天有效声量计算μ=AVERAGE、σ=STDEV(样本n-1)；比较近7天日均x̄_7d与前7天x̄_prev7d得Z=(x̄_7d-μ)/σ与WoW=(x̄_7d-x̄_prev7d)/x̄_prev7d；同时计算ΔNeg=近7天负面率-基线负面率。满足Z≥2.00或(WoW≥50%且x̄_7d≥10)或ΔNeg≥+8.0pct即判定宏观异常。',
         '宏观正常平台仍须扫弱信号'],
        ['MON-04', '信号簇四维评分',
         '满分100=S1声量突变与增速(25)+S2负面浓度与情绪烈度(25)+S3风险主题与合规敏感度(30)+S4跨端印证与扩散势能(20)。S1取主平台Z与簇环比高档(Z≥2.5或环比≥100%→25；[1.5,2.5)或[50%,100%)→16；[0.8,1.5)或[20%,50%)→8；其余→3)。',
         '分档取值见Sheet2'],
        ['MON-05', '弱信号早期捕获',
         '即使初判P2/P3或宏观Z<2.0，命中以下任一条件强制提级最低至P1橙警：WS-01合规前兆(强合规词命中≥1且有效≥3条或跨≥2平台)；WS-02跨端实物印证(线上≥3条且合作店LA-P01/NY-P01/SEA-P01实物印证≥2起)；WS-03头程批量隐患(头程异常线上≥4条且批次货值≥$15,000 USD)。',
         '核心早期防漏警机制'],
        ['MON-06', '等级分档与小基数降噪',
         '综合分≥80→P0红警；[60,80)→P1橙警；[40,60)→P2黄警；<40→P3蓝观察。反误报守卫：簇有效信号<5条且未命中任何WS弱信号规则、无强合规词、无门店印证时，禁止因小基数高环比升至P0/P1/P2，强制锁定P3蓝观察。',
         '防止1条变2条虚高告警'],
        ['MON-07', '风险敞口测算口径',
         '总风险敞口(USD)=销售损失敞口(ROUND(日均GMV_USD×14×折损率,2))+逆向拦截成本(ROUND(拦截件数×单件处理USD,2))+合规核检处置金(P0/P1且含合规风险时US/EU计$2,500、MX计$1,200，否则0)。折损率：P0=25%/P1=12%/P2=5%/P3=0%。折CNY=ROUND(USD×7.10,2)。',
         'USD为主口径'],
        ['MON-08', '跨时区值班预警路由',
         'P3直接归入日报队列；P0/P1/P2按簇内最新高危信号UTC小时区间×目标市场判定首发接警中心与接力交接中心：UTC[00,08)归HUB-HZ；UTC[08,14)欧洲归HUB-EU/美拉归HUB-HZ晚班；UTC[14,22)美拉归HUB-NA/欧洲兜底归HUB-NA；UTC[22,24)美拉归HUB-NA美西晚班/欧洲归HUB-HZ早班预备组。SLA：P0 1h/4h；P1 4h/12h；P2 12h/48h；P3 24h日报。',
         'Follow-the-Sun零空档'],
        ['MON-09', '审计留痕与边界声明',
         '台账必须完整保留平台宏观Z-Score、簇四维得分、WS弱信号或MON-06降噪路径、多币种折算列、UTC/本地时间戳及门店联动状态；本题限定2026 Q3欧美拉美英德西三语跨境监控，不含国内618或单一事件定级口径。',
         '不可省略明细链条'],
    ]
    write_table(wb, '监控与路由规则总表', '跨境多语种舆情信号监控与路由规则手册 MON-01~09',
                ['规则编号', '规则名称', '规则正文', '执行要点'], rules, [12, 22, 102, 26])

    write_table(wb, '四维分档取值表', '信号簇四维评分分档取值速查（MON-04）',
                ['维度', '分档条件', '得分', '说明'], [
                    ['S1声量突变与增速(25)', '主平台Z≥2.50 或 簇环比≥+100%', 25, '取平台宏观Z与簇环比高档'],
                    ['S1声量突变与增速(25)', '主平台Z∈[1.50,2.50) 或 簇环比∈[+50%,+100%)', 16, '—'],
                    ['S1声量突变与增速(25)', '主平台Z∈[0.80,1.50) 或 簇环比∈[+20%,+50%)', 8, '—'],
                    ['S1声量突变与增速(25)', '主平台Z<0.80 且 簇环比<+20%', 3, '—'],
                    ['S2负面浓度与情绪(25)', '簇有效信号平均情感分 ≤ -0.75', 25, '极度负面'],
                    ['S2负面浓度与情绪(25)', '平均情感分 ∈ (-0.75, -0.55]', 18, '明显负面'],
                    ['S2负面浓度与情绪(25)', '平均情感分 ∈ (-0.55, -0.35]', 10, '中度负面'],
                    ['S2负面浓度与情绪(25)', '平均情感分 > -0.35', 4, '轻微吐槽'],
                    ['S3风险主题敏感度(30)', '合规与安全（且含强合规词命中）', 30, 'CPSC/LFGB/NOM/安全伤害'],
                    ['S3风险主题敏感度(30)', '头程物流与履约', 20, '清关滞留/海运受潮/大批延误'],
                    ['S3风险主题敏感度(30)', '商品质量', 15, '异响/松动/渗液瑕疵'],
                    ['S3风险主题敏感度(30)', '服务价格', 6, '促销券/运费/退换响应'],
                    ['S4跨端与扩散势能(20)', '(跨平台≥2 或 合作店印证≥1) 且 总互动≥500', 20, '多点共振高扩散'],
                    ['S4跨端与扩散势能(20)', '(跨平台≥2 或 合作店印证≥1) 且 互动<500；或单平台互动≥1000', 14, '跨端或单端爆款'],
                    ['S4跨端与扩散势能(20)', '单平台且无门店印证 且 总互动∈[200,1000)', 8, '—'],
                    ['S4跨端与扩散势能(20)', '单平台且无门店印证 且 总互动<200', 3, '低扩散'],
                ], [24, 52, 8, 36])

    write_table(wb, '预警等级与SLA矩阵', '预警等级分档与跨时区SLA响应矩阵（MON-06/07/08）',
                ['预警等级', '综合分区间', '14天销售折损率', 'SLA时限', '处理闭环动作'], [
                    ['P0', '≥80', '25%', '1小时接警/4小时止血', '总控+区域负责人直管，停投/拦截发货/门店封样'],
                    ['P1', '[60,80) 或命中WS硬规则', '12%', '4小时接警/12小时闭环', '区域值班组+品控/头程专项核查并出整改单'],
                    ['P2', '[40,60)', '5%', '12小时接警/48小时跟进', '区域值班常规改进、优化话术与包装SOP'],
                    ['P3', '<40 或命中MON-06降噪', '0%', '24小时日报汇总', '自动归入日报趋势观察，不派发高优告警'],
                ], [12, 26, 16, 24, 54])
    wb.save(os.path.join(ATT, '附件05_舆情信号监控与预警路由规则手册.xlsx'))


# ============================================================
# 8. 生成 交付物多Sheet工作簿（含真实 Excel 公式，无外部死链）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws1 = wb.create_sheet('监控总览与预警摘要')
    ws2 = wb.create_sheet('平台声量基线与异常检测')
    ws3 = wb.create_sheet('信号簇评分与弱信号捕获')
    ws4 = wb.create_sheet('风险敞口与多币种测算')
    ws5 = wb.create_sheet('跨时区值班预警路由表')
    ws6 = wb.create_sheet('口径说明与关键判例')

    S1_N = '监控总览与预警摘要'
    S2_N = '平台声量基线与异常检测'
    S3_N = '信号簇评分与弱信号捕获'
    S4_N = '风险敞口与多币种测算'
    S5_N = '跨时区值班预警路由表'

    # --------------------------------------------------------
    # Sheet 2 先建（提供 352行日度底稿 + 30×8基线矩阵 + 8平台宏观检测表）
    # --------------------------------------------------------
    sw2 = SheetWriter(ws2)
    sw2.title(f'表2A：8大跨境多语种平台宏观声量基线（30天 {BASELINE_START}~{BASELINE_END}）与突变检测（近7天 {REC7_START}~{OBS_END}）', 15)
    h2a = [
        '平台ID', '平台名称', '语种', '币种',
        '基线日均μ', '基线标准差σ', '基线负面率',
        '前7天日均', '近7天日均', '近14天风险词捕获',
        '突变Z-Score', '环比WoW%', '近7天负面率', '负面率偏离ΔNeg', '宏观异常判定',
    ]
    r2a_hdr = sw2.header(h2a)
    r2a_start = sw2.r + 1
    for _ in PLATFORMS:
        sw2.row([None] * len(h2a))
    r2a_end = sw2.r

    sw2.blank()
    sw2.subtitle(f'表2B：基线30天有效声量横向矩阵（{BASELINE_START}~{BASELINE_END}，由表2C SUMIFS动态聚合供STDEV使用）', 10)
    r2b_hdr = sw2.header(['基线日期'] + [p['name'] for p in PLATFORMS])
    r2b_start = sw2.r + 1
    for _ in BASE_DATES:
        sw2.row([None] * 9)
    r2b_end = sw2.r

    sw2.blank()
    sw2.subtitle(f'表2C：8平台44天日度监测原始底稿（{BASELINE_START}~{OBS_END}，共{len(DAILY_ROWS)}行，与附件01一致）', 10)
    r2c_hdr = sw2.header(['日期', '窗口归属', '平台ID', '平台名称', '语种', '抓取总声量', '噪声剔除数', '有效总声量', '负面有效声量', '风险词有效捕获数'])
    r2c_start = sw2.r + 1
    for dr in DAILY_ROWS:
        sw2.row([dr['date'], dr['window'], dr['pid'], dr['plat'], dr['lang'],
                 dr['raw_total'], dr['noise'], dr['valid'], dr['neg'], dr['risk_cap']])
    r2c_end = sw2.r

    # 回填表2B公式（SUMIFS引用表2C）
    for idx_d, d_str in enumerate(BASE_DATES):
        rr = r2b_start + idx_d
        ws2.cell(row=rr, column=1, value=d_str)
        for idx_p in range(len(PLATFORMS)):
            col_l = get_column_letter(idx_p + 2)
            col_hdr = f'{col_l}${r2b_hdr}'
            ws2.cell(row=rr, column=idx_p + 2,
                     value=f'=SUMIFS($H${r2c_start}:$H${r2c_end},$A${r2c_start}:$A${r2c_end},$A{rr},$D${r2c_start}:$D${r2c_end},{col_hdr})')

    # 回填表2A公式（AVERAGE/STDEV引用表2B，SUMIFS引用表2C）
    for idx_p, p in enumerate(PLATFORMS):
        rr = r2a_start + idx_p
        b_col = get_column_letter(idx_p + 2)
        ws2.cell(row=rr, column=1, value=p['pid'])
        ws2.cell(row=rr, column=2, value=p['name'])
        ws2.cell(row=rr, column=3, value=p['lang'])
        ws2.cell(row=rr, column=4, value=p['curr'])
        # 基线均值、标准差、基线负面率（保留全精度参与Z-Score与WoW计算，显示2位小数）
        ws2.cell(row=rr, column=5, value=f'=AVERAGE({b_col}${r2b_start}:{b_col}${r2b_end})').number_format = '0.00'
        ws2.cell(row=rr, column=6, value=f'=STDEV({b_col}${r2b_start}:{b_col}${r2b_end})').number_format = '0.00'
        ws2.cell(row=rr, column=7, value=f'=SUMIFS($I${r2c_start}:$I${r2c_end},$D${r2c_start}:$D${r2c_end},B{rr},$B${r2c_start}:$B${r2c_end},"基线期")/SUMIFS($H${r2c_start}:$H${r2c_end},$D${r2c_start}:$D${r2c_end},B{rr},$B${r2c_start}:$B${r2c_end},"基线期")').number_format = '0.0%'
        # 前7天、近7天、14天风险词捕获
        ws2.cell(row=rr, column=8, value=f'=SUMIFS($H${r2c_start}:$H${r2c_end},$D${r2c_start}:$D${r2c_end},B{rr},$B${r2c_start}:$B${r2c_end},"观测-前7天")/7').number_format = '0.00'
        ws2.cell(row=rr, column=9, value=f'=SUMIFS($H${r2c_start}:$H${r2c_end},$D${r2c_start}:$D${r2c_end},B{rr},$B${r2c_start}:$B${r2c_end},"观测-近7天")/7').number_format = '0.00'
        ws2.cell(row=rr, column=10, value=f'=SUMIFS($J${r2c_start}:$J${r2c_end},$D${r2c_start}:$D${r2c_end},B{rr},$B${r2c_start}:$B${r2c_end},"观测*")')
        # Z-Score, WoW, 近7天负面率, ΔNeg, 触发判定
        ws2.cell(row=rr, column=11, value=f'=ROUND((I{rr}-E{rr})/F{rr},2)').number_format = '0.00'
        ws2.cell(row=rr, column=12, value=f'=(I{rr}-H{rr})/H{rr}').number_format = '+0.0%;-0.0%;0.0%'
        ws2.cell(row=rr, column=13, value=f'=SUMIFS($I${r2c_start}:$I${r2c_end},$D${r2c_start}:$D${r2c_end},B{rr},$B${r2c_start}:$B${r2c_end},"观测-近7天")/SUMIFS($H${r2c_start}:$H${r2c_end},$D${r2c_start}:$D${r2c_end},B{rr},$B${r2c_start}:$B${r2c_end},"观测-近7天")').number_format = '0.0%'
        ws2.cell(row=rr, column=14, value=f'=M{rr}-G{rr}').number_format = '+0.0%;-0.0%;0.0%'
        ws2.cell(row=rr, column=15, value=f'=IF(OR(K{rr}>=2,AND(L{rr}>=0.5,I{rr}>=10),N{rr}>=0.08),"触发异常","宏观正常")')

    autowidth(ws2, [12, 18, 10, 10, 12, 12, 12, 12, 12, 16, 12, 12, 14, 14, 14])
    ws2.freeze_panes = 'C3'

    # --------------------------------------------------------
    # Sheet 3：信号簇评分与弱信号捕获（表3A汇总 + 表3B 68条明细 + 表3C 门店 + 表3D 批次）
    # --------------------------------------------------------
    sw3 = SheetWriter(ws3)
    sw3.title('表3A：8大信号簇四维评分（MON-04）、弱信号早期捕获（MON-05）与小基数降噪（MON-06）', 20)
    h3a = [
        '簇ID', 'SKU', '商品名称', '主触发平台', '风险主题',
        '有效信号数', '前7天数', '近7天数', '簇环比%', '平均情感分',
        '总互动量', '强合规词数', '跨平台数', '合作店印证数', '主平台Z-Score',
        'S1突变(25)', 'S2情感(25)', 'S3主题(30)', 'S4扩散(20)', '综合总分',
        '初判等级', 'WS/降噪规则命中', '最终预警等级',
    ]
    sw3.header(h3a)
    r3a_start = sw3.r + 1
    for _ in CLUSTERS:
        sw3.row([None] * len(h3a))
    r3a_end = sw3.r

    sw3.blank()
    sw3.subtitle(f'表3B：多语种原始采集与去重审计明细（{OBS_START}~{OBS_END}，共{len(SIGNALS_RAW)}条=58有效+10噪声，与附件02一致）', 15)
    h3b = ['信号ID', '捕获UTC时间', '观测子窗', '本地时间', '平台名称', '语种', '关联SKU', '一级风险域',
           '归属信号簇', '清洗与去重状态', '强合规词命中', '情感极性分', '互动量', '原文摘要', '中文译文']
    sw3.header(h3b)
    r3b_start = sw3.r + 1
    for r in SIGNALS_RAW:
        p = PLAT_BY_NAME[r[2]]
        win_tag = '前7天' if r[1][:10] <= PREV7_END else '近7天'
        loc = f"{utc_to_local(r[1], p['utc_off'])} {p['tz_label']}"
        sw3.row([r[0], r[1], win_tag, loc, r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12]])
    r3b_end = sw3.r

    sw3.blank()
    sw3.subtitle('表3C：北美合作门店（LA-P01/NY-P01/SEA-P01）联动反馈明细（与附件03一致）', 10)
    sw3.header(['门店记录ID', '反馈日期', '门店编码', '门店名称', '本地时区', '关联SKU', '商品名称', '归属信号簇', '反馈摘要', '计入印证'])
    r3c_start = sw3.r + 1
    for s in STORE_FEEDBACK:
        sw3.row(list(s))
    r3c_end = sw3.r

    sw3.blank()
    sw3.subtitle('表3D：头程批次货值折算明细（USD=原币×汇率/7.10，供WS-03校验）', 8)
    sw3.header(['批次号', 'SKU', '原币币种', '批次货值原币', '对CNY汇率', '折算货值USD', '异常状态', '归属信号簇'])
    r3d_start = sw3.r + 1
    for idx_b, b in enumerate(BATCH_LEDGER):
        rr_d = sw3.r + 1
        sw3.row([b[0], b[1], b[4], b[5], FX_TO_CNY[b[4]], f'=ROUND(D{rr_d}*E{rr_d}/{FX_USD_CNY},2)', b[6], b[8]])
    r3d_end = sw3.r

    # 回填表3A公式（完全动态引用表3B、表3C、表3D、表2A）
    for idx_c, c in enumerate(CLUSTERS):
        rr = r3a_start + idx_c
        n_plats_val = CLU_STATS[c['cid']]['n_plats']  # 唯一平台计数列辅助用COUNTIFS聚合平台旗标
        # 用表3B跨8个固定平台COUNTIFS计算唯一跨平台数（纯Excel公式！）
        plat_exist_terms = '+'.join(
            f'IF(COUNTIFS($I${r3b_start}:$I${r3b_end},A{rr},$J${r3b_start}:$J${r3b_end},"有效*",$E${r3b_start}:$E${r3b_end},"{pm["name"]}")>0,1,0)'
            for pm in PLATFORMS
        )
        ws3.cell(row=rr, column=1, value=c['cid'])
        ws3.cell(row=rr, column=2, value=c['sku'])
        ws3.cell(row=rr, column=3, value=c['sku_name'])
        ws3.cell(row=rr, column=4, value=c['trigger_plat'])
        ws3.cell(row=rr, column=5, value=c['theme'])
        ws3.cell(row=rr, column=6, value=f'=COUNTIFS($I${r3b_start}:$I${r3b_end},A{rr},$J${r3b_start}:$J${r3b_end},"有效*")')
        ws3.cell(row=rr, column=7, value=f'=COUNTIFS($I${r3b_start}:$I${r3b_end},A{rr},$J${r3b_start}:$J${r3b_end},"有效*",$C${r3b_start}:$C${r3b_end},"前7天")')
        ws3.cell(row=rr, column=8, value=f'=COUNTIFS($I${r3b_start}:$I${r3b_end},A{rr},$J${r3b_start}:$J${r3b_end},"有效*",$C${r3b_start}:$C${r3b_end},"近7天")')
        ws3.cell(row=rr, column=9, value=f'=IF(G{rr}=0,0,(H{rr}-G{rr})/G{rr})').number_format = '+0.0%;-0.0%;0.0%'
        ws3.cell(row=rr, column=10, value=f'=ROUND(AVERAGEIFS($L${r3b_start}:$L${r3b_end},$I${r3b_start}:$I${r3b_end},A{rr},$J${r3b_start}:$J${r3b_end},"有效*"),3)').number_format = '0.000'
        ws3.cell(row=rr, column=11, value=f'=SUMIFS($M${r3b_start}:$M${r3b_end},$I${r3b_start}:$I${r3b_end},A{rr},$J${r3b_start}:$J${r3b_end},"有效*")')
        ws3.cell(row=rr, column=12, value=f'=COUNTIFS($I${r3b_start}:$I${r3b_end},A{rr},$J${r3b_start}:$J${r3b_end},"有效*",$K${r3b_start}:$K${r3b_end},"是")')
        ws3.cell(row=rr, column=13, value=f'={plat_exist_terms}')
        ws3.cell(row=rr, column=14, value=f'=COUNTIFS($H${r3c_start}:$H${r3c_end},A{rr},$J${r3c_start}:$J${r3c_end},"是")')
        ws3.cell(row=rr, column=15, value=f'=SUMIFS({S2_N}!$K${r2a_start}:$K${r2a_end},{S2_N}!$B${r2a_start}:$B${r2a_end},D{rr})').number_format = '0.00'
        # S1..S4 & 总分
        ws3.cell(row=rr, column=16, value=f'=IF(OR(O{rr}>=2.5,I{rr}>=1),25,IF(OR(O{rr}>=1.5,I{rr}>=0.5),16,IF(OR(O{rr}>=0.8,I{rr}>=0.2),8,3)))')
        ws3.cell(row=rr, column=17, value=f'=IF(J{rr}<=-0.75,25,IF(J{rr}<=-0.55,18,IF(J{rr}<=-0.35,10,4)))')
        ws3.cell(row=rr, column=18, value=f'=IF(AND(E{rr}="合规与安全",L{rr}>0),30,IF(E{rr}="头程物流与履约",20,IF(E{rr}="商品质量",15,6)))')
        ws3.cell(row=rr, column=19, value=f'=IF(AND(OR(M{rr}>=2,N{rr}>=1),K{rr}>=500),20,IF(OR(M{rr}>=2,N{rr}>=1,K{rr}>=1000),14,IF(K{rr}>=200,8,3)))')
        ws3.cell(row=rr, column=20, value=f'=P{rr}+Q{rr}+R{rr}+S{rr}')
        ws3.cell(row=rr, column=21, value=f'=IF(T{rr}>=80,"P0",IF(T{rr}>=60,"P1",IF(T{rr}>=40,"P2","P3")))')
        # WS-01/02/03 & MON-06 硬规则判定公式
        f_ws01 = f'AND(L{rr}>=1,OR(F{rr}>=3,M{rr}>=2))'
        f_ws02 = f'AND(F{rr}>=3,N{rr}>=2)'
        f_ws03 = f'AND(E{rr}="头程物流与履约",F{rr}>=4,SUMIFS($F${r3d_start}:$F${r3d_end},$H${r3d_start}:$H${r3d_end},A{rr})>=15000)'
        f_ws_any = f'OR({f_ws01},{f_ws02},{f_ws03})'
        f_mon06 = f'AND(F{rr}<5,NOT({f_ws_any}),L{rr}=0,N{rr}=0)'
        ws3.cell(row=rr, column=22, value=(
            f'=IF({f_mon06},"MON-06小基数降噪(<5条)",'
            f'IF({f_ws_any},'
            f'IF({f_ws01},"WS-01合规前兆","")&IF(AND({f_ws01},{f_ws02}),"+","")&IF({f_ws02},"WS-02跨端印证","")&IF(AND(OR({f_ws01},{f_ws02}),{f_ws03}),"+","")&IF({f_ws03},"WS-03头程隐患",""),'
            f'"分数直判"))'
        ))
        ws3.cell(row=rr, column=23, value=f'=IF({f_mon06},"P3",IF(AND({f_ws_any},OR(U{rr}="P2",U{rr}="P3")),"P1",U{rr}))')

    autowidth(ws3, [10, 10, 18, 18, 16, 12, 10, 10, 10, 12, 10, 12, 10, 14, 14, 11, 11, 11, 11, 11, 10, 26, 14])
    ws3.freeze_panes = 'C3'

    # --------------------------------------------------------
    # Sheet 4：风险敞口与多币种测算（USD主口径 + 7.10/7.80/0.41）
    # --------------------------------------------------------
    sw4 = SheetWriter(ws4)
    sw4.title('表4A：8大信号簇14天潜在财务风险敞口测算（USD主口径 + USD/CNY=7.10 · EUR/CNY=7.80 · MXN/CNY=0.41）', 15)
    h4a = [
        '簇ID', 'SKU', '最终等级', '结算币种', '7天日均GMV原币', '对CNY汇率',
        '折算日均GMV_USD', '14天折损率', '销售损失敞口USD',
        '预估拦截件数', '单件处理USD', '逆向拦截成本USD',
        '合规核检金Flag', '合规核检金USD', '总风险敞口USD', '折合CNY金额',
    ]
    sw4.header(h4a)
    r4a_start = sw4.r + 1
    for idx_c, c in enumerate(CLUSTERS):
        cid = c['cid']
        ep = EXP_MAP[cid]
        rr = sw4.r + 1
        r3 = r3a_start + idx_c
        sw4.row([
            cid, c['sku'], f'={S3_N}!W{r3}', ep['curr'], ep['avg7_gmv_orig'], FX_TO_CNY[ep['curr']],
            f'=ROUND(E{rr}*F{rr}/{FX_USD_CNY},2)',
            f'=IF(C{rr}="P0",0.25,IF(C{rr}="P1",0.12,IF(C{rr}="P2",0.05,0)))',
            f'=ROUND(G{rr}*14*H{rr},2)',
            ep['est_units'], ep['unit_ret_usd'], f'=ROUND(J{rr}*K{rr},2)',
            ep['has_comp_res'],
            f'=IF(AND(OR(C{rr}="P0",C{rr}="P1"),M{rr}="是"),IF(D{rr}="MXN",1200,2500),0)',
            f'=ROUND(I{rr}+L{rr}+N{rr},2)',
            f'=ROUND(O{rr}*{FX_USD_CNY},2)',
        ])
        ws4.cell(row=rr, column=5).number_format = '#,##0.00'
        ws4.cell(row=rr, column=8).number_format = '0%'
        for ci in (7, 9, 12, 14, 15, 16):
            ws4.cell(row=rr, column=ci).number_format = '#,##0.00'
    r4a_end = sw4.r
    r4a_tot = sw4.row([
        '合计', '8簇', '-', 'USD主口径', '-', '-',
        f'=SUM(G{r4a_start}:G{r4a_end})', '-', f'=SUM(I{r4a_start}:I{r4a_end})',
        f'=SUM(J{r4a_start}:J{r4a_end})', '-', f'=SUM(L{r4a_start}:L{r4a_end})',
        '-', f'=SUM(N{r4a_start}:N{r4a_end})', f'=SUM(O{r4a_start}:O{r4a_end})', f'=SUM(P{r4a_start}:P{r4a_end})',
    ], bold=True, fill_hex='F2F4F8')
    for ci in (7, 9, 12, 14, 15, 16):
        ws4.cell(row=r4a_tot, column=ci).number_format = '#,##0.00'

    r4a_p01 = sw4.row([
        'P0+P1核心敞口', '-', 'P0+P1', '占比%', '-', '-', '-', '-',
        f'=SUMIFS(I{r4a_start}:I{r4a_end},C{r4a_start}:C{r4a_end},"P0")+SUMIFS(I{r4a_start}:I{r4a_end},C{r4a_start}:C{r4a_end},"P1")',
        '-', '-',
        f'=SUMIFS(L{r4a_start}:L{r4a_end},C{r4a_start}:C{r4a_end},"P0")+SUMIFS(L{r4a_start}:L{r4a_end},C{r4a_start}:C{r4a_end},"P1")',
        '-',
        f'=SUMIFS(N{r4a_start}:N{r4a_end},C{r4a_start}:C{r4a_end},"P0")+SUMIFS(N{r4a_start}:N{r4a_end},C{r4a_start}:C{r4a_end},"P1")',
        f'=SUMIFS(O{r4a_start}:O{r4a_end},C{r4a_start}:C{r4a_end},"P0")+SUMIFS(O{r4a_start}:O{r4a_end},C{r4a_start}:C{r4a_end},"P1")',
        f'=O{r4a_tot+1}/O{r4a_tot}',
    ], bold=True, fill_hex='FFF2CC')
    for ci in (9, 12, 14, 15):
        ws4.cell(row=r4a_p01, column=ci).number_format = '#,##0.00'
    ws4.cell(row=r4a_p01, column=16).number_format = '0.0%'

    sw4.blank()
    sw4.subtitle('表4B：多语种噪声剔除审计汇总（自动引用表3B COUNTIF）', 5)
    sw4.header(['清洗状态分类', '记录条数', '占68条原始样本%', '处理说明'])
    noise_types = ['剔除-Bot水军', '剔除-词义歧义', '剔除-同源重复', '剔除-内部测试']
    r4b_start = sw4.r + 1
    for nt in noise_types:
        rr_n = sw4.r + 1
        sw4.row([nt, f'=COUNTIF({S3_N}!$J${r3b_start}:$J${r3b_end},A{rr_n})',
                 f'=B{rr_n}/COUNTA({S3_N}!$A${r3b_start}:$A${r3b_end})',
                 '依据MON-02从有效信号池剔除，防止污染Z-Score与S1~S4'])
        ws4.cell(row=rr_n, column=3).number_format = '0.0%'
    r4b_end = sw4.r
    r4b_tot = sw4.row(['噪声剔除合计', f'=SUM(B{r4b_start}:B{r4b_end})', f'=SUM(C{r4b_start}:C{r4b_end})', '其余58条有效信号归入CLU-01~CLU-08'], bold=True, fill_hex='F2F4F8')
    ws4.cell(row=r4b_tot, column=3).number_format = '0.0%'

    autowidth(ws4, [14, 10, 10, 10, 16, 12, 16, 12, 16, 14, 12, 16, 14, 14, 16, 16])
    ws4.freeze_panes = 'C3'

    # --------------------------------------------------------
    # Sheet 5：跨时区值班预警路由表（按优先队列排序）
    # --------------------------------------------------------
    sw5 = SheetWriter(ws5)
    sw5.title('跨时区值班预警路由与Follow-the-Sun交接队列（依据MON-08）', 13)
    h5 = [
        '优先排序', '簇ID', 'SKU', '最终预警等级', '综合得分', '主归属区域',
        '最新高危UTC时间', 'UTC小时', '本地时间(含时区)',
        '首发接警值班中心', '接力交接中心', 'SLA响应时限', '北美合作店自查联动指令',
    ]
    sw5.header(h5)
    for k in RANK_ORDER:
        cs = CLU_STATS[k]
        idx_c = CLUSTER_IDS.index(k)
        r3 = r3a_start + idx_c
        p_info = PLAT_BY_NAME[cs['trigger_plat']]
        rr = sw5.r + 1
        # 纯 Excel 公式判断 UTC 小时路由！
        f_hr = f'=VALUE(MID(G{rr},12,2))'
        f_primary = (
            f'=IF(D{rr}="P3","系统归档→日报队列(HUB-HZ)",'
            f'IF(H{rr}<8,"HUB-HZ 杭州总控值班台",'
            f'IF(H{rr}<14,IF(F{rr}="欧洲","HUB-EU 欧洲值班组","HUB-HZ 杭州晚班值班台"),'
            f'IF(H{rr}<22,IF(F{rr}="欧洲","HUB-NA 北美值班组(跨区兜底)","HUB-NA 北美值班组"),'
            f'IF(F{rr}="欧洲","HUB-HZ 杭州早班预备组","HUB-NA 北美美西晚班")))))'
        )
        f_handoff = (
            f'=IF(D{rr}="P3","HUB-HZ 日报追踪",'
            f'IF(H{rr}<8,IF(F{rr}="欧洲","HUB-EU 欧洲值班组(UTC 08:00接力)","HUB-NA 北美值班组(UTC 14:00复核)"),'
            f'IF(H{rr}<14,IF(F{rr}="欧洲","HUB-HZ 杭州合规/品控中心","HUB-NA 北美值班组(UTC 14:00接力)"),'
            f'IF(H{rr}<22,IF(F{rr}="欧洲","HUB-EU 欧洲次晨值班组(UTC 08:00)","HUB-HZ 杭州总控(UTC 00:00接力)"),'
            f'IF(F{rr}="欧洲","HUB-EU 欧洲值班组(UTC 08:00接力)","HUB-HZ 杭州早班(UTC 00:00接力)")))))'
        )
        f_sla = f'=IF(D{rr}="P0","1小时接警/4小时止血",IF(D{rr}="P1","4小时接警/12小时闭环",IF(D{rr}="P2","12小时接警/48小时跟进","24小时日报汇总")))'
        sw5.row([
            RANK_MAP[k], k, cs['sku'], f'={S3_N}!W{r3}', f'={S3_N}!T{r3}', p_info['region'],
            cs['latest_utc'], f_hr, cs['local_dt'],
            f_primary, f_handoff, f_sla, cs['store_action'],
        ])
    autowidth(ws5, [10, 10, 10, 12, 10, 12, 18, 10, 24, 28, 30, 22, 28])
    ws5.freeze_panes = 'C3'

    # --------------------------------------------------------
    # Sheet 1：监控总览与预警摘要（最后填充，交叉引用 Sheet 2/3/4/5）
    # --------------------------------------------------------
    sw1 = SheetWriter(ws1)
    sw1.title(f'棉朵BloomBaby 2026 Q3 跨境多语种品牌舆情信号监控与预警路由总览（审计截至 {SNAPSHOT_DATE}）', 14)
    sw1.subtitle('一、全局监测指标与分级分布（动态公式汇总）', 14)
    sw1.header(['监测维度', '指标名称', '实算数值', '单位/口径', '说明与勾稽来源'])
    kpi_rows = [
        ['平台宏观(14天)', '8平台14天抓取总声量', f'=SUMIFS({S2_N}!$F${r2c_start}:$F${r2c_end},{S2_N}!$B${r2c_start}:$B${r2c_end},"观测*")', '条', '引用Sheet2表2C观测窗'],
        ['平台宏观(14天)', '8平台14天噪声剔除量', f'=SUMIFS({S2_N}!$G${r2c_start}:$G${r2c_end},{S2_N}!$B${r2c_start}:$B${r2c_end},"观测*")', '条', '含自动词库过滤与人工标注噪声'],
        ['平台宏观(14天)', '8平台14天有效总声量', f'=SUMIFS({S2_N}!$H${r2c_start}:$H${r2c_end},{S2_N}!$B${r2c_start}:$B${r2c_end},"观测*")', '条', '有效=抓取-噪声'],
        ['平台宏观(14天)', '宏观异常触发平台数', f'=COUNTIF({S2_N}!$O${r2a_start}:$O${r2a_end},"触发异常")', '个(共8平台)', 'Amazon UK/TikTok US·UK/Reddit/ML MX'],
        ['信号捕获(附件02)', '多语种原始采集总数', f'=COUNTA({S3_N}!$A${r3b_start}:$A${r3b_end})', '条', '58条有效(入8簇) + 10条噪声剔除'],
        ['信号捕获(附件02)', '有效风险信号数', f'=SUM({S3_N}!$F${r3a_start}:$F${r3a_end})', '条', '与Sheet2近14天风险词捕获之和严格相等'],
        ['预警分级分布', 'P0 红警 / P1 橙警 / P2 黄警 / P3 蓝观察',
         f'=COUNTIF({S3_N}!$W${r3a_start}:$W${r3a_end},"P0")&" / "&COUNTIF({S3_N}!$W${r3a_start}:$W${r3a_end},"P1")&" / "&COUNTIF({S3_N}!$W${r3a_start}:$W${r3a_end},"P2")&" / "&COUNTIF({S3_N}!$W${r3a_start}:$W${r3a_end},"P3")',
         '簇(共8簇)', '含WS-01/02弱信号提级2簇 + MON-06降噪1簇'],
        ['财务风险敞口', '8簇14天总风险敞口(USD主口径)', f'={S4_N}!O{r4a_tot}', 'USD', '销售损失+逆向拦截+合规核检金'],
        ['财务风险敞口', '8簇14天总风险敞口(折合CNY)', f'={S4_N}!P{r4a_tot}', 'CNY', '按USD/CNY=7.10固定折算'],
    ]
    for kr in kpi_rows:
        rr_k = sw1.row(kr)
        if 'USD' in kr[3] or 'CNY' in kr[3]:
            ws1.cell(row=rr_k, column=3).number_format = '#,##0.00'

    sw1.blank()
    sw1.subtitle('二、8大信号簇监测结论与跨时区路由一表通（按预警优先级排序）', 14)
    sw1.header([
        '排名', '簇ID', 'SKU', '商品名称', '主触发平台', '语种', '风险主题',
        '有效信号', '综合分', '初判', '硬规则/降噪校正', '最终等级', '总敞口USD', '首发值班中心与SLA',
    ])
    for k in RANK_ORDER:
        idx_c = CLUSTER_IDS.index(k)
        r3 = r3a_start + idx_c
        r4 = r4a_start + idx_c
        r5 = RANK_MAP[k] + 2  # Sheet5 row = header(row 2) + rank
        c = CLU_MAP[k]
        rr1 = sw1.row([
            RANK_MAP[k], k, c['sku'], c['sku_name'], c['trigger_plat'], c['langs'], c['theme'],
            f'={S3_N}!F{r3}', f'={S3_N}!T{r3}', f'={S3_N}!U{r3}', f'={S3_N}!V{r3}', f'={S3_N}!W{r3}',
            f'={S4_N}!O{r4}', f'={S5_N}!J{r5}&"（"&{S5_N}!L{r5}&"）"',
        ])
        ws1.cell(row=rr1, column=13).number_format = '#,##0.00'
    autowidth(ws1, [14, 12, 12, 18, 18, 10, 16, 10, 10, 8, 26, 10, 14, 36])
    ws1.freeze_panes = 'C3'

    # --------------------------------------------------------
    # Sheet 6：口径说明与关键判例
    # --------------------------------------------------------
    sw6 = SheetWriter(ws6)
    sw6.title('关键判例分析、边界降噪说明与全口径数据血缘字典', 4)
    sw6.subtitle('一、关键监控判例与边界案例（6大核心判例）', 4)
    sw6.header(['判例编号/簇', '判例类型', '触发证据与数学验证', '业务处置与路由意义'])
    cases_notes = [
        ['CLU-01 (CS-200)', '跨平台+合作店共振P0红警',
         f"TikTok US(Z={PLAT_STATS['TikTok Shop US']['z_score']})与Reddit(Z={PLAT_STATS['Reddit']['z_score']})共振爆发，12条有效信号(前3→近9/+200%)，5条命中CPSC/pinch合规词，叠加LA-P01(2起)+SEA-P01(1起)试装印证，S1~S4得100分→P0；14天敞口${CLU_STATS['CLU-01']['total_exp_usd']:,.2f} USD。",
         '18:20 UTC触发即由HUB-NA(北美组)1h内接警，LA-P01/SEA-P01封样核查并纠正达人误导视频，UTC 00:00交接杭州总部质检。'],
        ['CLU-02 (BB-1000)', '拉美西语头程爆表P0红警',
         f"Mercado Libre MX 11条西语有效信号(前3→近8/+166.7%)，平台Z={PLAT_STATS['Mercado Libre MX']['z_score']}，平均情感-0.78，84分→P0；日均MXN 28,400按0.41/7.10折合$1,640.00 USD，敞口${CLU_STATS['CLU-02']['total_exp_usd']:,.2f} USD。",
         '演示拉美西语与MXN口径折算；HUB-NA拉美协同组接警并联动MTY1口岸清关加速及受压箱退换。'],
        ['CLU-03 (FM-02)', 'WS-01弱信号早期捕获提级',
         f"Amazon DE大盘宏观正常(Z={PLAT_STATS['Amazon DE']['z_score']}<0.8)，簇内仅6条德语信号且增速0%，综合分仅57分(初判P2)，但命中3条LFGB/德语说明书缺失强合规词且跨Amazon DE+Trustpilot，触发WS-01强制提级至P1橙警(敞口${CLU_STATS['CLU-03']['total_exp_usd']:,.2f} USD，EUR按7.80折算)。",
         '防止EU RAPEX产品安全合规抽检通报爆发前失守，由HUB-EU(欧洲组)10:15 UTC白班4h接警补贴德语法定说明页。'],
        ['CLU-04 (CM-90)', 'WS-02合作店实物弱信号提级',
         f"Amazon US大盘日均45+单将5条受潮差评完全淹没(Z={PLAT_STATS['Amazon US']['z_score']}<0.8，增速-33.3%)，综合分仅55分(初判P2)；且LOT货值$12,800<$15,000不触发WS-03，但NY-P01(2起)+LA-P01(1起)共3起实物受潮退换触发WS-02→强制提级P1。",
         '展示线下合作门店作为“早期传感器”穿透大盘均值盲区的价值；01:30 UTC由HUB-HZ杭州总控接警并派发美东仓开箱抽检。'],
        ['CLU-05 (MB-300)', '跨时区夜间兜底交接',
         f"Amazon UK+TikTok UK合计8条(2→6/+200%)，总分72分直判P1橙警，但最新触发时间为22:40 UTC(英国23:40 BST深夜)。",
         '由HUB-HZ杭州早班预备组(UTC 22:00-24:00)率先接警响应，08:00 UTC无缝交接HUB-EU，确保4h SLA零超时。'],
        ['CLU-08 (TK-100) + 10条噪声', 'MON-06小基数降噪与噪声过滤',
         'CLU-08在Reddit由1→2条呈现表面+100%高环比且表面得44分(P2区间)，但仅3条小样本(<5)且无合规词/无门店印证，被MON-06强制降噪为P3蓝观察($0.00敞口)；另精准剔除Bot水军×4、英德西词义歧义×3、同源重复×2、内测×1。',
         '避免小基数统计假阳性和跨语种歧义词（Bloom花店/Blume花瓶/algodón卫衣）耗尽值班团队算力。'],
    ]
    for cn in cases_notes:
        sw6.row(cn)

    sw6.blank()
    sw6.subtitle('二、核心口径、汇率锚点与同s3姊妹题边界声明', 4)
    sw6.header(['口径项目', '公式/标准定义', '依据规则', '与T3国内监控差异声明'])
    meta_notes = [
        ['监控时空与语种', f'2026 Q3（基线{BASELINE_START}~{BASELINE_END}；观测{OBS_START}~{OBS_END}），8个欧美拉美平台，EN/DE/ES三语', 'MON-01', 'T3聚焦2026 618前30天国内小红书/抖音/微博/天猫/京东/黑猫单语种'],
        ['汇率与主口径', 'USD为主口径；USD/CNY=7.10、EUR/CNY=7.80、MXN/CNY=0.41；UK站按集团USD结算；折USD=原币×本币对CNY÷7.10', 'MON-01/07', 'T3全量CNY人民币单一币种，无跨币种折算'],
        ['弱信号与降噪', 'WS-01合规前兆 / WS-02合作店实物印证(LA-P01·NY-P01·SEA-P01) / WS-03头程批量；MON-06小于5条无硬规则降噪P3', 'MON-05/06', '本题专有跨境合规、头程清关与北美线下合作店传感器联动'],
        ['跨时区路由', 'Follow-the-Sun四段UTC窗口路由至HUB-HZ / HUB-EU / HUB-NA并设接力交接点', 'MON-08', 'T3仅单一北京UTC+8时区派单'],
    ]
    for mn in meta_notes:
        sw6.row(mn)
    autowidth(ws6, [22, 26, 62, 54])
    ws6.freeze_panes = 'A4'

    wb.save(os.path.join(DEL, '2026Q3跨境多语种舆情信号监控与预警路由台账.xlsx'))


# ============================================================
# 9. 汇总写入 stats.json 并执行硬核自洽断言
# ============================================================
def build_stats():
    obs14_raw = sum(PLAT_STATS[p['name']]['obs14_raw'] for p in PLATFORMS)
    obs14_noise = sum(PLAT_STATS[p['name']]['obs14_noise'] for p in PLATFORMS)
    obs14_valid = sum(PLAT_STATS[p['name']]['obs14_valid'] for p in PLATFORMS)
    obs14_neg = sum(PLAT_STATS[p['name']]['obs14_neg'] for p in PLATFORMS)
    obs14_risk_cap = sum(PLAT_STATS[p['name']]['obs14_risk_cap'] for p in PLATFORMS)

    att02_valid = sum(1 for r in SIGNALS_RAW if r[7].startswith('有效'))
    att02_noise = sum(1 for r in SIGNALS_RAW if not r[7].startswith('有效'))
    assert obs14_risk_cap == att02_valid, f'Risk cap mismatch: {obs14_risk_cap} != {att02_valid}'
    for p in PLATFORMS:
        pname = p['name']
        p_att02_v = sum(1 for r in SIGNALS_RAW if r[2] == pname and r[7].startswith('有效'))
        assert PLAT_STATS[pname]['obs14_risk_cap'] == p_att02_v, f'{pname} mismatch'

    tot_exp_usd = xround(sum(CLU_STATS[k]['total_exp_usd'] for k in CLUSTER_IDS), 2)
    tot_exp_cny = xround(sum(CLU_STATS[k]['total_exp_cny'] for k in CLUSTER_IDS), 2)
    p01_exp_usd = xround(sum(CLU_STATS[k]['total_exp_usd'] for k in CLUSTER_IDS if CLU_STATS[k]['final_tier'] in ('P0', 'P1')), 2)

    noise_breakdown = {}
    for r in SIGNALS_RAW:
        if not r[7].startswith('有效'):
            noise_breakdown[r[7]] = noise_breakdown.get(r[7], 0) + 1

    stats = dict(
        tid=TID,
        scenario='2026 Q3 欧美与拉美跨境多语种平台品牌舆情信号监控、弱信号早期捕获与跨时区值班预警路由',
        snapshot_date=SNAPSHOT_DATE,
        baseline_window=f'{BASELINE_START}~{BASELINE_END}',
        observation_window=f'{OBS_START}~{OBS_END}',
        prev7_window=f'{OBS_START}~{PREV7_END}',
        rec7_window=f'{REC7_START}~{OBS_END}',
        fx_anchors=dict(USD_CNY=FX_USD_CNY, EUR_CNY=FX_EUR_CNY, MXN_CNY=FX_MXN_CNY),
        partner_stores=['LA-P01', 'NY-P01', 'SEA-P01'],
        macro_totals=dict(
            platforms=len(PLATFORMS),
            daily_rows=len(DAILY_ROWS),
            obs14_raw=obs14_raw,
            obs14_noise=obs14_noise,
            obs14_valid=obs14_valid,
            obs14_neg=obs14_neg,
            obs14_risk_cap=obs14_risk_cap,
            macro_triggered_platforms=[p['name'] for p in PLATFORMS if PLAT_STATS[p['name']]['macro_trigger']],
            macro_normal_platforms=[p['name'] for p in PLATFORMS if not PLAT_STATS[p['name']]['macro_trigger']],
        ),
        att02_totals=dict(
            raw_captured=len(SIGNALS_RAW),
            valid_signals=att02_valid,
            noise_filtered=att02_noise,
            noise_breakdown=noise_breakdown,
        ),
        platforms=PLAT_STATS,
        clusters={k: CLU_STATS[k] for k in CLUSTER_IDS},
        priority_queue=RANK_ORDER,
        tier_summary=dict(
            P0=[k for k in RANK_ORDER if CLU_STATS[k]['final_tier'] == 'P0'],
            P1=[k for k in RANK_ORDER if CLU_STATS[k]['final_tier'] == 'P1'],
            P2=[k for k in RANK_ORDER if CLU_STATS[k]['final_tier'] == 'P2'],
            P3=[k for k in RANK_ORDER if CLU_STATS[k]['final_tier'] == 'P3'],
        ),
        exposure_totals=dict(
            total_usd=tot_exp_usd,
            total_cny=tot_exp_cny,
            p0_p1_usd=p01_exp_usd,
            p0_p1_share=xround(p01_exp_usd / tot_exp_usd, 4),
        ),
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
    for p in PLATFORMS:
        ps = PLAT_STATS[p['name']]
        print(f"PLT {p['name']:18s}: mu={ps['base_mu']:5.2f} sigma={ps['base_sigma']:4.2f} rec7={ps['r7_mean']:5.2f} Z={ps['z_score']:5.2f} WoW={ps['wow']*100:+6.1f}% dNeg={ps['d_neg']*100:+5.1f}pct -> {ps['macro_trigger']} ({ps['trigger_desc']})")
    for k in RANK_ORDER:
        cs = CLU_STATS[k]
        print(f"RANK {RANK_MAP[k]} {k} ({cs['sku']:7s}): S=({cs['s1']},{cs['s2']},{cs['s3']},{cs['s4']})={cs['total']:3d} init={cs['init_tier']} -> {cs['final_tier']} [{cs['rule_path']}] | USD={cs['total_exp_usd']:8.2f} CNY={cs['total_exp_cny']:9.2f} | {cs['primary_hub']}")
    print('Exposure total USD:', stats['exposure_totals']['total_usd'], 'CNY:', stats['exposure_totals']['total_cny'], 'P0+P1 share:', stats['exposure_totals']['p0_p1_share'])


if __name__ == '__main__':
    main()
