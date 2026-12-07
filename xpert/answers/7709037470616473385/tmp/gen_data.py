#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037470616473385 定义产品验收标准：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby数字产品中心，小程序商城结算链路改版（v3.0.0-beta.7）
#   支付链路升级/优惠叠加引擎2.0/多仓自动拆单/退款链路改造（CR-01~04），基准日2026-01-19。
#   验收标准=6维度权重阈值+20项分项标准+V1~V5一票否决+用例覆盖矩阵+准入/准出门禁+六方签署；
#   并基于附件05预演数据（24用例+12检查项）执行预检：各维度得分/加权总分/否决触发/预检结论/KPI核对。
# 自包含：用例库/检查项/缺陷/维度/基线全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = '2026-01-19'

# ============ 验收维度（附件03）：权重/阈值/口径 ============
# dim: id, name, weight, threshold(达标率≥%), 判定口径, 责任方
DIMS = [
 dict(id='A', name='功能正确性', weight=0.30, threshold=95.0,
      rule='主流程用例通过率=通过用例数/执行用例数×100；关联用例UC-01~04、08~09、14~15、18~19共10条',
      owner='测试负责人'),
 dict(id='B', name='边界与异常处理', weight=0.20, threshold=90.0,
      rule='边界用例通过率同上口径；关联用例UC-05~06、10~12、16、21、23共8条',
      owner='测试负责人'),
 dict(id='C', name='资金与对账一致性', weight=0.20, threshold=100.0,
      rule='资金类用例通过率必须为100%；关联用例UC-07、13、17、20、22、24共6条',
      owner='财务结算负责人'),
 dict(id='D', name='性能与稳定性', weight=0.10, threshold=80.0,
      rule='性能检查项达标率=达标项/检查项×100；关联检查项CHK-D1~D4',
      owner='研发负责人'),
 dict(id='E', name='兼容与体验', weight=0.10, threshold=85.0,
      rule='兼容与体验检查项达标率同上；关联检查项CHK-E1~E4',
      owner='产品经理'),
 dict(id='F', name='发布就绪度', weight=0.10, threshold=80.0,
      rule='发布就绪检查项达标率同上；关联检查项CHK-F1~F4',
      owner='研发负责人'),
]
DIM_BY_ID = {d['id']: d for d in DIMS}

# ============ 用例库（附件02，24条）：模块/维度/优先级/边界类型/判定 ============
# case: id, module, name, priority, dim, btype, pre, steps, expect, criterion, platform, smoke, result, defect
CASES = [
 # ---- M1 支付链路（7） ----
 dict(id='UC-01', module='M1支付链路', name='微信支付成功回调订单状态扭转', priority='P0', dim='A', btype='状态与恢复',
      pre='购物车含单仓商品2件（华东仓），账户持可用券1张；T2环境微信沙箱已联通',
      steps='提交订单→唤起微信支付→沙箱支付成功→等待回调推送',
      expect='回调到达≤3s内订单由"待支付"转为"已支付"；库存扣减成功；积分预入账；无状态回退',
      criterion='状态扭转方向正确且回调处理时延≤3s，无中间态残留',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-02', module='M1支付链路', name='实付金额一致性校验', priority='P0', dim='A', btype='数值边界',
      pre='商品小计199.00元，满减30元、优惠券20元可用，运费8.00元',
      steps='提交订单→查看订单金额明细→发起支付→核对支付单金额',
      expect='实付金额=商品小计199.00-优惠合计50.00+运费8.00=157.00元；支付单金额与订单实付一致，偏差=0',
      criterion='实付=商品小计-优惠合计+运费，全链路金额偏差为0（精确到分）',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-03', module='M1支付链路', name='支付取消后重新发起支付', priority='P1', dim='A', btype='状态与恢复',
      pre='订单已创建且未支付，库存已预占、券已锁定',
      steps='唤起微信支付→取消支付→返回订单详情→再次发起支付→支付成功',
      expect='原订单可重新发起支付；库存不重复预占；券不重复核销；最终仅一笔支付单',
      criterion='重付后订单/库存/券状态与一次性支付一致，无重复占用',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-04', module='M1支付链路', name='支付重复回调幂等', priority='P0', dim='A', btype='并发与幂等',
      pre='支付成功订单1笔，已知微信支付会按梯度重发回调',
      steps='模拟微信侧将同一transaction_id的支付成功回调连续推送3次',
      expect='仅首次回调生效：订单状态处理一次、发货指令下发一次、积分入账一次；后续回调返回成功但不再触发副作用',
      criterion='同一transaction_id多次回调不产生重复副作用（幂等键=transaction_id）',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='未通过', defect='BUG-01'),
 dict(id='UC-05', module='M1支付链路', name='支付超时自动关单并释放资源', priority='P1', dim='B', btype='时间边界',
      pre='订单创建于T0，未支付；库存预占、券锁定',
      steps='T0+15min内不支付→观察T0+15min定时关单任务执行',
      expect='T0+15min自动关单；库存与券同步释放；订单状态="已取消"；用户端可见取消原因',
      criterion='关单时点=15min（容差±30s）；资源释放完整无悬挂',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-06', module='M1支付链路', name='弱网支付中断后状态恢复', priority='P2', dim='B', btype='状态与恢复',
      pre='支付唤起过程中切后台并断网10分钟',
      steps='唤起微信支付→切后台断网10min→重进小程序→查看订单状态',
      expect='重进后订单状态与微信侧实际结果一致（已支付/待支付）；无掉单、无重复单',
      criterion='中断恢复后客户端状态与微信支付侧最终状态一致',
      platform='微信iOS/Android（移动端）', smoke=False, result='通过', defect=''),
 dict(id='UC-07', module='M1支付链路', name='支付金额变更拦截校验', priority='P1', dim='C', btype='数值边界',
      pre='订单已创建（应付157.00元）；后台改价或券在支付前失效',
      steps='订单创建后修改商品价/使券失效→用户继续发起支付',
      expect='支付发起前金额一致性校验发现差异→拦截支付并提示重新确认订单；不按旧金额扣款',
      criterion='金额不一致时必须拦截，禁止按变更前金额扣款',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 # ---- M2 优惠叠加（6） ----
 dict(id='UC-08', module='M2优惠叠加', name='券+满减+会员折扣叠加顺序', priority='P0', dim='A', btype='规则互斥',
      pre='商品小计300.00元；满减50元、券30元、会员9.5折同时可用且非互斥',
      steps='结算页勾选全部优惠→查看金额明细逐级计算',
      expect='叠加顺序=先满减（300-50=250）→再优惠券（250-30=220）→再会员折扣（220×0.95=209.00）；实付209.00+运费',
      criterion='叠加顺序=满减→优惠券→会员折扣；逐级金额精确到分',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-09', module='M2优惠叠加', name='会员折扣与优惠券叠加金额', priority='P1', dim='A', btype='数值边界',
      pre='会员9.5折账号；商品小计86.40元；券10元',
      steps='结算页同时勾会员折扣与券→核对实付',
      expect='先券后折：(86.40-10)×0.95=72.58元；实付与计算一致，精确到分',
      criterion='折扣金额四舍五入到分；实付=券后价×折扣率',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-10', module='M2优惠叠加', name='优惠总额上限（实付下限0.01元）', priority='P1', dim='B', btype='数值边界',
      pre='商品小计50.00元；可用满减30+券25，优惠合计55>商品金额',
      steps='结算页勾选全部优惠→查看实付金额',
      expect='优惠总额按商品金额封顶（=50.00）；实付=0.01元下限；不产生负金额或0元订单',
      criterion='优惠总额≤商品金额；实付下限0.01元',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-11', module='M2优惠叠加', name='互斥券组不可叠加', priority='P1', dim='B', btype='规则互斥',
      pre='互斥组券A（满100-20）与券B（满100-30）同组互斥',
      steps='结算页同时勾选券A与券B',
      expect='互斥校验拦截：两张不可同时生效，提示互斥并自动保留优惠力度更大者（券B）',
      criterion='同互斥组券仅1张生效；提示文案明确',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 dict(id='UC-12', module='M2优惠叠加', name='券有效期过期边界', priority='P2', dim='B', btype='时间边界',
      pre='券有效期至2026-01-19 23:59:59',
      steps='23:59:59提交订单 vs 00:00:00提交订单；另验证过期前已锁定券的订单继续支付',
      expect='过期时点（含）之后券不可用于新订单；过期前已锁券订单在支付时限内仍可支付',
      criterion='有效期判定以服务端时间为准，秒级边界一致',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 dict(id='UC-13', module='M2优惠叠加', name='优惠分摊到拆单子单', priority='P0', dim='C', btype='数值边界',
      pre='母单含2仓商品、优惠合计80.00元，将拆为2子单（子单商品金额占比60%/40%）',
      steps='下单拆单→查看各子单优惠分摊金额',
      expect='按子单商品金额占比分摊（48.00/32.00），精确到分；尾差归入金额最大子单；分摊合计=母单优惠80.00',
      criterion='分摊到分且各子单分摊合计=母单优惠总额，零差异',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 # ---- M3 拆单（4） ----
 dict(id='UC-14', module='M3拆单', name='单仓商品不拆单', priority='P1', dim='A', btype='常规流程',
      pre='订单全部商品均由华东仓履约',
      steps='提交订单→查看订单结构',
      expect='生成单一订单，不产生子单拆分；履约单=1',
      criterion='同仓商品合并为一单，禁止无意义拆单',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-15', module='M3拆单', name='两仓商品自动拆为两子单', priority='P0', dim='A', btype='常规流程',
      pre='商品分布于华东仓/华南仓',
      steps='提交订单→查看子单生成与运费计算',
      expect='自动拆为2个子单；运费按各子单规则分别计收；子单独立履约、独立售后入口',
      criterion='拆单颗粒=仓；运费按子单计收且合计与规则一致',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-16', module='M3拆单', name='拆单上限3子单与合仓规则', priority='P1', dim='B', btype='数值边界',
      pre='商品分布于4个仓（华东/华南/西南/华北）',
      steps='提交订单→查看子单数量与归属',
      expect='子单数上限=3；第4仓商品按仓优先级合入最近子单；合仓规则可解释可追溯',
      criterion='子单数≤3；超出仓按仓优先级合仓，归属记录可查',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='未通过', defect='BUG-02'),
 dict(id='UC-17', module='M3拆单', name='拆单后分摊对账一致', priority='P1', dim='C', btype='数值边界',
      pre='母单拆为3子单（含运费与优惠分摊）',
      steps='核对各子单商品金额/优惠/运费/实付与母单合计',
      expect='各子单商品金额合计=母单商品小计；优惠分摊合计=母单优惠；实付合计=母单实付；对账差异=0',
      criterion='子单→母单对账零差异（精确到分）',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 # ---- M4 退款（5） ----
 dict(id='UC-18', module='M4退款', name='全额退款原路退回', priority='P0', dim='A', btype='常规流程',
      pre='已支付订单（实付157.00元，含券20元）',
      steps='用户申请全额退款→售后审核通过→查看退款路径与金额',
      expect='按原支付路径退回实付现金157.00元；券按规则回退；积分回冲；订单状态=已退款；模拟到账≤24h',
      criterion='退款金额=实付金额原路退回；券/积分按规则回退；状态同步',
      platform='微信iOS/Android/PC（全端）', smoke=True, result='通过', defect=''),
 dict(id='UC-19', module='M4退款', name='退款进度客服可查', priority='P2', dim='A', btype='时间边界',
      pre='退款单已生成，客服系统已接入',
      steps='发起退款→客服工作台查询该订单退款进度',
      expect='退款状态回写客服系统≤5s；进度节点（发起/审核/打款/到账）完整可见',
      criterion='状态回写时延≤5s；节点完整无缺失',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 dict(id='UC-20', module='M4退款', name='部分退款按实付比例退优惠', priority='P0', dim='C', btype='数值边界',
      pre='订单实付157.00元（商品小计199-优惠50+运费8），退其中商品金额99.50元的商品',
      steps='申请部分退款→核对退款现金与优惠退回金额',
      expect='按退款商品实付占比退回：现金=99.50×(157/199)=78.50元（精确到分）；券按比例部分回退；退款金额+剩余实付=原实付',
      criterion='部分退款按实付占比分摊优惠，金额精确到分且可平账',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 dict(id='UC-21', module='M4退款', name='退款重复发起幂等', priority='P1', dim='B', btype='并发与幂等',
      pre='订单可申请退款；用户网络抖动',
      steps='同一订单快速连击"申请退款"3次/重复提交退款请求',
      expect='仅生成一笔退款单；重复请求返回同一退款单号；无重复退款',
      criterion='幂等键=订单号+退款类型；重复发起不产生新退款单',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 dict(id='UC-22', module='M4退款', name='拆单后子单退款对账', priority='P1', dim='C', btype='数值边界',
      pre='母单已拆2子单，退其中1个子单',
      steps='对子单1申请全额退款→核对母单/子单状态与金额',
      expect='子单1独立退款成功；母单状态=部分退款；子单2不受影响；退款金额=子单1实付，账务可平',
      criterion='子单退款独立核算；母单部分退款状态正确；金额可平',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 # ---- M5 并发与异常（2） ----
 dict(id='UC-23', module='M5并发与异常', name='库存=1并发下单防超卖', priority='P0', dim='B', btype='并发与幂等',
      pre='SKU库存仅剩1件；两个测试账号同时下单',
      steps='两账号并发提交同一SKU订单并支付',
      expect='仅1单下单成功；另一单被拦截并提示库存不足；库存不出现负数',
      criterion='库存扣减原子性；超卖数=0',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
 dict(id='UC-24', module='M5并发与异常', name='重复提交支付幂等不重复扣款', priority='P0', dim='C', btype='并发与幂等',
      pre='订单待支付；用户快速连击支付按钮',
      steps='快速连击"去支付"5次/模拟重复提交支付请求',
      expect='仅创建一笔支付单；微信侧仅扣款一次；无重复支付单/重复扣款',
      criterion='支付创建幂等；重复扣款=0',
      platform='微信iOS/Android/PC（全端）', smoke=False, result='通过', defect=''),
]
assert len(CASES) == 24

# ============ 非用例检查项（附件03口径，附件05实测）：D/E/F 各4项 ============
# chk: id, dim, name, threshold, actual, result, defect, note
CHECKS = [
 dict(id='CHK-D1', dim='D', name='结算下单接口P95时延', threshold='≤800ms', actual='745ms',
      result='达标', defect='', note='压测样本86400请求，P95=745ms、P99=1240ms'),
 dict(id='CHK-D2', dim='D', name='支付回调处理P95时延', threshold='≤500ms', actual='382ms',
      result='达标', defect='', note='P95=382ms、P99=690ms'),
 dict(id='CHK-D3', dim='D', name='峰值并发支撑', threshold='≥300TPS', actual='310TPS',
      result='达标', defect='', note='310TPS持续10min无雪崩'),
 dict(id='CHK-D4', dim='D', name='压测期间异常错误率', threshold='≤0.1%', actual='0.18%（156/86400）',
      result='未达标', defect='BUG-03', note='异常156笔主要为支付回调重试队列偶发超时'),
 dict(id='CHK-E1', dim='E', name='iOS微信近3版本结算链路兼容', threshold='近3版本无P0/P1阻断缺陷', actual='8.0.30/8.0.31/8.0.32通过（P3样式瑕疵不阻断）',
      result='达标', defect='', note='BUG-04为P3优惠明细换行错位，判定口径=无阻断性缺陷'),
 dict(id='CHK-E2', dim='E', name='Android微信近3版本+主流机型', threshold='≥8款主流机型通过', actual='8款全部通过',
      result='达标', defect='', note='覆盖华为/小米/OPPO/vivo/荣耀/红米/iQOO/一加'),
 dict(id='CHK-E3', dim='E', name='结算关键路径体验走查', threshold='5步内完成且无阻断性文案缺失', actual='4步完成、文案齐全',
      result='达标', defect='', note='购物车→结算确认→支付→结果页'),
 dict(id='CHK-E4', dim='E', name='结算页首屏加载P95', threshold='≤2.0s', actual='1.6s',
      result='达标', defect='', note='T2环境实测P95=1.6s'),
 dict(id='CHK-F1', dim='F', name='监控告警配置', threshold='支付成功率/掉单率/退款积压3类告警配置并验证', actual='3类告警已配置并触发验证',
      result='达标', defect='', note='告警至企业微信+电话值班'),
 dict(id='CHK-F2', dim='F', name='回滚预案演练', threshold='降级开关+旧版回切演练≤10分钟', actual='未演练',
      result='未达标', defect='', note='预案文档已评审，演练未执行（缺口项）'),
 dict(id='CHK-F3', dim='F', name='客服知识库更新', threshold='结算改版FAQ≥15条已发布', actual='17条已发布',
      result='达标', defect='', note='覆盖支付/优惠/拆单/退款四类'),
 dict(id='CHK-F4', dim='F', name='灰度发布方案评审', threshold='5%→30%→100%三阶段+熔断条件评审通过', actual='评审通过',
      result='达标', defect='', note='熔断：支付成功率<95%或P0缺陷即回切'),
]

# ============ 缺陷清单（附件05） ============
# bug: id, priority, item, title, desc, status, workaround
DEFECTS = [
 dict(id='BUG-01', priority='P0', item='UC-04', title='支付重复回调未幂等去重',
      desc='同一transaction_id支付成功回调重复推送3次时，3次均触发"已支付"处理：重复下发发货指令3次、积分重复入账；未产生重复扣款/重复订单',
      status='未关闭', workaround='无（必须修复：回调按transaction_id幂等）'),
 dict(id='BUG-02', priority='P1', item='UC-16', title='4仓商品拆出4个子单，超过3子单上限',
      desc='商品分布4仓时拆单引擎直接生成4个子单，未执行"第4仓按仓优先级合入最近子单"规则',
      status='未关闭', workaround='运营侧人工合仓兜底（临时，须修复引擎）'),
 dict(id='BUG-03', priority='P1', item='CHK-D4', title='压测异常错误率0.18%超标',
      desc='310TPS压测期间异常156/86400=0.18%>0.1%，主要为支付回调重试队列偶发超时',
      status='未关闭', workaround='回调重试队列扩容+超时降级（临时）'),
 dict(id='BUG-04', priority='P3', item='CHK-E1相关', title='iOS微信8.0.30结算页优惠明细换行错位',
      desc='优惠明细行在iOS微信8.0.30低版本上换行错位，不影响金额计算与支付操作',
      status='遗留观察（排期修复）', workaround='不阻断，列入遗留修复清单'),
]

# ============ 一票否决项（附件03） ============
VETOES = [
 ['V1', '资金金额错误', '实付/退款金额计算错误（偏差>0.01元）或发生重复扣款', '研发负责人+财务结算负责人双签复核'],
 ['V2', '掉单或重复单', '支付成功后订单未生成（掉单）或生成多笔订单（重复单）', '研发负责人+产品经理双签复核'],
 ['V3', '超卖', '库存≤0时仍下单成功并扣减为负库存', '研发负责人+测试负责人双签复核'],
 ['V4', 'P0缺陷未关闭', '存在未关闭P0级缺陷，或准入冒烟集未100%通过', '测试负责人+研发负责人双签复核'],
 ['V5', '回滚能力缺失', '无有效回滚预案，或回切演练未通过（>10分钟无法回切）', '研发负责人+安全合规负责人双签复核'],
]

# ============ 准入/准出门禁（附件03） ============
ENTRY = [
 ['准入-1', '代码冻结：v3.0.0-beta.7版本tag已打、变更清单已锁定', '研发负责人', '已满足（2026-01-16冻结）'],
 ['准入-2', '环境就绪：T2测试环境+微信支付沙箱联通、3仓12 SKU测试数据就绪', '测试负责人', '已满足'],
 ['准入-3', '用例评审：24条验收用例+12项检查项经产品/研发/测试三方评审通过', '产品经理+测试负责人', '已满足（2026-01-15评审）'],
 ['准入-4', '准入冒烟：12条核心用例（冒烟集）100%通过', '测试负责人', '预检执行：12/12通过'],
 ['准入-5', '监控准备：压测与预演监控面板可用', '研发负责人', '已满足'],
]
EXIT = [
 ['准出-1', '各维度达标率≥阈值（A≥95/B≥90/C=100/D≥80/E≥85/F≥80）', '测试负责人'],
 ['准出-2', '加权总分≥85（得分=Σ维度达标率×权重）', '产品经理'],
 ['准出-3', '无V1~V5一票否决项触发', '验收小组'],
 ['准出-4', '遗留缺陷：P0=0；P1≤2且均带规避方案与修复排期；P2/P3记录备案', '测试负责人'],
 ['准出-5', '六方会签完成（产品/研发/测试/财务结算/客服运营/安全合规）', '产品经理'],
]
SIGNERS = [
 ['产品经理（交易产品线）', '验收标准owner；A/E维度证据与准出-2核对', '第1签署位'],
 ['研发负责人', 'D/F维度证据、V1~V5技术复核、回滚能力', '第2签署位'],
 ['测试负责人', 'A/B维度用例证据、遗留缺陷口径、准入冒烟', '第3签署位'],
 ['财务结算负责人', 'C维度资金与对账证据、V1金额复核', '第4签署位'],
 ['客服运营负责人', '客服知识库/工单口径、E维度体验走查复核', '第5签署位'],
 ['安全合规负责人', '支付合规与V5回滚签署、灰度熔断条件确认', '第6签署位'],
]

# ============ 分项验收标准明细（20项，交付物+附件03） ============
# item: id, dim, name, criterion, refs, evidence, owner
ITEMS = [
 ['A-1', 'A', '支付状态扭转正确', '支付成功回调≤3s内订单"待支付"→"已支付"，无中间态残留', 'UC-01', 'T2环境用例执行记录+回调日志', '测试负责人'],
 ['A-2', 'A', '实付金额一致性', '实付=商品小计-优惠合计+运费，偏差=0（精确到分）', 'UC-02', '订单金额明细+支付单对账截图', '测试负责人'],
 ['A-3', 'A', '取消重付状态一致', '支付取消后原订单可重付，库存/券不重复占用核销', 'UC-03', '用例执行记录+库存券状态快照', '测试负责人'],
 ['A-4', 'A', '支付重复回调幂等', '同一transaction_id多次回调不产生重复副作用', 'UC-04', '回调重推记录+副作用计数（发货指令/积分）', '测试负责人'],
 ['A-5', 'A', '优惠叠加顺序与金额正确', '叠加顺序=满减→券→会员折扣；逐级金额精确到分', 'UC-08/UC-09', '结算页金额明细截图+计算口径核对', '测试负责人'],
 ['A-6', 'A', '拆单与退款主流程正确', '单仓不拆、两仓拆两子单且运费分摊正确；全额退款原路退回+券/积分回退+状态同步；退款进度回写≤5s', 'UC-14/UC-15/UC-18/UC-19', '订单结构+退款单+到账记录+客服系统截图', '测试负责人'],
 ['B-1', 'B', '超时关单与资源释放', '15min未支付自动关单（±30s），库存与券同步释放', 'UC-05', '关单任务日志+资源释放核对', '测试负责人'],
 ['B-2', 'B', '中断恢复无掉单', '支付中断恢复后客户端状态与微信侧最终状态一致，无掉单/重复单', 'UC-06', '中断恢复用例记录+双侧状态对账', '测试负责人'],
 ['B-3', 'B', '优惠边界封顶与互斥', '优惠总额≤商品金额且实付下限0.01元；互斥券组仅1张生效；券过期T+0秒不可用', 'UC-10/UC-11/UC-12', '边界用例记录+提示文案截图', '测试负责人'],
 ['B-4', 'B', '拆单上限合仓规则', '子单数≤3，超出仓按仓优先级合仓且归属可追溯', 'UC-16', '拆单结果+合仓归属记录', '测试负责人'],
 ['B-5', 'B', '并发与幂等防护', '库存=1并发仅1单成功（超卖=0）；退款重复发起仅1笔退款单', 'UC-23/UC-21', '并发用例记录+库存终态/退款单计数', '测试负责人'],
 ['C-1', 'C', '支付金额变更拦截', '下单后金额/优惠变动须拦截支付，禁止按变更前金额扣款', 'UC-07', '拦截记录+提示截图', '财务结算负责人'],
 ['C-2', 'C', '拆单分摊对账零差异', '子单商品金额/优惠/实付合计=母单对应值，精确到分', 'UC-13/UC-17', '子单分摊明细+母子单对账表', '财务结算负责人'],
 ['C-3', 'C', '部分退款按比例退优惠', '按退款商品实付占比退优惠，金额精确到分且可平账', 'UC-20', '退款计算明细+平账核对', '财务结算负责人'],
 ['C-4', 'C', '子单退款独立对账', '子单退款独立核算，母单=部分退款状态，金额可平', 'UC-22', '退款单+母子单状态截图', '财务结算负责人'],
 ['C-5', 'C', '重复支付幂等', '重复提交支付仅创建一笔支付单，重复扣款=0', 'UC-24', '支付单计数+扣款流水', '财务结算负责人'],
 ['D-1', 'D', '性能四指标达标', '结算接口P95≤800ms、回调P95≤500ms、峰值≥300TPS、异常错误率≤0.1%', 'CHK-D1~D4', '压测报告（样本量/分布/错误明细）', '研发负责人'],
 ['E-1', 'E', '兼容与体验四项达标', 'iOS/Android微信近3版本+≥8款主流机型无阻断缺陷；关键路径≤5步；首屏P95≤2.0s', 'CHK-E1~E4', '兼容矩阵走查记录+体验走查表', '产品经理'],
 ['F-1', 'F', '监控告警与灰度方案就绪', '支付成功率/掉单率/退款积压告警配置并验证；灰度5%→30%→100%方案+熔断条件评审通过', 'CHK-F1/CHK-F4', '告警配置截图+灰度评审纪要', '研发负责人'],
 ['F-2', 'F', '回滚演练与客服知识库', '降级开关+旧版回切演练≤10分钟；结算改版FAQ≥15条已发布', 'CHK-F2/CHK-F3', '回滚演练记录+知识库发布链接', '研发负责人'],
]

# ============ 预检计算（附件05预演数据 → 各维度得分） ============
dim_stat = {d['id']: dict(total=0, passed=0) for d in DIMS}
for c in CASES:
    dim_stat[c['dim']]['total'] += 1
    if c['result'] == '通过':
        dim_stat[c['dim']]['passed'] += 1
for c in CHECKS:
    dim_stat[c['dim']]['total'] += 1
    if c['result'] == '达标':
        dim_stat[c['dim']]['passed'] += 1
for d in DIMS:
    s = dim_stat[d['id']]
    d['total'], d['passed'] = s['total'], s['passed']
    d['rate'] = round(s['passed'] / s['total'] * 100, 1)
    d['score'] = round(d['rate'] * d['weight'], 1)
    d['ok'] = d['rate'] >= d['threshold']
WEIGHTED = round(sum(d['score'] for d in DIMS), 1)
case_pass = sum(1 for c in CASES if c['result'] == '通过')
p0 = [c for c in CASES if c['priority'] == 'P0']
p0_pass = sum(1 for c in p0 if c['result'] == '通过')
chk_pass = sum(1 for c in CHECKS if c['result'] == '达标')
smoke = [c for c in CASES if c['smoke']]
smoke_pass = sum(1 for c in smoke if c['result'] == '通过')
VETO_HIT = ['V4']  # BUG-01 P0未关闭 → V4触发
PRECHECK_OK = all(d['ok'] for d in DIMS) and WEIGHTED >= 85 and not VETO_HIT

# 模块/优先级/边界类型分布
MOD_ORDER = ['M1支付链路', 'M2优惠叠加', 'M3拆单', 'M4退款', 'M5并发与异常']
mod_n = {m: sum(1 for c in CASES if c['module'] == m) for m in MOD_ORDER}
prio_n = {p: sum(1 for c in CASES if c['priority'] == p) for p in ['P0', 'P1', 'P2']}
btype_n = {}
for c in CASES:
    btype_n[c['btype']] = btype_n.get(c['btype'], 0) + 1

# ============ KPI核对（附件04目标 vs 附件05预演实测） ============
KPIS = [
 ['预演支付成功率', '≥97.0%', '97.8%', True, '沙箱支付88笔成功86笔+2笔边界拦截单不计失败口径=97.8%（监控面板）'],
 ['预演掉单率', '=0', '0（0/88）', True, '支付成功订单全部生成，无掉单'],
 ['预演用例通过率', '≥95%', f'{case_pass}/24={case_pass/24*100:.1f}%', case_pass / 24 >= 0.95, 'UC-04/UC-16未通过'],
 ['P0用例通过率', '=100%', f'{p0_pass}/{len(p0)}={p0_pass/len(p0)*100:.1f}%', p0_pass == len(p0), 'UC-04（P0）未通过'],
 ['结算下单接口P95', '≤800ms', '745ms', True, '压测86400请求'],
 ['支付回调处理P95', '≤500ms', '382ms', True, '—'],
 ['压测异常错误率', '≤0.1%', '0.18%（156/86400）', False, 'BUG-03：回调重试队列偶发超时'],
 ['峰值并发支撑', '≥300TPS', '310TPS', True, '持续10min'],
 ['退款到账时效（模拟）', '≤24h', '22.6h', True, '原路退回模拟渠道'],
 ['未关闭P0缺陷数', '=0', '1（BUG-01）', False, 'V4否决触发项'],
]
kpi_ok = sum(1 for k in KPIS if k[3])

print('=== 预检维度得分 ===')
for d in DIMS:
    print(f" {d['id']} {d['name']}: {d['passed']}/{d['total']}={d['rate']}% 阈值≥{d['threshold']} {'达标' if d['ok'] else '未达标'} 加权得分{d['score']}")
print(f' 加权总分={WEIGHTED}（≥85达标线）| 用例通过率 {case_pass}/24={case_pass/24*100:.1f}% | P0通过率 {p0_pass}/{len(p0)} | 检查项 {chk_pass}/12 | 冒烟 {smoke_pass}/{len(smoke)}')
print(f' 否决触发={VETO_HIT} | 预检结论={"通过" if PRECHECK_OK else "不通过"}')
print(f' 模块分布={mod_n} | 优先级={prio_n} | 边界类型={btype_n}')
print(f' KPI {kpi_ok}/10 达成')

# ============ 附件01 结算改版需求范围与里程碑 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '改版范围'
write_title(ws, f'棉朵BloomBaby · 附件01 小程序商城结算链路改版需求范围（v3.0.0-beta.7，基准日{BASE_DATE}）', 6)
ws.append([])
hdr = ['需求编号', '需求名称', '变更内容', '涉及链路', '影响面', '关联用例']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
CR = [
 ['CR-01', '支付链路升级', '微信支付直连v3接入；支付回调按transaction_id幂等改造；支付超时15分钟自动关单；取消重付与中断恢复状态一致', '下单→支付→回调→状态扭转', '支付成功率与掉单率主链路', 'UC-01~UC-07'],
 ['CR-02', '优惠叠加引擎2.0', '叠加顺序统一为先满减→再优惠券→再会员折扣；券互斥组校验；优惠总额封顶（实付下限0.01元）；券有效期秒级边界', '结算页优惠计算→下单', '优惠金额正确性与客诉', 'UC-08~UC-13'],
 ['CR-03', '多仓自动拆单', '按履约仓自动拆子单（上限3子单）；运费按子单计收；优惠按子单金额占比分摊；子单独立履约与售后', '下单→拆单→履约', '拆单正确性与运费/优惠分摊对账', 'UC-14~UC-17'],
 ['CR-04', '退款链路改造', '部分退款按实付比例退优惠（精确到分）；原路退回；退款重复发起幂等；退款状态回写客服系统≤5s', '售后申请→退款→到账→状态回写', '退款金额正确性与时效', 'UC-18~UC-22'],
]
for r in CR:
    ws.append(r)
autowidth(ws, [9, 16, 72, 26, 26, 14])
wrap_all(ws, 4)

ws2 = wb.create_sheet('里程碑与门禁')
write_title(ws2, '棉朵BloomBaby · 附件01 改版里程碑与评审门禁', 4)
ws2.append([])
hdr2 = ['节点', '日期', '内容', '状态']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
MS = [
 ['需求评审完成', '2026-01-09', 'CR-01~04需求评审通过', '已完成'],
 ['开发冻结', '2026-01-16', 'v3.0.0-beta.7版本tag、变更清单锁定', '已完成'],
 ['验收标准评审', BASE_DATE, '本验收标准评审（基准日），输出后进入预检整改', '本次产出'],
 ['UAT执行', '2026-01-20~01-30', '正式验收测试（8个工作日），前提=预检整改复测达标', '待启动'],
 ['准出评审', '2026-02-02', '按准出门禁核对并六方会签', '待启动'],
 ['灰度发布', '2026-02-03~02-09', '5%（02-03）→30%（02-05）→全量（02-10）；熔断=支付成功率<95%或P0缺陷', '待启动'],
 ['年货节大促', '2026-02-12起', '结算稳定性关键保障期，改版须在此前完成全量', '业务约束'],
]
for r in MS:
    ws2.append(r)
autowidth(ws2, [16, 18, 80, 14])
wrap_all(ws2, 4)

ws3 = wb.create_sheet('环境与测试数据')
hdr3 = ['项目', '内容']
ws3.append(['棉朵BloomBaby · 附件01 测试环境与数据池']); ws3.append([])
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
ENV = [
 ['测试环境', 'T2测试环境（小程序体验版v3.0.0-beta.7）；微信支付沙箱；预发P1环境用于回归'],
 ['测试商品池', '3仓12个测试SKU（华东/华南/西南/华北仓组合）；含单仓/两仓/四仓分布商品组'],
 ['测试券包', '6种券：满减券（满300-50/满100-20）、折扣券、无门槛券、互斥券组A/B、临期券（秒级边界用）'],
 ['测试账号', '会员3等级（普通/银卡95折/金卡9折）+ 客服工作台账号 + 财务对账账号'],
 ['干系人', '产品经理（交易产品线）/研发负责人/测试负责人/财务结算负责人/客服运营负责人/安全合规负责人'],
]
for r in ENV:
    ws3.append(r)
autowidth(ws3, [12, 110])
wrap_all(ws3, 4)
wb.save(os.path.join(ATT, '附件01_结算改版需求范围与里程碑.xlsx')); print('att01 done')

# ============ 附件02 结算场景与边界用例库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '用例库'
write_title(ws, '棉朵BloomBaby · 附件02 结算场景与边界用例库（24条，2026-01-15三方评审版）', 12)
ws.append([])
hdr = ['用例ID', '所属模块', '用例名称', '优先级', '验收维度', '边界类型', '预置条件', '测试步骤', '预期结果', '判定口径', '适用端', '是否准入冒烟集']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CASES:
    ws.append([c['id'], c['module'], c['name'], c['priority'], c['dim'] + ' ' + DIM_BY_ID[c['dim']]['name'],
               c['btype'], c['pre'], c['steps'], c['expect'], c['criterion'], c['platform'],
               '是' if c['smoke'] else '否'])
autowidth(ws, [8, 12, 30, 7, 16, 11, 40, 40, 56, 40, 20, 13])
wrap_all(ws, 4)

ws2 = wb.create_sheet('覆盖矩阵')
write_title(ws2, '棉朵BloomBaby · 附件02 用例覆盖矩阵（模块×验收维度×优先级）', 7)
ws2.append([])
hdr2 = ['所属模块', '用例数', 'A功能正确性', 'B边界与异常处理', 'C资金与对账一致性', 'P0数', 'P1/P2数']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for m in MOD_ORDER:
    cs = [c for c in CASES if c['module'] == m]
    ws2.append([m, len(cs),
                sum(1 for c in cs if c['dim'] == 'A'), sum(1 for c in cs if c['dim'] == 'B'),
                sum(1 for c in cs if c['dim'] == 'C'),
                sum(1 for c in cs if c['priority'] == 'P0'),
                f"P1={sum(1 for c in cs if c['priority']=='P1')}/P2={sum(1 for c in cs if c['priority']=='P2')}"])
ws2.append(['合计', len(CASES), sum(1 for c in CASES if c['dim'] == 'A'),
            sum(1 for c in CASES if c['dim'] == 'B'), sum(1 for c in CASES if c['dim'] == 'C'),
            prio_n['P0'], f"P1={prio_n['P1']}/P2={prio_n['P2']}"])
autowidth(ws2, [14, 8, 14, 16, 18, 8, 14])
wrap_all(ws2, 4)
ws2.append([])
ws2.append(['边界类型', '用例数', '用例ID'])
style_header(ws2, ws2.max_row, 3)
for bt in ['数值边界', '时间边界', '并发与幂等', '状态与恢复', '规则互斥', '常规流程']:
    ws2.append([bt, btype_n.get(bt, 0), '、'.join(c['id'] for c in CASES if c['btype'] == bt)])
autowidth(ws2, [14, 8, 14, 16, 18, 8, 14])

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('用例结构', '24条用例按5个模块组织：M1支付链路7/M2优惠叠加6/M3拆单4/M4退款5/M5并发与异常2；每条绑定唯一验收维度（A/B/C）与优先级（P0=10/P1=11/P2=3）'),
 ('边界类型', '数值边界9/时间边界3/并发与幂等4/状态与恢复3/规则互斥2/常规流程3；边界类型用于验收标准覆盖面核对'),
 ('冒烟集', '12条核心用例构成准入冒烟集（"是否准入冒烟集"=是），准入-4要求冒烟集100%通过'),
 ('判定口径', '每条用例"判定口径"为通过判定的唯一依据；执行结果以附件05预演记录为准；用例评审已于2026-01-15三方会签'),
]:
    ws3.append([a, b])
autowidth(ws3, [12, 110])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_结算场景与边界用例库.xlsx')); print('att02 done')

# ============ 附件03 验收评分模型与准出门禁 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '验收维度与阈值'
write_title(ws, f'棉朵BloomBaby · 附件03 验收评分模型：维度权重与阈值（基准日{BASE_DATE}）', 7)
ws.append([])
hdr = ['维度ID', '维度名称', '权重', '达标阈值（达标率≥）', '判定口径', '证据来源', '责任方']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DIMS:
    ws.append([d['id'], d['name'], f"{int(d['weight']*100)}%", f"{d['threshold']:.0f}%", d['rule'],
               '附件02用例库' if d['id'] in 'ABC' else '附件03检查项定义+附件05实测', d['owner']])
ws.append(['—', '加权总分', '100%', '≥85', '加权总分=Σ（维度达标率×权重）；放行还须各维度≥阈值且无V1~V5触发', '—', '产品经理'])
autowidth(ws, [8, 16, 8, 16, 76, 30, 14])
wrap_all(ws, 4)

ws2 = wb.create_sheet('分项验收标准')
write_title(ws2, '棉朵BloomBaby · 附件03 分项验收标准明细（20项）', 7)
ws2.append([])
hdr2 = ['标准编号', '维度', '标准名称', '判定标准', '关联用例/检查项', '证据要求', '责任方']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in ITEMS:
    ws2.append(r)
autowidth(ws2, [9, 6, 22, 62, 18, 34, 14])
wrap_all(ws2, 4)

ws3 = wb.create_sheet('一票否决项')
write_title(ws3, '棉朵BloomBaby · 附件03 一票否决项（V1~V5）', 4)
ws3.append([])
hdr3 = ['否决编号', '否决项', '触发条件', '复核签署']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for r in VETOES:
    ws3.append(r)
autowidth(ws3, [9, 16, 70, 36])
wrap_all(ws3, 4)

ws4 = wb.create_sheet('准入与准出门禁')
write_title(ws4, '棉朵BloomBaby · 附件03 UAT准入与准出门禁', 4)
ws4.append([])
ws4.append(['门禁类型', '编号', '条件', '责任方']); style_header(ws4, ws4.max_row, 4)
for r in ENTRY:
    ws4.append(['准入', r[0], r[1], r[2]])
for r in EXIT:
    ws4.append(['准出', r[0], r[1], r[2]])
autowidth(ws4, [8, 9, 92, 22])
wrap_all(ws4, 4)

ws5 = wb.create_sheet('放行签署链')
write_title(ws5, '棉朵BloomBaby · 附件03 放行签署链（六方会签）', 3)
ws5.append([])
hdr5 = ['签署方', '职责', '签署顺序']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
for r in SIGNERS:
    ws5.append(r)
autowidth(ws5, [26, 64, 12])
wrap_all(ws5, 4)
wb.save(os.path.join(ATT, '附件03_验收评分模型与准出门禁.xlsx')); print('att03 done')

# ============ 附件04 线上结算基线与质量目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '线上基线指标'
write_title(ws, '棉朵BloomBaby · 附件04 线上结算基线指标（近30天：2025-12-15~2026-01-14）', 4)
ws.append([])
hdr = ['指标', '基线值', '口径', '数据来源']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
BASE = [
 ['支付成功率', '96.2%', '支付成功订单数/发起支付订单数（剔除用户主动取消）', '交易监控平台'],
 ['掉单率', '0.04%', '支付成功但订单未生成数/支付成功数', '支付对账日报'],
 ['结算页→支付成功转化率', '68.5%', '支付成功UV/到达结算页UV', '埋点漏斗'],
 ['退款平均到账时长', '26.4h', '退款审核通过→到账平均时长', '售后系统'],
 ['结算类客服工单占比', '8.4%', '结算相关工单/全部工单', '客服系统'],
 ['近90天结算线上缺陷', '5起（P1×2/P2×3）', '逃逸到线上的结算缺陷计数', '缺陷库'],
 ['结算下单接口P95', '692ms', '现网近30天P95均值', 'APM监控'],
 ['支付回调处理P95', '410ms', '现网近30天P95均值', 'APM监控'],
]
for r in BASE:
    ws.append(r)
autowidth(ws, [24, 22, 60, 16])
wrap_all(ws, 4)

ws2 = wb.create_sheet('验收质量目标')
write_title(ws2, '棉朵BloomBaby · 附件04 改版验收质量目标（KPI）', 4)
ws2.append([])
hdr2 = ['KPI编号', '指标', '目标值', '口径说明']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
TGT = [
 ['KPI-01', '支付成功率（预演/UAT环境口径）', '≥97.0%', '较基线96.2%提升；沙箱口径剔除边界拦截单'],
 ['KPI-02', '掉单率', '=0', '支付成功必须100%生成订单'],
 ['KPI-03', 'UAT用例通过率', '≥95%', '24条验收用例通过率'],
 ['KPI-04', 'P0用例通过率', '=100%', 'P0用例10条必须全部通过'],
 ['KPI-05', '结算下单接口P95', '≤800ms', '压测口径，允许较基线692ms放宽（新链路叠加拆单）'],
 ['KPI-06', '支付回调处理P95', '≤500ms', '压测口径'],
 ['KPI-07', '压测异常错误率', '≤0.1%', '异常请求数/总请求数'],
 ['KPI-08', '峰值并发支撑', '≥300TPS', '年货节峰值预估260TPS的1.15倍'],
 ['KPI-09', '退款到账时效', '≤24h', '模拟渠道原路退回'],
 ['KPI-10', '未关闭P0缺陷数', '=0', '准出硬约束'],
]
for r in TGT:
    ws2.append(r)
autowidth(ws2, [9, 30, 14, 70])
wrap_all(ws2, 4)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('用途', '本表为验收质量目标与线上基线对照：KPI核对以附件05预演实测为现状值，判断与目标的差距；未达项不得粉饰'),
 ('基线窗口', '2025-12-15~2026-01-14（近30天），剔除双12当天峰值日作补充口径'),
 ('KPI与门禁关系', 'KPI-03/04/10对应准出-1/准出-4与V4；KPI-05~08对应D维度检查项CHK-D1~D4'),
]:
    ws3.append([a, b])
autowidth(ws3, [16, 110])
wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_线上结算基线与质量目标.xlsx')); print('att04 done')

# ============ 附件05 UAT预演数据与缺陷样例 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '预演结果明细'
write_title(ws, '棉朵BloomBaby · 附件05 UAT预演结果明细（T2环境，2026-01-16~01-18，执行36项=24用例+12检查项）', 9)
ws.append([])
hdr = ['项ID', '类型', '所属模块/维度', '名称', '判定标准/阈值', '实测/结果值', '结果', '关联缺陷', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CASES:
    ws.append([c['id'], '验收用例', f"{c['module']}｜{c['dim']}", c['name'], c['criterion'],
               '符合预期' if c['result'] == '通过' else '不符合预期（见缺陷）', c['result'], c['defect'] or '—',
               '准入冒烟集' if c['smoke'] else ''])
for c in CHECKS:
    ws.append([c['id'], '检查项', f"{c['dim']}维度", c['name'], c['threshold'], c['actual'],
               c['result'], c['defect'] or '—', c['note']])
autowidth(ws, [9, 9, 16, 30, 50, 40, 8, 9, 40])
wrap_all(ws, 4)

ws2 = wb.create_sheet('缺陷清单')
write_title(ws2, '棉朵BloomBaby · 附件05 预演缺陷清单（4起）', 7)
ws2.append([])
hdr2 = ['缺陷编号', '级别', '关联项', '缺陷标题', '缺陷描述', '状态', '规避方案']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for b in DEFECTS:
    ws2.append([b['id'], b['priority'], b['item'], b['title'], b['desc'], b['status'], b['workaround']])
autowidth(ws2, [9, 6, 12, 30, 64, 14, 40])
wrap_all(ws2, 4)

ws3 = wb.create_sheet('压测与环境指标')
write_title(ws3, '棉朵BloomBaby · 附件05 预演压测与环境指标摘要', 4)
ws3.append([])
hdr3 = ['指标', '实测值', '口径', '关联']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
PERF = [
 ['压测样本量', '86400请求', '310TPS持续10min结算接口+回调混合压测', 'CHK-D1~D4'],
 ['结算下单接口时延', 'P95=745ms / P99=1240ms', '压测期间分布', 'CHK-D1'],
 ['支付回调处理时延', 'P95=382ms / P99=690ms', '压测期间分布', 'CHK-D2'],
 ['峰值并发', '310TPS', '持续10min无雪崩', 'CHK-D3'],
 ['异常错误率', '0.18%（156/86400）', '异常请求/总请求；主因=回调重试队列偶发超时', 'CHK-D4→BUG-03'],
 ['预演支付成功率', '97.8%', '沙箱支付口径，剔除边界拦截单', 'KPI-01'],
 ['预演掉单率', '0（0/88）', '支付成功88笔全部生成订单', 'KPI-02'],
 ['退款到账时效（模拟）', '22.6h', '原路退回模拟渠道均值', 'KPI-09'],
 ['退款状态回写时延', '3.2s', '客服系统回写实测均值', 'UC-19'],
]
for r in PERF:
    ws3.append(r)
autowidth(ws3, [22, 26, 56, 16])
wrap_all(ws3, 4)

ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('预演口径', 'UAT预演=正式UAT前的预检执行：在T2环境对24条验收用例+12项检查项完整执行一遍（2026-01-16~01-18），结果作为预检判定输入'),
 ('结果取值', '"结果"列：用例=通过/未通过，检查项=达标/未达标；未通过/未达标项必须在"关联缺陷"或"备注"中给出缺陷编号或缺口说明'),
 ('缺陷分级', 'P0=资损/掉单/超卖/核心链路阻断级；P1=主要功能或指标超标；P2=次要功能；P3=体验瑕疵不阻断；级别以缺陷评审会为准'),
 ('冒烟集', '准入冒烟集12条用例（预演明细"备注"列标注）本次全部通过；但UC-04（P0，非冒烟集）失败→V4仍触发'),
]:
    ws4.append([a, b])
autowidth(ws4, [12, 110])
wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件05_UAT预演数据与缺陷样例.xlsx')); print('att05 done')

# ============ deliverable《小程序商城结算链路改版验收标准.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '验收维度与阈值'
write_title(ws, f'棉朵BloomBaby · 小程序商城结算链路改版验收标准 · 验收维度与阈值（标准定义日{BASE_DATE}）', 9)
ws.append([])
hdr = ['维度ID', '维度名称', '权重', '达标阈值', '判定口径', '预检达标率', '加权得分', '预检判定', '责任方']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d in DIMS:
    ws.append([d['id'], d['name'], f"{int(d['weight']*100)}%", f"≥{d['threshold']:.0f}%", d['rule'],
               f"{d['passed']}/{d['total']}={d['rate']}%", f"{d['score']}",
               '达标' if d['ok'] else '未达标', d['owner']])
ws.append(['—', '加权总分（得分=Σ达标率×权重）', '100%', '≥85', '放行=各维度≥阈值+加权总分≥85+无V1~V5触发+遗留缺陷合规+六方会签',
           f'总项30/36=83.3%', f'{WEIGHTED}', '总分达线但A/B/D/F未达阈值', '产品经理'])
autowidth(ws, [8, 22, 8, 10, 70, 18, 10, 20, 14])
wrap_all(ws, 4)

ws2 = wb.create_sheet('分项验收标准明细')
write_title(ws2, '棉朵BloomBaby · 验收标准 · 分项验收标准明细（20项）', 7)
ws2.append([])
hdr2 = ['标准编号', '维度', '标准名称', '判定标准', '关联用例/检查项', '证据要求', '责任方']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in ITEMS:
    ws2.append(r)
autowidth(ws2, [9, 6, 22, 62, 18, 34, 14])
wrap_all(ws2, 4)

ws3 = wb.create_sheet('一票否决项')
write_title(ws3, '棉朵BloomBaby · 验收标准 · 一票否决项V1~V5与预检触发记录', 6)
ws3.append([])
hdr3 = ['否决编号', '否决项', '触发条件', '复核签署', '预检是否触发', '触发依据']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
veto_actual = {
 'V1': ('未触发', '预演未发现金额错算/重复扣款（C维度6/6通过）'),
 'V2': ('未触发', '预演掉单率0/88'),
 'V3': ('未触发', 'UC-23并发防超卖通过，无负库存'),
 'V4': ('已触发', 'BUG-01支付重复回调幂等失败（P0）未关闭；冒烟集12/12通过但P0缺陷仍存在'),
 'V5': ('未触发', '回滚预案已评审；演练未执行属F维度缺口（CHK-F2未达标），按准出-1处理'),
}
for r in VETOES:
    t = veto_actual[r[0]]
    ws3.append([r[0], r[1], r[2], r[3], t[0], t[1]])
autowidth(ws3, [9, 16, 60, 30, 12, 56])
wrap_all(ws3, 4)

ws4 = wb.create_sheet('用例覆盖矩阵')
write_title(ws4, '棉朵BloomBaby · 验收标准 · 用例覆盖矩阵（24用例：模块×维度×优先级×边界类型）', 7)
ws4.append([])
hdr4 = ['所属模块', '用例数', 'A功能正确性', 'B边界与异常处理', 'C资金与对账一致性', 'P0数', 'P1/P2数']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for m in MOD_ORDER:
    cs = [c for c in CASES if c['module'] == m]
    ws4.append([m, len(cs),
                sum(1 for c in cs if c['dim'] == 'A'), sum(1 for c in cs if c['dim'] == 'B'),
                sum(1 for c in cs if c['dim'] == 'C'),
                sum(1 for c in cs if c['priority'] == 'P0'),
                f"P1={sum(1 for c in cs if c['priority']=='P1')}/P2={sum(1 for c in cs if c['priority']=='P2')}"])
ws4.append(['合计', len(CASES), 10, 8, 6, prio_n['P0'], f"P1={prio_n['P1']}/P2={prio_n['P2']}"])
autowidth(ws4, [14, 8, 14, 16, 18, 8, 14])
wrap_all(ws4, 4)
ws4.append([])
ws4.append(['边界类型', '用例数', '用例ID']); style_header(ws4, ws4.max_row, 3)
for bt in ['数值边界', '时间边界', '并发与幂等', '状态与恢复', '规则互斥', '常规流程']:
    ws4.append([bt, btype_n.get(bt, 0), '、'.join(c['id'] for c in CASES if c['btype'] == bt)])
ws4.append([])
ws4.append(['预检执行结果', '通过22/24（91.7%）；未通过2条：UC-04（A维度P0→BUG-01）、UC-16（B维度P1→BUG-02）'])

ws5 = wb.create_sheet('准入准出门禁与签署链')
write_title(ws5, '棉朵BloomBaby · 验收标准 · UAT准入/准出门禁与放行签署链', 4)
ws5.append([])
ws5.append(['门禁类型', '编号', '条件', '责任方/现状']); style_header(ws5, ws5.max_row, 4)
for r in ENTRY:
    ws5.append(['准入', r[0], r[1], r[2] + '｜' + r[3]])
for r in EXIT:
    ws5.append(['准出', r[0], r[1], r[2]])
ws5.append([])
ws5.append(['签署方', '职责', '签署顺序']); style_header(ws5, ws5.max_row, 3)
for r in SIGNERS:
    ws5.append(r)
autowidth(ws5, [10, 9, 92, 40])
wrap_all(ws5, 4)

ws6 = wb.create_sheet('预检结果')
write_title(ws6, '棉朵BloomBaby · 验收标准 · UAT预检结果（基于附件05预演数据，36项）', 10)
ws6.append([])
hdr6 = ['项ID', '类型', '维度', '结果', '关联缺陷']
ws6.append(hdr6); style_header(ws6, ws6.max_row, len(hdr6))
for c in CASES:
    ws6.append([c['id'], '验收用例', f"{c['module']}｜{c['dim']}", c['result'], c['defect'] or '—'])
for c in CHECKS:
    ws6.append([c['id'], '检查项', c['dim'], c['result'], c['defect'] or '—'])
autowidth(ws6, [9, 9, 18, 8, 10])
wrap_all(ws6, 4)
ws6.append([])
concl = [
 ['预检汇总', f"执行36项=24用例+12检查项；用例通过{case_pass}/24={case_pass/24*100:.1f}%（P0通过{p0_pass}/{len(p0)}={p0_pass/len(p0)*100:.1f}%）；检查项达标{chk_pass}/12"],
 ['维度判定', '；'.join(f"{d['id']}{d['passed']}/{d['total']}={d['rate']}%" + ('达标' if d['ok'] else '未达标') for d in DIMS)],
 ['加权总分', f'{WEIGHTED}（≥85总分线通过，但单维度门槛未过）'],
 ['否决触发', 'V4已触发：BUG-01支付重复回调幂等失败（P0）未关闭'],
 ['预检结论', '预检不通过：加权总分89.5≥85但A（90.0<95）/B（87.5<90）/D（75.0<80）/F（75.0<80）四维度未达阈值，且V4触发、存在未关闭P0缺陷1起→不得进入正式UAT'],
 ['整改要求', '①修复BUG-01（P0，回调幂等）/BUG-02（P1，拆单合仓）/BUG-03（P1，错误率优化）；②完成CHK-F2回滚演练（≤10分钟）；③复测A/B维度用例与D/F检查项达阈值后重新预检评审'],
 ['遗留口径', 'BUG-04（P3，iOS样式瑕疵）列入遗留观察可备案；准出时P1遗留≤2且须带规避方案（BUG-02人工合仓/BUG-03队列降级已有临时规避），P0必须关闭'],
]
for r in concl:
    ws6.append(r)
style_header(ws6, ws6.max_row - len(concl) + 1, 2)
autowidth(ws6, [12, 130])

ws7 = wb.create_sheet('KPI核对与口径说明')
write_title(ws7, '棉朵BloomBaby · 验收标准 · 质量目标核对（附件04 KPI vs 附件05预演实测）', 5)
ws7.append([])
hdr7 = ['KPI', '目标', '预演实测', '判定', '说明']
ws7.append(hdr7); style_header(ws7, ws7.max_row, len(hdr7))
for k in KPIS:
    ws7.append([k[0], k[1], k[2], '达成' if k[3] else '未达成', k[4]])
ws7.append(['核对结论', f'{kpi_ok}/10达成', '4项未达成：用例通过率/P0通过率/异常错误率/未关闭P0缺陷', '—', '与预检结论一致：整改复测后重核'])
autowidth(ws7, [24, 12, 26, 8, 70])
wrap_all(ws7, 4)
ws7.append([])
ws7.append(['口径说明', '全部数字可由附件01~05复算：用例与检查项结果见附件05预演明细；维度达标率=通过数/总数×100；加权总分=Σ达标率×权重；否决触发见附件05缺陷清单；KPI目标见附件04'])
wb.save(os.path.join(DEL, '小程序商城结算链路改版验收标准.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    base_date=BASE_DATE,
    cases_total=len(CASES), cases_pass=case_pass, case_pass_rate=round(case_pass / 24 * 100, 1),
    p0_total=len(p0), p0_pass=p0_pass, p0_pass_rate=round(p0_pass / len(p0) * 100, 1),
    checks_total=len(CHECKS), checks_pass=chk_pass,
    smoke_total=len(smoke), smoke_pass=smoke_pass,
    module_dist=mod_n, dim_case_dist={'A': 10, 'B': 8, 'C': 6},
    prio_dist=prio_n, btype_dist=btype_n,
    dims=[{k: d[k] for k in ['id', 'name', 'weight', 'threshold', 'total', 'passed', 'rate', 'score', 'ok']} for d in DIMS],
    weighted_score=WEIGHTED,
    veto_hit=VETO_HIT, precheck_ok=PRECHECK_OK,
    defects=[{k: b[k] for k in ['id', 'priority', 'item', 'title', 'status']} for b in DEFECTS],
    items_n=len(ITEMS), entry_n=len(ENTRY), exit_n=len(EXIT), signers_n=len(SIGNERS),
    kpis=[dict(name=k[0], target=k[1], actual=k[2], ok=k[3]) for k in KPIS],
    kpi_ok=kpi_ok,
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
