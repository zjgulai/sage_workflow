【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】

# 字段变更血缘影响分析报告 · 作答摘要（CR-2025-11-001，基准日2025-11-10）

## 一、变更与正向血缘遍历

变更源：AS-09.cost_price 拆分为 cost_fob/freight_inbound/duty_tax + 新增 landed_cost（约1,930个在售SKU，约1,150个到岸口径/约780个FOB口径混用，2025-12-01生效）。

成本链正向遍历（LT-02，4条作业边）：
AS-09.cost_price →(JOB-E07)→ AS-27.cost_price →(JOB-E23)→ AS-36.unit_cost →(JOB-E33)→ AS-41.unit_cost；AS-36.gross_margin_rate →(JOB-E33)→ AS-41.gross_margin_rate。

## 二、直接影响 vs 资产内派生影响（LT-04）

- **直接影响**：AS-27.cost_price、AS-36.unit_cost、AS-41.unit_cost（及RPT-14直连cost_price）。
- **资产内派生**：AS-36内 cogs=unit_cost×units_sold、gross_margin_rate=(revenue−cogs)/revenue 视为受影响并继续传导 → AS-41.gross_margin_rate 为两跳派生传导。
- **不受影响字段**：价格/收入/SKU/状态链（FE-05~11）与成本链正交，如AS-36.stock_turn_days/sell_through_30d/return_rate_qty、AS-41.unit_price/revenue_usd。

## 三、影响报表（15份逐一判定，LT-03）

**受影响3份**：
- RPT-03 商品分析-动销看板（AS-41：unit_cost+gross_margin_rate）；
- RPT-15 财务毛利月报（AS-36：unit_cost/cogs/gross_margin_rate）；
- RPT-14 价格监控看板（AS-09：cost_price直连）。
**不受影响12份**：RPT-01/02/04/05/06/07/08/09/10/11/12/13 均不消费成本链字段（动销率虽权威资产为AS-36但公式不含成本，属指标侧边界）。

## 四、影响指标（13项逐一判定，附件04公式为准）

**受影响5项**：毛利率、商品成本COGS、库存成本（公式含unit_cost/cogs）；促销毛利校验、定价底价（依赖新增landed_cost口径）。
**不受影响8项**：GMV、净收入、结算净收入、退货率、动销率、客单价AOV、ROAS、CSAT。

## 五、未登记直连链路风险（LT-05）

- **RISK-01**：RPT-14价格监控看板直连AS-09（price_usd;cost_price;promo_price）无ETL作业支撑，跨商品/订单域拼接——cost_price拆分后三字段失效/口径混乱，血缘遍历无法覆盖；建议改造为landed_cost直连或补登ETL链路。
- **RISK-02**：landed_cost字段在血缘登记表无边（LT-01字段映射缺失=血缘不完整），促销毛利校验/定价底价公式已引用；实施时须补登 cost_fob+freight_inbound+duty_tax→landed_cost 边。
- 提示：RPT-05手工Excel、RPT-12 Redis缓存不消费成本字段，不列入本次成本变更风险。

## 六、迁移与重述建议（2025-12-01前）

1. AS-09字段迁移+约1,930 SKU历史成本回填（两套口径分别映射）；2. JOB-E07/E23/E33下游统一改landed_cost口径；3. AS-36/AS-41历史数据按新口径重述防毛利率趋势断裂；4. 11-24~12-01新旧口径双跑校验；5. RPT-14改造与链路补登；6. 5项指标公式口径更新+landed_cost血缘边补登；7. 受影响报表字段映射更新与15份报表回归。

## 七、汇总统计

受影响资产4个 / 报表3份 / 指标5项；不受影响报表12份 / 指标8项；未登记链路风险1条+1项血缘不完整。全部判定可由附件01~05按LT-01~06独立复算。
