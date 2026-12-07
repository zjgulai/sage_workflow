# Scenario Input - inventory-demand-forecaster

Fixture Version: 2026-09-29-v1（本地夹具，随包分发）
Fixture Path: `examples/sample-data.csv`（30 行 `date,quantity`）

## Prompt

`拿这 30 天的销量帮我算：按 7 天补货周期、95% 服务水平，该备多少安全库存、再订货点是多少？如果是大促，按 3.5 倍备货再看一遍。`

## Data Slice

- 30 天日销量，均值 ≈481.5，波动 415–540
- 预设结论：`--lead-time 7` → 安全库存 162.06、ROP 3532.56、EOQ 1325.7；
  `--promo-multiplier 3.5` → 预测均值 ×3.5（1685.25），ROP 随之升到 11958.81
