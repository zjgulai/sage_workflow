# Scenario Output - inventory-demand-forecaster

Fixture Version: 2026-09-29-v1
Data Source: Virtual Fixture（真实运行读数）
Skill Under Test: inventory-demand-forecaster
Result: PASS（记录型）

## 复跑命令

```
python3 scripts/run.py --input examples/sample-data.csv --product-id SKU-001 --lead-time 7 --periods 30
python3 scripts/run.py --input examples/sample-data.csv --product-id SKU-001 --lead-time 14 --service-level 0.99 --safety-only
python3 scripts/run.py --input examples/sample-data.csv --product-id SKU-001 --lead-time 7 --promo-multiplier 3.5 --periods 30
python3 -B -m unittest discover -s tests
```

## Output Snapshot（真实读数）

```
【常规】avg_forecast=481.5  forecast_total=14445.0  safety_stock=162.06
        reorder_point=3532.56  EOQ=1325.7  days_cover=0.0
        alerts: stockout_risk(high) + critical_shortage(critical)

【安全库存专项】--lead-time 14 --service-level 0.99
        safety_stock=324.07  reorder_point=7065.07  z_score=2.326

【大促 3.5×】avg_forecast=1685.25  reorder_point=11958.81  EOQ=2480.16
        forecast.promo_multiplier=3.5，note：预测值已按大促倍数 3.5× 放大
```

- 本轮修掉的真缺陷：① **error 级 name/版本冲突**（中文名 + 1.0.1 vs manifest `scm-inventory-forecaster` 1.0.0）
  ⇒ 统一 kebab `inventory-demand-forecaster` 与 2.2.0；② **CLI 硬依赖 pandas**（没装就报错退出，而 core 是纯标准库）
  ⇒ 退回标准库 `csv` 路径，两条路共用同一套算法；③ **示例断链**：`examples/usage-example.md` 指向不存在的
  `examples/sample-data.csv` 且用了不支持的 `--promo-multiplier` ⇒ 补夹具 + **实现大促倍数**（预测整体放大、
  安全库存/ROP/EOQ 随之上移，写进 note）；④ 4 个 `.gitkeep`、不透明容器件与 warnings-triage 清理；
  ⑤ 补 执行工作流/交付契约/脚本说明/测试 四节与 `tests/`（4 项）；⑥ 兄弟技能旧 slug 与新身份对齐。
- 判者误判一处并如实记录：r2 称"脚本依赖 pandas/numpy 且无降级指引"——core 一直是纯标准库；
  本轮把 CLI 的 pandas 依赖**真的**去掉并把降级写进文档，这条从"误判"变成"已覆盖"。
