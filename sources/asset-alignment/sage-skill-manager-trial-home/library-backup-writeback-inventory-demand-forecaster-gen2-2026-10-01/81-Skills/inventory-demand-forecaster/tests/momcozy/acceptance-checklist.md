# Acceptance Checklist - inventory-demand-forecaster

- [x] 使用统一虚拟夹具（`examples/sample-data.csv`，随包分发、可复跑）
- [x] 读数来自 `scripts/run.py` 真实运行（常规 / 安全库存专项 / 大促倍数三条路径）
- [x] 标注 Data Source: Virtual Fixture
- [x] **无 pandas 也能跑**（标准库 csv 兜底），且文档写明两条路
- [x] 示例里的每条命令都真的能执行（夹具存在、`--promo-multiplier` 已实现）
- [x] `tests/test_forecaster.py` 4 项断言钉死（含双形态输入与错误路径）
- [x] 可进入下一轮优化/复测
