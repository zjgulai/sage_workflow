# Acceptance Checklist - tech-pack-generator

- [x] 使用随包规格夹具（硅胶辅食碗），可复跑
- [x] 读数来自 `scripts/run.py` 真实运行（DFM 6 / 合规 16 / BOM 2，风险摘要指向脱模）
- [x] 标注 Data Source: Virtual Fixture
- [x] **CLI 直跑可用**（双兼容导入回归）；缺文件 → 退出码 1、无裸 traceback
- [x] **DFM 回填真实规格值**（已给值不再报 not specified；拔模按硅胶 3° 阈值）
- [x] **身份一致**：SKILL.md / manifest / 目录名统一为 `tech-pack-generator`
- [x] 可进入下一轮优化/复测
