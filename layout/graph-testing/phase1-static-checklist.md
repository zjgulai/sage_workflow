# Phase 1 静态一致性检查清单

- [x] 节点存在性校验（图谱节点 vs `skills/*/SKILL.md`）
- [x] 同名 Skill 跨图谱复杂度冲突检查
- [x] 依赖端点存在性校验（edge from/to，含代号归一化）
- [x] hard dependency 断裂检查
- [x] 路由 entry/next 节点存在性校验
- [x] 路由条件可判定性初筛

## 统计
- 节点总数：71
- 边总数：84
- 路由规则行数：17
- skills 目录技能数：76
