# Intake & Grading 细则（skill-forge）

权威流程见 `docs/workflows/skill-lifecycle-workflow.md`；本文件只放判定操作细则，防止 SKILL.md 臃肿。

## 立项判定细则

### 值得沉淀的四个必要条件（同时满足才进 skill 体系）

1. **可重复**：同类任务会再来，不是一次性应急。
2. **步骤稳定**：流程骨架不随输入剧变；输入变化的是参数不是结构。
3. **成功标准可描述**：能写出机器或人工可核验的完成判据（QA 口径、checklist、阈值）。
4. **无覆盖**：检索 `skills/`、`under_review_skill/`、`core_skills_library/` 与外部常用目录后无等价 skill；有等价物则转「改进」判定。

### 反向判例（应判「只留文档」或「拒绝」）

- 一次性迁移/补数据脚本：用完即弃，留 commit message 即可。
- 强个人偏好的写作风格：可复现性低，留 notes 模板更诚实。
- 与 `lute-skills-creator` 方法论 80% 重叠的「skill 写作助手」：无增量，拒绝并说明。
- 需要外部付费 API 且无 fallback 的 skill：先补 fallback 设计再立项。

## 分级评估判定（三轴）

| 轴 | 问法 | 倾向 |
|---|---|---|
| 可机判性 | 输出能否用脚本断言对错（文件结构/数值勾稽/格式校验） | 能 → L1 |
| 复用频率 | 每周/月会用几次 | 高频+可机判 → L1；低频 → L2/L3 |
| 环境依赖 | 是否绑死特定项目路径/账号/数据 | 强依赖 → L2（真实任务验证） |

- **L1 客观 eval**：输出可机判 → evals.json + with/without baseline + benchmark，走 `lute-skills-eval` 六维评分。
- **L2 真实任务验证**：流水线型/项目型/强环境依赖 → 真实任务端到端跑通 + retro 记录即验收（xpert-wave-runner 案例）。
- **L3 轻量人工**：主观质量型（写作/设计/判断类）→ 2-3 个测试 prompt 人工验收 + checklist。

判级存疑时取**更低**一级（宁可少验不错验），并在 README 注明理由。

## 盘点判定（两层）

### 仓内层（存量治理）

数据源：`layout/skills_structure.csv` + 文件系统扫描。每 skill 记录：name、目录层级（skills/under_review/core_skills_library/archive）、有无 README/.skill-meta/references/tests、complexity、最近 git 变更。输出健康度统计与缺件清单到 `docs/reviews/`。

### 外部层（收编候选队列）

扫描目录：`~/.claude/skills/`、`~/.agents/skills/`、`~/.config/devin/skills/`、`~/.codex/skills/`、`~/.copilot/skills/`、各项目 `.devin/skills/` 与 `.claude/skills/`。

**自创判定**（满足任一即候选）：
- description 为中文业务场景描述（非通用英文教程腔）
- SKILL.md/正文引用自有项目（xpert、sage、mkt53、superset、dws、getnote、lark、voc 等）
- 在 `~/ai-now/` skills 库存有对应记录
- 同目录有配套 retro/脚本/数据产物

第三方安装包（无上述特征）不盘点。候选逐个过立项判定四条件，产出「待收编 → under_review」队列；已在用的高频自创 skill 优先排期。

## 晋升核验清单（skill-forge 收尾用）

- [ ] `validate-skill.py --strict` 0 warning
- [ ] README 晋升条件已按评估级填写（L1 写 evals/baseline 要求；L2 写真实任务+retro；L3 写人工验收记录）
- [ ] description 触发词实测：用 2-3 个自然语言请求验证能命中、不误伤相邻 skill
- [ ] 上线 checklist（工作流文档 §6）逐项核销
