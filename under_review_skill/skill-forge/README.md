# skill-forge

Skill 全生命周期流程守门员（meta-skill）。判定「值不值得沉淀、按什么标准走、验收到什么程度」，编排 `docs/workflows/skill-lifecycle-workflow.md` 定义的完整流程。

## 定位

- **不是** skill 写法教师（那是 `skill-creator`），**不是**会话沉淀识别器（那是 `skillify`），**不是**执行器（那是 `lute-skills-creator`/`eval`/`opt`）。
- 本 skill 回答：立项判定（新建/改进/只留文档/拒绝）、类型模板、L1/L2/L3 评估分级、孵化晋升门禁、盘点口径。

## 评估级

L3 轻量人工——meta-skill 本身以「真实立项请求跑通流程」为试跑证据验收。

## 晋升条件（under_review → skills/）

- [ ] ≥1 个真实立项/评估请求端到端跑通并留记录
- [ ] description 触发实测：命中目标场景、不与 skillify/skill-creator 误触发
- [ ] `validate-skill.py --strict` 0 warning
- [ ] `lute-skills-eval` score ≥ 85

## 退役条件

- 生命周期工作流文档废弃或被替代规范覆盖 → 归档 `archive/`。
