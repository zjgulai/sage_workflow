---
name: skill-forge
description: |
  Skill 全生命周期流程守门员。当用户要求「把这个工作流沉淀成 skill」「标准化这个 skill」「创建/改进/评估/晋升一个 skill」「盘点 skill 库存」「判断这个 skill 该不该建」「skill-forge」时使用。覆盖立项判定（新建/改进/只留文档/拒绝）、模板套用、L1/L2/L3 分级评估判定、under_review 孵化与晋升门禁的编排。
  不适用：泛泛的 skill 写法教学（用 skill-creator）；只识别「有没有值得沉淀的」（用 skillify）；执行具体创建/评估/优化（用 lute-skills-creator/eval/opt）；修改 lute 仓治理规范本身。
version: "0.1.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge", limitations: ["中文判例需人工适配"] }
  minimax: { status: "bridge", limitations: ["同 gpt"] }
triggers:
  - 沉淀成 skill
  - 标准化 skill
  - skill 全生命周期
  - 盘点 skill 库存
  - skill 晋升 / 退役判定
---

# Skill Forge — 生命周期流程守门员

权威规范：`docs/workflows/skill-lifecycle-workflow.md`（下称「工作流文档」）。本 skill 只做**判定与编排**，不复制执行细节——判定细则见 `references/intake-grading.md`。

## 0. 与相邻组件的边界（防触发竞争）

| 场景 | 走谁 |
|---|---|
| 「这个会话做的事值不值得沉淀」 | `skillify`（识别层） |
| 「怎么写 SKILL.md / 怎么跑 eval 基建」 | `skill-creator`（通用方法论） |
| 「按我们的标准，这个 skill 该怎么立项、验收、归档」 | **本 skill** |
| 实际写代码、跑 validate-skill.py、跑 eval/opt | `lute-skills-creator` / `lute-skills-eval` / `lute-skills-opt` |

判定顺序：先问「值不值得沉淀」（skillify 的事）→ 再问「按本仓标准怎么走」（本 skill）→ 最后才动手执行（creator/eval/opt）。

## 1. 立项判定（每次请求先走这步）

对「新建/改进/评估某个 skill」的请求，按四选一输出结论并记录理由：

1. **新建** — 满足：可重复、步骤稳定、成功标准可描述、无现存 skill 覆盖 → 进 `under_review_skill/` 孵化。
2. **改进** — 已有 skill 存在但有缺陷/坑点 → 走该 skill 的迭代路径（retro 回流），不新建平行版本。
3. **只留文档** — 一次性/强个人化/成功标准不可描述 → 落 `docs/` 或项目 notes，不进 skill 体系。
4. **拒绝** — 与现有 skill 高度重叠且无增量，或触发边界无法写清 → 说明理由后终止。

细则与判例：`references/intake-grading.md` §立项判定。

## 2. 编排流程（判定通过后）

```text
立项判定 → 定类型(流水线/工具/知识) → 套模板(§3 工作流文档) → 判评估级(L1/L2/L3)
→ 落 under_review_skill/<name>/ → 真实任务试跑 → 晋升门槛核验 → skills/ 或回炉/淘汰
```

- **模板**：最小必需 + 按类型骨架，见工作流文档 §3。
- **评估级**：按「可机判性 × 复用频率 × 环境依赖」三轴判 L1（客观 eval）/ L2（真实任务验证）/ L3（轻量人工），见工作流文档 §4 与 `references/intake-grading.md` §分级判定。判级结论必须写入 skill 的 README 晋升条件。
- **执行委派**：需要 eval 基建时调用 `lute-skills-eval`（六维评分 ≥85）与 `lute-skills-opt`；需要创建执行时调用 `lute-skills-creator`。本 skill 不内嵌其方法论。
- **盘点**：仓内+外部两层盘点的口径与判定标准见 `references/intake-grading.md` §盘点判定；盘点报告落 `docs/reviews/`。

## 3. 晋升与退役门禁（复述自权威源，不改写）

- 晋升：`under_review_skill/README.md` 门槛 + `validate-skill.py --strict` 0 warning + eval score ≥85。L2 级 skill 以「真实任务端到端跑通 + retro 记录」替代 evals.json，但仍须过结构校验。
- 退役：按 `docs/skill-deprecation.md`，迁 `archive/` 不删除。
- **诚实红线**：未跑过真实任务的 skill 不得标「已验证」；孵化期 skill 不得在 description 宣称正式能力。

## 4. 交付物检查（收尾必做）

- [ ] SKILL.md frontmatter 齐全（name kebab-case / description 含触发词+不适用 / version / complexity / compatibility / triggers）
- [ ] 正文无第二人称、imperative voice；复杂度与字数匹配（minimal<2000 / standard<4000 / complex<8000）
- [ ] `validate-skill.py --strict` 0 warning；README + `.skill-meta/manifest.yaml` 就位
- [ ] 评估级判定与理由写入 README 晋升条件
- [ ] 上线 checklist（工作流文档 §6）逐项核销

## 5. 当前孵化状态（自举说明）

本 skill 自身处于 `under_review_skill/` 孵化期，按 L3 轻量人工评估验收：以「真实立项请求跑通本流程」为试跑证据，晋升条件见 README。
