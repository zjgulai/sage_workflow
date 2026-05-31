# under_review_skill

`under_review_skill/` 是本仓库的预发布试验区，用来存放仍在试跑、验证、优化和迭代中的 skill。

这里的 skill 不直接视为正式发布版本。它们可以先在真实使用场景中连续跑几天，观察触发效果、输出质量、信息密度、稳定性和可复用性，再决定是否进入 `skills/` 目录做正式发布。

## 目录定位

- `under_review_skill/`：预发布孵化区，允许快速试验和连续迭代
- `skills/`：正式发布区，要求通过标准工作流和质量检查

## 适用场景

- 新 idea 刚成型，需要先验证是否值得做成 skill
- description 还需要试跑，观察是否 undertrigger 或 overtrigger
- 主 workflow 已有雏形，但 references / examples / DoD 还要继续打磨
- 需要先在真实任务里连续迭代几天，再决定是否发布

## 预发布工作流

1. 在 `under_review_skill/` 下创建独立文件夹，目录名与 skill 的 `name` 保持一致
2. 先补最小可用版本：`SKILL.md`
3. 按需增加 `references/`、`examples/`、`README.md`、`.skill-meta/`
4. 在真实任务中连续试跑，记录触发是否准确、输出是否稳定、是否真正提升效率
5. 根据试跑结果迭代 description、workflow、report template 和 examples
6. 连续迭代数天后，再决定是否迁移到 `skills/` 并走正式评估与发布流程

## 晋升到正式发布区的建议门槛

- 单一职责清晰，一句话能说清做什么和不做什么
- description 足够具体，触发稳定
- 核心 workflow 经真实任务验证，不依赖临时解释
- 至少有 1 个高质量 example 和一组可复用 eval prompts
- 通过 `lute-skills-eval` 的内容评估
- 迁移后可接 `lute-skills-opt` 做进一步优化

## 当前孵化中的 skills

| Skill | 状态 | 说明 |
|---|---|---|
| `company-research` | under_review | 公司级研究与尽调候选 Skill，验证 source tier、交叉验证、confidence、L1-L4 深度分级是否具备独立入库价值。 |
| `cross-border-product-selection` | under_review | SKU 级跨境选品采集候选 Skill，验证 detail-page-first、variant 展开、图片 URL 校验和 JSON/CSV 硬校验是否具备独立入库价值。 |
| `da-ecommerce-ml-modeling-advisor` | under_review | 电商业务建模顾问候选 Skill，验证业务问题到标签、特征、模型选择、验证指标、解释监控和业务动作的方案设计能力。 |

## 维护原则

- 优先保留真实使用中验证有效的内容
- 避免把偶发技巧过早固化为正式规范
- 先追求可用和可迭代，再追求完整和发布级包装
