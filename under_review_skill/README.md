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
| lute-skills-security-validator | review | Skill 安装、晋升、入库前的安全审计能力；源自 2026-06-02 跨境电商 AI skills 日报中的 SkillSpector 风险提示，先在孵化区验证。 |
| skill-forge | incubating | Skill 生命周期立项守门员（新建/改进/只留文档/拒绝四选一），2026-12-05 新建。 |
| xpert-wave-runner | incubating | xpert 标注答案包波次编排器，L2 真实任务验证级，2026-12-05 迁入孵化。 |
| opinion-impact-level-checklist | incubating | 舆情影响定级输出完整性 checklist（0.1.2）；双臂评测已执行且独立收益可证（candidate 11/11 vs no_skill 6/11），eval-opt 闭环修复转介缺口一轮，待晋升裁决。见 eval/reports/2026-12-11-checklist-promotion-evals.md。 |
| crisis-statement-approval-checklist | incubating | 危机口径审批发布前核验 checklist（0.1.3）；双臂评测已执行且独立收益可证（candidate 13/14 vs no_skill 8/14），eval-opt 闭环修复转介缺口一轮，待晋升裁决。见 eval/reports/2026-12-11-checklist-promotion-evals.md。 |

## 维护原则

- 优先保留真实使用中验证有效的内容
- 避免把偶发技巧过早固化为正式规范
- 先追求可用和可迭代，再追求完整和发布级包装
