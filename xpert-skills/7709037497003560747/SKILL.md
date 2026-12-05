---
name: xpert-7709037497003560747
description: "供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。 触发：核验供应商合规资质、供应商准入工作流、供应商质量工程师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497003560747"
  s2: "供应商准入工作流"
  s3: "核验供应商合规资质"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 核验供应商合规资质

> 二级工作流「供应商准入工作流」· 三级任务「核验供应商合规资质」· tid `7709037497003560747` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与规则基线正确** — 覆盖10家供应商、13份报告、19个供货批次；正确引用GB 4806.1-2016、GB 4806.7-2023、GB 9685-2016（塑料件）与GB 4806.1-2016、GB 4806.11-2016、GB 9685-2016（硅…
2. **许可证真实性与证载范围勾稽正确** — 官方有效9/10；FCM-07登记库无此证号且二维码/模板异常→V1；FCM-05证载范围仅普通塑料餐饮具、未覆盖婴幼儿奶瓶→V2；申报证载文本全覆盖9/10，官方有效且范围全覆盖8/10
3. **报告标准适用与实验室资质核验正确** — 13份报告CMA有效13/13、CNAS有效12/13；R0401缺CNAS认可→补正；标准完整12/13，R0301缺GB 4806.7-2023→补正；报告真伪与印章核验均通过

## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/7709037497003560747 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497003560747/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
