---
name: xpert-7709037442859765567
description: "客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill完成反馈归集、指标核算、问题识别与改进建议，交付可复核的客户体验洞察结果。 触发：评估体验问题影响、客户体验洞察工作流、客户体验专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442859765567"
  s2: "客户体验洞察工作流"
  s3: "评估体验问题影响"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 评估体验问题影响

> 二级工作流「客户体验洞察工作流」· 三级任务「评估体验问题影响」· tid `7709037442859765567` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill完成反馈归集、指标核算、问题识别与改进建议，交付可复核的客户体验洞察结果。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **数据窗口与对照组口径正确** — 明确基线期2026-01-12~02-08（28天）vs事件期2026-02-09~03-08（28天），事件期拆分早期/延续期，尾随期不计入对比；对照组=FF-1101/FF-1103/FF-1104同品类未受影响SKU
2. **评论口碑指标复算正确** — FF-1102差评率17.9%→62.9%、低星率6.5%→44.0%、平均星级4.23→2.82、口感词评论日均0.25→3.00（12.0x）；对照组差评率18.6%→19.5%平稳；超额恶化+44.0/+36.4pct
3. **客服工单与NPS指标复算正确** — FF-1102工单日均4.04→10.36（2.57x）、口感标签占比33.3%→92.9%（+59.6pct）、NPS贬损率18.9%→57.5%（超额+41.9pct）、NPS值38.3→-34.0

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

- 本地安装：`cp -r xpert-skills/7709037442859765567 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442859765567/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
