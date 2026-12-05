---
name: xpert-7709037526643658515
description: " 触发：监控指标数据质量、指标体系与经营看板工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526643658515"
  s2: "指标体系与经营看板工作流"
  s3: "监控指标数据质量"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 监控指标数据质量

> 二级工作流「指标体系与经营看板工作流」· 三级任务「监控指标数据质量」· tid `7709037526643658515` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **六维权重与24条DQC规则口径正确** — 准确遵循附件01六维权重（完整性20/及时性15/准确性20/一致性20/唯一性15/有效性10，总分100）及24条DQC规则（DQC-01~DQC-24）的阈值、严重级（P0/P1/P2）与货币基准（USD/CNY=7.10、EUR/C…
2. **及时性与完整性维度复算准确** — 准确复算完整性实得10/20分（50.0%，通过2/4：DQC-02/03 PASS；失败2/4：DQC-01空值率4.33%、DQC-04填充率93.70%）与及时性实得6/15分（40.0%，通过2/4：DQC-07 -5分钟、DQC-…
3. **唯一性与有效性维度复算准确** — 准确复算唯一性实得9/15分（60.0%，通过3/4：DQC-18/19/20 PASS；失败1/4：DQC-17重复312/42,500=0.73%）与有效性实得4/10分（40.0%，通过2/4：DQC-23/24 PASS；失败2/4…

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

- 本地安装：`cp -r xpert-skills/7709037526643658515 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526643658515/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
