---
name: xpert-7709037458022059817
description: " 触发：生成隐私影响评估、消费者与数据合规工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458022059817"
  s2: "消费者与数据合规工作流"
  s3: "生成隐私影响评估"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 生成隐私影响评估

> 二级工作流「消费者与数据合规工作流」· 三级任务「生成隐私影响评估」· tid `7709037458022059817` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **强制评估触发判定正确** — 按PIA-R-01逐项判定12项处理活动：命中9项（T1×4=P01/P06/P09/P10，T2×4=P05/P06/P07/P08，T3×2=P04/P12，T4×1=P12，T5×2=P06/P08）；未命中P02/P03/P11
2. **敏感与未成年人字段识别完整** — 识别敏感个人信息5个（F06宝宝出生日期/F20月龄段标签/F22健康推断标签/F27健康咨询记录/F29身份验证件）与未成年人相关5个（F05/F06/F07/F20/F22）
3. **最小必要缺口判定正确** — 识别3项必要性缺口：F10通讯录/F11相册越权权限申请、F22健康推断标签超出必要范围、F29身份验证件收集超出核验必要；给出裁剪/下线/最小化处置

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

- 本地安装：`cp -r xpert-skills/7709037458022059817 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458022059817/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
