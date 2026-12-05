---
name: xpert-7709037536354946859
description: " 触发：记录客户服务过程、客户咨询处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536354946859"
  s2: "客户咨询处理工作流"
  s3: "记录客户服务过程"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 记录客户服务过程

> 二级工作流「客户咨询处理工作流」· 三级任务「记录客户服务过程」· tid `7709037536354946859` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **记录范围与工单粒度完整** — 覆盖12通会话并生成12张工单；明确总轮次72轮、客户/客服各36轮；渠道分布天猫3/京东3/抖音2/小程序3/Amazon EU 1；不得合并或遗漏会话
2. **客户诉求与情绪轨迹提取正确** — 12通会话均有主诉求和次诉求；情绪初始强度高4/中5/低3，结束强度中3/低9；识别DIA-03/04/09结束后仍为中强度残留
3. **承诺与待办拆分正确** — 提取客服承诺17项并识别1项违规承诺（DIA-04当天退款到账）；待办24项，责任方分布客户10/客服或专员12/仓库1/系统1；一项一行且有时限/状态/来源轮次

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

- 本地安装：`cp -r xpert-skills/7709037536354946859 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536354946859/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
