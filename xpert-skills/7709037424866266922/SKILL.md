---
name: xpert-7709037424866266922
description: " 触发：评估设施安全等级、设施与作业安全治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037424866266922"
  s2: "设施与作业安全治理工作流"
  s3: "评估设施安全等级"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 评估设施安全等级

> 二级工作流「设施与作业安全治理工作流」· 三级任务「评估设施安全等级」· tid `7709037424866266922` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评分口径与数据勾稽正确** — 明确评估范围9家在营（F10冷链仓在建不评级）、六维权重25/20/15/15/15/10合计100、维度得分=100-Σ检查项扣分、加权总分=Σ(维度得分×权重)/100按0.001精确值判定、展示值四舍五入至0.1；附件04的216行检…
2. **加权总分数值准确** — 9家加权总分精确值：华东仓90.400、华南仓80.300、华北仓79.800、分拣中心70.300、上海旗舰店91.200、深圳社区店89.900、南京江宁店85.600、杭州滨江店89.950、成都体验店69.800；每个总分可由维度得…
3. **等级判定正确且边界规则应用完整** — 等级分布：A优秀×2（华东仓90.400、上海旗舰店91.200）、B良好×4（华南仓80.300、深圳社区店89.900、南京江宁店85.600、杭州滨江店89.950）、C合格×2（华北仓79.800、分拣中心70.300）、D不合格×…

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

- 本地安装：`cp -r xpert-skills/7709037424866266922 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037424866266922/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
