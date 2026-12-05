---
name: xpert-7709037502480305974
description: " 触发：优化客户触达频次、客户生命周期运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502480305974"
  s2: "客户生命周期运营工作流"
  s3: "优化客户触达频次"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 优化客户触达频次

> 二级工作流「客户生命周期运营工作流」· 三级任务「优化客户触达频次」· tid `7709037502480305974` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **数据清洗与覆盖正确** — 识别并剔除TEST-001~008内部测试账号8行，有效客户3,600人；分群600/900/1,100/500/300/200合计3,600；等级普通1,825/银卡1,118/金卡509/铂金148
2. **合并触达量计算正确** — T=SMS+Push+企微+邮件营销触达合计；全池120,424次（15,519/57,285/18,036/29,584）；交易类触达9,165次不计入；T>36判硬超限共1,114人
3. **疲劳度评分正确** — FS=6×SMS+4×企微+1.5×Push+1×邮件−min(40,2×点击+4×购买)+50×退订+30×屏蔽+80×投诉；全池均值66.0、最高259.5；负反馈退订90/屏蔽209/投诉12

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

- 本地安装：`cp -r xpert-skills/7709037502480305974 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502480305974/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
