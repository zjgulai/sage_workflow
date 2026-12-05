---
name: xpert-7709037425340043044
description: "转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。 触发：分析用户转化漏斗、转化率优化工作流、CRO数据分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425340043044"
  s2: "转化率优化工作流"
  s3: "分析用户转化漏斗"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 分析用户转化漏斗

> 二级工作流「转化率优化工作流」· 三级任务「分析用户转化漏斗」· tid `7709037425340043044` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **漏斗口径与总账勾稽正确** — 明确会话级严格嵌套五级漏斗与存量用户口径：原始商详会话1,338,900剔除游客96,400/新客58,200/爬虫12,800/跨境21,500后有效F0=1,150,000；逐级362,121/201,276/179,657/136,6…
2. **逐级CVR与双周对比计算正确** — 计算大促周环节CVR：加购31.49%、提交55.58%、发起支付89.26%、支付成功76.05%、整体11.88%；基线周27.32%/53.31%/91.66%/79.85%/10.66%；差值+4.17/+2.27/-2.40/-3…
3. **渠道×设备交叉分层正确** — 给出5渠道×2设备共10单元格：移动端F0占86.4%（994,060）整体12.14%、支付成功率76.65%；PC网页155,940会话支付成功率71.83%垫底、低移动端4.82pp；各渠道F0/整体CVR正确（自然34.0%/11.…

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

- 本地安装：`cp -r xpert-skills/7709037425340043044 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425340043044/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
