---
name: xpert-7709037530175557395
description: "转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。 触发：分析用户转化漏斗、转化率优化工作流、CRO数据分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037530175557395"
  s2: "转化率优化工作流"
  s3: "分析用户转化漏斗"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 分析用户转化漏斗

> 二级工作流「转化率优化工作流」· 三级任务「分析用户转化漏斗」· tid `7709037530175557395` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

转化率优化工作流是“广告投放与用户增长”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键漏斗转化异常”启动，编排原子Skill并交付“形成经实验验证的转化改进”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **漏斗口径与总账勾稽正确** — 明确五级漏斗定义、严格嵌套、T+14闭合观察和有效注册口径；说明原始注册46,059剔除1,059后F0=45,000，且120行明细与cohort/渠道/设备/组别汇总闭合
2. **逐级CVR与月度对比计算正确** — 计算11月CVR：73.88%、85.06%、40.20%、66.47%、整体16.79%；10月：69.10%、84.41%、36.14%、62.66%、整体13.21%；说明11月整体+3.58pp、注册量+5.6%、首单数+34.3%
3. **注册周cohort诊断正确** — 列出W1~W5整体CVR 17.30%/17.49%/16.91%/14.68%/19.67%；识别W4注册12,800最高但整体低于月均值2.11pp且激活70.51%严重偏弱；识别W5为2天短cohort但T+14闭合、效率最高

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

- 本地安装：`cp -r xpert-skills/7709037530175557395 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037530175557395/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
