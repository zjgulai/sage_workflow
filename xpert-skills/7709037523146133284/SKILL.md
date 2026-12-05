---
name: xpert-7709037523146133284
description: " 触发：配置会员权益规则、会员体系与权益工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523146133284"
  s2: "会员体系与权益工作流"
  s3: "配置会员权益规则"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 配置会员权益规则

> 二级工作流「会员体系与权益工作流」· 三级任务「配置会员权益规则」· tid `7709037523146133284` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **站点会员规模与分层数据正确** — 6站点活跃会员合计500,000人（US180,000/EU-DE120,000/UK60,000/MX80,000/TH40,000/AE20,000）；L1=292,000/L2=151,000/L3=57,000；注册未激活90,00…
2. **等级规则全链完整且口径可执行** — 升级=每月1日评估滚动12月含税消费额≥门槛→次月1日生效；保级=每年1月15日考核上年1~12月（≥门槛保级/≥保级线宽限/<保级线降级）3月1日生效；降级每次最多一级、L1→L0；权益自生效月按新等级
3. **权益目录与等级映射正确** — B1~B8权益定义完整；B1 L1=4/L2=8/L3=12张每年；B2全等级1张/年×系数1.0/1.5/2.0；B3 L2=2包/L3=4包每年；B4倍率1.2x/1.5x/2.0x；B5~B8适用等级与规则正确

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

- 本地安装：`cp -r xpert-skills/7709037523146133284 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523146133284/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
