---
name: xpert-7709037310394437430
description: "转化率优化工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「页面流量与行为数据就绪」启动，编排漏斗分析、转化障碍识别、实验假设制定与复盘验证的原子Skill，交付可量化、可验证的页面转化优化结论。 触发：识别页面转化障碍、转化率优化工作流、CRO专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037310394437430"
  s2: "转化率优化工作流"
  s3: "识别页面转化障碍"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 识别页面转化障碍

> 二级工作流「转化率优化工作流」· 三级任务「识别页面转化障碍」· tid `7709037310394437430` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

转化率优化工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「页面流量与行为数据就绪」启动，编排漏斗分析、转化障碍识别、实验假设制定与复盘验证的原子Skill，交付可量化、可验证的页面转化优化结论。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **分析口径与范围控制正确** — 以2025-11-10~11-16为窗口、2025-11-17为报告基准日；范围限定首页/分类导航/站内搜索/活动落地页的发现→浏览→加购；明确发现、浏览、加购、搜索零结果率的分母，百分比6位小数
2. **漏斗分层与基准比对正确** — 分设备×入口页比较：移动端活动落地页浏览率40.570200% vs 48.000000%、加购率4.245600% vs 6.000000%；相对差-15.478800%与-29.240000%，判重大断点；移动端分类/搜索为次级断点，P…
3. **移动端活动页证据链完整** — 用模板对照和性能/UX信号共同证明：LP-BF-hero-v3浏览率38.278100%、加购率3.774800%，LP-BF-list-v2为45.064900%、5.168800%；v3 LCP p75=4.8秒、hero图2,860K…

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

- 本地安装：`cp -r xpert-skills/7709037310394437430 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037310394437430/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
