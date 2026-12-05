---
name: xpert-7709037467471466276
description: "本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。 触发：筛选本地补贴对象、本地补贴与活动工作流、补贴策略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471466276"
  s2: "本地补贴与活动工作流"
  s3: "筛选本地补贴对象"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 筛选本地补贴对象

> 二级工作流「本地补贴与活动工作流」· 三级任务「筛选本地补贴对象」· tid `7709037467471466276` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SEL-01~06 多级规则执行顺序与逻辑完整性** — 严格按 SKU级前置SEL-01 → 合规效期SEL-02 → 头程在途截点与覆盖SEL-03 → 多币VAT净贡献SEL-04 → 站点评分与ML-MX重价SEL-05 → 站点排序截断SEL-06 顺序执行，输出入选/备选/排除三级判定
2. **SEL-01 SKU级前置淘汰判定准确** — 精确识别并全站点淘汰2个SKU（共6单元）：BB-1100（退货率8.6%>8.0%且上期ROI 1.05<1.20）与 CM-Winter（季节高库龄风险="是"且退货率9.2%>8.0%），其余13个SKU（39单元）进入站点级筛选
3. **SEL-02 合规认证效期与效期敏感品批次双门禁准确** — 对39单元核验证书状态="有效"且剩余>=150天，且对效期敏感品="是"核验批次剩余保质期>=12个月；精确拦截U-25 TP-02@AMZ-UK（UKCA剩余115天<150天）、U-37 FM-02@ML-MX（NOM-003待取证0…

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

- 本地安装：`cp -r xpert-skills/7709037467471466276 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471466276/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
