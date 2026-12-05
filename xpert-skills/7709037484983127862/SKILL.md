---
name: xpert-7709037484983127862
description: "商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。 触发：核验商品条码唯一性、商品主数据维护工作流、商品主数据专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484983127862"
  s2: "商品主数据维护工作流"
  s3: "核验商品条码唯一性"
  experts: ["AGT-045"]
  source: xpert-answer-pack
---
# 核验商品条码唯一性

> 二级工作流「商品主数据维护工作流」· 三级任务「核验商品条码唯一性」· tid `7709037484983127862` · 隶属专家 AGT-045 · 状态 ready

## 技能说明

商品主数据维护工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品主数据从采集、核验、关联到发布前的全生命周期质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **存量库核查口径正确** — 明确本题是存量商品库条码重用违规排查，不套用新供应商入库批量核验口径；以2026-11-30为基准日并使用附件01–05全量证据
2. **EAN-13格式与校验位复核准确** — 说明EAN-13前12位按1/3交替权重计算校验位，并识别全部4行格式或制式缺陷
3. **一码多物识别完整** — 从条码→商品方向识别5组有效一码多物、11条分配记录，并列出CM-01~CM-05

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

- 本地安装：`cp -r xpert-skills/7709037484983127862 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484983127862/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
