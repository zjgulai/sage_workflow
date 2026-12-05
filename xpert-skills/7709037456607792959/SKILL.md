---
name: xpert-7709037456607792959
description: " 触发：分配部门经营指标、经营目标与绩效复盘工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456607792959"
  s2: "经营目标与绩效复盘工作流"
  s3: "分配部门经营指标"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 分配部门经营指标

> 二级工作流「经营目标与绩效复盘工作流」· 三级任务「分配部门经营指标」· tid `7709037456607792959` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **公司目标桥接与净销售口径正确** — 净销售=新客94,500,000-3,150,000-1,350,000+老客100,800,000-3,360,000-1,440,000=186,000,000元；毛利=186,000,000-117,420,000=68,580,00…
2. **五部门横向指标分解完整** — 商品/供应链/营销/海外运营/财务各7项：结果3、过程2、否决2；共35项=结果15+过程10+否决10
3. **新品范围与缺货损失口径处理正确** — 新品=42,000,000-2,000,000=40,000,000元；缺货损失GMV 2,800,000元用于否决门槛，损失毛利1,032,387.10元仅作敏感性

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

- 本地安装：`cp -r xpert-skills/7709037456607792959 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456607792959/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
