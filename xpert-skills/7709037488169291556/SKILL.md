---
name: xpert-7709037488169291556
description: "店铺页面运营工作流是「独立站/店铺装修与大促组件」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销活动方案承接、组件类型与投放位配置、折扣与人群策略落地、预算与合规校验的完整链路。 触发：配置店铺营销组件、店铺页面运营工作流、独立站运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488169291556"
  s2: "店铺页面运营工作流"
  s3: "配置店铺营销组件"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 配置店铺营销组件

> 二级工作流「店铺页面运营工作流」· 三级任务「配置店铺营销组件」· tid `7709037488169291556` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

店铺页面运营工作流是「独立站/店铺装修与大促组件」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销活动方案承接、组件类型与投放位配置、折扣与人群策略落地、预算与合规校验的完整链路。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **组件实例覆盖完整** — 输出14个组件实例，8类组件类型齐全（AN-01公告条/BN-01首屏轮播/PO-01弹窗/CP-01领券楼层/TM-01倒计时条/RP-01推荐楼层/PS-01人群专属楼层/CV-01会场入口），预热期6个+正式期8个
2. **投放楼层映射与排期窗口正确** — 各组件投放楼层符合RK-01投放位（轮播→F1、公告条→F2、领券→F5、推荐→F6、人群楼层→F7、会场→F4、倒计时→F1下通栏、弹窗→首页触发）；生效时段⊆活动窗口（预热2026-12-20~2027-01-04/正式2027-01-…
3. **SKU折扣资格四重判定** — 按RK-06/09对20个池内SKU判定：白名单∩库存覆盖≥20天∩成本达标=14个进入折扣；剔除DB-Night(18.7天)/CM-Cream(18.3天)/CL-Pyj(19.0天)库存不达标+BB-Car/NP-Rail/JK-Do…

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

- 本地安装：`cp -r xpert-skills/7709037488169291556 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488169291556/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
