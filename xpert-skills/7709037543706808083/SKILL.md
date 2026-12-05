---
name: xpert-7709037543706808083
description: "直播场控运营工作流是「直播电商运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次筹备、商品链接配置、库存价格校验、合规标注与开播前检查的全流程场控管理。 触发：配置直播商品链接、直播场控运营工作流、直播场控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543706808083"
  s2: "直播场控运营工作流"
  s3: "配置直播商品链接"
  experts: ["AGT-033", "AGT-030"]
  source: xpert-answer-pack
---
# 配置直播商品链接

> 二级工作流「直播场控运营工作流」· 三级任务「配置直播商品链接」· tid `7709037543706808083` · 隶属专家 AGT-033, AGT-030 · 状态 ready

## 技能说明

直播场控运营工作流是「直播电商运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次筹备、商品链接配置、库存价格校验、合规标注与开播前检查的全流程场控管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **LK-01~LK-09规则完整执行** — 对24条商品池逐条执行全部适用规则，挂车18/不挂车6；不挂车拆分异常拦截4（价格1/库存1/合规2）与赠品不占位2，规则依据标注完整
2. **LK-02价格锚点校验** — 22个正装SKU均同时比较直播价、站内日常价与近30天最低成交价；FM-02直播价¥529.00>站内¥499.00且>30日低价¥489.00，判定违规不挂车；21个价格通过
3. **价格阈值边界处理** — 正确处理“小于或等于”边界：BF-150/SC-250/CM-50/SW-60直播价等于近30天最低价，判定通过；不得把等于阈值误判为违规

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

- 本地安装：`cp -r xpert-skills/7709037543706808083 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543706808083/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
