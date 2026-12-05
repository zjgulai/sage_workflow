---
name: xpert-7709037509498048292
description: "商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品下架与召回从事件触发、双线分流、范围识别、渠道协同到执行闭环的全链路质量门禁。 触发：识别商品下架范围、商品下架与召回协同工作流、商品安全专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509498048292"
  s2: "商品下架与召回协同工作流"
  s3: "识别商品下架范围"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 识别商品下架范围

> 二级工作流「商品下架与召回协同工作流」· 三级任务「识别商品下架范围」· tid `7709037509498048292` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品下架与召回从事件触发、双线分流、范围识别、渠道协同到执行闭环的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **不合规SKU识别正确** — 正确识别7个不合规SKU：TY-RD03/TY-PL05/TY-EL06/TY-PZ08/TY-KT11/TY-CR09/TY-BL12，且逐一对应不合格检测项与实测值
2. **类目适用性边界正确** — 明确16个SKU中14个玩具类目适用GB6675，FD-HB15（GB4806）、CL-OP16（GB31701）非玩具类目排除；并指出跨境站点销售不适用本标准
3. **过渡期批次分层正确** — 按批次生产日期×实施日2026-03-01分层：立即冻结3批（RK-TY-20260320-01/RK-TY-20260305-01/RK-TY-20260402-01），限期销售6批（RK-TY-20260115-03等实施日前批次）；T…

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

- 本地安装：`cp -r xpert-skills/7709037509498048292 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509498048292/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
