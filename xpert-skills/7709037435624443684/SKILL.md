---
name: xpert-7709037435624443684
description: " 触发：编制零售数据目录、零售数据治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037435624443684"
  s2: "零售数据治理工作流"
  s3: "编制零售数据目录"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 编制零售数据目录

> 二级工作流「零售数据治理工作流」· 三级任务「编制零售数据目录」· tid `7709037435624443684` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **盘点对象、范围与底数复算正确** — 明确本题是物理数据资产/表级目录而非指标口径字典；覆盖11个数据域、15个系统；登记条目118条、去重物理资产107个、冗余登记11条
2. **数据域×系统分布矩阵复算正确** — 去重后数据域分布准确为商品域12、交易域14、履约域10、库存域9、会员域12、营销域9、财务域11、供应商域8、门店域8、客服域7、组织权限域7；系统分布准确为DWH19、ERP17、POS10、WMS10、MKT8、SCM8、CRM7、…
3. **重复登记判例识别与合并逻辑正确** — 准确识别9个重复登记判例组、20个登记条目、9个物理资产、11条冗余；DUP-01与DUP-04各3条，其余7组各2条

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

- 本地安装：`cp -r xpert-skills/7709037435624443684 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037435624443684/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
