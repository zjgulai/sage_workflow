---
name: xpert-7709037538740145961
description: " 触发：核验退货物流信息、退货逆向履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538740145961"
  s2: "退货逆向履约工作流"
  s3: "核验退货物流信息"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 核验退货物流信息

> 二级工作流「退货逆向履约工作流」· 三级任务「核验退货物流信息」· tid `7709037538740145961` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **物流单与RMA索引完整性** — 正确识别退货物流单240票、RMA授权清单260条、轨迹节点1130条，逐票建立退货单号/原订单号/品类/金额/运费/承运商/运单号/节点/签收全字段索引，无遗漏、无重复、无串项。
2. **四要素核验执行** — 逐票判定E1-E4：E1退货单号（RMA在册且状态=已授权+运单号≥10位且前缀=承运商前缀）、E2承运商在5家合同名录、E3节点≥3且含揽收、E4签收字段自洽+类型枚举+签收节点一致；四要素通过199票、不通过41票。
3. **异常分类判定与优先级** — 按 信息缺失→单证不符→丢件→超时→轨迹断点→正常 首匹配归类：信息缺失28、单证不符13、丢件18、超时22、轨迹断点14、正常145，每票仅归一个主异常类型。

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

- 本地安装：`cp -r xpert-skills/7709037538740145961 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538740145961/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
