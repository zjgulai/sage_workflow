---
name: xpert-7709037440187387691
description: " 触发：生成商品补货建议、智能补货工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037440187387691"
  s2: "智能补货工作流"
  s3: "生成商品补货建议"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 生成商品补货建议

> 二级工作流「智能补货工作流」· 三级任务「生成商品补货建议」· tid `7709037440187387691` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **补货范围与输入台账完整性** — 正确识别20个高频母婴SKU、近8周（W1-W8=2026-01-12至2026-03-08）天猫/京东/抖音/私域四渠道销量、现有可用库存、在途PO、目标水位、供应商交期、箱规与MOQ输入完整无遗漏；20个SKU×8周×4渠道=640条销…
2. **需求预测与可用库存口径执行** — 正确执行需求预测F=近4周（W5-W8）周均销量=近4周合计÷4；可用库存A=现有可用库存OH+窗口内在途IT；窗口外在途单独列示不计入A。
3. **缺口量与补货数量（箱规/MOQ）计算** — 正确执行缺口G=MAX(0,目标水位T-A)；补货数量Q=G=0时为0，否则MAX(MOQ,ROUNDUP(G/箱规,0)*箱规)；MOQ约束优先于箱规取整，Q=0的SKU不下单。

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

- 本地安装：`cp -r xpert-skills/7709037440187387691 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037440187387691/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
