---
name: xpert-7709037541705748243
description: " 触发：匹配退货分流规则、退货逆向履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541705748243"
  s2: "退货逆向履约工作流"
  s3: "匹配退货分流规则"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 匹配退货分流规则

> 二级工作流「退货逆向履约工作流」· 三级任务「匹配退货分流规则」· tid `7709037541705748243` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **退货洪峰分流范围与订单台账完整性** — 正确识别双11大促后退货洪峰场景、峰值期2026-11-12~11-20共9天与消化期2026-11-21~12-05共15天（3批×5天）窗口，退货订单共150笔、涉及7个品类、6类退货原因、3级预判与3级时效紧迫度，逐条使用退货单号、R…
2. **优先级排序键与名次赋值执行** — 正确执行优先级字典序：时效紧迫度级（紧急=3>高=2>普通=1）>退款金额（元，降序）>品类优先级权重（降序，喂养7>纸尿裤6>洗护5>寝居4>服饰3>孕产2>玩具1）>退货单号（升序）；名次=严格高于本单的订单数+1，输出150笔全量排序…
3. **分流规则库命中与去向判定** — 按附件04规则库R01→R08顺序首条命中判定每单分流去向：R01拍错发错且可回架→直接回架、R02未拆封且可回架→直接回架、R03已拆封且可回架且棉品服饰/益智玩具→直接回架、R04质量问题/R05描述不符/R06已拆封七天无理由/R07…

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

- 本地安装：`cp -r xpert-skills/7709037541705748243 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541705748243/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
