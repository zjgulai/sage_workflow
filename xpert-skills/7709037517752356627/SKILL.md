---
name: xpert-7709037517752356627
description: " 触发：计算跨境商品成本、跨境价格与汇率工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517752356627"
  s2: "跨境价格与汇率工作流"
  s3: "计算跨境商品成本"
  experts: ["AGT-026", "AGT-042"]
  source: xpert-answer-pack
---
# 计算跨境商品成本

> 二级工作流「跨境价格与汇率工作流」· 三级任务「计算跨境商品成本」· tid `7709037517752356627` · 隶属专家 AGT-026, AGT-042 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **出厂净采购与出口退税折算正确** — 按FX=7.10及VAT=13%精准核算12SKU净采购USD，正确应用公式：净采购CNY=含税价-含税价÷1.13×退税率，区分13%（10SKU）与9%（FW-80X6、NB-DB01）两档退税率
2. **外箱物理指标、泡比与计费基准复算准确** — 正确复算12SKU单件CBM、单件实重、空派体积重(L×W×H÷6000÷装箱数)、泡比与箱密度；识别3个泡比>2.5抛货(BS-4P=4.30、TK-100=3.20、SW-01=2.64)及2个密度>1000kg/CBM重货(BS-30…
3. **三链路国内段与干线头程运费复算准确** — 平行算清FCL($10+$75=$85/CBM)、LCL($20+$170=$190/RT)、空派($0.80+普货$5.80/敏感货$6.80/kg)的国内集港报关与干线头程运费，正确区分普货与带电/液膏敏感货空派费率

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

- 本地安装：`cp -r xpert-skills/7709037517752356627 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517752356627/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
