---
name: xpert-7709037461355220777
description: " 触发：识别数据质量异常、零售数据治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461355220777"
  s2: "零售数据治理工作流"
  s3: "识别数据质量异常"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 识别数据质量异常

> 二级工作流「零售数据治理工作流」· 三级任务「识别数据质量异常」· tid `7709037461355220777` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **质检范围与覆盖匹配正确** — 明确扫描ERP商品360行、PIM商品297行、供应商98行、供货关系421行，合计1176行；物理商品300个、供应商主体80个；ERP-PIM匹配285个、匹配率95.0%、PIM-only12、ERP-only15
2. **商品重复簇识别正确** — 识别商品重复簇48个，精确条码重复28簇、模糊规格重复20簇；覆盖108行，非留存档60行
3. **供应商重复簇识别正确** — 识别供应商重复簇14个，精确信用代码重复6簇、模糊名称重复8簇；覆盖32行，非留存档18行；商品+供应商合计非留存78行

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

- 本地安装：`cp -r xpert-skills/7709037461355220777 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461355220777/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
