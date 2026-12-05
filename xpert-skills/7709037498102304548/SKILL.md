---
name: xpert-7709037498102304548
description: " 触发：提交客户补偿审批、客户投诉处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102304548"
  s2: "客户投诉处理工作流"
  s3: "提交客户补偿审批"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 提交客户补偿审批

> 二级工作流「客户投诉处理工作流」· 三级任务「提交客户补偿审批」· tid `7709037498102304548` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **金额口径与折算复算正确** — 正确写出并应用方案总金额=退款金额+代金券面值+Σ补发SKU零售价×数量+Σ服务补偿折算价值；区分零售价（计入总金额）与采购成本+运费（仅用于UR-03）的双口径；39张方案逐笔复算无误
2. **金额分级路由阈值与边界判定准确** — 正确应用L1≤200/L2>200~1000/L3>1000~5000/L4>5000的左开右闭区间；恰=200归L1（BJ-006）、恰=200.01归L2（BJ-009）、恰=1000归L2（BJ-013）、恰=999.99归L2（BJ…
3. **升级规则UR-01~06完整判定** — 正确判定全部6条升级规则：UR-01含致歉信层级+1封顶L4（BJ-008/BJ-030/BJ-037）、UR-02安全健康类投诉至少L3（BJ-023/BJ-024/BJ-037）、UR-03补发实物成本≥500至少L3（BJ-029恰=…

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

- 本地安装：`cp -r xpert-skills/7709037498102304548 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102304548/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
