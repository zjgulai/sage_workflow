---
name: xpert-7709037536353537835
description: " 触发：制定库存清理方案、库存健康与清理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536353537835"
  s2: "库存健康与清理工作流"
  s3: "制定库存清理方案"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 制定库存清理方案

> 二级工作流「库存健康与清理工作流」· 三级任务「制定库存清理方案」· tid `7709037536353537835` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **清理范围与批次台账完整性** — 正确识别清理范围为42个SKU、76个批次、6个品类、4个仓库，盘点基准日2026-11-20、清理窗口28天、截止日2026-12-18、年货节启动日2026-12-20；逐批建立批次号、SKU、仓库、数量、成本、零售价、效期、库龄、销量…
2. **风险类型判定口径执行** — 按附件05优先级判定76批次风险类型：可售状态=残损判残损（10批）、否则剩余效期≤90天判临期（20批）、否则旧包装=是判旧包装（15批）、否则数量>近90天销量×2判滞销（31批）；恰=90天按临期、恰=91天不判临期。
3. **八路径瀑布分配引擎** — 按附件02确定性瀑布执行分配：批次按风险优先级降序→库存成本金额降序→批次号升序处理，每批次按跨仓调拨→直播秒杀→渠道分销→阶梯降价→捆绑赠品→员工内购→供应商退换→合规报废顺序取min(剩余量,单批上限,池/缺口余额)；合规报废兜底，分配…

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

- 本地安装：`cp -r xpert-skills/7709037536353537835 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536353537835/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
