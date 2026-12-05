---
name: xpert-7709037491399774006
description: " 触发：监控商品动销表现、商品生命周期管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399774006"
  s2: "商品生命周期管理工作流"
  s3: "监控商品动销表现"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 监控商品动销表现

> 二级工作流「商品生命周期管理工作流」· 三级任务「监控商品动销表现」· tid `7709037491399774006` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与SKU周度台账完整性** — 正确建立36个SKU、432个SKU-周的动销台账，逐行核对SKU编号、分层、周次、周起始日、期初库存、本周入库、本周销量、期末库存，无遗漏、无重复、无串项；分层合计为畅销12+长尾16+新品8=36；监控周SKU-周=141。
2. **周度库存勾稽与期初期末一致性** — 逐周校验期末库存=期初库存+本周入库-本周销量、期初[w+1]=期末[w]，432行勾稽差=0；断货周销量受可用库存上限约束（如SKU-B11第11-12周断供期末归零）；可售校验（销量≤期初+入库）异常数=0。
3. **监控指标计算口径（周均销量/平均库存/动销率/周转天数/可售天数/补货缺口）** — 按附件03口径计算：监控周（第9-12周）周均销量与平均库存取在售周口径（新品仅计上市后周，有效周数=min(4,13-上市周)）；动销率=第12周销量/第12周期初；周转天数=平均库存×7/周均销量；可售天数=第12周期末×7/周均销量；…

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

- 本地安装：`cp -r xpert-skills/7709037491399774006 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399774006/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
