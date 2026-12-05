---
name: xpert-7709037520256601892
description: " 触发：分析承运商客诉表现、承运商管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520256601892"
  s2: "承运商管理工作流"
  s3: "分析承运商客诉表现"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 分析承运商客诉表现

> 二级工作流「承运商管理工作流」· 三级任务「分析承运商客诉表现」· tid `7709037520256601892` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **分析范围与六源整合口径** — 正确识别本次为棉朵BloomBaby 2026-10承运商客诉表现专项分析，覆盖6家承运商×5个销售渠道×4个目的区域共120个发货单元格、1,252条客诉工单、六类来源（客服工单/平台物流投诉/签收评价/破损照片申诉/赔付记录/回访登记）…
2. **工单明细核验与记录级勾稽** — 对1,252条客诉工单明细逐条核验字段完整性，赔付金额=索赔基数×赔付比例按ROUND_HALF_UP保留2位逐条勾稽一致，提交日期覆盖期间首日2026-10-01与末日2026-10-31，非赔付类根因赔付比例为0
3. **承运商客诉率计算与排名正确性** — 6家承运商客诉率=客诉工单数÷该承运商发货单量保留6位小数全部正确，客诉率降序排名正确（通兴快运>华迅快递>绿途物流>顺达运输>安行物流>速捷快运），发货量分母取自120格台账按承运商汇总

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

- 本地安装：`cp -r xpert-skills/7709037520256601892 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520256601892/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
