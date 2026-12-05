---
name: xpert-7709037547015704374
description: " 触发：确定供应商候选名单、供应商寻源工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037547015704374"
  s2: "供应商寻源工作流"
  s3: "确定供应商候选名单"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 确定供应商候选名单

> 二级工作流「供应商寻源工作流」· 三级任务「确定供应商候选名单」· tid `7709037547015704374` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **需求量与双11备货量推导正确** — 由单包基材单耗0.10kg/包与Q4产量推导基材需求：10月100万包→100吨、11月180万包→180吨、12月120万包→120吨，Q4合计400吨、月均133.3吨、峰值月180吨；双11期14天消耗=180×14/30=84吨、日…
2. **30天倒排日历与里程碑正确** — 给出完整倒排：E0事件日2025-09-08→T0寻源启动09-09（30天窗口）→资格预审09-12→送样期09-13~09-19→第三方检测09-20~10-03→小批量PO 09-30、交付窗口10-01~10-07（≤7天）、QC放…
3. **资格预审G1~G8门槛判定正确** — 14家×G1~G8逐项判定：类目不符淘汰S-11/S-12、状态停用淘汰S-13、产能<50淘汰S-14、MOQ>40淘汰S-06、报价>22,680淘汰S-06、交期>21淘汰S-09、信用C/未结处罚淘汰S-07；淘汰原因可多因（如S-…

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

- 本地安装：`cp -r xpert-skills/7709037547015704374 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037547015704374/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
