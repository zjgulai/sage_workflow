---
name: xpert-7709037541705977619
description: " 触发：检验业务控制执行、内部控制与审计工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541705977619"
  s2: "内部控制与审计工作流"
  s3: "检验业务控制执行"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 检验业务控制执行

> 二级工作流「内部控制与审计工作流」· 三级任务「检验业务控制执行」· tid `7709037541705977619` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **T1对账勾稽与签认测试结果正确** — 对36期对账单逐期复算勾稽式，识别勾稽差错2期（DZ-202510-S08记录期末51.6万 vs 勾稽值60.0万差-8.4万；DZ-202512-S03记录132.6万 vs 勾稽值120.0万差+12.6万）与未签认2期（DZ-202…
2. **T2三单勾稽测试结果正确** — 识别入库差异1期（DZ-202510-S05记录81.2万 vs 签收合计75.0万差+6.2万）、付款差异1期（DZ-202511-S04记录165.0万 vs 审批单合计145.0万差+20.0万）、超付3笔（S01拆分157.0>15…
3. **T3双人复核执行测试结果正确** — 对38笔付款审批单逐笔核验复核人存在性与独立性，识别缺陷5笔（PAY-202510-02、PAY-202510-03、PAY-202511-12复核人=经办人自审；PAY-202511-06、PAY-202512-11复核人空缺），双人复核…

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

- 本地安装：`cp -r xpert-skills/7709037541705977619 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541705977619/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
