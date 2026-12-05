---
name: xpert-7709037470616227625
description: "品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类经营目标自下而上测算、战略分级约束、目标分解到渠道与大促、集团级校验的全链路决策门禁。 触发：设定品类经营目标、品类战略规划工作流、品类运营总监"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470616227625"
  s2: "品类战略规划工作流"
  s3: "设定品类经营目标"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 设定品类经营目标

> 二级工作流「品类战略规划工作流」· 三级任务「设定品类经营目标」· tid `7709037470616227625` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类经营目标自下而上测算、战略分级约束、目标分解到渠道与大促、集团级校验的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **TG-01多币种实绩折算与基数核对正确** — 将附件01的64条品类×渠道原币实绩按USD=7.10、EUR=7.80、MXN=0.41、CNY=1.00逐行折算CNY，汇总得2025 H2集团基数16,250.00万元（跨境7,582.00万+国内8,668.00万），且8品类基数（…
2. **TG-02 SKU底稿聚合与BB-1100合规冻结锁定正确** — 汇总32个SKU底稿前，将「合规冻结」SKU BB-1100误报的+18.00%强制覆写为0.00%（锁定480.00万），使CAT-03审定草稿总额由3,752.80万（+29.41%）修正为3,666.40万（g0=+26.43%）；其…
3. **TG-03战略分级增速带第一轮钳制(g0→g1)正确** — 按重点[24%,38%]/选择性[10%,24%]/维持[0%,10%]/退出[-15%,0%]钳制8品类：4个带内通过（CAT-01 29.48%/CAT-02 33.15%/CAT-04 19.51%/CAT-05 21.56%）、3个…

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

- 本地安装：`cp -r xpert-skills/7709037470616227625 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470616227625/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
