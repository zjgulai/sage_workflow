---
name: xpert-7709037517752045331
description: " 触发：评估组织方案影响、组织与零售人力规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517752045331"
  s2: "组织与零售人力规划工作流"
  s3: "评估组织方案影响"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 评估组织方案影响

> 二级工作流「组织与零售人力规划工作流」· 三级任务「评估组织方案影响」· tid `7709037517752045331` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **编制迁移与管理跨度复算准确** — 准确核算74名现状员工去向（保留38/转岗中台16/跨区调岗5/冗余解约15）+3名P6补招→目标62.0 FTE（净减12.0 FTE，-16.2%）；明确冗余构成（重复广告投放6/供应链接口冗余6/重复BU管理3）；管理层8→5人，层级…
2. **多法域合规解约与一次性总成本复算准确** — 按附件03各辖区公式复算15名优化人员解约总成本=$209,500.00（基础解约金$114,000.00+代通知金$55,600.00+COBRA及本地律师公证费$39,900.00）；加总安家费$97,000.00、培训费$40,800…
3. **稳态年化净节约、EBIT改善与静态Payback准确** — 现状年化人工总成本$5,072,040.00降至目标$4,246,752.00，年化净人力节约=$825,288.00（释放$1,080,600.00减去3名补招$255,312.00）；加重复SaaS/外包节约$50,400.00得稳态年…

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

- 本地安装：`cp -r xpert-skills/7709037517752045331 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517752045331/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
