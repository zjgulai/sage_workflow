---
name: xpert-7709037526645149459
description: "促销与折扣管理工作流是\"商品与品类经营\"下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"促销目标或库存压力出现\"启动，编排原子Skill并交付\"完成促销定价、执行与效果复盘\"。 触发：设计商品促销机制、促销与折扣管理工作流、首席商品官"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526645149459"
  s2: "促销与折扣管理工作流"
  s3: "设计商品促销机制"
  experts: ["AGT-026"]
  source: xpert-answer-pack
---
# 设计商品促销机制

> 二级工作流「促销与折扣管理工作流」· 三级任务「设计商品促销机制」· tid `7709037526645149459` · 隶属专家 AGT-026 · 状态 ready

## 技能说明

促销与折扣管理工作流是"商品与品类经营"下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"促销目标或库存压力出现"启动，编排原子Skill并交付"完成促销定价、执行与效果复盘"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **准入筛选正确** — 按PR-01完成16个候选SKU准入：SW-01库龄>180天占比52%≥40%剔除、FM-02可售库存20件<周均18件×2=36件剔除，其余14个通过进入定价
2. **直降率分档与库存压力上浮** — 按PR-02价格带分档：大件≥$100取8%~12%（BB-1000/CS-200=10%、MB-300=12%）、中件$30~$99取10%~15%（BS-4P=15%）、轻小件<$30取15%~20%（16%~20%）；CM-90库龄>…
3. **毛利测算口径与达标** — 净毛利率=(促销价×(1−佣金率)−履约成本−采购成本)/促销价；13个入选SKU全部≥品类底线（出行/喂养/玩具/洗护18%、家居15%、消耗品22%），最低=NB-DB01 22.66%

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

- 本地安装：`cp -r xpert-skills/7709037526645149459 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526645149459/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
