---
name: xpert-7709037517751832339
description: "零售定价管理工作流是“商品与品类经营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“成本、竞争或需求发生变化”启动，编排原子Skill并交付“形成并执行合规价格方案”。 触发：发布商品销售价格、零售定价管理工作流、首席商品官"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517751832339"
  s2: "零售定价管理工作流"
  s3: "发布商品销售价格"
  experts: ["AGT-026"]
  source: xpert-answer-pack
---
# 发布商品销售价格

> 二级工作流「零售定价管理工作流」· 三级任务「发布商品销售价格」· tid `7709037517751832339` · 隶属专家 AGT-026 · 状态 ready

## 技能说明

零售定价管理工作流是“商品与品类经营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“成本、竞争或需求发生变化”启动，编排原子Skill并交付“形成并执行合规价格方案”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **目标毛利底线测算完整且正确** — 48行均须按统一公式计算费率合计、毛利底线裸价、发布下限和申请价毛利率；发布下限=毛利底线裸价+0.50元；申请价低于底线4行且位置正确
2. **促销定价方案制定与修正逻辑正确** — 最终发布价按低于下限上调、高于上限下调生成；修正类型闭合：未修正38、上调4、下调6；BB-MILK-01六行下调、BB-MILK-02双11京东上调至197.83元
3. **平台价格规则核验正确** — 促销价格上限=min(日常价×大促系数,历史最低价×历史系数)；申请价超上限6行且全部为BB-MILK-01；规则冲突1行为BB-MILK-01双11京东，发布下限209.23元高于上限206.87元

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

- 本地安装：`cp -r xpert-skills/7709037517751832339 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517751832339/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
