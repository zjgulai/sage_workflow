---
name: xpert-7709037502481338166
description: "直播策划与排品工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次策划、商品池组织、排品顺序编排、讲品话术匹配、库存价格核验与场控执行的全链路管理。 触发：编排直播商品顺序、直播策划与排品工作流、直播策划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481338166"
  s2: "直播策划与排品工作流"
  s3: "编排直播商品顺序"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 编排直播商品顺序

> 二级工作流「直播策划与排品工作流」· 三级任务「编排直播商品顺序」· tid `7709037502481338166` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

直播策划与排品工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次策划、商品池组织、排品顺序编排、讲品话术匹配、库存价格核验与场控执行的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PP-01/PP-02双循环结构与零重叠时间轴正确** — 240min连续划分为Loop 1(0~120min,11位序)与Loop 2(120~240min,12位序)，各含引流憋单/核心爆品/高毛利利润/复购收尾4阶段；首位0起、末位240止，相邻零重叠零断档；各角色讲品时长全部落入PP-02…
2. **PP-04定时憋单拉新钩子精准命中30/90/150/210min** — 第30min(18:30)、90min(19:30)、150min(20:30)、210min(21:30)4个节点均精准以该分钟作为start_min嵌入低客单(<¥60)定时憋单钩子
3. **PP-03安全库存口径与黄金流量峰红线合规** — 可用库存=max(0,主仓-锁仓)；<15件硬剔除2款(BB-1100=0,TK-200=10)；15≤可用<40件2款禁入[60,180)黄金峰(NP-01=32件排非峰S20售24件,MB-300=30件入非峰备选)；4款复讲品累计单量…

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

- 本地安装：`cp -r xpert-skills/7709037502481338166 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481338166/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
