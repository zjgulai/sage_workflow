---
name: xpert-7709037531723845430
description: "直播策划与排品工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次策划、商品池组织、排品顺序编排、讲品话术匹配、库存价格核验与场控执行的全链路管理。 触发：编排直播商品顺序、直播策划与排品工作流、直播策划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723845430"
  s2: "直播策划与排品工作流"
  s3: "编排直播商品顺序"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 编排直播商品顺序

> 二级工作流「直播策划与排品工作流」· 三级任务「编排直播商品顺序」· tid `7709037531723845430` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

直播策划与排品工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次策划、商品池组织、排品顺序编排、讲品话术匹配、库存价格核验与场控执行的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **KOL-02/04 候选筛选与独家控价淘汰完整正确** — 完成16款候选SKU规则审查；淘汰3款：MB-300价格倒挂(¥439>¥429)、HT-01让利不足5%(1.1%)、TK-Xmas契合度63.6<70且可用净库存45<100
2. **KOL-06 1.3x库存约束与降档替补执行正确** — 可用净库存=杭州实物-已锁预占（不含12-10后在途）；CS-200(265<390)强制降档尾段限流200件(1.33x)；CM-90候补转正升黄金Slot 06；BB-1000跨段累计540件×1.3=702≤800(1.48x)；BF…
3. **KOL-01 120min四段爆发节奏与时间轴零重叠** — 19:00-21:00共120min排13坑位无缝闭合；四段时长分配：前15min(2坑7+8)→黄金45min(4坑13+10+12+10)→中段40min(4坑10×4)→尾段20min(3坑7+7+6)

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

- 本地安装：`cp -r xpert-skills/7709037531723845430 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723845430/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
