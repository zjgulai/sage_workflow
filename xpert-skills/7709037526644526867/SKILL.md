---
name: xpert-7709037526644526867
description: "直播策划与排品工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次策划、商品池组织、排品顺序编排、讲品话术匹配、库存价格核验与场控执行的全链路管理。 触发：核验直播价格库存、直播策划与排品工作流、直播运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526644526867"
  s2: "直播策划与排品工作流"
  s3: "核验直播价格库存"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 核验直播价格库存

> 二级工作流「直播策划与排品工作流」· 三级任务「核验直播价格库存」· tid `7709037526644526867` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

直播策划与排品工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次策划、商品池组织、排品顺序编排、讲品话术匹配、库存价格核验与场控执行的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **26条直播链接全量审计与分级完整正确** — 完成LK-01~LK-26全部26条草稿（天猫13+抖音13）逐行审计；分级准确：P0阻断开播10条（LK-01~10）、P1修正上架7条（LK-11~17）、正常通过9条（LK-18~26），异常合计17条（65.4%）
2. **三仓真实可售核算与在途库存剔除正确** — 严格按 (杭州+华南+华北物理库存)-安全锁定-他渠预占-残次冻结 计算32个SKU真实可售，完全剔除在途调拨库存（重点：LK-09 CM-90可售仅200件而非含在途300的450件；GF-01在途500件不计入）
3. **买赠木桶短板锁死与赠品状态校验正确** — 准确识别买赠短板：LK-03主品可配2,200套但1:1赠品GF-01可用仅180件→锁死180套（拦截超配1,320）；LK-04主品可配2,100套但1:2赠品GF-03可用仅180件→锁死90套（拦截超配710）；识别LK-07 GF…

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

- 本地安装：`cp -r xpert-skills/7709037526644526867 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526644526867/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
