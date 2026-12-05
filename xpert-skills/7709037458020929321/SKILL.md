---
name: xpert-7709037458020929321
description: "本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。 触发：筛选本地补贴对象、本地补贴与活动工作流、补贴策略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458020929321"
  s2: "本地补贴与活动工作流"
  s3: "筛选本地补贴对象"
  experts: ["AGT-026", "AGT-035"]
  source: xpert-answer-pack
---
# 筛选本地补贴对象

> 二级工作流「本地补贴与活动工作流」· 三级任务「筛选本地补贴对象」· tid `7709037458020929321` · 隶属专家 AGT-026, AGT-035 · 状态 ready

## 技能说明

本地补贴与活动工作流是「促销与活动运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖各市场平台补贴计划的规则设计、对象筛选、预算分配、审批执行与效果评估的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则引擎优先级与五级流程执行完整** — 严格执行BL-G* > BL-C* > L1~L3硬底线（WL-WAIVE仅软放宽L1毛利>=33%/SC-350 ROI>=1.00，不得豁免BL-C） > L4 WL-PASS优先占位与配额截断，完成40×5=200单元全量判定
2. **L1全局黑名单与SKU级硬门槛判定准确** — 准确淘汰6款SKU（30单元）：全局黑名单3款（BB-1200 BL-G01、ST-200 BL-G02退货14.8%/3.7星、BB-Rain BL-G03退市245天/ROI 0.72）及L1-b淘汰3款（PT-04认证待续期、BW-1…
3. **L2渠道黑名单与市场物理/价格/素材限制准确** — 准确执行BL-C01~C04与各市场价格/毛重/彩盒/直播素材门槛，L2共淘汰15单元：AMZ-US 1(BF-Nipple<$12)、TT-US 6(CR-500/CS-400/BB-1000/BB-1100/NP-02/SG-100)、…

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

- 本地安装：`cp -r xpert-skills/7709037458020929321 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458020929321/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
