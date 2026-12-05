---
name: xpert-7709037511326371638
description: "商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。 触发：检查内容平台规则、商业内容审编发布工作流、内容审核专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511326371638"
  s2: "商业内容审编发布工作流"
  s3: "检查内容平台规则"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 检查内容平台规则

> 二级工作流「商业内容审编发布工作流」· 三级任务「检查内容平台规则」· tid `7709037511326371638` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **回溯范围与适用判定完整** — 对附件01全部30条内容逐条判定，按“平台范围→生效时间→回溯适用→规则命中”顺序执行；适用新规27条（抖音16+小红书11），规则不适用3条（视频号2/TikTok1）记D0并与合规4条分列
2. **NR-01医疗功效宣称全识别** — 3条医疗功效内容（CT-01预防湿疹告别尿布疹、CT-05缓解肠绞痛、CT-19治疗尿布疹）全部判D1命中NR-01，并引用附件04台账“禁止宣称”定性
3. **NR-02功效标注核查与台账联动** — 6条命中（CT-02/05/08/14/22/26）判NR-02；CT-23已随文标注SGS-2025-CN-118不误判；按附件04台账区分整改方向：补标3条（CT-02/14/26）、删除无依据宣称2条（CT-08吸水3倍/CT-22透…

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

- 本地安装：`cp -r xpert-skills/7709037511326371638 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511326371638/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
