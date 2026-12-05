---
name: xpert-7709037436702117686
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。 触发：激活商家店铺、商家入驻与开店工作流、店铺激活运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037436702117686"
  s2: "商家入驻与开店工作流"
  s3: "激活商家店铺"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 激活商家店铺

> 二级工作流「商家入驻与开店工作流」· 三级任务「激活商家店铺」· tid `7709037436702117686` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **RA-01六项条件核验正确** — 对12家休眠店铺逐家核验R1资质>30天/R2保证金足额/R3违规清零/R4体检≥70/R5承诺书/R6账户验证六条件，判定可复营8/待补齐3/不予复营1
2. **R2保证金补缴测算正确** — R2=保证金余额≥类目当前标准足额；泡芙推车CAT-06余额$4,800<标准$6,000判未过，补缴额=6,000−4,800=$1,200；奶雾森林$4,000=$4,000边界值判过
3. **R4体检分判定正确** — 体检分=商品40%+服务30%+物流20%+合规10%加权；泡芙推车62.0<70判未过；可复营店最低积木盒子71.0、晨光妈咪72.0均≥70判过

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

- 本地安装：`cp -r xpert-skills/7709037436702117686 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037436702117686/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
