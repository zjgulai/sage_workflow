---
name: xpert-7709037430448787241
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。 触发：收集商家入驻资料、商家入驻与开店工作流、入驻运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037430448787241"
  s2: "商家入驻与开店工作流"
  s3: "收集商家入驻资料"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 收集商家入驻资料

> 二级工作流「商家入驻与开店工作流」· 三级任务「收集商家入驻资料」· tid `7709037430448787241` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **BR-01~04核验规则完整执行** — 对16个品牌逐家计算应提交材料数=10、已核验通过数（含BR-05~07视同调整）、完整度（保留1位小数）与判定结果，全部规则正确应用
2. **R标核验BR-05正确执行** — 识别谷初乳T1仅提交商标注册申请受理通知书（TM标）而非注册证，视同待补正（TM标待转R）→关键材料失败→退回补件；其90.0%完整度不豁免
3. **授权链核验BR-06正确执行** — 按附件02逐级核对授权方/被授权方衔接：识别柔丫L2授权方（杭州柔丫贸易）≠L1被授权方（上海柔丫母婴）视同待补正（授权链断链）；妙趣屋L2授权期至2026-03-31<2026-06-30视同待补正（授权临期）；二者均关键失败→退回补件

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

- 本地安装：`cp -r xpert-skills/7709037430448787241 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037430448787241/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
