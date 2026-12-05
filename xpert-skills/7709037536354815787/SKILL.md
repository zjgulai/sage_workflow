---
name: xpert-7709037536354815787
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。 触发：收集商家入驻资料、商家入驻与开店工作流、入驻运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536354815787"
  s2: "商家入驻与开店工作流"
  s3: "收集商家入驻资料"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 收集商家入驻资料

> 二级工作流「商家入驻与开店工作流」· 三级任务「收集商家入驻资料」· tid `7709037536354815787` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **RN-01~10核验规则完整执行** — 对22家商家按主体类型分别计算应提交材料数（分销商13项/个体工商户12项）、已核验通过数（含RN-05/RN-06视同调整）、完整度（保留1位小数）与判定结果，全部规则正确应用
2. **双主体差异化清单适用正确** — 分销商应提交=A1~A5+D1~D3+B1/B2+C1~C3共13项；个体工商户应提交=E1~E5+D1/D2+B1/B2+C1~C3共12项（E4个人收款账户及经营者税务声明替代对公账户、免D3）；明细合计276行
3. **完整度计算准确** — 完整度=视同调整后已核验通过数÷该主体应提交数×100%保留1位小数；已提交待核验不计入；22家完整度值与golden一致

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

- 本地安装：`cp -r xpert-skills/7709037536354815787 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536354815787/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
