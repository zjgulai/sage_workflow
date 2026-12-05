---
name: xpert-7709037405283028790
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。 触发：激活商家店铺、商家入驻与开店工作流、店铺激活运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405283028790"
  s2: "商家入驻与开店工作流"
  s3: "激活商家店铺"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 激活商家店铺

> 二级工作流「商家入驻与开店工作流」· 三级任务「激活商家店铺」· tid `7709037405283028790` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻资料收集、材料核验、账户开通、店铺激活的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **G1~G7逐门核验与三态判定正确** — 对贝安母婴旗舰店逐门核验G1合同/G2保证金/G3收款账户/G4新手任务/G5首单测试/G6上新门槛/G7风控终审，判定通过5项、未过2项（G2+G5），综合判定=待激活（非可激活/不予激活）
2. **G2保证金口径与缺口计算正确** — 要求额=经营类目最高下限（奶粉辅食$5,000）×50%首年优惠=$2,500；仅合同对公账户来款计入：PAY-2025-1101 $1,500+PAY-2025-1103 $500+PAY-2025-1104 $400=$2,400；缺口…
3. **G4新手任务判定正确** — 必做9项全部完成（9/9）；平台规则考试取最高分：EX-01 88分（11-04）未达标、EX-02补考93分（11-06）≥90达标计入NT-07完成；可选任务NT-10/NT-11不计入门禁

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

- 本地安装：`cp -r xpert-skills/7709037405283028790 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405283028790/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
