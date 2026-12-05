---
name: xpert-7709037538661895979
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻审批后的账户创建、店铺开通、编号分配、管理员账号生成、默认子账号配置、店铺命名唯一性校验到激活跟踪的全链路质量门禁。 触发：创建商家账户、商家入驻与开店工作流、开店专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538661895979"
  s2: "商家入驻与开店工作流"
  s3: "创建商家账户"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 创建商家账户

> 二级工作流「商家入驻与开店工作流」· 三级任务「创建商家账户」· tid `7709037538661895979` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻审批后的账户创建、店铺开通、编号分配、管理员账号生成、默认子账号配置、店铺命名唯一性校验到激活跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **站点映射判定正确** — 按MX-05映射US/UK/DE/FR→BB-CN、JP/SG/AU/AE→BB-HK：4个映射不符拦截——AP-2605 CN×日本站、AP-2606 CN×新加坡站、AP-2607 HK×美国站、AP-2608 HK×英国站，均指引改用…
2. **重复开户拦截正确** — 存量重复2个：AP-2601（存量BB-CN-US-000占用美国站）、AP-2609（存量BB-HK-JP-000占用日本站）；批内重复2个：AP-2613（AP-2602先受理）、AP-2614（AP-2610先受理）；拦截合计8个均不…
3. **创建前置判定与暂缓正确** — 存活6个申请三前置判定：4个可创建（AP-2602/2603/2604/2610）、2个暂缓——AP-2611保证金应缴$800实缴$500缺口$300、AP-2612阿联酋站站点资质（中东进口商备案）待复核；暂缓不占编号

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

- 本地安装：`cp -r xpert-skills/7709037538661895979 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538661895979/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
