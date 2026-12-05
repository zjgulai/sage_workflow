---
name: xpert-7709037310394765110
description: "商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻审批后的账户创建、店铺开通、编号分配、管理员账号生成、默认子账号配置、店铺命名唯一性校验到激活跟踪的全链路质量门禁。 触发：创建商家账户、商家入驻与开店工作流、开店专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037310394765110"
  s2: "商家入驻与开店工作流"
  s3: "创建商家账户"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 创建商家账户

> 二级工作流「商家入驻与开店工作流」· 三级任务「创建商家账户」· tid `7709037310394765110` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

商家入驻与开店工作流是“平台运营”域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家入驻审批后的账户创建、店铺开通、编号分配、管理员账号生成、默认子账号配置、店铺命名唯一性校验到激活跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **资质材料逐项核验正确** — 按MG-01清单核验8项：首轮6项通过、2项驳回——商标注册证填报注册号45678921≠证载45678912（号码不一致）、基本存款账户信息影像模糊账号末4位不可辨识；11-04补正2项复核通过，终验8/8
2. **资质核验口径执行正确** — MG-02三口径逐项落地：主体名称一致（营业执照与各证照同全称）、号码一致（填报=证载）、有效期≥申请日+30天（质检报告按出具日2025-08-12+1年=2026-08-11判定达标）
3. **法人人脸实名判定正确** — 首次（11-04 15:02）相似度91.2%≥85%但活体检测未通过→驳回；二次（15:24）活体通过+相似度92.4%→通过；同自然日2次≤3次上限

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

- 本地安装：`cp -r xpert-skills/7709037310394765110 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037310394765110/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
