---
title: 2026-06-02 日报安全审计入库样例
doc_type: analysis
module: skills-governance
topic: skill-security-validator-intake
status: review
created: 2026-06-02
updated: 2026-06-02
owner: self
source: human+ai
---

# 2026-06-02 日报安全审计入库样例

## 输入信号

`core_skills_library/跨境电商AI skills 日报20260602.md` 提到 NVIDIA SkillSpector，并提示 AI Agent Skills 可能存在 prompt injection、数据外泄、恶意指令和 token 失控风险。

## 价值萃取

- 对跨境电商团队，Skill 常接触亚马逊 API Key、广告账户、订单 CSV、财务数据和客户隐私。
- 第三方 Skill 安装前缺少安全审计，会把业务数据和凭证暴露给未验证指令链。
- 本仓库已有 `lute-skills-doctor` 处理结构治理，但不覆盖安全风险。

## 入库结论

- 不直接进入正式 `skills/`。
- 先创建 `under_review_skill/lute-skills-security-validator/`。
- 连续审计真实候选 Skill 后，再评估是否晋升正式区。
