---
title: Skill Security Validator
doc_type: workflow
module: skills-governance
topic: skill-security-validation
status: review
created: 2026-06-02
updated: 2026-06-02
owner: self
source: human+ai
---

# lute-skills-security-validator

`lute-skills-security-validator` 用于第三方或内部 Skill 的安装前、入库前、晋升前安全审计。

## 当前状态

- 状态：`under_review`
- 来源：`core_skills_library/跨境电商AI skills 日报20260602.md`
- 入库原因：日报明确提示 Skill 生态存在 prompt injection、数据外泄、恶意指令和 token 失控风险；本仓库缺少独立安全审计 skill。

## 使用方式

1. 提供待审计 Skill 目录或仓库链接。
2. 按 `SKILL.md` 的审计工作流读取文件。
3. 使用 `references/security-risk-checklist.md` 完成风险分级。
4. 输出是否允许安装、隔离试跑、修改后复审或拒绝。

## 晋升门槛

- 至少完成 3 个真实第三方 Skill 审计样例。
- 至少覆盖 1 个 P1 风险样例和 1 个低风险通过样例。
- 输出报告能稳定区分安全问题、结构问题和内容质量问题。
- 通过 `validate-skill.py --strict` 和仓库图谱一致性检查。
