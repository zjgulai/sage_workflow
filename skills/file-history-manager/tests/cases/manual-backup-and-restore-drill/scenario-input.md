---
title: file-history-manager 测试输入：手动备份与恢复演练
doc_type: other
module: file-history-manager
topic: test-input-manual-backup-and-restore-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# file-history-manager 测试输入：手动备份与恢复演练

## Case Metadata

- Skill Under Test: `file-history-manager`
- Case Slug: `manual-backup-and-restore-drill`
- Data Source: Repo Internal Case
- Fixture Version: batch4-20260611
- Business Goal: 验证文件历史 Skill 能把查看、备份、恢复和风险提示串成可回退流程。
- Expected Output: 给出备份命令、恢复前 diff 检查、恢复命令和不可直接覆盖的安全边界。

## Input Payload

- 用户误覆盖 `drafts/analysis/project-debt-audit-remediation-plan-draft-20260611.md` 后要求找回上一版。
- 仓库内已有 `~/.Codex/file-history/` 备份策略，但用户未提供具体时间戳。
- 禁止直接覆盖当前文件，必须先展示候选版本与差异摘要。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
