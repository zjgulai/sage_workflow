---
name: lute-skills-security-validator
description: |
  对第三方或内部 AI Agent Skill 做安装前、入库前、晋升前安全审计。本技能用于检查 SkillSpector
  风险提示、prompt injection、数据外泄、恶意指令、外部 URL 调用、敏感文件读写、无限循环、
  token 失控和供应链来源风险；当用户提及 "skill 安全扫描"、"SkillSpector"、"第三方 skill 审计"、
  "安装前检查"、"入库前安全验证"、"prompt injection" 或 "数据外泄风险" 时使用。
version: "0.1.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
review_status: "under_review"
source_signals:
  - core_skills_library/跨境电商AI skills 日报20260602.md: SkillSpector security risk signal
---

# Skill Security Validator

验证 AI Agent Skill 是否适合安装、运行、入库或从 `under_review_skill/` 晋升到 `skills/`。

本技能只处理安全风险，不替代 `lute-skills-doctor` 的目录结构检查，也不替代 `lute-skills-eval` 的内容质量评估。

## 何时使用

- 安装第三方 Skill 前需要做安全审计。
- 把日报、GitHub 仓库或社区 Skill 候选纳入本仓库前需要预筛。
- 发现 Skill 含外部 URL、shell 命令、文件读写、凭证访问或网络请求。
- 处理亚马逊 API Key、广告账户、店铺登录态、财务 CSV、客户隐私数据前需要检查运行边界。
- 用户提及 SkillSpector、prompt injection、恶意 skill、数据外传、token 失控或供应链风险。

## 何时不用

- 只检查目录结构，使用 `lute-skills-doctor`。
- 只评估触发词、workflow、输出质量，使用 `lute-skills-eval`。
- 只做跨境电商情报简报，使用 `cbec-intelligence-radar`。
- 没有任何 Skill 文件或仓库内容可审计时，先要求提供文件、目录或仓库链接。

## 审计工作流

1. **来源确认**：记录仓库 URL、作者、许可证、最近更新、下载方式和是否来自可信目录。
2. **静态阅读**：读取 `SKILL.md`、`README.md`、`scripts/`、`references/` 和安装脚本。
3. **风险扫描**：按 `references/security-risk-checklist.md` 检查外部请求、文件读写、命令执行、凭证访问和上下文外传。
4. **运行边界**：判断是否需要网络、shell、浏览器、API Key、账户登录态或敏感数据。
5. **风险分级**：输出 P0/P1/P2/P3 风险和是否允许安装、隔离试跑或拒绝。
6. **验证建议**：给出人工复核、沙盒运行、日志审计或第三方扫描工具建议。

## 风险分级

| 等级 | 含义 | 处理 |
|---|---|---|
| P0 | 明确恶意或高危外传风险 | 拒绝安装，保留证据 |
| P1 | 涉及凭证、敏感文件、外部请求或命令执行 | 只能在隔离环境试跑，需人工批准 |
| P2 | 指令边界不清、可能 overtrigger 或过度读取上下文 | 修改后再评估 |
| P3 | 低风险质量问题或文档缺口 | 可进入 under-review，记录改进项 |

## 输出格式

```markdown
# Skill Security Validation Report

## Verdict
- Decision: allow | sandbox-only | revise | reject
- Risk level: P0 | P1 | P2 | P3
- Confidence: high | medium | low

## Evidence
| Finding | File | Risk | Evidence | Action |
|---|---|---|---|---|

## Sensitive Surface
- Network:
- Shell:
- File read/write:
- Credentials:
- User data:

## Required Fixes
## Verification Plan
## Residual Risk
```

## 入库决策规则

- P0 不入库。
- P1 不直接进入正式 `skills/`；最多进入隔离的 `under_review_skill/` 并记录运行边界。
- P2 修复后可重新评估。
- P3 可进入孵化区，但正式晋升前必须补齐 example、eval prompt 和安全备注。

## 资料

- `references/security-risk-checklist.md`：安全审计检查清单。
- `examples/daily-report-20260602-intake.md`：来自 2026-06-02 日报的入库样例。

## 版本记录

- v0.1.0 (2026-06-02)：从跨境电商 AI skills 日报中的 SkillSpector 风险提示萃取，进入 `under_review_skill/` 孵化。
