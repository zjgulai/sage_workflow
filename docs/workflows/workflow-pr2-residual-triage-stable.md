---
title: PR #2 残留 Diff 审计与关闭记录
doc_type: workflow
module: project-governance
topic: pr2-residual-triage
status: stable
created: 2026-06-28
updated: 2026-06-28
owner: self
source: human+ai
---

# PR #2 残留 Diff 审计与关闭记录

## 1. 决策

PR #2 已作为 historical draft/index PR 关闭。

事实：

- PR: `https://github.com/zjgulai/lute_skills_starlink/pull/2`
- 标题: `[codex] 收口 Skill L3 证据链与前端一致性治理`
- Head: `codex/frontend-ux-e2e-consistency`
- Base: `main`
- 关闭前状态: `OPEN`, `DRAFT`, `mergeable=CONFLICTING`
- 关闭后状态: `CLOSED`
- `closedAt`: `2026-06-28T06:05:14Z`
- 本次未删除 source branch。

推断：

- #2 已不适合作为直接合并入口。它在 PR #3-#7 多轮窄范围抽取后仍保留大量历史治理资产、目录迁移、产品原型和 CI 变更，继续以单个 PR 审查会混淆证据层级和变更所有权。

不确定项：

- `src/backend` 与 `src/frontend` 中的产品原型是否仍符合当前产品方向，需要独立产品代码审查后决定。
- `.github/workflows/quality-gates.yml` 是否应完整抽取，需要单独审阅 workflow 内容和当前仓库 CI 约束。

## 2. 残留 Diff 快照

基于 `origin/main...origin/codex/frontend-ux-e2e-consistency` 的本地只读 diff：

| 指标 | 数值 |
|---|---:|
| Changed files | 2036 |
| Insertions | 127715 |
| Deletions | 4054 |
| Added files | 1327 |
| Deleted files | 187 |
| Modified files | 83 |
| Rename/copy entries | 439 |

主要目录分布：

| 顶层路径 | Changed files |
|---|---:|
| `skills/` | 1166 |
| `archive/` | 547 |
| `docs/` | 99 |
| `layout/` | 74 |
| `drafts/` | 43 |
| `src/` | 39 |

## 3. 保留的后续任务

本次关闭 #2 不代表丢弃所有残留内容。可审查残留改为以下任务继续推进：

| ID | 范围 | 决策 |
|---|---|---|
| T9 | `.github/workflows/quality-gates.yml` | 单独抽取为 CI quality gate PR，避免与历史治理资产混合 |
| T10 | `src/backend`, `src/frontend` | 单独做产品代码原型审查，确认是否仍符合当前产品方向 |

## 4. 证据边界

可声明：

- 已执行 GitHub metadata 读取、本地 diff 审计和 GitHub PR close action。
- PR #2 已关闭，source branch 未在本次操作中删除。
- T9/T10 是待审任务，不是已合并代码。

不可声明：

- 不得把 #2 残留产品代码写成当前产品已上线能力。
- 不得把 #2 的旧 CI checks 写成当前 `origin/main` 或 PR #8 的远端 CI 通过。
- 不得把 fixture、dry-run、manifest-only 或 repository-local package 写成 production read、production write、provider call、live send 或客户业务效果证明。

## 5. Fresh Verification

```bash
git fetch origin --prune
gh pr view 2 --json number,title,state,isDraft,url,baseRefName,headRefName,mergeable,updatedAt,statusCheckRollup
git diff --shortstat origin/main...origin/codex/frontend-ux-e2e-consistency
git diff --name-status origin/main...origin/codex/frontend-ux-e2e-consistency
gh pr close 2 --comment "<closeout comment>"
gh pr view 2 --json number,state,isDraft,closedAt,url,headRefName,mergeable
```

结果：

- #2 关闭前: `OPEN`, `DRAFT`, `mergeable=CONFLICTING`
- #2 关闭后: `CLOSED`, `closedAt=2026-06-28T06:05:14Z`
- 残留 diff: `2036 files changed, 127715 insertions(+), 4054 deletions(-)`
- GitHub PR close action: success
