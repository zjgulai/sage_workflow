---
title: 项目未完成任务登记表
doc_type: workflow
module: project-governance
topic: open-task-register
status: stable
created: 2026-06-28
updated: 2026-06-28
owner: self
source: human+ai
---

# 项目未完成任务登记表

## 1. 证据边界

本登记表基于 `origin/main` commit `05b068d363c424da1038c2da00849b6953d75412` 的本地文件审计、GitHub PR/issue 元数据读取，以及当前会话 fresh verification。

可声明：

- 当前 active skills 为 74。
- 74 个 skill 均存在 `tests/cases/*/golden-fixture.json` fixture。
- 9 个 skill 已进入 repository-local L3 evidence registry。
- Batch3 仍是 manifest/user-provided-export 治理链路，未证明真实外部系统读取。
- PR #2 已作为 historical draft/index PR 关闭，source branch 未在本次操作中删除。

不可声明：

- 不得把 fixture、dry-run、manifest-only 或 repository-local package 写成真实客户批准、provider call、production write、external system read、live send 或业务效果证明。
- 不得把 #2 draft index PR 写成可直接合并。

## 2. 当前快照

| 指标 | 数值 |
|---|---:|
| Active skills | 74 |
| Skills with fixture cases | 74 |
| Skills without executable `tests/test_*.py` regression files | 62 |
| Skills without `examples/*.md` success-case docs | 59 |
| L3 repository-local evidence packages | 2 |
| L3 repository-local covered skills | 9 |
| L3 repository-local artifact count | 119 |
| Batch3 user-provided read-only candidates | 40 |
| Batch3 recommended first candidates | 8 |
| L4 authorization-boundary skills | 14 |
| L2 fixture-only skills | 11 |
| Historical skill-name open actions | 0 |
| Open GitHub PRs | 1 |
| Closed historical draft/index PRs | 1 |
| Open GitHub issues | 0 |

## 3. 待完成任务合并视图

| ID | 任务 | 状态 | 下一步 |
|---|---|---|---|
| T1 | Entry documentation state sync | started in this change | 更新 README、CLAUDE、layout README，并保持本文为入口索引 |
| T2 | PR #2 historical draft/index triage | completed: closed historical index PR | #2 已关闭；CI 与产品代码残留已拆为 T9/T10 |
| T3 | Executable skill regression coverage | pending batch execution | 为缺少 `test_*.py` 的 62 个 skill 分批补可执行回归 |
| T4 | Success-case example documentation coverage | pending batch execution | 从既有 fixture 输出生成 59 个缺失 examples 文档 |
| T5 | Batch3 user-provided read-only export intake | blocked | 等用户提供脱敏只读 export manifest 后运行 validator |
| T6 | L4 authorization boundary execution | blocked | 等显式授权和 live execution log |
| T7 | L2 fixture-only promotion strategy | pending design | 为 11 个 skill 设计非 L3 的质量评估/合成评估门禁 |
| T8 | Legacy `tests/momcozy` consolidation | pending review | 复核 68 个旧场景目录是否迁移到 archive/experiments |
| T9 | Remote CI quality gate extraction | pending extraction | 从 #2 残留 diff 中只抽取 `.github/workflows/quality-gates.yml`，不带历史噪音 |
| T10 | Product app prototype extraction decision | pending product-code review | 单独审查 #2 残留 `src/backend` 与 `src/frontend`，决定是否抽取为产品代码 PR |

## 4. 推荐执行顺序

1. 完成 T1：文档事实层同步。
2. T2 已处理：#2 已关闭为 historical draft/index，不删除 source branch。
3. 执行 T3/T4：按 skill 批次补齐 executable regression 和 success-case docs。
4. 准备 T5：建立用户导出 manifest 接收 checklist，等待真实脱敏导出。
5. 保持 T6 fail-closed：无授权不执行 live action。
6. 设计 T7：为无法 L3 化的创意/生成类 skill 建立合成质量门禁。
7. 处理 T8/T9/T10：目录治理、CI 提取和产品代码原型审查必须单独 PR，避免和业务证据链混合。

## 5. Fresh Verification

```bash
python3 -m pytest tests/layout --maxfail=1
python3 -m py_compile layout/scripts/*.py tests/layout/*.py
python3 layout/scripts/sync_skills.py --repo-root . --dry-run
python3 layout/scripts/sync_master_index.py --repo-root . --dry-run
python3 layout/scripts/validate_graph_consistency.py
```

结果：

- `tests/layout`: 17 passed
- `py_compile`: pass
- `sync_skills.py --dry-run`: 74 skill dirs
- `sync_master_index.py --dry-run`: skills=74, graph_code_entries=58
- `validate_graph_consistency.py`: pass
