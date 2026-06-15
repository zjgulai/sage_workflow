---
title: kee-semantic-document-chunker 成功案例：Markdown RAG 分块方案
doc_type: other
module: kee-semantic-document-chunker
topic: success-case-markdown-rag-chunk-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-semantic-document-chunker 成功案例：Markdown RAG 分块方案

## Case Context

- Skill Under Test: `kee-semantic-document-chunker`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Case Date: 2026-06-11
- Business Goal: 验证文档分块器能保持 Markdown 层级和语义边界。

## Input

- Markdown 文档包含 H1、三个 H2 和多个 H3。
- 第二个 H2 超过目标 token 上限，内部有 H3 可作为二级切分点。
- 用户要求用于 RAG 入库，必须保留章节路径。

## Output Summary

- 按 H2 粗分，再对超大 H2 按 H3 递归细分。
- 每个 chunk 保留 `parent_path`、标题层级和 source line range。
- 禁止在表格中间或代码块中间切断。

## Why This Passed

- 案例覆盖标题树、递归细分和保留语义边界。
- 没有宣称处理了真实 100k token 文档。

## Optimization Applied

不改分块策略；补充 RAG 入库前的结构化成功案例。

## Residual Risk

长文档性能和 token 估算仍需脚本化回归验证。

## Reuse Guidance

复用本案例时，将输入替换为同类脱敏材料，并保持证据等级为 `L2-fixture-or-dry-run`，除非补充真实读证据或授权执行日志。
