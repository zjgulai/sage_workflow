---
title: kee-semantic-document-chunker 测试输入：Markdown RAG 分块方案
doc_type: other
module: kee-semantic-document-chunker
topic: test-input-markdown-rag-chunk-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# kee-semantic-document-chunker 测试输入：Markdown RAG 分块方案

## Case Metadata

- Skill Under Test: `kee-semantic-document-chunker`
- Case Slug: `markdown-rag-chunk-plan`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证文档分块器能保持 Markdown 层级和语义边界。
- Expected Output: 输出 chunk 列表、父子关系、超大块处理方式和不可切断段落。

## Input Payload

- Markdown 文档包含 H1、三个 H2 和多个 H3。
- 第二个 H2 超过目标 token 上限，内部有 H3 可作为二级切分点。
- 用户要求用于 RAG 入库，必须保留章节路径。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
