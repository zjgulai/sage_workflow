---
name: grill-with-docs
description: A relentless interview to sharpen a plan or design, which also creates docs (ADR's and glossary) as we go。触发词：grill
  with docs。
disable-model-invocation: true
version: 1.0.0
complexity: minimal
compatibility:
  claude:
    status: native
  kimi:
    status: native
  cursor:
    status: native
  gpt:
    status: bridge
  minimax:
    status: bridge
when_not_to_use:
- 超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求
title: 文档式访谈
triggers:
- 文档式访谈
- M03 用户研究与问题定义
---

Call the Skill tool twice, for "grilling" and "domain-modeling".

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
