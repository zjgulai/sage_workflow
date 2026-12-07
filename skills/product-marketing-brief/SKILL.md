---
name: product-marketing-brief
description: Synthesize product features and customer insights into a comprehensive marketing brief to guide messaging and
  sales positioning。触发词：product marketing brief。
version: 1.0.0
complexity: standard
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
title: 产品营销简报
triggers:
- 产品营销简报
- 内容创作与营销
---

## When to Use
Trigger this skill when starting a new product launch, a feature update, or a website rewrite. This skill helps consolidate fragmented information (technical specs, customer feedback, competitive data) into a single "Source of Truth" for marketing and sales.

## The 12 Sections of a Product Marketing Brief
A comprehensive brief must cover:
1. **Product Overview**: What is it, in one simple sentence?
2. **Target Audience**: The specific segment this version is built for.
3. **Personas**: The individual roles (e.g., "The Overworked Manager") and their daily workflows.
4. **Problems & Pain Points**: The specific frustrations the user faces today.
5. **Competitive Landscape**: Who are the direct and indirect competitors?
6. **Differentiation**: Why choose us? (Speed, Cost, Ease of Use, Unique Data).
7. **Objections**: Why would they say "no"? (Price, Security, Integration effort).
8. **Switching Dynamics (JTBD)**: What are the "Pushes" from the old tool and "Pulls" to the new one?
9. **Customer Language**: Verbatim quotes and terminology used by actual users.
10. **Brand Voice**: Should we sound Authoritative, Friendly, or Disruptive?
11. **Proof Points**: Case studies, data points, or technical benchmarks.
12. **Success Metrics**: How will we know the marketing for this product is working?

## Data Collection Modes
### 1. Conversational Collection
The agent interviews the user to extract "hidden" knowledge. 
*Example Prompt: "Tell me about the last customer who switched to you from a competitor. What was their 'breaking point'?"*

### 2. Document Synthesis
The agent analyzes existing materials (Sales decks, Technical docs, Customer interview transcripts) to draft the brief automatically.

## The Power of Verbatim Language
A critical rule in product marketing: **"Don't guess how customers talk—listen."**
- **Polished (Weak)**: "Our solution provides optimized resource allocation for cross-functional teams."
- **Verbatim (Strong)**: "It finally stops my developers from arguing with the design team about which ticket to work on first."
Always prioritize raw customer quotes in the "Customer Language" section.

## Switching Dynamics: The 4 Forces (Jobs-to-be-Done)
When evaluating the "Switching Dynamics" section, analyze:
- **Push**: What is so bad about their current situation that they are looking?
- **Pull**: What is the specific "magic" in the product that attracts them?
- **Anxiety**: What are they worried will go wrong if they switch?
- **Habit**: What "comforts" of the old way are hard to let go?

## Outcome & Usage
The final output is a structured **Product Marketing Context Document**. This document should be used as the foundation for:
- Landing page copywriting
- Sales pitch scripts
- Ad creative briefs
- Email nurturing sequences
- Onboarding flow messaging

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
