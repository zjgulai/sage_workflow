---
name: experience-system-blueprint
description: Documentation pattern for translating brand platforms into modular experience systems。触发词：experience system blueprint。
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
title: 品牌体验系统蓝图
triggers:
- 品牌体验系统蓝图
- brand
---

# Experience System Blueprint Skill

## When to Use
- Creating scalable design systems anchored in brand strategy.
- Handing off brand concepts to product, web, or event teams.
- Auditing touchpoints for coherence and accessibility.

## Framework
1. **System Principles** – design tenets, accessibility standards, inclusivity commitments.
2. **Component Library** – modules for hero sections, CTAs, motion behaviors, environmental elements.
3. **Sensory Spec** – visual, motion, audio, haptics guidelines with do/don't examples.
4. **Channel Adaptations** – matrices showing how components flex by channel/device.
5. **QA & Measurement** – checklist + instrumentation hooks to track fidelity and impact.

## Templates
- Blueprint deck with principle → component → channel mapping.
- Figma/Notion doc outlining specs, tokens, and usage rules.
- QA worksheet for reviewing executions before launch.

## Tips
- Version-control blueprints so teams know which system is authoritative.
- Embed accessibility best practices early to avoid retrofits.
- Pair with `design-multi-channel-brand-experience` command for turnkey toolkits.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
