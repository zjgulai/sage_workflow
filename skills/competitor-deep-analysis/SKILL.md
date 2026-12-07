---
name: competitor-deep-analysis
description: Identify market gaps and strategic advantages through systematic multi-layer intelligence gathering and review
  mining。触发词：competitor deep analysis。
version: 1.0.0
complexity: complex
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
title: 竞品深度分析
triggers:
- 竞品深度分析
- 市场调研与分析
---

# Competitor Deep Analysis

## Overview
Surface-level competitive research is insufficient for gaining a true market edge. This framework provides a systematic methodology to dissect competitors across strategy, product, pricing, marketing, and customer sentiment—transforming raw data into actionable market gaps and sharp positioning hooks.

---

## Phase 1: Strategic Competitor Triaging
Not all competitors warrant the same depth of analysis. Categorize them to prioritize the research efforts:

- **Direct Competitors:** Solve the exact same problem for the exact same audience. These are the primary benchmarks for feature parity and pricing.
- **Indirect Competitors:** Solve the same problem with a different solution, or serve a different audience with a similar tool. They represent the "alternative" choices the customers consider.
- **Benchmark Competitors:** Industry leaders or adjacent players who define the standard of excellence. They may not compete today but set the UX and service expectations for the customers.

**Target Scope:** Identify 3-5 Direct, 2-3 Indirect, and 1-2 Benchmark competitors. Focus 80% of the energy on the top 3 Direct competitors.

---

## Phase 2: The 6-Layer Intelligence Framework
For high-priority competitors, extract data across these dimensions:

### Layer 1: Strategy & Positioning
- **Core Value Proposition:** What is their primary "hook" or slogan?
- **Ideal Customer Profile (ICP):** Who do they explicitly claim to serve? (Analyze homepage headlines and "About" pages).
- **The "Unserved" Segment:** Who do they ignore? (e.g., "Enterprise-only" focus leaves a gap for SMBs).
- **Brand Voice:** Is it authoritative, playful, technical, or simplified?

### Layer 2: Product & Feature Depth
- **Core Functionality:** What is the "Job to be Done" (JTBD) their product solves?
- **Complexity Spectrum:** Is it a lightweight utility or an all-in-one platform?
- **Technical Debt/Moat:** Do they have proprietary technology, or is it a wrapper on existing APIs?
- **Integration Ecosystem:** Which platforms do they "play nice" with? (Shopify, Amazon, Google, etc.)

### Layer 3: Pricing & Business Model
- **Pricing Tiers:** Map out entry-level vs. professional vs. enterprise costs.
- **Value Metrics:** Do they charge per user, per seat, per volume (e.g., emails sent), or a flat fee?
- **Conversion Funnel:** Do they offer a Freemium model, a 14-day trial, or "Request a Demo"?
- **Psychological Anchoring:** How do they use "Most Popular" tags or annual discount incentives?

### Layer 4: Marketing & Distribution
- **Acquisition Channels:** Where does their traffic come from?
    - **SEO:** Analyze their top-performing keywords and backlink profiles using industry tools.
    - **Paid Media:** Check the Meta Ad Library or Google Transparency Center for active creatives.
    - **Content:** Review their blog, YouTube, or TikTok presence to identify their educational focus.
- **Partnership Strategy:** Do they have an affiliate program or agency certification?

### Layer 5: Customer Review Mining (The Gold Mine)
Extract and analyze at least 20+ reviews per competitor from sources like G2, Trustpilot, App Store, or Reddit. Categorize feedback into:
- **Feature Gaps:** "I wish it could do X..."
- **UX Friction:** "It takes too many clicks to..."
- **Pricing Sensitivity:** "Too expensive for what it offers..."
- **Support Failures:** "No response for 48 hours..."
- **Onboarding Hurdles:** "Steep learning curve..."

*Benchmark: If 30% of reviews mention the same pain point, it is a structural market opportunity.*

### Layer 6: SEO & Content Intelligence
- **Keyword Dominance:** Which "Money Keywords" do they own?
- **Content Gaps:** Are they ignoring "How-to" guides in favor of product updates?
- **Authority Score:** How established is their domain? (Determines if compete on head terms or long-tail keywords).

---

## Phase 3: The Competitive Matrix & Scoring
Create a side-by-side matrix comparing competitors against the proposed solution. Use a 1-5 scoring system for critical success factors:

| Dimension | Competitor A | Competitor B | The Solution |
| :--- | :--- | :--- | :--- |
| **Price Point** | $$$ | $$ | $ |
| **Ease of Setup** | 2/5 | 4/5 | 5/5 |
| **Feature X** | Yes | No | Yes |
| **Mobile UX** | 3/5 | 5/5 | 4/5 |
| **Support Speed**| 1/5 | 3/5 | 5/5 |

---

## Phase 4: Identifying Exploitable Gaps
A gap is only "exploitable" if it meets the **Triple-Threat Criteria**:
1. **Pervasive:** Multiple competitors share the same weakness.
2. **Verified:** Customers are actively complaining about it in reviews.
3. **Solvable:** fix it within the current technical and budgetary constraints.

---

## Phase 5: Defining The Competitive Hook
The "Hook" is the single, sharp reason a customer switches to you. Use the **Unique Positioning Formula**:

> "The only [Product Category] for [Specific Audience] that solves [Specific Pain Point] via [Unique Methodology]."

**Validation Checklist:**
- Is it immediately understandable?
- Is it defensible for at least 6 months?
- Does it address a "Top 3" complaint found in Phase 2?

---

## Phase 6: Continuous Intelligence Routine
Competitive landscapes are dynamic. Implement these checkpoints:
- **Weekly (5 mins):** Monitor Google Alerts for competitor news and funding.
- **Monthly (30 mins):** Audit the latest 5-10 reviews on G2/Trustpilot.
- **Quarterly (2 hours):** Refresh the Competitive Matrix and adjust the roadmap based on new feature releases.

---

## Common Pitfalls
- **Feature Mimicry:** Don't build what they have; build what their customers *wish* they had.
- **Ignoring the "Status Quo":** The biggest competitor is often "doing nothing" or using a spreadsheet.
- **Confirmation Bias:** Don't just look for bad reviews; study their "Best-in-Class" features to ensure you meet the baseline industry standard.

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
