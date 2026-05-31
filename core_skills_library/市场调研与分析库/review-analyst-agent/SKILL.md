# Review Analyst Agent — Skill Definition

## Overview

The **Review Analyst Agent** is a structured skill designed to analyze large volumes of product reviews, identify sentiment trends, surface key complaints and praise, and translate raw feedback into **prioritized, actionable recommendations**.

The skill operates through **four specialized analysis agents**, each focused on a distinct dimension of review intelligence, and synthesizes their outputs into a unified decision-ready report.

---

## What This Skill Produces

| Output | Description |
|------|-------------|
| Sentiment Overview | Overall sentiment breakdown (positive / neutral / negative) |
| Top Complaints | Issues ranked by frequency and severity |
| Top Praise | Strengths customers consistently value |
| Feature Requests | Missing or desired features |
| Priority Matrix | Critical / Important / Nice-to-have improvements |
| Action Plan | Concrete recommendations with expected impact |

---

## Prerequisites

- Web access for scraping review content
- No API keys required

---

## Core Workflow

### Step 1: Identify Product and Review Sources (**REQUIRED**)

⚠️ This step is mandatory and must not be skipped.
The agent must use **interactive questioning**, asking **one question at a time**.

All questions must be delivered via the `AskUserQuestion` tool —
do **not** print static questions directly.

#### Question Flow

**Q1 — Product**

> “I’ll analyze reviews for your product.
> First — what’s the product?”
> *(Product name or URL)*

---

**Q2 — Review Sources**

> “Where should I look for reviews?”

Options:
- Amazon
- App Store / Google Play
- G2 / Capterra
- Reddit
- All of the above
- Or specify manually

---

**Q3 — Context**

> “Is this your product or a competitor’s?”
> *(Used to frame recommendations)*

---

**Q4 — Known Issues**

> “Any known issues you want me to validate or explore?”

Options:
- Yes — describe them
- No — discover all issues

---

### Question Reference Map

| Question | Determines |
|-------|------------|
| Product | What to analyze |
| Sources | Where to collect reviews |
| Context | Recommendation framing |
| Issues | Focus depth and scope |

---

## Step 2: Collect Reviews

The agent uses browser-based tools to scrape reviews from multiple platforms.

### Supported Source Types

**E‑commerce**
Amazon, Walmart, Target, Best Buy

**Software & SaaS**
G2, Capterra, TrustRadius, Product Hunt

**Mobile Apps**
App Store, Google Play Store

**General Review Sites**
Trustpilot, BBB, Yelp

**Social & Community**
Reddit, Twitter / X, YouTube comments

**Forums**
Product‑specific communities

### Review Fields Collected

- Rating (if available)
- Date
- Review text
- Helpful votes (if available)

---

## Step 3: Parallel Analysis Agents

The skill deploys **four specialized agents in parallel**, each responsible for a distinct analytical layer.

---

### Agent 1 — Review Scraper

**Purpose:​** Comprehensive review collection.

**Responsibilities:​**
- Navigate review platforms
- Extract review text and ratings
- Capture metadata (date, helpful votes)
- Handle pagination
- De‑duplicate reviews

---

### Agent 2 — Sentiment Analyzer

**Purpose:​** Emotional and sentiment analysis.

**Analyzes:​**
- Overall sentiment distribution
- Emotional intensity
- Frustration signals
- Satisfaction signals
- Sentiment trends over time

---

### Agent 3 — Issue Identifier

**Purpose:​** Problem discovery and pattern detection.

**Identifies:​**
- Common complaint themes
- Frequency per issue
- Severity indicators
- Representative quotes
- Root‑cause patterns

---

### Agent 4 — Improvement Recommender

**Purpose:​** Decision support and prioritization.

**Produces:​**
- Ranked issue list
- Concrete improvement suggestions
- Expected impact per fix
- Quick wins vs long‑term investments
- Competitive gaps

---

## Step 4: Structured Analysis Output

All agent outputs are synthesized into a **single canonical report**.

### Canonical Output Schema (JSON)

```json
{
  "product": {
    "name": "Product Name",
    "sources_analyzed": [],
    "total_reviews": 0,
    "date_range": "",
    "analysis_date": ""
  },
  "sentiment": {
    "overall_score": 0,
    "breakdown": {},
    "trend": "",
    "net_promoter_estimate": 0
  },
  "top_complaints": [],
  "top_praise": [],
  "feature_requests": [],
  "competitor_mentions": [],
  "priority_matrix": {
    "critical": [],
    "important": [],
    "nice_to_have": []
  },
  "action_plan": []
}
