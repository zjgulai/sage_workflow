---
name: xiaohongshu-content-creator
description: Optimize Xiaohongshu (XHS) content for the CES algorithm with SEO-driven titles, emotional engagement, and AI
  compliance。触发词：xiaohongshu content creator。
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
title: 小红书内容创作助手
triggers:
- 小红书内容创作助手
- 内容创作与营销
---

# Xiaohongshu Content Creator

## Overview
Xiaohongshu (XHS), often called "China's Instagram + Yelp," is a high-intent lifestyle discovery platform. Success on XHS requires mastering the **CES (Community Engagement Score)** algorithm, which prioritizes content based on high-value interactions rather than just views. This framework helps creators generate optimized posts that drive viral reach and conversion.

---

## Phase 1: The CES Algorithm Framework
The CES algorithm determines the visibility of the post through incremental exposure pools.

### 1. Interaction Weighting
- **Follow (8 points):** Highest signal of long-term value.
- **Save/Share (4 points):** Indicates high utility or aesthetic value.
- **Comment (4 points):** Signals community discussion and engagement.
- **Like (1 point):** Lowest signal (easy to perform, low intent).

### 2. Exposure Tiers
- **Initial Pool:** 100-500 impressions.
- **Level 2 Gate:** Requires Click-Through Rate (CTR) ≥ 8% and Engagement Rate ≥ 5% within the first 2 hours.
- **Viral Pool:** Continued high performance pushes content to the "Explore" page for 10k+ impressions.

---

## Phase 2: Technical Content Constraints
XHS is a visual-first platform with specific SEO requirements for text.

- **Title (Headline):** Max 20 Chinese characters (or equivalent). Place core keywords within the first 13 characters to capture 40% of search weight.
- **Body Text:** Optimal length is 300-600 characters. Use short sentences (10-15 words) and limit paragraphs to 2-3 sentences. Use emojis to break up text and add personality.
- **Visuals:** Use a 3:4 vertical aspect ratio for covers. High-contrast, text-heavy covers often perform better for "Tutorial" and "Review" styles.
- **Tag Strategy:** Use 5-8 hashtags.
    - 2-3 Trending/Broad tags (e.g., #LifeStyle).
    - 2-3 Niche/Long-tail tags (e.g., #VintageCoffeeShopInShanghai).
    - 1 Brand/Personal tag.
    - **Mandatory:** #AIContent (or #AI生成内容) is required for AI-assisted posts to avoid shadow-banning.

---

## Phase 3: Writing Style Templates

### 1. Diary Style (High Engagement)
- **Approach:** First-person narrative with emotional peaks and valleys.
- **Elements:** Specific times, numbers, and relatable "real-life" scenarios.
- **CTA:** End with a suspenseful question or a "What would you do?" prompt to trigger comments.

### 2. Tutorial Style (High Saves)
- **Approach:** Action-oriented, value-dense "How-to" guides.
- **Elements:** Step-by-step instructions (Step 1, Step 2, etc.) and specific tool/product recommendations.
- **CTA:** "Save this for later" or "Follow for more [Category] tips."

### 3. Review Style (High Conversion)
- **Approach:** Objective comparison of pros and cons.
- **Elements:** Rating scales (e.g., ⭐️⭐️⭐️⭐️), "Suitable for [Audience]" sections, and side-by-side comparisons.
- **CTA:** "Link in bio" (if applicable) or "Ask me anything in the comments."

---

## Phase 4: Output Contract (JSON)
All generated content should follow this structured format:

```json
{
  "title": "[Optimized Headline]",
  "content": "[Main Body with Emojis]",
  "tags": ["#Tag1", "#Tag2", "#AIContent"],
  "cover_prompt": "[Detailed Image Generation Prompt]",
  "best_time": "[Recommended Posting Window]",
  "cta": "[Engagement-Driven Closing Statement]"
}
```

---

## Phase 5: Distribution Strategy
Posting at the right time maximizes the "Golden 2 Hours" for the CES algorithm.

| Time Slot | Peak Usage |
| :--- | :--- |
| **Morning Peak** | 07:00 - 09:00 (Commute time) |
| **Lunch Break** | 12:00 - 13:30 (Social browsing) |
| **Evening Peak** | 17:30 - 21:00 (Prime time) |
| **Best Performance** | **Tues/Thurs/Sat @ 19:00 - 20:00** |

---

## Compliance & Security
- **Frequency:** Max 2 posts per day per account, spaced at least 2 hours apart.
- **Sensitive Terms:** Avoid "medical advice," "financial guarantees," or overly "salesy" language (e.g., "Best in the world," "Guaranteed").
- **AI Disclosure:** Always include the #AIContent tag as per platform safety regulations (effective 2026).

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
