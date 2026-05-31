# Review Summarizer

## Overview

Review Summarizer is a skill for scraping, analyzing, and summarizing product or business reviews from multiple platforms. It converts large volumes of public review data into concise, structured insights, including sentiment analysis, pros and cons, recurring themes, and recommendation signals.

This skill is designed for research, decision support, content generation, and ongoing review monitoring.

---

## Core Capabilities

### 1. Multi-Platform Review Scraping

Supports collecting reviews from multiple public platforms.

**Supported platforms**
- Amazon (product reviews)
- Google (Google Maps, Google Shopping)
- Yelp (business and product reviews)
- TripAdvisor (hotels, restaurants, attractions)
- Custom platforms via URL pattern matching

**Scraping options**
- All reviews or specific time ranges
- Verified purchases only
- Rating-based filters (1–5 stars)
- Include images and media
- Maximum review count limits

### 2. Sentiment Analysis

Analyzes review sentiment from both overall and aspect-based perspectives.

**Includes**
- Overall sentiment score (-1.0 to +1.0)
- Sentiment distribution (positive / neutral / negative)
- Key sentiment drivers
- Sentiment trend over time
- Aspect-based sentiment (for example: battery life, quality, shipping)

### 3. Insight Extraction

Extracts the most relevant patterns and themes from reviews.

**Automatically identifies**
- Top pros
- Common complaints and cons
- Frequently asked questions
- Use cases and applications
- Competitive comparisons
- Feature-specific feedback

### 4. Summary Generation

Produces summaries in multiple practical formats.

**Output options**
- Executive summary (150–200 words)
- Detailed category breakdown
- Pros / cons lists with frequency counts
- Statistical summary (average rating, review count, etc.)
- CSV export for analysis
- Markdown report for documentation

### 5. Recommendation Engine

Generates recommendations from review-derived signals.

**Recommendation inputs**
- Overall sentiment score
- Review volume and recency
- Verified purchase ratio
- Aspect-based ratings
- Competitive comparison

---

## Quick Start

### Summarize Amazon Product Reviews

```bash
python3 scripts/scrape_reviews.py \
  --url "https://amazon.com/product/dp/B0XXXXX" \
  --platform amazon \
  --max-reviews 100 \
  --output amazon_summary.md
