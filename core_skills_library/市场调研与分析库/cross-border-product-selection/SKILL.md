# Cross-Border Product Selection Skill

## Overview

This skill is used for **cross-border e-commerce product selection** by scraping and structuring product data from platforms such as Amazon.
It enforces **detail-page–first extraction**, **SKU-level expansion**, and **strict data validation**, and outputs standardized local files for analysis.

Output formats include **JSON (structured)​** and **CSV (SKU-expanded)​**.

---

## Core Principles

- **Detail page first**: Listing pages are incomplete and must not be treated as final data sources.
- **SKU-level granularity**: Each SKU variant must be represented as an independent record.
- **Real data only**: No mock data, placeholders, or inferred values.
- **Hard validation gates**: Any unmet condition must stop execution.

---

## NEVER DO

- Construct image URLs directly from ASIN
  → Must use a three-tier image extraction mechanism

- Skip HTTP HEAD verification for image links
  → Must verify link validity before use

- Scrape only listing pages
  → Must enter every product detail page

- Create only one record per product
  → Must expand by SKU, one record per SKU

- Leave required fields empty
  → All core fields are mandatory

---

## Intent Decision Logic

User request determines scraping target by one of the following:

- Keyword search
- Category or ranking page
- Explicit ASIN list

Flow:

1. Extract ASIN list from listing page
2. For each ASIN:
   - Navigate to detail page
   - Extract full product data
   - Extract SKU variants
3. Expand records by SKU
4. Validate data integrity
5. Save local files

---

## Hard-Gate Execution Mechanism

### Phase 1: Preparation

- Target website URL is accessible
- Required field mapping is prepared

### Phase 2: Data Scraping

- Each product detail page is visited
- Rating, reviews, sales, selling points, and specs are extracted
- SKU variants (size, color, price) are extracted

### Phase 3: Data Validation

- Total record count equals the sum of all SKU counts
- Each SKU has an independent price
- No required field is empty

### Phase 4: Save

- Image links verified via HTTP HEAD (if applicable)
- Data saved locally as JSON and CSV

**If any phase fails → Stop execution and inform the user**

---

## Output Structure
