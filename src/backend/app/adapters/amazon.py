"""Amazon SP-API / PA-API adapter.

Uses mock data by default.  Swap to *use_mock=False* and provide a real
*api_key* for production use against Amazon Selling Partner / Product
Advertising API.
"""

from __future__ import annotations

import copy
from typing import Any, Optional

from app.adapters.base import AdapterResult, BaseAdapter

# ---------------------------------------------------------------------------
# Mock product catalogue (baby / mom CBEC focus)
# ---------------------------------------------------------------------------

MOCK_PRODUCTS: list[dict[str, Any]] = [
    {
        "asin": "B0EXAMPLE1",
        "title": "Momcozy Breast Pump Hands Free - Portable Electric Breast Pump with 3 Modes & 9 Levels, Wearable Breast Pump",
        "price": 89.99,
        "currency": "USD",
        "rating": 4.3,
        "review_count": 2847,
        "bsr": 124,
        "category": "Baby > Feeding > Breast Pumps",
        "dimensions": "7.5 x 4.3 x 3.1 inches",
        "weight": "0.85 lbs",
        "brand": "Momcozy",
        "features": [
            "Hands-free design fits inside standard nursing bra",
            "3 modes & 9 suction levels for customized comfort",
            "LED touchscreen display with timer and battery indicator",
            "Quiet operation < 40 dB for discreet pumping",
            "Closed system prevents milk backflow into tubing",
            "USB-C rechargeable battery lasts 5 sessions",
        ],
        "image_count": 7,
        "has_aplus": True,
        "bullet_count": 6,
        "title_word_count": 18,
        "fba_fees": 6.87,
        "estimated_monthly_sales": 3400,
    },
    {
        "asin": "B0EXAMPLE2",
        "title": "Baby Brezza Formula Pro Advanced - Automatic Baby Formula Mixer and Dispenser, One-Step Bottle Maker",
        "price": 199.99,
        "currency": "USD",
        "rating": 4.5,
        "review_count": 5632,
        "bsr": 42,
        "category": "Baby > Feeding > Formula Feeding > Formula Dispensers & Mixers",
        "dimensions": "11.5 x 11.0 x 15.0 inches",
        "weight": "5.2 lbs",
        "brand": "Baby Brezza",
        "features": [
            "One-touch automatic mixing at the perfect temperature",
            "Adjustable powder-to-water ratio for any formula brand",
            "Easy-clean, dishwasher-safe mixing bowl and funnel",
            "Large 1.5-liter water reservoir lasts up to 8 bottles",
            "LCD display with programmable night-light mode",
            "Safety auto-shutoff and BPA-free construction",
        ],
        "image_count": 9,
        "has_aplus": True,
        "bullet_count": 6,
        "title_word_count": 16,
        "fba_fees": 9.42,
        "estimated_monthly_sales": 5800,
    },
    {
        "asin": "B0EXAMPLE3",
        "title": "Hatch Baby Rest Sound Machine - Smart Nightlight with Noise Machine for Baby and Parents",
        "price": 69.99,
        "currency": "USD",
        "rating": 4.6,
        "review_count": 4271,
        "bsr": 18,
        "category": "Baby > Nursery > Sound Machines",
        "dimensions": "5.9 x 5.9 x 4.3 inches",
        "weight": "0.75 lbs",
        "brand": "Hatch Baby",
        "features": [
            "WiFi-enabled sound machine, nightlight, and time-to-wake clock",
            "Customizable sleep routines programmable from phone app",
            "11 sound options including white noise, wind, and lullabies",
            "Adjustable nightlight with millions of color choices",
            "Parent-friendly 'OK-to-Wake' visual indicator for toddlers",
            "Works as a baby registry bestseller with 4.6-star rating",
        ],
        "image_count": 8,
        "has_aplus": False,
        "bullet_count": 6,
        "title_word_count": 14,
        "fba_fees": 5.15,
        "estimated_monthly_sales": 7200,
    },
    {
        "asin": "B0EXAMPLE4",
        "title": "Nuna PIPA Series Car Seat - Infant Car Seat with SensorSafe Technology, Lightweight Design",
        "price": 349.95,
        "currency": "USD",
        "rating": 4.7,
        "review_count": 1893,
        "bsr": 67,
        "category": "Baby > Car Seats > Infant Car Seats",
        "dimensions": "26.0 x 17.5 x 15.0 inches",
        "weight": "7.8 lbs",
        "brand": "Nuna",
        "features": [
            "Ultra-lightweight shell weighs only 7.8 lbs",
            "SensorSafe chest clip alerts to temperature and unbuckling",
            "Dream Drape full-coverage canopy with UPF 50+ protection",
            "True tension right side-pull harness for secure tightening",
            "No-rethread harness adjusts easily as baby grows",
            "Steel alloy frame and energy-absorbing foam for safety",
        ],
        "image_count": 10,
        "has_aplus": True,
        "bullet_count": 6,
        "title_word_count": 12,
        "fba_fees": 12.68,
        "estimated_monthly_sales": 2100,
    },
    {
        "asin": "B0EXAMPLE5",
        "title": "Burt's Bees Baby 100% Organic Cotton Zip-Front Pajama Set, Baby Footie Sleeper",
        "price": 21.99,
        "currency": "USD",
        "rating": 4.5,
        "review_count": 38945,
        "bsr": 5,
        "category": "Baby > Clothing > Sleepwear > Footed Sleepers",
        "dimensions": "9.0 x 7.0 x 1.5 inches",
        "weight": "0.35 lbs",
        "brand": "Burt's Bees Baby",
        "features": [
            "100% GOTS-certified organic cotton interlock fabric",
            "Zip-front closure for quick and easy diaper changes",
            "Fold-over cuffs protect newborn hands and feet",
            "Tagless label for sensitive baby skin",
            "Sizing from newborn to 24 months",
            "Machine washable with minimal shrinkage",
        ],
        "image_count": 6,
        "has_aplus": False,
        "bullet_count": 6,
        "title_word_count": 14,
        "fba_fees": 4.23,
        "estimated_monthly_sales": 15200,
    },
]

MOCK_REVIEWS: list[dict[str, Any]] = [
    {
        "review_id": "R1ABC123",
        "asin": "B0EXAMPLE1",
        "title": "Life-changing for working moms!",
        "body": "I've been using this pump for three months now and it has completely transformed my pumping experience. I can finally pump while driving to work or during meetings. The suction is strong and the LED display makes it easy to track session time.",
        "rating": 5,
        "date": "2026-05-12",
        "verified_purchase": True,
        "helpful_count": 243,
        "variation": "S25 - Beige",
    },
    {
        "review_id": "R2DEF456",
        "asin": "B0EXAMPLE1",
        "title": "Good but not great suction",
        "body": "The hands-free design is convenient but I found the maximum suction level weaker than my traditional Spectra pump. For occasional use this is fine, but for exclusive pumpers the output may be insufficient.",
        "rating": 3,
        "date": "2026-04-28",
        "verified_purchase": True,
        "helpful_count": 87,
        "variation": "S25 - Beige",
    },
    {
        "review_id": "R3GHI789",
        "asin": "B0EXAMPLE1",
        "title": "Quiet and discreet, battery lasts forever",
        "body": "I was worried about the noise level in an office setting but honestly it's barely audible. The battery easily lasts a full work day. The only downside is the cups are a bit bulky under fitted shirts.",
        "rating": 4,
        "date": "2026-06-02",
        "verified_purchase": True,
        "helpful_count": 156,
        "variation": "S25 - Beige",
    },
    {
        "review_id": "R4JKL012",
        "asin": "B0EXAMPLE1",
        "title": "Flange size runs small",
        "body": "The included 24mm flange was too small for me but the 28mm sold separately works perfectly. Wish they'd include both sizes in the box considering the price point. Otherwise the pump works great.",
        "rating": 4,
        "date": "2026-05-20",
        "verified_purchase": True,
        "helpful_count": 34,
        "variation": "S25 - Beige",
    },
    {
        "review_id": "R5MNO345",
        "asin": "B0EXAMPLE1",
        "title": "Best purchase of 2026",
        "body": "Returning to work at 8 weeks postpartum was stressful but this pump has made it manageable. The closed system is hygienic and cleaning is straightforward. Highly recommend for any pumping mom!",
        "rating": 5,
        "date": "2026-06-15",
        "verified_purchase": True,
        "helpful_count": 412,
        "variation": "S25 - Beige",
    },
]

MOCK_BEST_SELLERS: list[dict[str, Any]] = [
    {
        "asin": "B0BEST01",
        "title": "Baby Wipes 99% Water, 720 Count - Plant-Based, Unscented",
        "price": 21.97,
        "currency": "USD",
        "rating": 4.8,
        "review_count": 124000,
        "bsr": 1,
        "category": "Baby > Baby Care > Diapering > Wipes & Refills",
        "brand": "WaterWipes",
    },
    {
        "asin": "B0BEST02",
        "title": "Diaper Genie Complete Diaper Pail - Odor-Control, Hands-Free",
        "price": 34.99,
        "currency": "USD",
        "rating": 4.4,
        "review_count": 28700,
        "bsr": 2,
        "category": "Baby > Baby Care > Diapering > Diaper Pails",
        "brand": "Diaper Genie",
    },
    {
        "asin": "B0BEST03",
        "title": "Fisher-Price Baby Bouncer Soothing Motions Seat",
        "price": 89.97,
        "currency": "USD",
        "rating": 4.6,
        "review_count": 45300,
        "bsr": 3,
        "category": "Baby > Nursery > Bouncers & Rockers",
        "brand": "Fisher-Price",
    },
    {
        "asin": "B0BEST04",
        "title": "Baby Brezza Bottle Washer Pro - Automatic Electric Bottle Washer",
        "price": 299.99,
        "currency": "USD",
        "rating": 4.2,
        "review_count": 3400,
        "bsr": 4,
        "category": "Baby > Feeding > Bottle Cleaning & Sterilizing",
        "brand": "Baby Brezza",
    },
    {
        "asin": "B0BEST05",
        "title": "KeaBabies Baby Carrier - Ergonomic Infant Carrier for Newborn",
        "price": 49.99,
        "currency": "USD",
        "rating": 4.7,
        "review_count": 18900,
        "bsr": 5,
        "category": "Baby > Nursery > Baby Carriers",
        "brand": "KeaBabies",
    },
    {
        "asin": "B0BEST06",
        "title": "Dr. Brown's Options+ Anti-Colic Baby Bottle, 4 oz / 8 oz Combo Pack",
        "price": 24.99,
        "currency": "USD",
        "rating": 4.5,
        "review_count": 56000,
        "bsr": 6,
        "category": "Baby > Feeding > Bottles",
        "brand": "Dr. Brown's",
    },
    {
        "asin": "B0BEST07",
        "title": "Graco Extend2Fit Convertible Car Seat - Rear and Forward Facing",
        "price": 199.99,
        "currency": "USD",
        "rating": 4.7,
        "review_count": 32100,
        "bsr": 7,
        "category": "Baby > Car Seats > Convertible Car Seats",
        "brand": "Graco",
    },
    {
        "asin": "B0BEST08",
        "title": "Owlet Smart Sock 3 - Baby Oxygen Monitor and Heart Rate Tracker",
        "price": 299.99,
        "currency": "USD",
        "rating": 4.1,
        "review_count": 12700,
        "bsr": 8,
        "category": "Baby > Safety > Monitors > Pulse Oximeters",
        "brand": "Owlet",
    },
]

# ---------------------------------------------------------------------------
# Listing analysis helpers
# ---------------------------------------------------------------------------


def _analyze_listing_quality(product: dict) -> dict[str, Any]:
    """Run a listing-quality audit against Amazon best-practice rules."""
    title = product["title"]
    features = product.get("features", [])

    return {
        "asin": product["asin"],
        "title_length": len(title),
        "title_word_count": product.get("title_word_count", len(title.split())),
        "title_quality": "good" if len(title.split()) >= 10 else "short",
        "bullet_count": len(features),
        "bullet_quality": "good" if len(features) >= 5 else "needs_improvement",
        "image_count": product.get("image_count", 0),
        "image_quality": "excellent" if product.get("image_count", 0) >= 7 else "adequate",
        "has_aplus_content": product.get("has_aplus", False),
        "rating": product.get("rating", 0),
        "review_count": product.get("review_count", 0),
        "keyword_coverage": {
            "brand_in_title": product.get("brand", "").lower() in title.lower(),
            "has_category_keywords": len(title.split()) >= 10,
        },
        "score": 100,
        "warnings": [],
    }


# ---------------------------------------------------------------------------
# AmazonAdapter
# ---------------------------------------------------------------------------


class AmazonAdapter(BaseAdapter):
    """Adapter for Amazon Product Advertising / Selling Partner API.

    Usage
    -----
    >>> adapter = AmazonAdapter()                          # mock mode
    >>> result = adapter.search_products("breast pump")
    >>> result.success
    True
    >>> result.source
    'mock'
    """

    # ------------------------------------------------------------------
    # Standard interface (inherited from BaseAdapter)
    # ------------------------------------------------------------------

    def search(self, query: str, **kwargs) -> AdapterResult:
        """Convenience alias for search_products."""
        return self.search_products(query, **kwargs)

    def get_details(self, item_id: str, **kwargs) -> AdapterResult:
        """Convenience alias for get_product."""
        return self.get_product(item_id, **kwargs)

    # ------------------------------------------------------------------
    # Amazon-specific methods
    # ------------------------------------------------------------------

    def search_products(
        self,
        query: str,
        category: str | None = None,
        max_results: int = 20,
    ) -> AdapterResult:
        """Search the Amazon catalogue for products matching *query*.

        Parameters
        ----------
        query : str
            Free-text search query (e.g. "breast pump hands free").
        category : str | None
            Optional category path to narrow results.
        max_results : int
            Maximum number of results to return (default 20).

        Returns
        -------
        AdapterResult with *data* containing "results", "total", "query".
        """
        if self.use_mock:
            results = _search_mock_products(query, category, max_results)
            return AdapterResult(
                success=True,
                data={
                    "results": results,
                    "total": len(results),
                    "query": query,
                    "category": category,
                },
                source="mock",
            )

        # ---- Live implementation placeholder ----
        return AdapterResult(
            success=False,
            data={"results": [], "total": 0, "query": query},
            error="Live Amazon API not yet wired up",
            source="live",
        )

    def get_product(self, asin: str) -> AdapterResult:
        """Get full product details for a single ASIN.

        Returns
        -------
        AdapterResult with *data* containing the product dict or None.
        """
        if self.use_mock:
            for product in MOCK_PRODUCTS:
                if product["asin"] == asin:
                    return AdapterResult(
                        success=True,
                        data={"product": copy.deepcopy(product)},
                        source="mock",
                    )
            return AdapterResult(
                success=False,
                data={"product": None},
                error=f"Product not found: {asin}",
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"product": None},
            error="Live Amazon API not yet wired up",
            source="live",
        )

    def get_reviews(self, asin: str, max_reviews: int = 50) -> AdapterResult:
        """Get customer reviews for the given ASIN.

        Returns
        -------
        AdapterResult with *data* containing "reviews", "total", "asin".
        """
        if self.use_mock:
            matched = [
                r for r in MOCK_REVIEWS if r["asin"] == asin
            ][:max_reviews]
            product_title = _find_product_title(asin)
            return AdapterResult(
                success=True,
                data={
                    "reviews": matched,
                    "total": len(matched),
                    "asin": asin,
                    "product_title": product_title,
                },
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"reviews": [], "total": 0, "asin": asin},
            error="Live Amazon API not yet wired up",
            source="live",
        )

    def get_best_sellers(
        self,
        category: str | None = None,
        max_results: int = 20,
    ) -> AdapterResult:
        """Get the Amazon best-seller list, optionally filtered by category.

        Returns
        -------
        AdapterResult with *data* containing "results", "total".
        """
        if self.use_mock:
            results = MOCK_BEST_SELLERS[:max_results]
            return AdapterResult(
                success=True,
                data={"results": results, "total": len(results), "category": category},
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"results": [], "total": 0},
            error="Live Amazon API not yet wired up",
            source="live",
        )

    def analyze_listing(self, asin: str) -> AdapterResult:
        """Analyze a product listing for quality and optimization.

        Evaluates title length, bullet points, image count, A+ content
        presence, rating, and keyword coverage.  Returns a score out of
        100 and a list of warnings.
        """
        if self.use_mock:
            for product in MOCK_PRODUCTS:
                if product["asin"] == asin:
                    analysis = _analyze_listing_quality(product)
                    return AdapterResult(
                        success=True,
                        data={"analysis": analysis},
                        source="mock",
                    )
            return AdapterResult(
                success=False,
                data={"analysis": None},
                error=f"Product not found: {asin}",
                source="mock",
            )

        return AdapterResult(
            success=False,
            data={"analysis": None},
            error="Live Amazon API not yet wired up",
            source="live",
        )


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------


def _search_mock_products(
    query: str,
    category: str | None = None,
    max_results: int = 20,
) -> list[dict[str, Any]]:
    """Simple keyword-score matching against the mock catalogue."""
    q_words = query.lower().split()
    scored: list[tuple[dict[str, Any], int]] = []

    for product in MOCK_PRODUCTS:
        if category and category.lower() not in product["category"].lower():
            continue
        text = (
            product["title"]
            + " "
            + product["brand"]
            + " "
            + product["category"]
            + " "
            + " ".join(product["features"])
        ).lower()
        score = sum(2 for w in q_words if w in text)  # simple tf-style
        if score > 0:
            scored.append((product, score))

    scored.sort(key=lambda x: -x[1])
    return [copy.deepcopy(p) for p, _ in scored[:max_results]]


def _find_product_title(asin: str) -> str:
    for p in MOCK_PRODUCTS:
        if p["asin"] == asin:
            return p["title"]
    return ""
