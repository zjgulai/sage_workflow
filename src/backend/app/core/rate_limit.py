"""Simple in-memory rate limiter (token bucket algorithm)."""
from dataclasses import dataclass, field
from time import time
from fastapi import Request, HTTPException


@dataclass
class TokenBucket:
    tokens: float
    last_refill: float
    rate: float  # tokens per second
    capacity: float  # max tokens

    def consume(self, tokens: float = 1.0) -> bool:
        now = time()
        elapsed = now - self.last_refill
        self.tokens = min(self.capacity, self.tokens + elapsed * self.rate)
        self.last_refill = now
        if self.tokens >= tokens:
            self.tokens -= tokens
            return True
        return False


class RateLimiter:
    """Per-IP rate limiter."""

    def __init__(self, requests_per_minute: int = 60, burst: int = 10):
        self.rate = requests_per_minute / 60.0
        self.capacity = burst
        self._buckets: dict[str, TokenBucket] = {}

    def is_allowed(self, key: str) -> bool:
        if key not in self._buckets:
            self._buckets[key] = TokenBucket(
                tokens=self.capacity,
                last_refill=time(),
                rate=self.rate,
                capacity=self.capacity,
            )
        # Cleanup old entries periodically to prevent memory leak
        if len(self._buckets) > 10_000:
            self._buckets.clear()
        return self._buckets[key].consume()


# Global instances
general_limiter = RateLimiter(requests_per_minute=180, burst=40)


def _client_ip(request: Request) -> str:
    peer = request.client.host if request.client else "unknown"
    if peer in ("127.0.0.1", "::1", "localhost"):
        real_ip = (request.headers.get("x-real-ip") or "").strip()
        if real_ip:
            return real_ip
        xff = (request.headers.get("x-forwarded-for") or "").split(",")[0].strip()
        if xff:
            return xff
    return peer


async def rate_limit_dependency(request: Request):
    if not general_limiter.is_allowed(_client_ip(request)):
        raise HTTPException(429, "Too many requests. Please slow down.")
