"""Test configuration — patch rate limiter and auth for test mode."""
import os

# Signal test mode for auth middleware
os.environ["LUTE_TESTING"] = "1"

def pytest_configure(config):
    """Override rate limiter before any test imports."""
    from app.core.rate_limit import RateLimiter, general_limiter
    # Replace with unlimited limiter for tests
    permissive = RateLimiter(requests_per_minute=60000, burst=60000)
    general_limiter.rate = permissive.rate
    general_limiter.capacity = permissive.capacity
    # Clear any existing buckets
    general_limiter._buckets.clear()
