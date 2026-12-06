from __future__ import annotations

import json
import os
from contextlib import asynccontextmanager
from pathlib import Path

from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response

from app.api import adapters, auth, chat, home, lifecycle, presets, scenarios, skills, taxonomy, workflows, graph, uploads, workspaces, reports, market, teams, xpert_skills, refinery
from app.core.database import init_db


@asynccontextmanager
async def lifespan(_app: FastAPI):
    init_db()
    try:
        from app.services.scheduler import get_scheduler

        get_scheduler().start()
    except Exception:
        pass
    try:
        yield
    finally:
        try:
            from app.services.scheduler import get_scheduler

            get_scheduler().stop()
        except Exception:
            pass


app = FastAPI(
    title="Sage Store Workflow API",
    version="1.1.0",
    description="Official Sanbao Skill Marketplace, lifecycle governance, workflow routing, and benchmark API.",
    lifespan=lifespan,
)

allowed_origins = os.environ.get("CORS_ORIGINS", "http://localhost:3000,http://127.0.0.1:3000").split(",")
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_methods=["*"],
    allow_headers=["*"],
)



@app.middleware("http")
async def security_headers_middleware(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["X-XSS-Protection"] = "1; mode=block"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    if not os.environ.get("LUTE_DEV"):
        response.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    return response

@app.middleware("http")
async def rate_limit_middleware(request: Request, call_next):
    from app.core.rate_limit import rate_limit_dependency

    try:
        await rate_limit_dependency(request)
    except HTTPException as e:
        return Response(
            content=json.dumps({"success": False, "error": e.detail}),
            status_code=429,
            media_type="application/json",
        )
    return await call_next(request)

app.include_router(home.router, prefix="/api", tags=["Home"])
app.include_router(skills.router, prefix="/api", tags=["Skills"])
app.include_router(lifecycle.router, prefix="/api", tags=["Lifecycle"])
app.include_router(refinery.router)
app.include_router(scenarios.router, prefix="/api", tags=["Scenarios"])
app.include_router(taxonomy.router, prefix="/api", tags=["Taxonomy"])
app.include_router(presets.router, prefix="/api", tags=["Presets"])
app.include_router(xpert_skills.router, prefix="/api", tags=["XpertSkills"])
app.include_router(workflows.router, prefix="/api", tags=["Workflows"])
app.include_router(graph.router, prefix="/api", tags=["Graph"])
app.include_router(uploads.router)
app.include_router(workspaces.router)
app.include_router(reports.router)
app.include_router(chat.router)
app.include_router(auth.router)
app.include_router(adapters.router)
app.include_router(market.router)
app.include_router(teams.router)


# ── Global auth middleware ────────────────────────────────────────────
# All API endpoints except whitelisted public paths require authentication
PUBLIC_EXACT_PATHS = {
    "/", "/api/health", "/api/home/stats", "/api/home/domains", "/api/home/diagnostics",
    "/api/skills", "/api/skills/hubs", "/api/workflows",
    "/api/lifecycle", "/api/lifecycle/routing",
    "/api/refinery/submissions", "/api/refinery/sanbao-queue", "/api/refinery/telemetry",
    "/api/scenarios", "/api/taxonomy", "/api/presets",
    "/api/xpert-skills",
    "/api/graph", "/api/chat/route-intent",
    "/api/auth/login", "/api/auth/register", "/api/market/skills",
    "/docs", "/openapi.json", "/redoc",
}
PUBLIC_PREFIXES = (
    "/api/skills/",
    "/api/xpert-skills/",
    "/api/workflows/",
    "/api/market/v1/",
    "/api/refinery/deprecate/",
    "/docs/",
    "/redoc/",
)


def _extract_optional_user_id(request: Request) -> str | None:
    auth_header = request.headers.get("authorization") or ""
    if not auth_header.lower().startswith("bearer "):
        return None
    token = auth_header[7:].strip()
    if not token:
        return None
    try:
        import jwt as _jwt
        from app.core.auth import ALGORITHM, SECRET_KEY

        payload = _jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        sub = payload.get("sub")
        return str(sub) if sub else None
    except Exception:
        return None


def _is_public(path: str) -> bool:
    return path in PUBLIC_EXACT_PATHS or any(path.startswith(prefix) for prefix in PUBLIC_PREFIXES)


@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    request.state.user_id = _extract_optional_user_id(request)

    if os.environ.get("LUTE_TESTING"):
        return await call_next(request)

    if _is_public(request.url.path):
        return await call_next(request)

    from app.core.auth import security, SECRET_KEY, ALGORITHM
    try:
        credentials = await security(request)
    except HTTPException as exc:
        return Response(
            content=json.dumps({"success": False, "error": exc.detail}),
            status_code=exc.status_code,
            media_type="application/json",
        )
    if credentials is None:
        return Response(
            content=json.dumps({"success": False, "error": "Authentication required"}),
            status_code=401,
            media_type="application/json",
        )

    try:
        import jwt as _jwt
        payload = _jwt.decode(credentials.credentials, SECRET_KEY, algorithms=[ALGORITHM])
        if not payload.get("sub"):
            raise ValueError("No sub in token")
        request.state.user_id = str(payload["sub"])
    except Exception:
        return Response(
            content=json.dumps({"success": False, "error": "Invalid or expired token"}),
            status_code=401,
            media_type="application/json",
        )

    response = await call_next(request)
    return response


@app.get("/")
async def root() -> dict[str, str]:
    return {"service": "lute-starlink-api", "status": "ok"}


@app.get("/api/monitor")
async def monitor():
    """System monitoring dashboard — task status + health summary."""
    from app.services.scheduler import get_scheduler
    sched = get_scheduler()
    status = sched.get_status()
    # Run all inspections on demand
    results = [r.to_dict() for r in sched.run_all()]
    return {
        "success": True,
        "data": {
            "scheduler": status,
            "last_inspection": results,
            "skills_count": len([d for d in (Path(__file__).resolve().parent.parent.parent.parent / "skills").iterdir() if d.is_dir() and not d.name.startswith("_")]) if (Path(__file__).resolve().parent.parent.parent.parent / "skills").exists() else 0,
        }
    }


@app.get("/api/monitor/history")
async def monitor_history(task_id: str = "skill-health-scan", limit: int = 10):
    """Get task execution history."""
    from app.services.scheduler import get_scheduler
    sched = get_scheduler()
    return {"success": True, "data": sched.get_results(task_id, limit)}
