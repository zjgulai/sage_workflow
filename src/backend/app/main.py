from __future__ import annotations

import json

from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response

from app.api import adapters, auth, chat, home, skills, workflows, graph, uploads, workspaces, reports, market, teams
from app.core.database import init_db

app = FastAPI(
    title="路特星链 API",
    version="1.0.0",
    description="Skill catalog, workflow routing, graph visualization, and workspace management API for the 路特星链 web application.",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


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


@app.on_event("startup")
def on_startup():
    from app.core.database import init_db as _init_db
    _init_db()
    # Start auto-inspection scheduler
    try:
        from app.services.scheduler import get_scheduler
        sched = get_scheduler()
        sched.start()
    except Exception:
        pass


@app.on_event("shutdown")
def on_shutdown():
    try:
        from app.services.scheduler import get_scheduler
        get_scheduler().stop()
    except Exception:
        pass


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
