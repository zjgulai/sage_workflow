from __future__ import annotations

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.api import adapters, chat, home, skills, workflows, graph, uploads, workspaces, reports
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

app.include_router(home.router, prefix="/api", tags=["Home"])
app.include_router(skills.router, prefix="/api", tags=["Skills"])
app.include_router(workflows.router, prefix="/api", tags=["Workflows"])
app.include_router(graph.router, prefix="/api", tags=["Graph"])
app.include_router(uploads.router)
app.include_router(workspaces.router)
app.include_router(reports.router)
app.include_router(chat.router)
app.include_router(adapters.router)


@app.on_event("startup")
def on_startup():
    init_db()


@app.get("/")
async def root() -> dict[str, str]:
    return {"service": "lute-starlink-api", "status": "ok"}
