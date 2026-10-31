# API Architecture

> 路特星链 backend: FastAPI, SQLite persistence, 30 endpoints, dynamic SkillRunner engine.

## Overview

- **Framework**: FastAPI (Python 3.11+)
- **Server**: Uvicorn (`python -m uvicorn app.main:app --reload`)
- **Data sources**: CSV/YAML layout files (read-only catalog) + SQLite (runtime persistence)
- **Adapter layer**: Mock external API adapters (YouTube, Amazon, Reddit) via `BaseAdapter` ABC
- **CORS**: Wide-open (`allow_origins=["*"]`)
- **Port**: 8000 (default)

## Endpoints by Domain

### Home (prefix: `/api`, tags: Home)

| Method | Path | Description | Response |
|--------|------|-------------|----------|
| GET | `/api/home/stats` | Aggregate statistics from CSV data | `{data: HomeStats}` |
| GET | `/api/home/domains` | Per-domain skill grouping with hub info | `{data: DomainInfo[]}` |
| GET | `/api/health` | Health check (verifies data files exist) | `{status, data_file, routing_file}` |

### Skills (prefix: `/api`, tags: Skills)

| Method | Path | Description | Query Params |
|--------|------|-------------|--------------|
| GET | `/api/skills` | Paginated skill catalog with filters | `search`, `domain`, `tech_type`, `complexity`, `page`, `page_size`, `sort`, `order` |
| GET | `/api/skills/hubs` | All Orchestrator-type skills (hubs) | -- |
| GET | `/api/skills/{name}` | Single skill detail | -- |
| GET | `/api/skills/{name}/routes` | Routing rules (as_from, as_to) | -- |

**Request example**:
```
GET /api/skills?search=breast&domain=%E8%B7%A8%E5%A2%83%E7%94%B5%E5%95%86&page=1&page_size=20
```

**Response example**:
```json
{
  "data": [{ "name": "...", "business_domain": "...", "tech_type": "Analyzer", ... }],
  "meta": { "total": 12, "page": 1, "page_size": 20 }
}
```

### Workflows (prefix: `/api`, tags: Workflows)

| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/workflows` | All 4 workflow templates with resolved nodes/edges |
| GET | `/api/workflows/{workflow_id}` | Single workflow detail |

### Graph (prefix: `/api`, tags: Graph)

| Method | Path | Description | Query Params |
|--------|------|-------------|--------------|
| GET | `/api/graph` | Knowledge graph nodes + edges | `domain` (optional filter) |

### Chat (prefix: `/api/chat`, tags: Chat)

| Method | Path | Description | Query Params |
|--------|------|-------------|--------------|
| GET | `/api/chat/route-intent` | Context-first Candidate routing; general content-only input fails closed with clarification | `query`, `use_llm`, `workflow_context=general|voc-comment-analysis` |

### Adapters (prefix: `/api/adapters`, tags: Adapters)

| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/adapters/amazon/search` | Amazon product search |
| GET | `/api/adapters/amazon/product/{asin}` | Product detail |
| GET | `/api/adapters/amazon/reviews/{asin}` | Customer reviews |
| GET | `/api/adapters/amazon/best-sellers` | Best-seller list |
| GET | `/api/adapters/amazon/analyze-listing/{asin}` | Listing quality analysis |
| GET | `/api/adapters/reddit/search` | Search subreddit posts |
| GET | `/api/adapters/reddit/comments/{post_id}` | Post comments |
| POST | `/api/adapters/reddit/sentiment` | Sentiment analysis |
| GET | `/api/adapters/youtube/search` | YouTube video search |
| GET | `/api/adapters/youtube/video/{video_id}` | Video stats/metadata |
| GET | `/api/adapters/youtube/comments/{video_id}` | Video comments |
| GET | `/api/adapters/youtube/trending` | Trending by category |

### Workspaces (prefix: `/api/workspaces`)

| Method | Path | Description |
|--------|------|-------------|
| POST | `/api/workspaces/` | Create workspace |
| GET | `/api/workspaces/` | List all workspaces |
| GET | `/api/workspaces/{workspace_id}` | Get workspace with runs + uploads |
| PATCH | `/api/workspaces/{workspace_id}` | Update workspace name |
| DELETE | `/api/workspaces/{workspace_id}` | Delete workspace (cascading) |
| POST | `/api/workspaces/runs` | Create workflow run (auto-generates jobs) |
| GET | `/api/workspaces/runs/{run_id}` | Get run with jobs |
| PATCH | `/api/workspaces/runs/{run_id}/status` | Update run status |
| POST | `/api/workspaces/runs/{run_id}/execute` | Execute all jobs |

### Uploads (prefix: `/api/uploads`)

| Method | Path | Description |
|--------|------|-------------|
| POST | `/api/uploads/` | Upload CSV file (multipart) |
| GET | `/api/uploads/{upload_id}` | Get upload details |

### Reports (prefix: `/api/reports`)

| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/reports/{report_id}` | Get report by ID |
| POST | `/api/reports/` | Generate report skeleton for a run |
| GET | `/api/reports/{report_id}/pdf` | Download report as PDF |

### Workspaces — Security (prefix: `/api/workspaces`)

| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/workspaces/security/audit/{skill_name}` | Run security audit on a Skill's scripts |

### Auth (prefix: `/api/auth`, tags: Auth)

| Method | Path | Description |
|--------|------|-------------|
| POST | `/api/auth/register` | Register a new user account |
| POST | `/api/auth/login` | Authenticate and return JWT token (rate limited: 5 attempts) |
| GET | `/api/auth/me` | Get current authenticated user |
| POST | `/api/auth/refresh` | Refresh the access token |

### Market (prefix: `/api/market`, tags: Market)

| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/market/skills` | Browse published skills in the market |
| POST | `/api/market/install/{skill_id}` | Install a skill from the market into the local `skills/` directory |
| POST | `/api/market/publish` | Publish a skill to the market |

### Teams (prefix: `/api/teams`, tags: Teams)

| Method | Path | Description |
|--------|------|-------------|
| POST | `/api/teams/` | Create team |
| GET | `/api/teams/` | List teams |
| POST | `/api/teams/{team_id}/members` | Add team member |
| GET | `/api/teams/{team_id}/members` | List team members |

### Health

| Method | Path | Description |
|--------|------|-------------|
| GET | `/` | Root health check: `{service, status}` |

**Total**: 49 explicit endpoints + 1 startup event.

## Authentication (Current)

**JWT-based auth** on `/api/auth/*` (register/login/me/refresh); global middleware (`app/main.py` `auth_middleware`) enforces token validation except whitelisted public paths. `LUTE_TESTING` env bypasses auth in tests (see `app/main.py` + `tests/conftest.py`).

**Public whitelist** (`app/main.py` `PUBLIC_EXACT_PATHS` + `PUBLIC_PREFIXES`):
- Exact: `/`, `/api/health`, `/api/home/stats`, `/api/home/domains`, `/api/skills`, `/api/skills/hubs`, `/api/workflows`, `/api/graph`, `/api/chat/route-intent`, `/api/auth/login`, `/api/auth/register`, `/api/market/skills`, `/docs`, `/openapi.json`, `/redoc`
- Prefix: `/api/skills/`, `/api/workflows/`, `/docs/`, `/redoc/`

**Known gap**: missing `LUTE_SECRET_KEY` falls back to an in-repo development default with a warning instead of failing startup — deployment must set this variable explicitly (adversarial audit F2).

## Error Handling

- **Standard**: FastAPI `HTTPException` with status code + detail string
  - `404`: Skill/workspace/report not found
  - `400`: Invalid parameters or status transitions
- **Missing data files**: Raises `FileNotFoundError` (would propagate as 500)
- **Adapter errors**: Returned in `AdapterResult.error` with `success=False`
- **No global exception handlers**: No `@app.exception_handler` registered
- **Response envelope**: Catalog endpoints return Pydantic models directly; workspace/adapter endpoints wrap in `{success, data}`

## Rate Limiting (Planned)

- Not yet implemented
- Recommended: per-IP rate limiting on adapter endpoints (YouTube/Amazon/Reddit)
- No API key quotas or throttling present

## Dependencies

```
fastapi, uvicorn, pyyaml, pandas, pydantic, sqlalchemy, python-multipart
```

## SkillRunner Engine

**`app/services/skill_runner.py`** -- dynamic Python import engine:

1. Discovers `scripts/core.py` or `scripts/run.py` under `skills/{name}/`
2. Tries dispatch functions in order: `process` -> `run_pipeline` -> `run` -> `main`
3. Uses `inspect.signature` for intelligent parameter matching
4. Returns `ExecutionResult` (skill_name, status, exit_code, output, error, duration_ms)
5. `execute_chain()` pipes output between sequential skills
6. Singleton via `get_runner()`

## Adapter Architecture

Base class: `BaseAdapter` (ABC)

- `__init__(api_key: str = "", use_mock: bool = True)`: defaults to mock if no key
- Abstract methods: `search(query)`, `get_details(item_id)`
- `AdapterResult`: dataclass with `success`, `data`, `error`, `source` (mock/live)

Implementations: `AmazonAdapter`, `RedditAdapter`, `YouTubeAdapter` -- all default to mock mode with realistic test data.
