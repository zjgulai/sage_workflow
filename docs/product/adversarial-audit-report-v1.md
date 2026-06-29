---
title: 对抗式审计报告 — 脆弱点、债务与修复方案
doc_type: audit
module: lute-starlink
topic: adversarial-security-audit
status: final
created: 2026-06-29
source: ai
---

# 路特星链 — 对抗式审计报告 v1.0

> 审计方法：攻击者视角 × 运维工程师视角 × 新开发者视角 × 数据工程师视角，四维交叉验证。
> 审计日期: 2026-06-29 | 审计范围: 全栈 (249 Python 文件 + 38 前端文件 + 配置 + Docker)

---

## 一、发现总览

| 严重度 | 数量 | 关键问题聚类 |
|--------|------|------------|
| **CRITICAL** | 7 | 认证缺失、JWT密钥硬编码、market文件写入无保护、Docker构建断裂、路径注入 |
| **HIGH** | 8 | CORS通配符、上传路径穿越、Alembic迁移缺失、API双格式、DB路径错误、352内联样式 |
| **MEDIUM** | 12 | TOCTOU沙箱、localStorage token、CSV数据空白、无RBAC、service-worker地址 |
| **LOW** | 6 | 无安全头、调度器中断、README错误、缓存策略 |

---

## 二、CRITICAL — 必须立即修复

### F1: 49/54 API端点零认证 🔴

**位置**: 全部 `app/api/*.py`
**影响**: 攻击者无需任何凭证即可：删除所有workspace、触发真实脚本执行、上传恶意文件、安装任意Skill写入文件系统、查看所有用户数据。

**根本原因**: `auth.py:45` 使用 `HTTPBearer(auto_error=False)`，`require_user` 只在 teams.py(4个) 和 auth.py /me(1个) 中使用。其余 49 个端点无任何认证依赖。

**修复方案**: 对以下端点添加 `Depends(require_user)`:
- `workspaces.py`: 全部 CRUD + execute + security/audit
- `uploads.py`: POST upload
- `reports.py`: POST create, GET pdf
- `market.py`: POST install, POST publish
- `adapters.py`: 全部 adapter 端点 (含敏感业务数据)
- `chat.py`: GET route-intent (可匿名，但需限流更严格)
- `main.py`: GET /api/monitor (系统信息泄露)

```python
# auth.py — 同时也改为 auto_error=True
security = HTTPBearer(auto_error=True)
```

### F2: JWT密钥硬编码可伪造 🔴

**位置**: `app/core/auth.py:16`
```python
SECRET_KEY = os.environ.get("LUTE_SECRET_KEY", "lute-starlink-dev-key-change-in-production")
```
**影响**: 任何有源码访问权限的人都知道JWT签名密钥，可伪造任意用户的token。

**修复方案**:
```python
SECRET_KEY = os.environ.get("LUTE_SECRET_KEY")
if not SECRET_KEY:
    raise RuntimeError("LUTE_SECRET_KEY environment variable is required")
# 仅在开发环境允许默认密钥
if SECRET_KEY == "lute-starlink-dev-key-change-in-production" and os.environ.get("LUTE_ENV") != "development":
    raise RuntimeError("Insecure default SECRET_KEY not allowed in non-dev environments")
```

### F3: Market安装写入文件无保护 🔴

**位置**: `app/api/market.py:66-115`, `POST /api/market/install/{skill_id}`
**影响**: 无认证、无文件名校验、无路径消毒。攻击者用 POST 写入任意文件到 `skills/{name}/SKILL.md`，然后通过 `execute?real=true` 触发执行。

**修复方案**:
1. 添加 `require_user`
2. 校验 skill_name 格式：`re.match(r'^[a-z0-9]+(-[a-z0-9]+)*$', name)`
3. 限制写入路径：`target_dir.resolve()` 必须在 `settings.repository_root / "skills"` 内
4. 限制 SKILL.md 大小：最多 64KB

### F4: 文件上传路径穿越 🔴

**位置**: `app/api/uploads.py:41`
```python
file_path = os.path.join(UPLOAD_DIR, f"{workspace_id}_{file.filename}")
```
**影响**: `file.filename` 直接拼入路径，无消毒。攻击者上传 `../../../etc/cron.d/evil` 可写入系统目录。

**修复方案**:
```python
import uuid, re
safe_name = re.sub(r'[^a-zA-Z0-9._-]', '_', file.filename)
file_path = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex[:8]}_{safe_name}")
if not Path(file_path).resolve().is_relative_to(Path(UPLOAD_DIR).resolve()):
    raise HTTPException(400, "Invalid file path")
```

### F5: 前端Docker构建断裂 🔴

**位置**: `src/frontend/Dockerfile.frontend:4`
```dockerfile
RUN npm ci
```
**影响**: `npm ci` 需要 `package-lock.json`，但 `src/frontend/` 中不存在该文件。构建会直接失败。

**修复方案**: 生成 `package-lock.json`（在可联网环境运行 `npm install`），或改用 `npm install --omit=dev`。

### F6: CORS `allow_origins=["*"]` 🔴

**位置**: `app/main.py:19-23`
**影响**: 任意网站可向API发送已认证请求（若用户已登录，浏览器自动携带 cookie / localStorage token）。

**修复方案**:
```python
allowed_origins = os.environ.get("CORS_ORIGINS", "http://localhost:3000").split(",")
app.add_middleware(CORSMiddleware, allow_origins=allowed_origins, ...)
```

### F7: `repository_root` 解析路径错误 🔴

**位置**: `app/core/config.py:12`, `_default_repository_root()`
```python
return Path(__file__).resolve().parents[4]  # 4 levels up from core/config.py → src/
```
**影响**: 所有文件路径操作（skills CSV、routing YAML、数据库、uploads）基于 `src/` 而非项目根目录。数据库写入 `src/data/` 而非 `data/`。Docker volume mount 指向 `/app/data` 但代码写入 `/app/src/data/`。容器中数据全部丢失。

**修复方案**: `parents[4]` → `parents[5]`（core/config.py → app/ → backend/ → src/ → . → 项目根）

---

## 三、HIGH — 应本周修复

### H1: JWT存localStorage 无httpOnly保护
- Token存 `localStorage`，XSS攻击可直接窃取
- 修复: 生产环境改用 httpOnly cookie + CSRF token，或至少设短TTL access token (15min) + refresh token

### H2: 无Alembic迁移文件
- `alembic/versions/` 只有 `.gitkeep`，`Base.metadata.create_all()` 绕过迁移
- 修复: 生成初始迁移 `alembic revision --autogenerate -m "initial"`

### H3: API响应双格式不统一
- `home/skills/workflows/graph` 返回裸 Pydantic 模型；`workspaces/reports/auth` 返回 `{success, data}` 包装
- 修复: 统一为 `{success: True, data: {...}}` 格式，或至少前端 API client 自动标准化

### H4: 55/81 Skills的CSV input为空, 57/81 output为空
- 前端 Catalog 卡片和详情页的 input/output 区域为空白
- 修复: 优先补齐 Tier 1-2 15个高频 Skill。剩余的在 `sync_skills.py` 中标记为 "待补充"

### H5: 352个内联style属性
- 各页面大量 `style={{}}`，无复用，难维护
- 修复: 将高频样式提取到 `globals.css` 为 CSS class

### H6: 沙箱绕过 (TOCTOU + 反射)
- regex审计后 `importlib` 同进程加载，可被绕过
- 修复: 短期 — 同时审计 loaded module 的 `__dict__`；长期 — subprocess + RestrictedPython

### H7: Token 8小时无刷新无吊销
- 一旦签发无法吊销，泄露后持续有效8小时
- 修复: 缩短到30分钟，加 refresh token 端点

### H8: Rate limit 可被 LUTE_TESTING 环境变量绕过
- 设置 `LUTE_TESTING=1` 完全禁用限流
- 修复: 移除环境变量检查，改为测试配置中 patch `general_limiter`

---

## 四、MEDIUM — 本月修复

| # | 问题 | 修复 |
|---|------|------|
| M1 | `auth.py` `auto_error=False` 使认证可被静默绕过 | 改为 `auto_error=True` |
| M2 | 26/81 Skill 的 `related_skills` 为空 | 补齐关联关系 |
| M3 | User 模型未关联 Workspace | 添加 `workspace.user_id` FK |
| M4 | `TeamMember`/`Team` 缺级联删除 | 添加 `cascade="all, delete-orphan"` |
| M5 | Scheduler 停服不等任务完成 | 加 `join(timeout=5)` |
| M6 | `upload_file` 吞所有CSV错误 | 区分错误类型，至少 log 异常 |
| M7 | 无安全响应头 | 加 `X-Content-Type-Options`, `X-Frame-Options`, `CSP` |
| M8 | 登录/注册无限流保护 | 加 per-IP rate limit，失败计数 |
| M9 | Docker容器 root 运行 | 加 `USER appuser` |
| M10 | 无 .env 在 .gitignore | 添加 `.env*` 排除 |
| M11 | Upload 无文件内容校验 | 加 magic bytes 检测 |
| M12 | `PYTHONPATH=.` vs `PYTHONPATH=..` README错误 | 修正为 `PYTHONPATH=..` 或写清 `cd src && PYTHONPATH=.` |

---

## 五、LOW — 季度优化

| # | 问题 |
|---|------|
| L1 | 无 `helmet` 式安全头 (CSP/HSTS/X-Frame) |
| L2 | `bare except: pass` 在 main.py on_shutdown |
| L3 | `upload_file` 吞CSV错误无日志 |
| L4 | 缓存策略 `Cache-Control` 缺失 |
| L5 | Service Worker 缓存 `/api/` 以外的静态资源 — 正确，但 PWA 缓存策略无版本控制 |
| L6 | `workers.py` 436行违反 SRP |

---

## 六、执行计划

### 今日 — CRITICAL 修复 (2h)

| # | 任务 | 文件 |
|---|------|------|
| 1 | 加 `require_user` 到 49 个端点 | `app/api/*.py` (全部) |
| 2 | JWT 移除默认密钥 | `app/core/auth.py` |
| 3 | Market 加认证 + 路径消毒 | `app/api/market.py` |
| 4 | Upload 路径消毒 | `app/api/uploads.py` |
| 5 | `repository_root` 修正 | `app/core/config.py` |
| 6 | CORS 限制 | `app/main.py` |
| 7 | 生成 package-lock.json | `src/frontend/` |

### 本周 — HIGH 修复 (4h)

| # | 任务 |
|---|------|
| 8 | 生成 Alembic 初始迁移 |
| 9 | 统一 API 响应格式 |
| 10 | 补齐 Tier 1-2 Skills 的 CSV input/output |
| 11 | 提取内联样式到 CSS class |

### 本月 — MEDIUM 修复 (6h)

| # | 任务 |
|---|------|
| 12 | User-Workspace 关联 + RBAC 接线 |
| 13 | Token refresh 端点 |
| 14 | 安全响应头中间件 |
| 15 | 登录限流 |
| 16 | Docker USER 切换 |

---

**审计完成** | 发现 33 项问题 | 7 CRITICAL · 8 HIGH · 12 MEDIUM · 6 LOW
