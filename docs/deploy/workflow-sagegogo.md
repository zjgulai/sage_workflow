# 生产部署 Runbook — workflow.sagegogo.com

Sage Store Workflow 工作台的生产部署记录与操作手册。

## 架构

```
Internet
  └─ 宿主机 Nginx :443 (workflow.sagegogo.com, Let's Encrypt)
       ├─ location /api/ → 127.0.0.1:18000  (sage_workflow_backend, FastAPI :8000)
       └─ location /     → 127.0.0.1:13000  (sage_workflow_frontend, Next.js :3000)
```

- 宿主机：腾讯云轻量服务器 `81.68.192.59`（TencentOS 4，x86_64，Docker 29.7 + Compose v5.4）
- 反代：宿主机 Nginx，配置 `/etc/nginx/conf.d/workflow.sagegogo.com.conf`（certbot 管理）
- 应用目录：`/opt/sage-workflow/`（源码快照 + `.env` + `data/`）
- Compose：`docker-compose.prod.yml`（容器 `sage_workflow_backend` / `sage_workflow_frontend`）
- 端口仅绑定 `127.0.0.1`，不直接暴露公网

## 目录与数据

| 挂载 | 容器内路径 | 说明 |
|---|---|---|
| `./layout` | `/app/layout:ro` | 技能结构 CSV/YAML（只读） |
| `./skills` | `/app/skills:ro` | 259 个正式 skill + `_shared`（只读） |
| `./presets` | `/app/presets:ro` | 53 专家预设 + 8 场景工作流与 Playbooks（只读） |
| `./assets` | `/app/assets:ro` | 资产注册表与 Sanbao 对齐清单（只读） |
| `./eval` | `/app/eval:ro` | 路由基准与评测读数（只读，lifecycle/diagnostic 页） |
| `./under_review_skill` | `/app/under_review_skill:ro` | 孵化区 skill（只读，lifecycle 页） |
| `./archive` | `/app/archive:ro` | 归档 skill（只读，lifecycle 页） |
| `./xpert-skills` | `/app/xpert-skills:ro` | 766 个 xpert evidence-pack ~121MB（只读） |
| `./src/backend/app/data` | `/app/src/backend/app/data:ro` | taxonomy/scenarios/market_catalog JSON（只读，重生成后 rsync 即生效） |
| `./data` | `/app/data` | SQLite `lute_starlink.db` + `uploads/` + `market_installs/`（读写，持久化） |

## 环境变量（服务器 `/opt/sage-workflow/.env`，不入库）

```bash
LUTE_SECRET_KEY=<openssl rand -hex 32 生成>
CORS_ORIGINS=https://workflow.sagegogo.com
```

`NEXT_PUBLIC_API_URL` 留空 = 浏览器走同源 `/api/*`；`BACKEND_INTERNAL_URL=http://backend:8000`
在构建期烘焙进 Next.js rewrites 作为兜底（nginx `/api/` 优先直连后端）。

## 首次部署步骤

```bash
# 1. 本地：推送代码到 GitHub（main）

# 2. 服务器：同步源码（排除 .git/node_modules/.next/.venv/data/.env）
rsync -avz --delete \
  --exclude .git --exclude node_modules --exclude .next --exclude .venv \
  --exclude /data --exclude /.env --exclude /tmp --exclude /output \
  --exclude .playwright-cli --exclude test-results --exclude .DS_Store \
  --exclude __pycache__ --exclude '*.pyc' \
  ~/project/Sage_hub/sage_workflow/ \
  root@81.68.192.59:/opt/sage-workflow/
# 注意：exclude 必须带前导 / 锚定根目录——裸 `data` 会误删
# src/backend/app/data/（org_taxonomy.json 等 API 数据，已踩过此坑）

# 3. 服务器：写入 .env
ssh root@81.68.192.59
cd /opt/sage-workflow
cat > .env <<'EOF'
LUTE_SECRET_KEY=<生成的随机密钥>
EOF
mkdir -p data

# 4. 构建并启动
# 首次部署注意：容器内 appuser uid=100，宿主机 data/ 需授权一次
# （否则 SQLite unable to open database file）：
#   chown 100:65534 /opt/sage-workflow/data
docker compose -f docker-compose.prod.yml up -d --build

# 5. Nginx：先只配 80 端口 ACME，再签证书
docker compose -f docker-compose.prod.yml ps   # 等 healthy

# 6. 签发证书（certbot nginx 插件自动改写配置）
certbot --nginx -d workflow.sagegogo.com

# 7. 验收
curl -s https://workflow.sagegogo.com/api/health
curl -sI https://workflow.sagegogo.com/zh | head -1
```

## 更新发布

> **源目录必须是 `~/project/Sage_hub/sage_workflow/`**（12-07 独立化迁移后的法定归宿，
> remote `zjgulai/sage_workflow.git`）。旧路径 `~/project/lute_skills_starlink/` 仍在磁盘上
> 且 catalog 停在 249，带 `--delete` 同步它会把生产打回旧快照。

```bash
rsync -avz --delete \
  --exclude .git --exclude node_modules --exclude .next --exclude .venv \
  --exclude /data --exclude /.env --exclude /tmp --exclude /output \
  --exclude .playwright-cli --exclude test-results --exclude .DS_Store \
  --exclude __pycache__ --exclude '*.pyc' \
  ~/project/Sage_hub/sage_workflow/ root@81.68.192.59:/opt/sage-workflow/
```

代码变更才需要 `--build`；仅 `xpert-skills/`、`skills/`、`layout/` 数据更新可直接
`docker compose -f docker-compose.prod.yml restart backend`（只读挂载即时生效）。

**市场 feed 例外**：`_load_compiled_catalog()` 带 `@lru_cache(maxsize=1)`
（[src/backend/app/api/market.py:44](../../src/backend/app/api/market.py)），进程内只读一次
`market_catalog.json`。rsync 完必须 `restart backend` 才会换版本，否则 feed 仍返回旧条数。

发布后自检（条数与字段都要对得上）：

```bash
curl -s https://workflow.sagegogo.com/api/market/v1/skills.json \
  | python3 -c "import json,sys,collections;d=json.load(sys.stdin);print(d['total'], collections.Counter(i.get('kind','<none>') for i in d['skills']))"
# 期望：259 Counter({'skill': 251, 'workflow': 8})
```

## 回滚

```bash
# 回滚到上一份源码快照：重新 rsync 旧版本后 up -d --build
# 或仅回滚容器：docker compose -f docker-compose.prod.yml down && 旧镜像 tag 恢复
# 数据（data/）独立于镜像，不受回滚影响
```

## 验收清单

- [ ] `https://workflow.sagegogo.com/` → 301/200 到 `/zh`
- [ ] `https://workflow.sagegogo.com/api/health` → `{"status":"healthy"}`
- [ ] `/zh/catalog`、`/zh/catalog/org`、`/zh/catalog/tasks` → 200
- [ ] `/api/taxonomy` → 组织/专家/766 tid 计数正确
- [ ] `/api/xpert-skills` → count=766；`/{tid}` 详情与 `bundle.zip` 可下载
- [ ] 登录/注册可用（`/api/auth/register`）
- [ ] TLS 证书有效、HSTS 生效
- [ ] `docker ps` 中其他 22 个容器不受影响
