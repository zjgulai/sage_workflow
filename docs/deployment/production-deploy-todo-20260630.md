---
title: 路特星链生产部署计划与 TODO
created_at: 2026-06-30
status: deployed-verified
scope: production-deploy
target_host: 101.34.52.232
target_domain: brand.lute-tlz-dddd.top
evidence_grade: L4-authorized-live
---

# 路特星链生产部署计划与 TODO

## 决策边界

- 用户已授权开始部署前处理、生产部署与测试。
- 生产写入范围仅限 `brand.lute-tlz-dddd.top` 对应的新隔离 Docker 环境、Nginx vhost、TLS 证书与部署目录。
- 不改动其他线上应用的数据卷、容器、Nginx 站点和证书，除非是新增独立反向代理配置所需的 Nginx reload。
- 不调用外部 AI provider，不执行远程市场同步，不做未授权的数据迁移。

## 当前已知事实

- 本地仓库存在大量未提交改动和未跟踪文件，部署包必须来自当前工作区快照，不能假设 Git clean。
- 当前前端使用 `pnpm`，`src/frontend/Dockerfile.frontend` 已支持 `pnpm-lock.yaml`，旧部署文档中的 `package-lock.json/npm` 步骤不再适用。
- 仓库已有 `docker-compose.brand.yml`，目标域名为 `brand.lute-tlz-dddd.top`，服务名和容器名已经独立为 `lute_starlink_*`。
- `docker-compose.brand.yml` 依赖外部网络 `lighthouse_ai_video_net`；服务器已存在该网络，且 `ai_video_nginx` 已在该网络内代理 brand 站点。
- 实际生产部署目录为 `/home/ubuntu/lute-starlink-brand/app`，不是旧计划中的 `/opt/lute-starlink-brand`。
- Nginx 与 TLS 已由现有容器 `ai_video_nginx` 承载，brand vhost 已存在；本轮未修改 Nginx 配置、未 reload Nginx、未申请新证书。
- 服务器根分区仍为高风险状态：清理 Docker build cache/dangling images 后 `/` 约 3.5G 可用，使用率仍为 99%。

## P0 部署前未完成项

- [x] 确认本地测试矩阵最新通过：backend pytest、frontend typecheck、frontend build、Playwright E2E。
- [x] 确认本地预览关键页面可打开，覆盖 `/zh`、catalog、workflow、graph、chat、run、diagnostic、market 等路由。
- [x] 确认 `docker-compose.brand.yml` 配置可解析，且不暴露 `3000/8000` 到宿主公网端口。
- [x] 确认 SSH key、服务器登录、Ubuntu/Docker/Compose/Nginx 容器状态。
- [x] 确认服务器现有容器、网络、Nginx 站点、80/443 端口占用；未触碰其他应用数据卷。
- [x] 确认 DNS `brand.lute-tlz-dddd.top` 指向 `101.34.52.232`。

## P1 生产部署 TODO

- [x] 使用现有隔离部署目录 `/home/ubuntu/lute-starlink-brand/app`，并在替换前创建远端 app 备份。
- [x] 使用 tar/scp 上传当前工作区快照，排除 `.git`、`node_modules`、`.next`、venv、缓存和本地输出。
- [x] 保留服务器已有 `.env`，未在输出或文档中记录 secret。
- [x] 确认外部 Docker network `lighthouse_ai_video_net` 已存在。
- [x] 使用 `docker compose -f docker-compose.brand.yml -p lute-starlink-brand build` 构建后端与前端镜像。
- [x] 使用 `docker compose -f docker-compose.brand.yml -p lute-starlink-brand up -d` 启动服务。
- [x] 只读检查容器状态、容器日志、后端健康接口和前端本地响应。
- [x] 复用既有 `ai_video_nginx` brand vhost，未新增 Nginx vhost。
- [x] 未执行 `nginx reload`，因为 vhost 已存在且本轮只替换应用容器。
- [x] 复用既有 HTTPS 证书；公网 HTTPS 验证通过。

## P2 测试与验收 TODO

- [x] 生产只读 API smoke：`/api/health` 返回 `healthy`，`skills_count=81`。
- [x] 生产公开页面 smoke：首页、星链广场、Skill 详情、业务连廊、Workflow 详情、知识图谱、链上对话、执行工作台、诊断中心、市场页。
- [x] 生产安全检查：未认证 workspace API 返回 401，HTTP 跳转 HTTPS，安全响应头存在，恶意 Origin 未被 CORS 反射。
- [x] Playwright 桌面与移动 E2E：11 条路由、2 个 viewport、API health，共 25 条结果记录，`failures: []`。
- [x] 对抗式检查：`/api/workspaces/` 从 500 修复为 401，`/no-such-route` 从 200 修复为 404。
- [x] 保存截图和 JSON 结果到 `output/deploy/20260630-brand/production-smoke/`。

## 回滚 TODO

- [x] 部署前备份远程 app 目录到 `/home/ubuntu/lute-starlink-brand/backups/`，并保留 `app.prev-*` 目录。
- [x] 记录部署前容器、网络、Nginx 代理和证书承载方式。
- [x] 回滚路径：将 `/home/ubuntu/lute-starlink-brand/app.prev-*` 恢复为 app 后执行 `docker compose -f docker-compose.brand.yml -p lute-starlink-brand up -d`。
- [x] 回滚不触碰其他 compose project、volume 或 Nginx site。

## 当前执行状态

- P0: completed
- P1: completed
- P2: completed
- production: deployed and verified

## 验收证据摘要

- 本地后端：`PYTHONPATH=src/backend src/backend/.venv/bin/python -m pytest src/backend/tests tests/test_tier2_functional.py`，250 passed。
- 本地前端：`./node_modules/.bin/tsc --noEmit` 通过；`pnpm build` 通过；`pnpm test:e2e` 10 passed。
- 远端容器：`lute_starlink_backend` 与 `lute_starlink_frontend` 均为 `Up`，仅连接 `lighthouse_ai_video_net`，未暴露宿主公网端口。
- 公网 HTTPS：`https://brand.lute-tlz-dddd.top/` 返回 `307 -> /zh -> 200`，`/api/health` 返回 `healthy`。
- 对抗性检查：`/api/workspaces/` 返回 401；`/no-such-route` 返回 404；`http://brand.lute-tlz-dddd.top/` 返回 301 到 HTTPS。
- 生产 Playwright：`output/deploy/20260630-brand/production-smoke/production-smoke-results.json`，`failures: []`。

## 剩余风险

- 服务器根分区仍为 99% 使用率，当前可用空间约 3.5G；后续需要做独立磁盘治理或迁移策略，不能再把构建缓存当作长期缓冲。
- 本轮没有清理历史 `app.prev-*` 和备份包，因为它们是回滚证据；待生产稳定后可人工确认保留周期再清理。
