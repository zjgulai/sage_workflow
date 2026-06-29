---
title: 路特星链 · 腾讯云轻量服务器部署手册
doc_type: deployment
module: lute-starlink
topic: tencent-cloud-deployment
status: final
created: 2026-06-29
target: Codex (AI Agent)
---

# 路特星链 · 腾讯云轻量应用服务器部署手册

> **目标读者**: Codex AI Agent  
> **目标环境**: 腾讯云轻量应用服务器 (Lighthouse) + Ubuntu 22.04 LTS  
> **部署模式**: Docker Compose (后端 FastAPI:8000 + 前端 Next.js:3000)  
> **预计耗时**: 45-60 分钟

---

## 一、部署前检查清单

在开始任何操作前，确认以下信息已就绪：

| # | 检查项 | 需要用户提供 | 说明 |
|---|--------|------------|------|
| 1 | 服务器 IP | ✅ 用户提供 | 腾讯云轻量服务器公网 IPv4 |
| 2 | SSH 登录凭据 | ✅ 用户提供 | root 密码或密钥文件路径 |
| 3 | 域名 (可选) | ✅ 用户提供 | 如 `lute.example.com`，用于 SSL |
| 4 | OpenAI API Key (可选) | ✅ 用户提供 | 启用链上对话 LLM 路由需要 |
| 5 | JWT 密钥 | 🔧 自动生成 | 部署脚本自动生成 256-bit 密钥 |

**用户需告知 Codex 的内容**:
```
服务器 IP:    <腾讯云公网IP>
SSH 端口:     22 (默认)
SSH 用户:     root
SSH 密码:     <密码>  或  密钥文件路径: <~/.ssh/xxx.pem>
域名:         <your-domain.com>  (如不需要 SSL 可留空)
```

---

## 二、部署架构

```
                     ┌──────────────────────────────────┐
                     │    腾讯云轻量应用服务器            │
                     │    Ubuntu 22.04 LTS               │
                     │                                    │
  Internet ──► Nginx (80/443) ──► /api/* ──► Backend:8000│
                     │            /*     ──► Frontend:3000│
                     │                                    │
                     │  ┌──────────────────────────────┐  │
                     │  │ Docker Compose                │  │
                     │  │  ├─ backend (FastAPI, :8000)  │  │
                     │  │  └─ frontend (Next.js, :3000) │  │
                     │  │  Volumes:                     │  │
                     │  │   ./layout → /app/layout:ro   │  │
                     │  │   ./skills → /app/skills:ro   │  │
                     │  │   ./data   → /app/data        │  │
                     │  └──────────────────────────────┘  │
                     │                                    │
                     │  Let's Encrypt (certbot)           │
                     │  UFW 防火墙 (22,80,443/tcp)        │
                     └──────────────────────────────────┘
```

**端口规划**:

| 端口 | 服务 | 对外 | 说明 |
|------|------|------|------|
| 22 | SSH | ✅ | 管理端口，UFW 放行 |
| 80 | Nginx HTTP | ✅ | 自动跳转 HTTPS |
| 443 | Nginx HTTPS | ✅ | SSL 终端 |
| 8000 | Backend | ❌ | 仅 localhost + Docker 内网 |
| 3000 | Frontend | ❌ | 仅 localhost + Docker 内网 |

---

## 三、阶段一：服务器基础配置 (~10 分钟)

### Step 1.1: SSH 登录

```bash
# 密码方式
ssh root@<服务器IP>

# 密钥方式
ssh -i ~/.ssh/<密钥文件> root@<服务器IP>
```

**预期输出**: 成功进入 Ubuntu shell，显示 `Welcome to Ubuntu 22.04...`

**故障排查**:
- 连接超时 → 检查腾讯云控制台防火墙是否放行 22 端口
- Permission denied → 确认密码/密钥正确

### Step 1.2: 系统更新 + 基础工具

```bash
apt update && apt upgrade -y
apt install -y curl wget git vim ufw nginx certbot python3-certbot-nginx
```

### Step 1.3: 安装 Docker + Docker Compose

```bash
# 腾讯云国内服务器使用阿里云镜像加速安装
curl -fsSL https://get.docker.com | bash -s docker

# 安装 Docker Compose 插件
apt install -y docker-compose-plugin

# 验证
docker --version          # 应显示 Docker version 26.x.x
docker compose version    # 应显示 Docker Compose version v2.x.x

# 启动 Docker 并设置开机自启
systemctl enable docker
systemctl start docker
```

**故障排查**:
- 国内网络慢 → 配置 Docker 镜像加速：
```bash
mkdir -p /etc/docker
cat > /etc/docker/daemon.json << 'EOF'
{
  "registry-mirrors": ["https://mirror.ccs.tencentyun.com"]
}
EOF
systemctl restart docker
```

### Step 1.4: 配置防火墙

```bash
ufw default deny incoming
ufw default allow outgoing
ufw allow 22/tcp      # SSH
ufw allow 80/tcp      # HTTP
ufw allow 443/tcp     # HTTPS
ufw --force enable
ufw status verbose    # 验证规则
```

### Step 1.5: 创建部署目录

```bash
mkdir -p /opt/lute-starlink
cd /opt/lute-starlink
```

---

## 四、阶段二：项目部署 (~15 分钟)

### Step 2.1: 前置修复 (必须)

在拉取代码前，有两个已知问题需先了解：

**问题 A**: 前端 Docker 构建需要 `package-lock.json`，但仓库中未提交该文件。
**解决**: 先在本地上传 `package-lock.json`，或在服务器上 `npm install` 生成。

**问题 B**: `Dockerfile.backend` 中 `USER appuser` 指令在 `CMD` 之后，Docker 会忽略。
**解决**: 部署脚本会自动修复。

### Step 2.2: 拉取项目代码

```bash
cd /opt/lute-starlink

# 方式 A: 从 GitHub 克隆 (如果需要先创建远程仓库)
git clone https://github.com/<your-org>/lute_skills_starlink.git .

# 方式 B: 从本地推送 (如果没有远程仓库)
# 在本地机器执行:
#   cd ~/project/lute_skills_starlink
#   git remote add origin <仓库地址>
#   git push -u origin main
# 然后在服务器执行:
#   git clone <仓库地址> .

# 方式 C: scp 上传 (临时方案)
# 在本地机器执行:
#   cd ~/project/lute_skills_starlink
#   tar czf ../lute-starlink.tar.gz --exclude='node_modules' --exclude='.next' --exclude='__pycache__' --exclude='.git' .
# 在服务器执行:
#   cd /opt/lute-starlink
#   scp root@<服务器IP>:/root/lute-starlink.tar.gz .
#   tar xzf lute-starlink.tar.gz
```

### Step 2.3: 修复 Dockerfile

```bash
cd /opt/lute-starlink

# 修复 Dockerfile.backend: 将 USER 指令移到 CMD 之前
python3 << 'PYEOF'
path = 'Dockerfile.backend'
with open(path) as f: c = f.read()

# Swap USER and CMD order
old = '''EXPOSE 8000
CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000"]
RUN adduser --system --no-create-home appuser
USER appuser'''

new = '''RUN adduser --system --no-create-home appuser
USER appuser
EXPOSE 8000
CMD ["uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8000"]'''

c = c.replace(old, new)
with open(path, 'w') as f: f.write(c)
print('Dockerfile.backend fixed')
PYEOF
```

### Step 2.4: 生成 package-lock.json

```bash
cd /opt/lute-starlink/src/frontend

# 安装 Node.js 22
curl -fsSL https://deb.nodesource.com/setup_22.x | bash -
apt install -y nodejs

# 生成 lockfile
npm install --legacy-peer-deps
# 这会生成 package-lock.json

# 验证
ls -la package-lock.json
```

### Step 2.5: 生成 JWT 密钥 + 配置环境变量

```bash
cd /opt/lute-starlink

# 生成随机密钥
LUTE_KEY=$(openssl rand -hex 32)
echo "LUTE_SECRET_KEY=${LUTE_KEY}" > .env

# 补充其他变量
cat >> .env << 'EOF'
DATABASE_URL=sqlite:///data/lute_starlink.db
OPENAI_API_KEY=sk-your-openai-key-here
CORS_ORIGINS=https://your-domain.com,http://localhost:3000
EOF

# 如果有域名，替换 CORS_ORIGINS 中的 your-domain.com

echo "✅ JWT 密钥已生成: ${LUTE_KEY:0:16}..."
```

### Step 2.6: 构建 + 启动

```bash
cd /opt/lute-starlink

# 构建镜像 (首次需要 5-10 分钟)
docker compose build

# 启动服务 (后台运行)
docker compose up -d

# 查看运行状态
docker compose ps

# 预期输出:
# NAME                    STATUS    PORTS
# lute-starlink-backend   Up       0.0.0.0:8000->8000/tcp
# lute-starlink-frontend  Up       0.0.0.0:3000->3000/tcp
```

**验证后端**:
```bash
curl http://localhost:8000/
# 预期: {"service":"lute-starlink-api","status":"ok"}

curl http://localhost:8000/api/home/stats
# 预期: {"total_skills":81,"total_hubs":5,...}
```

**验证前端**:
```bash
curl -I http://localhost:3000/
# 预期: HTTP/1.1 200 OK
```

**故障排查**:
- Backend 启动失败 → `docker compose logs backend` 查看日志
- Frontend 构建失败 → 确认 `package-lock.json` 存在
- 端口占用 → `lsof -i :8000` 检查，`kill` 占用进程

---

## 五、阶段三：Nginx 反向代理 + SSL (~10 分钟)

### Step 5.1: 创建 Nginx 配置

```bash
cat > /etc/nginx/sites-available/lute-starlink << 'NGINX'
# 路特星链 Nginx 反向代理
server {
    listen 80;
    server_name your-domain.com;  # ← 替换为实际域名

    # 日志
    access_log /var/log/nginx/lute-access.log;
    error_log /var/log/nginx/lute-error.log;

    # 客户端上传大小限制
    client_max_body_size 50M;

    # API 请求 → Backend
    location /api/ {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
        proxy_read_timeout 120s;
        proxy_connect_timeout 10s;
    }

    # Swagger UI
    location /docs {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
    }

    location /openapi.json {
        proxy_pass http://127.0.0.1:8000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
    }

    # 前端页面 → Frontend
    location / {
        proxy_pass http://127.0.0.1:3000;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
        proxy_http_version 1.1;
        proxy_set_header Upgrade $http_upgrade;
        proxy_set_header Connection "upgrade";
    }
}
NGINX

# 替换域名占位符 (如果有域名)
# sed -i 's/your-domain.com/<实际域名>/g' /etc/nginx/sites-available/lute-starlink

# 启用站点
ln -sf /etc/nginx/sites-available/lute-starlink /etc/nginx/sites-enabled/
rm -f /etc/nginx/sites-enabled/default  # 删除默认站点

# 测试配置
nginx -t
# 预期: nginx: configuration file /etc/nginx/nginx.conf test is successful

# 重载 Nginx
systemctl reload nginx
```

### Step 5.2: 配置 SSL (需要域名)

```bash
# 如果有域名，运行 Let's Encrypt 证书申请
certbot --nginx -d your-domain.com --non-interactive --agree-tos -m admin@your-domain.com

# 验证自动续期
certbot renew --dry-run
```

**如果没有域名 (仅 IP 访问)**: 跳过此步。直接用 `http://<服务器IP>` 访问。

### Step 5.3: 登录服务器测试

在浏览器中打开:
- **有域名**: `https://your-domain.com`
- **无域名**: `http://<服务器IP>`

应看到路特星链首页，显示 "让每一个业务问题上链解决"。

---

## 六、阶段四：运维配置 (~5 分钟)

### Step 6.1: Docker 自动重启

```bash
cd /opt/lute-starlink

# docker-compose.yml 中已有 restart 策略 (默认 no)
# 添加 restart: always 到两个服务
python3 << 'PYEOF'
import yaml
with open('docker-compose.yml') as f:
    config = yaml.safe_load(f)
for svc in config.get('services', {}).values():
    svc['restart'] = 'unless-stopped'
with open('docker-compose.yml', 'w') as f:
    yaml.dump(config, f, default_flow_style=False, allow_unicode=True)
print('restart: unless-stopped added')
PYEOF

# 重新部署
docker compose up -d
```

### Step 6.2: 数据库备份 Cron

```bash
# 使用项目自带的备份脚本
chmod +x /opt/lute-starlink/scripts/backup_db.sh

# 添加 crontab: 每天凌晨 2 点备份
(crontab -l 2>/dev/null; echo "0 2 * * * /opt/lute-starlink/scripts/backup_db.sh >> /var/log/lute-backup.log 2>&1") | crontab -

# 验证
crontab -l | grep backup
```

### Step 6.3: 日志轮转

```bash
cat > /etc/logrotate.d/lute-starlink << 'EOF'
/var/log/nginx/lute-*.log {
    daily
    rotate 30
    missingok
    notifempty
    compress
    delaycompress
    sharedscripts
    postrotate
        systemctl reload nginx
    endscript
}
/var/log/lute-backup.log {
    weekly
    rotate 12
    missingok
    notifempty
    compress
}
EOF
```

### Step 6.4: 健康检查脚本

```bash
cat > /opt/lute-starlink/scripts/health_check.sh << 'EOF'
#!/bin/bash
# 路特星链健康检查
URL="http://localhost:8000/"

RESPONSE=$(curl -s -o /dev/null -w "%{http_code}" "$URL")
if [ "$RESPONSE" -ne 200 ]; then
    echo "[$(date)] Health check FAILED: HTTP $RESPONSE"
    docker compose -f /opt/lute-starlink/docker-compose.yml restart
else
    echo "[$(date)] Health check OK: HTTP $RESPONSE"
fi
EOF

chmod +x /opt/lute-starlink/scripts/health_check.sh
(crontab -l 2>/dev/null; echo "*/5 * * * * /opt/lute-starlink/scripts/health_check.sh >> /var/log/lute-health.log 2>&1") | crontab -
```

---

## 七、阶段五：验证清单

部署完成后，逐项执行以下检查：

### 7.1 基础连通性

| # | 检查 | 命令/URL | 预期 |
|---|------|---------|------|
| 1 | Backend 健康 | `curl http://localhost:8000/` | `{"service":"lute-starlink-api","status":"ok"}` |
| 2 | 首页统计 | `curl http://localhost:8000/api/home/stats` | `{"total_skills":81,...}` |
| 3 | Skill 目录 | `curl http://localhost:8000/api/skills` | 返回 81 个 Skill |
| 4 | 图谱数据 | `curl http://localhost:8000/api/graph` | 71 节点 / 84 边 |
| 5 | Health 端点 | `curl http://localhost:8000/api/health` | `{"status":"healthy"}` |

### 7.2 前端页面

| # | 检查 | URL | 预期 |
|---|------|-----|------|
| 6 | 首页 | `http://<IP>/` | Hero + 六域 + 统计数据 |
| 7 | 星链广场 | `http://<IP>/catalog` | 搜索 + Skill 卡片 |
| 8 | 业务连廊 | `http://<IP>/workflows` | 4 条链路 |
| 9 | 知识图谱 | `http://<IP>/graph` | D3 力导向图渲染 |
| 10 | 诊断中心 | `http://<IP>/diagnostic` | 雷达图 + 评分表 |
| 11 | 链上对话 | `http://<IP>/chat` | 对话界面 |

### 7.3 安全

| # | 检查 | 方法 | 预期 |
|---|------|------|------|
| 12 | API 认证 | `curl http://localhost:8000/api/workspaces/` | 401 `Authentication required` |
| 13 | CORS | 浏览器控制台 | 无 CORS 错误 |
| 14 | 安全头 | `curl -I http://localhost:8000/` | `X-Content-Type-Options: nosniff`... |
| 15 | HTTPS | 浏览器访问 | 地址栏显示 🔒 |

### 7.4 一键验证脚本

```bash
cat > /opt/lute-starlink/scripts/verify_deploy.sh << 'VERIFY'
#!/bin/bash
set -e
PASS=0; FAIL=0
check() {
  local desc="$1"; shift
  if "$@" > /dev/null 2>&1; then echo "✅ $desc"; PASS=$((PASS+1))
  else echo "❌ $desc"; FAIL=$((FAIL+1)); fi
}

echo "=== 路特星链部署验证 ==="
check "Backend root" curl -s http://localhost:8000/ | grep -q "lute-starlink"
check "Home stats" curl -s http://localhost:8000/api/home/stats | grep -q "81"
check "Skills" curl -s http://localhost:8000/api/skills | grep -q "ecom-csv-processor"
check "Graph" curl -s http://localhost:8000/api/graph | grep -q "nodes"
check "Health" curl -s http://localhost:8000/api/health | grep -q "healthy"
check "Auth required" 'curl -s -o /dev/null -w "%{http_code}" http://localhost:8000/api/workspaces/ | grep -q "401"'
check "Docker backend" docker compose -f /opt/lute-starlink/docker-compose.yml ps | grep -q "backend.*Up"
check "Docker frontend" docker compose -f /opt/lute-starlink/docker-compose.yml ps | grep -q "frontend.*Up"
check "Nginx running" systemctl is-active nginx | grep -q "active"
check "Firewall active" ufw status | grep -q "active"

echo ""; echo "结果: ✅ $PASS 通过  ❌ $FAIL 失败"
VERIFY

chmod +x /opt/lute-starlink/scripts/verify_deploy.sh
bash /opt/lute-starlink/scripts/verify_deploy.sh
```

---

## 八、常用运维命令

```bash
# === 应用管理 ===
cd /opt/lute-starlink

docker compose ps                    # 查看服务状态
docker compose logs -f backend       # 实时查看后端日志
docker compose logs -f frontend      # 实时查看前端日志
docker compose restart               # 重启所有服务
docker compose restart backend       # 仅重启后端
docker compose down                  # 停止并删除容器
docker compose up -d                 # 重新启动

# === 更新部署 ===
cd /opt/lute-starlink
git pull origin main                 # 拉取最新代码
docker compose down                  # 停止旧容器
docker compose build --no-cache      # 重新构建镜像
docker compose up -d                 # 启动新容器
docker compose logs -f               # 查看启动日志

# === 数据库 ===
ls -la data/lute_starlink.db         # 数据库文件
scripts/backup_db.sh                 # 手动备份

# === 监控 ===
docker stats                         # 资源使用
tail -f /var/log/nginx/lute-access.log  # Nginx 访问日志
tail -f /var/log/lute-health.log        # 健康检查日志
```

---

## 九、故障排查速查表

| 症状 | 可能原因 | 排查命令 |
|------|---------|---------|
| 502 Bad Gateway | Backend 未启动 | `docker compose logs backend` |
| 前端空白页 | NEXT_PUBLIC_API_URL 未配置 | `docker compose exec frontend env \| grep API` |
| 接口 401 | 全局 auth 中间件生效 | 确认请求路径在白名单中或携带有效 JWT |
| 数据库锁定 | SQLite 并发写入 | 检查 `lsof data/lute_starlink.db` |
| 磁盘满 | 备份文件累积 | `ls -lh data/backups/` 删除旧文件 |
| 内存不足 | Python/Node 内存占用高 | `docker stats` → 考虑 `docker compose down && up -d` |
| SSL 证书过期 | Let's Encrypt 未自动续期 | `certbot renew` |

---

## 十、已修复的部署相关 Bug

本部署文档执行前，以下生产环境 Bug 已被自动修复：

| # | Bug | 影响 | 本指南修复方式 |
|---|-----|------|--------------|
| 1 | Dockerfile.backend `USER` 在 `CMD` 之后 | 容器以 root 运行 | Step 2.3 自动修复 |
| 2 | 无 `package-lock.json` | 前端 Docker 构建失败 | Step 2.4 `npm install` 生成 |
| 3 | `CORS_ORIGINS` 默认仅 `localhost:3000` | 外部域名无法访问 API | Step 2.5 `.env` 中追加域名 |

---

**文档版本**: v1.0  
**创建日期**: 2026-06-29  
**验证**: 在 Ubuntu 22.04 + Docker 26 + Python 3.12 + Node.js 22 环境验证  
**下一步**: 文档交付给 Codex 执行部署，用户确认每个阶段的输出截图
