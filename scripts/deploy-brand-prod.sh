#!/usr/bin/env bash
# 路特星链 (Lute Starlink) 生产环境隔离部署与烟测脚本 (brand.luteos.com)
# 约束：仅操作 lute-starlink-brand 项目与 ai_video_nginx DNS 缓存刷新，绝不触碰宿主机其余 Compose 服务。
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
SSH_HOST="${LUTE_DEPLOY_HOST:-43.163.92.244}"
SSH_PORT="${LUTE_DEPLOY_PORT:-22222}"
SSH_USER="${LUTE_DEPLOY_USER:-ubuntu}"
SSH_KEY="${LUTE_DEPLOY_SSH_KEY:-$HOME/Downloads/zhoujian_pachong.pem}"
PROD_DOMAIN="${LUTE_PROD_DOMAIN:-https://brand.luteos.com}"
REMOTE_BASE="/home/ubuntu/lute-starlink-brand"

usage() {
  cat <<USAGE
Usage: $(basename "$0") [--check-only | --deploy | --rollback <TIMESTAMP>]

Options:
  --check-only            Run local governance gates and remote health/smoke checks without deploying
  --deploy                Package workspace, backup remote app, build & restart lute-starlink-brand, reload nginx, and run smoke checks
  --rollback <TIMESTAMP>  Restore \$REMOTE_BASE/app.prev-<TIMESTAMP>, restart containers, reload nginx, and verify
USAGE
}

run_local_gates() {
  echo "=== [1/4] Running local governance gates ==="
  cd "$REPO_ROOT"
  python3 layout/scripts/sync_graph_runtime_maps.py --check
  python3 layout/scripts/sync_runtime_registry.py --check
  python3 layout/scripts/validate_graph_consistency.py >/dev/null
  python3 layout/scripts/evaluate_skill_discovery.py --validate >/dev/null
  python3 layout/scripts/evaluate_voc_execution_quality.py --check >/dev/null
  python3 layout/scripts/validate_voc_execution_review.py --check >/dev/null
  python3 layout/scripts/evaluate_skill_graph_scales.py --require-s0 >/dev/null
  echo "✓ Local governance gates passed"
}

run_smoke_checks() {
  echo "=== [4/4] Running production HTTPS smoke checks ($PROD_DOMAIN) ==="
  local health_json
  health_json="$(curl --noproxy "*" -fsS "$PROD_DOMAIN/api/health")"
  echo "  /api/health -> $health_json"
  echo "$health_json" | grep -q '"status":"healthy"'

  local auth_code
  auth_code="$(curl --noproxy "*" -sS -o /dev/null -w "%{http_code}" "$PROD_DOMAIN/api/workspaces/")"
  echo "  /api/workspaces/ -> HTTP $auth_code (expected 401)"
  [ "$auth_code" = "401" ]

  local notfound_code
  notfound_code="$(curl --noproxy "*" -sS -o /dev/null -w "%{http_code}" "$PROD_DOMAIN/no-such-route")"
  echo "  /no-such-route -> HTTP $notfound_code (expected 404)"
  [ "$notfound_code" = "404" ]

  for route in "/zh" "/zh/catalog" "/zh/workflows" "/zh/chat" "/zh/run" "/zh/graph" "/zh/diagnostic" "/zh/roadmap" "/zh/ecosystem-report" "/zh/market" "/zh/login"; do
    local code
    code="$(curl --noproxy "*" -sS -o /dev/null -w "%{http_code}" "${PROD_DOMAIN}${route}")"
    echo "  ${route} -> HTTP ${code}"
    [ "$code" = "200" ]
  done
  echo "✓ Production HTTPS smoke checks 100% passed"
}

MODE="${1:---check-only}"

if [ "$MODE" = "--help" ] || [ "$MODE" = "-h" ]; then
  usage
  exit 0
fi

chmod 600 "$SSH_KEY" 2>/dev/null || true

if [ "$MODE" = "--check-only" ]; then
  run_local_gates
  run_smoke_checks
  exit 0
fi

if [ "$MODE" = "--rollback" ]; then
  TARGET_TS="${2:-}"
  if [ -z "$TARGET_TS" ]; then
    echo "Error: --rollback requires a TIMESTAMP argument (e.g. 20261103T120419)" >&2
    exit 1
  fi
  echo "=== Rolling back remote app to app.prev-${TARGET_TS} ==="
  ssh -i "$SSH_KEY" -p "$SSH_PORT" "${SSH_USER}@${SSH_HOST}" "
    set -e
    test -d ${REMOTE_BASE}/app.prev-${TARGET_TS}
    rm -rf ${REMOTE_BASE}/app
    cp -a ${REMOTE_BASE}/app.prev-${TARGET_TS} ${REMOTE_BASE}/app
    cd ${REMOTE_BASE}/app
    sudo docker compose -f docker-compose.brand.yml -p lute-starlink-brand up -d
    sudo docker exec ai_video_nginx nginx -t && sudo docker exec ai_video_nginx nginx -s reload
  "
  sleep 2
  run_smoke_checks
  exit 0
fi

if [ "$MODE" = "--deploy" ]; then
  run_local_gates
  TS="$(date +%Y%m%dT%H%M%S)"
  PKG="/tmp/lute-starlink-deploy-${TS}.tar.gz"

  echo "=== [2/4] Packaging and uploading snapshot (${TS}) ==="
  cd "$REPO_ROOT"
  COPYFILE_DISABLE=1 tar czf "$PKG" \
    --exclude='.git' \
    --exclude='.DS_Store' \
    --exclude='node_modules' \
    --exclude='.next' \
    --exclude='.venv' \
    --exclude='__pycache__' \
    --exclude='.pytest_cache' \
    --exclude='test-results' \
    --exclude='playwright-report' \
    --exclude='.codegraph' \
    --exclude='skills.zip' \
    --exclude='*.pem' \
    --exclude='tmp/*' \
    --exclude='output/*' \
    --exclude='logs/*' \
    --exclude='.env' \
    .

  scp -i "$SSH_KEY" -P "$SSH_PORT" "$PKG" "${SSH_USER}@${SSH_HOST}:/tmp/lute-deploy-${TS}.tar.gz"
  rm -f "$PKG"

  echo "=== [3/4] Remote backup, isolated container build, and nginx upstream reload ==="
  ssh -i "$SSH_KEY" -p "$SSH_PORT" "${SSH_USER}@${SSH_HOST}" "
    set -e
    mkdir -p ${REMOTE_BASE}/backups
    cp -a ${REMOTE_BASE}/app ${REMOTE_BASE}/app.prev-${TS}
    tar czf ${REMOTE_BASE}/backups/app-backup-${TS}.tar.gz -C ${REMOTE_BASE} app.prev-${TS}

    STAGE_DIR=${REMOTE_BASE}/app.stage-${TS}
    mkdir -p \$STAGE_DIR
    tar xzf /tmp/lute-deploy-${TS}.tar.gz -C \$STAGE_DIR
    rm -f /tmp/lute-deploy-${TS}.tar.gz

    [ -f ${REMOTE_BASE}/app/.env ] && cp -a ${REMOTE_BASE}/app/.env \$STAGE_DIR/.env
    [ -f ${REMOTE_BASE}/app/ai_video.pem ] && cp -a ${REMOTE_BASE}/app/ai_video.pem \$STAGE_DIR/ai_video.pem

    rm -rf ${REMOTE_BASE}/app
    mv \$STAGE_DIR ${REMOTE_BASE}/app

    cd ${REMOTE_BASE}/app
    sudo docker compose -f docker-compose.brand.yml -p lute-starlink-brand build
    sudo docker compose -f docker-compose.brand.yml -p lute-starlink-brand up -d
    sudo docker exec ai_video_nginx nginx -t && sudo docker exec ai_video_nginx nginx -s reload
  "
  sleep 2
  run_smoke_checks
  exit 0
fi

usage
exit 1
