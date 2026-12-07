---
name: superset-ops
description: Superset 生产环境运维 SOP。用于 SSH 诊断、Docker 容器管理、Dashboard/Chart 修复、数据库操作、Vambery AI Agent 管理、CSRF/Secure cookie 回归、RBAC/RLS 部门权限巡检和 SSO 接入前验证。当需要对腾讯云 VOC Superset 实例（voc.lute-tlz-dddd.top）进行诊断、修复、重建、升级或权限/安全回归时使用。触发词：superset 报错/chart 渲染失败/dashboard 空白/容器状态/DB 连接/Celery/Vambery/语言包/position_json/query_context/CSRF/RBAC/RLS/SSO/部门权限。
---

# Superset 生产运维 SOP

## 环境凭证（固定引用，不重复输入）

```
服务器: 101.34.52.232 (VM-0-16-ubuntu)
SSH: ssh -i /Users/pray/project/ai_nlp_voc/ai_video.pem -o StrictHostKeyChecking=no ubuntu@101.34.52.232
域名: https://voc.lute-tlz-dddd.top
Superset admin user: admin
Superset password: 从 `SUPERSET_PASSWORD` 环境变量或受控 secret 获取，禁止写入 skill
Docker Compose: /opt/voc-superset/docker-compose.yml
```

## 一、快速健康检查（每次操作前必跑）

```bash
# 1. 容器状态
docker ps --format '{{.Names}} {{.Status}}' | grep voc_

# 2. Superset 健康
curl -sk https://voc.lute-tlz-dddd.top/health | head -1

# 3. 关键错误日志
docker logs --tail 20 voc_superset 2>&1 | grep -E "(ERROR|Exception|Traceback)"

# 4. AI Agent 状态
curl -sk https://voc.lute-tlz-dddd.top/api/v1/ai_assistant/health?quick=1 | python3 -m json.tool

# 5. 磁盘
df -h / | tail -1
```

## 二、常见故障诊断路径

### A. Dashboard 空白 / Chart 渲染失败
```bash
# 1. 检查 query_context（缺失是常见根因）
docker exec voc_bi_pg psql -U voc_bi -d superset_meta -t -c \
  "SELECT id, slice_name FROM slices WHERE query_context IS NULL OR query_context='' LIMIT 10;"

# 2. 检查 position_json（缺 ROOT_ID 导致 500）
docker exec voc_bi_pg psql -U voc_bi -d superset_meta -t -c \
  "SELECT id, dashboard_title FROM dashboards WHERE position_json NOT LIKE '%ROOT_ID%' LIMIT 5;"

# 3. 检查 datasource 格式（旧格式 "1__table" 导致渲染失败）
docker exec voc_bi_pg psql -U voc_bi -d superset_meta -t -c \
  "SELECT COUNT(*) as old_fmt FROM slices WHERE params::jsonb->>'datasource' ~ '^\d+__table$';"
```

### B. async_event 500 错误（控制台刷屏）
根因：GLOBAL_ASYNC_QUERIES_CACHE_BACKEND 配置错误（用了 CACHE_REDIS_URL 而非 CACHE_REDIS_HOST）
```bash
grep 'GLOBAL_ASYNC_QUERIES_CACHE' /opt/voc-superset/superset_config.py
# 正确应为 CACHE_REDIS_HOST: "voc_superset_redis"，而非 CACHE_REDIS_URL
```

### C. language_pack/zh/ 404
根因：messages.json 文件缺失，需从 .po 转换
```bash
# 检查
docker exec voc_superset ls /app/superset/translations/zh/LC_MESSAGES/
# 修复：运行 po2jed.py（见 /tmp/po2jed.py）+ Nginx location 拦截
curl -sk -o /dev/null -w '%{http_code}\n' https://voc.lute-tlz-dddd.top/superset/language_pack/zh/
```

### D. echarts_bar 不可注册 / viz_type 渲染失败
已知 viz_type 兼容性（Superset 6.1.0 实测）：
- ✅ 可用: table, big_number_total, echarts_timeseries_line, pie, heatmap_v2, radar, funnel, bubble_v2
- ❌ 不可用: echarts_bar（改为 table）, sankey_v2（数据需无环）, mixed_timeseries（改为 echarts_timeseries_line）
- ⚠️ 注意: pie 必须用 `metric`（单数对象）而非 `metrics[]`；time_grain_sqla 不支持 P4W

### E. Extensions API 403（Vambery 侧边栏不显示）
```bash
# 检查 Public 角色是否有 ExtensionsRestApi 权限
docker exec voc_bi_pg psql -U voc_bi -d superset_meta -t -c \
  "SELECT COUNT(*) FROM ab_permission_view_role pvr
   JOIN ab_role r ON pvr.role_id=r.id
   JOIN ab_permission_view pv ON pvr.permission_view_id=pv.id
   JOIN ab_view_menu vm ON pv.view_menu_id=vm.id
   WHERE r.name='Public' AND vm.name='ExtensionsRestApi';"
# 如果返回 0，需要授权
```

## 三、标准修复操作

### 批量修复 query_context（脚本上传模式）
```python
# 本地写脚本，然后上传执行（绕过 SSH heredoc 引号转义问题）
# 1. 本地：write /tmp/fix_script.py
# 2. scp -i ai_video.pem /tmp/fix_script.py ubuntu@101.34.52.232:/tmp/
# 3. docker cp /tmp/fix_script.py voc_superset:/tmp/
# 4. docker exec voc_superset python3 -u /tmp/fix_script.py
```

### Dashboard position_json 修复
正确层级：ROOT_ID → GRID_ID → ROW-N → COL-N → CHART-N
```python
# 通过 psycopg2 直接更新（比 PUT API 更可靠，避免 process_tab_diff 500）
import psycopg2, json
import os
conn = psycopg2.connect(
    host="voc_bi_pg",
    port=5432,
    dbname="superset_meta",
    user=os.environ["VOC_BI_DB_USER"],
    password=os.environ["VOC_BI_DB_PASSWORD"],
)
```

### Redis 缓存清理（修复后必跑）
```bash
docker exec voc_superset_redis redis-cli FLUSHDB
```

### 重启 Superset（不影响 Celery）
```bash
cd /opt/voc-superset && sudo docker compose up -d --force-recreate voc_superset
# 等待健康
docker inspect voc_superset --format '{{.State.Health.Status}}'
```

## 四、Superset API 快捷操作

```bash
# 获取 JWT Token
TOKEN=$(curl -sk -X POST https://voc.lute-tlz-dddd.top/api/v1/security/login \
  -H 'Content-Type: application/json' \
  -d "{\"username\":\"admin\",\"password\":\"${SUPERSET_PASSWORD:?set SUPERSET_PASSWORD}\",\"provider\":\"db\"}" \
  | python3 -c "import sys,json; print(json.load(sys.stdin)['access_token'])")

# 刷新所有 Datasets
for DS_ID in $(seq 1 56); do
  curl -sk -X PUT "https://voc.lute-tlz-dddd.top/api/v1/dataset/${DS_ID}/refresh" \
    -H "Authorization: Bearer $TOKEN" -o /dev/null -w "%{http_code} ds$DS_ID\n"
done

# 删除全部 Charts（危险！确认后执行）
# curl -sk "https://voc.lute-tlz-dddd.top/api/v1/chart/?q=(page_size:200,page:0)" -H "Authorization: Bearer $TOKEN" | python3 -c "..."
```

## 五、关键字段映射（常见错误根源）

| 表/视图 | 正确字段名 | 常见错误字段名 |
|---|---|---|
| competitor_node_monthly | brand | ~~brand_name~~ |
| granger_results | cause, effect, min_p_value, optimal_lag_weeks | ~~cause_node, effect_node, p_value~~ |
| prophet_forecasts | indicator_code, forecast_week | ~~metric_code, forecast_date~~ |
| indicator_baseline | baseline_value | ~~indicator_value~~ |
| country_tag_neg_rate | country, tag_id, neg_rate | ~~country_code, tag_cn~~ |
| persona_tag_sentiment_diff | persona_tag | ~~persona~~ |
| cross_spu_experience_transfer | prev_product_line, product_line, transfer_count | ~~from_product_line, user_count~~ |
| narrative_reports | report_id, template_id, audience, title, body_md | ~~priority, storyline_type, status~~ |
| mv_dept_health_daily | neg_rate | ~~avg_neg_rate~~ |

## 五-A、Phase 9 安全与权限巡检

### 安全基线

```bash
# CSRF 必须开启
docker exec voc_superset python3 - <<'PY'
from superset import app
print("WTF_CSRF_ENABLED=", app.config.get("WTF_CSRF_ENABLED"))
print("SESSION_COOKIE_SECURE=", app.config.get("SESSION_COOKIE_SECURE"))
PY

# unsafe API 请求必须先取 CSRF token，并带 Referer
curl -sk -c /tmp/superset_cookie.txt -X POST https://voc.lute-tlz-dddd.top/api/v1/security/login \
  -H 'Content-Type: application/json' \
  -d "{\"username\":\"admin\",\"password\":\"${SUPERSET_PASSWORD:?set SUPERSET_PASSWORD}\",\"provider\":\"db\",\"refresh\":true}" \
  | python3 -m json.tool
```

不要为了修复 Vambery、MAA 或 SQL Lab POST 问题关闭 CSRF；修复方向应是 HTTPS session cookie、CSRF token 和 Referer。

### RBAC/RLS 元数据检查

```sql
-- 角色应存在：voc_viewer_base、voc_shared、7 个 voc_dept_*
SELECT name FROM ab_role WHERE name LIKE 'voc_%' ORDER BY name;

-- 7 条 RLS filter 应存在
SELECT id, name, filter_type, clause
FROM row_level_security_filters
WHERE name LIKE 'voc_rls_dept_%'
ORDER BY name;

-- RLS table binding 基线：7 部门 × 14 个 dept_owner dataset = 98
SELECT COUNT(*) AS rls_table_bindings
FROM rls_filter_tables rft
JOIN row_level_security_filters rls ON rls.id = rft.rls_filter_id
WHERE rls.name LIKE 'voc_rls_dept_%';

-- dashboard role 绑定应覆盖 shared + 7 部门 dashboard
SELECT d.id, d.dashboard_title, r.name AS role_name
FROM dashboard_roles dr
JOIN dashboards d ON d.id = dr.dashboard_id
JOIN ab_role r ON r.id = dr.role_id
WHERE r.name LIKE 'voc_%'
ORDER BY d.id, r.name;
```

### 部门用户 smoke

每次权限、SSO、dataset 或 dashboard 变更后，至少验证 7 个部门测试身份：

1. 登录返回 200。
2. CSRF token 获取返回 200。
3. 共享导航 dashboard 可访问。
4. 本部门 dashboard 可访问。
5. 其他部门 dashboard 返回 403/404。
6. 总览 dashboard 对部门用户不可访问，除非明确改变产品策略。
7. chart data 返回 200，且查询 SQL 包含对应 `dept_owner` 过滤。
8. 测试用户清理后，业务用户不得残留 `Admin`、`Alpha`、`Gamma`、`sql_lab`。

### SSO 接入前门禁

- 身份源必须提供稳定 email/name/department claim。
- 所有业务用户 role 组合固定为 `voc_viewer_base` + `voc_shared` + 一个或多个 `voc_dept_*`。
- 先用 7 个部门测试身份跑完整 smoke，再开放给真实部门 owner。
- SSO 失败时回滚认证配置，不回滚 CSRF、secure cookie 或 RLS。

## 六、Celery + MAA 周报诊断

```bash
# Worker 状态
docker exec voc_superset_worker celery -A superset.tasks.celery_app:app inspect active

# 手动触发周报
docker exec voc_superset python3 -c "
import sys; sys.path.insert(0,'/app/superset_home')
from maa_report.report import MAAReportGenerator
r = MAAReportGenerator().generate()
MAAReportGenerator().deliver(r)
"

# 检查 Beat 调度
docker logs --tail 10 voc_superset_beat 2>&1 | grep -E "(beat|schedule|ERROR)"
```

## 七、验收清单（每次操作完成后）

- [ ] 容器全部 healthy
- [ ] `curl -sk https://voc.lute-tlz-dddd.top/health` → OK
- [ ] CSRF 与 secure cookie 仍为开启状态
- [ ] 7 部门 RBAC/RLS smoke 通过（如本次涉及权限、SSO、dataset 或 dashboard）
- [ ] 浏览器打开看板，Console: 0 errors（允许 language_pack warning）
- [ ] Chart 数据渲染正常（非空白、非 Data error）
- [ ] 磁盘 < 80%
- [ ] `docker exec voc_superset_redis redis-cli FLUSHDB` 已执行
