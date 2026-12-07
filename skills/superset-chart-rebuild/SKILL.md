---
name: superset-chart-rebuild
description: Superset Dashboard 和 Chart 全量重建工作流。按 v6.2 洞察故事线规划（或任意指定方案），完整执行：备份→清理→物化视图创建→Dataset 注册→Chart 创建→Dashboard 创建→position_json
  修复→query_context 批量生成→验证。当需要推倒重建 Superset 看板体系时使用。触发词：重建看板/重建 chart/推倒重建/全量清理 dashboard/重新组织看板。
version: 1.0.0
complexity: complex
compatibility:
  claude:
    status: native
  kimi:
    status: native
  cursor:
    status: native
  gpt:
    status: bridge
  minimax:
    status: bridge
when_not_to_use:
- 超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求
---

# Superset Chart 全量重建 SOP

## 前置条件检查

```bash
# 确认数据库可连
docker exec voc_bi_pg psql -U voc_bi -d superset_meta -t -c "SELECT COUNT(*) FROM dashboards;"
# 确认物化视图基础存在
docker exec voc_bi_pg psql -U voc_bi -d voc_bi -t -c \
  "SELECT relname FROM pg_stat_user_tables WHERE relname LIKE 'mv_%' ORDER BY relname;"
```

## 阶段 0：备份（不可跳过）

```bash
sudo mkdir -p /opt/backups/daily
docker exec voc_bi_pg pg_dump -U voc_bi -d superset_meta | gzip \
  > /opt/backups/daily/superset_meta_pre_rebuild_$(date +%Y%m%d_%H%M%S).sql.gz
ls -lh /opt/backups/daily/ | tail -3
```

## 阶段 1：清理旧资产

```python
# 脚本：通过 API 删除所有 Dashboards 和 Charts
import requests; requests.packages.urllib3.disable_warnings()
BASE = "http://localhost:8088"  # 在容器内执行用 localhost
T = requests.post(f"{BASE}/api/v1/security/login",
    json={"username":"admin","password":"voc_admin_2026","provider":"db"}).json()["access_token"]
H = {"Authorization": f"Bearer {T}"}

# 删除所有 dashboards（多轮执行直到为 0）
for res in ["dashboard","chart"]:
    data = requests.get(f"{BASE}/api/v1/{res}/?q=(page_size:200,page:0)", headers=H).json()
    for item in data["result"]:
        requests.delete(f"{BASE}/api/v1/{res}/{item['id']}", headers=H)

# 删除 ai_* 虚拟 datasets
datasets = requests.get(f"{BASE}/api/v1/dataset/?q=(page_size:200,page:0)", headers=H).json()
for d in datasets["result"]:
    if d["table_name"].startswith("ai_"):
        requests.delete(f"{BASE}/api/v1/dataset/{d['id']}", headers=H)

# SQL 兜底（清理残留）
# docker exec voc_bi_pg psql -U voc_bi -d superset_meta -c "DELETE FROM dashboard_slices; DELETE FROM slices; DELETE FROM dashboards;"
```

## 阶段 2：创建物化视图

```sql
-- 核心视图（按此顺序执行）
-- 1. mv_dept_health_daily（主视图，最重要，约 30min 构建）
-- 关键注意：JOIN 用 jsonb_array_elements_text(vl.voc_tags)，不是其他方式
-- sentiment 值：'负向'/'正向'/'中性'（中文），不是 negative/positive

CREATE MATERIALIZED VIEW mv_dept_health_daily AS
WITH dept_tag_hits AS (
  SELECT dt.dept_owner, dt.tag_id, dt.name_cn AS tag_cn, dt.theme,
         dt.aipl_node, dt.default_priority,
         DATE_TRUNC('week', vl.review_date) AS week,
         vl.source_type,
         COALESCE(vl.country_code, 'XX') AS country_code,
         COUNT(*) FILTER (WHERE vl.dominant_sentiment = '负向') AS neg_count,
         COUNT(*) FILTER (WHERE vl.dominant_sentiment = '正向') AS pos_count,
         COUNT(*) FILTER (WHERE vl.dominant_sentiment = '中性') AS neu_count,
         COUNT(*) AS total_count,
         ROUND(AVG(vl.rating), 2) AS avg_rating
  FROM voc_labeled vl
  JOIN dim_tag_v6 dt ON dt.tag_id = ANY(SELECT jsonb_array_elements_text(vl.voc_tags))
  WHERE vl.voc_tags IS NOT NULL AND vl.voc_tags::text != '[]'
    AND dt.dept_owner IS NOT NULL AND dt.dept_owner != ''
    AND vl.review_date >= CURRENT_DATE - INTERVAL '12 weeks'
  GROUP BY dt.dept_owner, dt.tag_id, dt.name_cn, dt.theme, dt.aipl_node,
           dt.default_priority, DATE_TRUNC('week', vl.review_date),
           vl.source_type, COALESCE(vl.country_code, 'XX')
)
SELECT *, 
  ROUND(pos_count::numeric/NULLIF(total_count,0)*100,2) AS sat_score,
  ROUND(neg_count::numeric/NULLIF(total_count,0)*100,2) AS neg_rate,
  CASE WHEN default_priority='P0' THEN 100 WHEN default_priority='P1' THEN 50 ELSE 10 END
    + ROUND(neg_count::numeric/NULLIF(total_count,0)*100,0) AS action_score
FROM dept_tag_hits;

CREATE INDEX idx_mv_dept_health_dept ON mv_dept_health_daily(dept_owner);
CREATE INDEX idx_mv_dept_health_week ON mv_dept_health_daily(week);

-- 2. 派生视图（从 mv_dept_health_daily 构建，秒级）
CREATE MATERIALIZED VIEW mv_dept_kpi_cards AS
SELECT dept_owner, COUNT(DISTINCT tag_id) AS tag_count, SUM(total_count) AS total_hits,
       ROUND(AVG(sat_score),2) AS avg_sat, ROUND(AVG(neg_rate),2) AS avg_neg_rate,
       SUM(neg_count) AS total_neg, SUM(pos_count) AS total_pos, MAX(week) AS latest_week
FROM mv_dept_health_daily GROUP BY dept_owner;

CREATE MATERIALIZED VIEW mv_dept_trend AS
SELECT dept_owner, week, SUM(total_count) AS weekly_hits,
       ROUND(AVG(sat_score),2) AS avg_sat, ROUND(AVG(neg_rate),2) AS avg_neg_rate,
       SUM(neg_count) AS weekly_neg
FROM mv_dept_health_daily GROUP BY dept_owner, week ORDER BY dept_owner, week;

-- 3. 原子指标（从 mv_dept_health_daily 派生，不要重扫 voc_labeled）
CREATE MATERIALIZED VIEW mv_atomic_indicators_v1 AS
-- ... 见项目文档
```

## 阶段 3：注册 Datasets

```python
# 通过 API 批量注册（在容器内用 localhost 执行更快）
BASE = "http://localhost:8088"
# 获取 voc_bi 数据库 ID
db_id = next(d["id"] for d in requests.get(f"{BASE}/api/v1/database/", headers=H).json()["result"]
             if "voc_bi" in d["database_name"])

new_views = ["mv_dept_health_daily","mv_dept_kpi_cards","mv_dept_trend",
             "mv_action_queue_enhanced","mv_atomic_indicators_v1",
             "mv_logistics_detail","mv_brand_awareness"]

for vname in new_views:
    resp = requests.post(f"{BASE}/api/v1/dataset/", headers=H, json={
        "database": db_id, "schema": "public", "table_name": vname
    })
    print(f"Dataset {vname}: {resp.status_code} id={resp.json().get('id','?')}")

# 刷新所有 datasets（1-56）
for ds_id in range(1, 57):
    requests.put(f"{BASE}/api/v1/dataset/{ds_id}/refresh", headers=H)
```

## 阶段 4：创建 Charts 和 Dashboards

**关键技巧**：

```python
# 1. 使用 localhost:8088（比 HTTPS 快 20x）
# 2. 使用 python3 -u 确保实时输出（stdout buffering 坑）
# 3. Dashboard 创建用 json_metadata 不是 metadata（6.1 breaking change）
# 4. position_json 必须包含完整层级，否则 PUT 会 500

def build_position_json(chart_ids):
    pos = {
        "DASHBOARD_VERSION_KEY": "v2",
        "ROOT_ID": {"type": "ROOT", "id": "ROOT_ID", "children": ["GRID_ID"]},
        "GRID_ID": {"type": "GRID", "id": "GRID_ID", "children": []},
    }
    cols_per_row = min(4, len(chart_ids))
    col_width = 24 // cols_per_row
    row_idx = 0
    for i, cid in enumerate(chart_ids):
        if i % cols_per_row == 0:
            row_key = f"ROW-{row_idx}"
            pos["GRID_ID"]["children"].append(row_key)
            pos[row_key] = {"type": "ROW", "id": row_key,
                           "meta": {"background": "BACKGROUND_TRANSPARENT"}, "children": []}
            row_idx += 1
        row_key = pos["GRID_ID"]["children"][-1]
        col_key = f"COL-{cid}"; chart_key = f"CHART-{cid}"
        pos[row_key]["children"].append(col_key)
        pos[col_key] = {"type": "COLUMN", "id": col_key,
                       "meta": {"background": "BACKGROUND_TRANSPARENT", "width": col_width},
                       "children": [chart_key]}
        pos[chart_key] = {"type": "CHART", "id": chart_key,
                         "meta": {"chartId": cid, "width": col_width, "height": 50}, "children": []}
    return json.dumps(pos)

# 5. position_json 必须通过 SQL 直接更新（PUT API 有 bug）
# conn = psycopg2.connect("postgresql://voc_bi:...@voc_bi_pg:5432/superset_meta")
# cur.execute("UPDATE dashboards SET position_json=%s WHERE id=%s", (pos_json, dash_id))
```

## 阶段 5：批量生成 query_context

```python
# 所有新建 chart 必须设置 query_context，否则 Dashboard 报 "Chart has no query context"
# 分页获取所有 charts
resp = requests.get(f"{BASE}/api/v1/chart/?q=(page_size:200,page:0)", headers=H).json()
charts = resp["result"]

for c in charts:
    cid = c["id"]
    params = json.loads(c.get("params","{}"))
    ds = params.get("datasource",{})
    if not ds: continue
    
    qc = {
        "datasource": ds, "force": False,
        "queries": [{"metrics": params.get("metrics",[]), "filters": [],
                    "extras": {"where":"","having":""},
                    "applied_time_extras": {},
                    "columns": params.get("columns", params.get("groupby",[])),
                    "groupby": params.get("groupby", params.get("columns",[])),
                    "adhoc_filters": params.get("adhoc_filters",[]),
                    "orderby": [], "row_limit": params.get("row_limit",100),
                    "order_desc": True, "url_params": {}, "custom_params": {},
                    "custom_metric_suffix": ""}],
        "form_data": params, "result_format": "json", "result_type": "full"
    }
    requests.put(f"{BASE}/api/v1/chart/{cid}", headers=H, json={
        "query_context": json.dumps(qc), "query_context_generation": True
    })
```

## 阶段 6：关联 Chart 到 Dashboard

```sql
-- 用 SQL 直接操作（比 add_slices API 更可靠）
-- 先清空，再按名称前缀匹配插入
DELETE FROM dashboard_slices;

INSERT INTO dashboard_slices (dashboard_id, slice_id)
SELECT d.id, s.id
FROM dashboards d JOIN slices s ON (
  (d.slug = 'voc-overview' AND s.slice_name LIKE 'Overview%') OR
  (d.slug ~ 'voc-dept-' AND s.slice_name LIKE split_part(d.slug,'-',3) || '%') OR
  (d.slug = 'd-health' AND s.slice_name LIKE 'D-Health%') OR
  (d.slug = 'd-action' AND s.slice_name LIKE 'D-Action%') OR
  (d.slug ~ 'insight-i1[^0]' AND s.slice_name ~ '^I1 ·') OR
  -- ... 以此类推
  (d.slug = 'insight-i10' AND s.slice_name ~ '^I10 ·')
) ON CONFLICT DO NOTHING;
```

## 阶段 7：验收

```bash
# 统计结果
docker exec voc_bi_pg psql -U voc_bi -d superset_meta -c "
SELECT d.dashboard_title, COUNT(ds.slice_id) AS charts
FROM dashboards d LEFT JOIN dashboard_slices ds ON d.id=ds.dashboard_id
GROUP BY d.id, d.dashboard_title ORDER BY d.id;"

# 浏览器测试（需 Playwright）
# 对每个关键 Dashboard 截图，确认 Console: 0 errors
```

## 已知坑一览

| 坑 | 表现 | 解决 |
|---|---|---|
| `echarts_bar` not registered | Data error | 改为 `table` viz_type |
| `pie` 用了 `metrics[]` | label undefined | 改为 `metric{}` 单数 |
| `time_grain_sqla: "P4W"` | Request incorrect | 改为 `P1W` |
| `sankey_v2` 数据有环 | DAG cycle error | 改为 `table` |
| `mixed_timeseries` empty query | Empty query? | 改为 `echarts_timeseries_line` |
| `position_json` 缺 ROOT_ID | PUT 500 Fatal error | 通过 SQL 直接更新 |
| `query_context` 缺失 | Chart has no query context | 批量 PUT query_context |
| Extensions API 403 | Vambery 侧边栏不显示 | 给 Public 角色授权 can_get/can_content |

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
