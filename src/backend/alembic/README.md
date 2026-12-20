# Alembic migrations — Expand-Only discipline（WP-11）

本目录是 backend 的 Alembic 迁移链（`alembic.ini` `script_location = alembic`）。
早期评估里的「无 alembic/migrations 目录」不成立：`alembic/` 已存在且带两条版本
（`950b2559827c_initial` → `20261206_0002_refinery_workbench`），本 WP 复用现有目录，
不另建平行 `migrations/`。

## 规模列锁步第③步：Expand-Only 滚动

1. `upgrade()` 只允许**扩张**：`create_table` / `add_column` / `create_index`（新列必须
   带安全 `server_default`）。禁止在 `upgrade()` 里 `drop_table` / `drop_column` /
   `alter_column` 收紧约束 / 重命名列。
2. 收缩（删列、收紧、改名）必须拆两步跨版本：先停写/双写（N），下一版再收缩（N+1）。
3. 新列一律可空或带默认值，保证旧代码在滚动窗口内仍能读写。
4. 迁移脚本必须幂等：先 `inspect` 表与列是否存在，再做变更（兼容既有的
   `create_all` 建好的存量库）。
5. 已知契约相关约束（D-68 契约列车）：未知枚举一律 Fail-Closed，不得用迁移
   `server_default` 悄悄补语义值。

## 本地操作

```bash
cd src/backend
.venv/bin/alembic upgrade head      # 空库建全量；存量库只补新增列/表
.venv/bin/alembic current
```

存量 `data/lute_starlink.db`（本地运行态，gitignored）在首次 `upgrade head` 时
会记录 `alembic_version`；之后每条迁移都按上面的扩张规则递增。
