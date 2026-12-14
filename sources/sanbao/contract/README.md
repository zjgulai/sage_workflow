# Sanbao 对端契约快照

本目录固定 `zjgulai/Sanbao` (`sources/sanbao/dsh-overseas-skills/manifest/`) 中两份清单的 SHA-256 摘要与来源 commit，供门禁做「别名桥接漂移」校验：

- `skill-map.sha256` —— `manifest/skills.json`（对端技能名表 131 条，`LUTE_TO_SANBAO_BRIDGE` 78 条别名在此命中 23 条）
- `role-assignments.sha256` —— `manifest/role-assignments.json`（对端岗位→技能归位 293 条，同一批别名在此命中 73 条）

命中率由 `scripts/gate.py` 的 `sanbao-contract-snapshot-check` 逐次校验；漂移 = FAIL + 报告，由供给对齐员人工裁决后更新快照与 commit sha。

> 数据源：`https://github.com/zjgulai/Sanbao` (src/sanbao/dsh-overseas-skills/manifest/)，commit 见下表。对端回滚或重提交后，此处 sha 与 commit 必须同步更新，否则门禁拒绝通过。

| 文件 | sha256 | 来源 commit | 抓取日期 |
|---|---|---|---|
| `skills.json` | c8340d6792d1c41d8b7f89addf80eead8a6d7df9e192cab5b5a42402dead2bf7 | fce73a71e0303c22998b88ddb23dd553f35957ff | 2026-12-14 |
| `role-assignments.json` | 5c75f7d8d6e8e389725962a5bd55170c590b1135b1d1fa18499bc7ef47e71856 | fce73a71e0303c22998b88ddb23dd553f35957ff | 2026-12-14 |
