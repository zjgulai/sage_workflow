# Sage Workflow 独立化迁移设计与执行记录

日期：2026-12-07  
目标仓库：`https://github.com/zjgulai/sage_workflow`  
目标目录：`/Users/pray/project/Sage_hub/sage_workflow`

## 1. 决策

采用“保留现有仓库历史 + 快照纳入 xpert + 最小外部依赖快照”的迁移方案。

不采用 subtree 合并 xpert 历史。  
不采用全新快照仓库。  
不执行 force push。  
不迁移完整 `paper_to_skills` 项目。  
不迁移完整 Sage_hub、Career、VOA、技能库或 Sanbao 工作区。

## 2. 独立性口径

本仓的独立性定义为：

- 应用运行不依赖 `Sage_hub` 兄弟目录。
- 核心治理构建不依赖 `Sage_hub` 兄弟目录。
- 核心治理构建不依赖 `~/project/xpert`。
- 核心治理构建默认读取仓内快照。
- 原始外部路径只保留在 provenance manifest 中。
- 物理目录位于 `Sage_hub` 内不构成运行时依赖。

本决策不要求删除 Sage、Sanbao、lute 等业务或产品术语。  
本决策不要求批量重命名 API、数据库字段或技能名。

## 3. 迁移范围

### 3.1 保留的原项目内容

保留原 `lute_skills_starlink` 仓库内容，包括：

- `skills/`
- `under_review_skill/`
- `xpert-skills/`
- `layout/`
- `presets/`
- `assets/`
- `eval/`
- `scripts/`
- `docs/`
- `src/`

本地未提交的 S3 专家先验路由改动已作为独立提交迁入。

### 3.2 xpert 正式资产

迁移到仓内 `xpert/`：

- `answers/`
- `batches/`
- `docs/`
- `source/`
- `scripts/`
- `build/`
- `README.md`
- `CLAUDE.md`
- `LICENSE`

排除：

- `.git/`
- `.devin/`
- 顶层 `tmp/`
- `.DS_Store`

保留 `answers/<tid>/tmp/`。  
该目录是正式答案包契约的一部分。  
eval 任务直接引用其中的 rubric 文件。

源仓库 provenance 记录在 `xpert/SOURCE_PROVENANCE.json`。

### 3.3 最小外部依赖快照

迁移到仓内 `sources/`：

- `sources/sanbao/dsh-overseas-skills/manifest/`
- `sources/sanbao/dsh-overseas-skills/docs/skill-taxonomy-v2.md`
- `sources/sanbao/dsh-overseas-skills/scripts/81-mapping.json`
- `sources/org-taxonomy/cache/`
- `sources/asset-alignment/`
- `sources/paper2skills/`
- `sources/tier-a/`

`sources/asset-alignment/` 只包含 `assets/sanbao-alignment.json` 实际引用的 1285 个候选对象。  
`paper2skills` 只包含索引实际引用的 1660 张 method card。  
完整 `paper_to_skills` 项目不迁移。  
完整 Career、VOA、Sage pilot、技能库不迁移。

快照映射和规模记录在 `sources/asset-alignment/SOURCE_MANIFEST.json`。

## 4. 路径解耦

以下构建脚本已切换为仓内默认路径：

- `scripts/build_org_taxonomy.py`
- `scripts/build_asset_registry.py`
- `scripts/build_xpert_skill_packages.py`
- `scripts/align_sanbao_sources.py`

以下运行逻辑已支持仓内相对路径：

- `skills/_shared/batch_refinery.py`
- `src/backend/app/services/refinery_service.py`

以下 eval YAML 已改为仓内相对路径：

- `eval/tasks/public-opinion-crisis/*.yaml`
- `eval/tasks/public-opinion-crisis/errata-adjusted/*.yaml`

`assets/sanbao-alignment.json` 中的外部绝对路径已改写为仓内相对路径。  
原始绝对路径只保存在 `sources/asset-alignment/SOURCE_MANIFEST.json` 的 provenance key 中。

## 5. 重建命令

组织 taxonomy 离线重建：

```bash
python3 scripts/build_org_taxonomy.py --no-gh
```

资产注册表离线重建：

```bash
python3 scripts/build_asset_registry.py
```

xpert 证据包重建：

```bash
python3 scripts/build_xpert_skill_packages.py
```

完整门禁：

```bash
python3 scripts/gate.py --full
```

## 6. 明确排除项

以下内容不进入新仓库：

- `lute_skills_starlink/data/`
- `src/backend/.venv/`
- `src/frontend/node_modules/`
- `src/frontend/.next/`
- `output/`
- 顶层 `tmp/`
- xpert 顶层 `tmp/`
- xpert `.git/` 历史
- 完整 `paper_to_skills`
- 完整 Sage_hub 外部资产池
- Sage 桌面产品 worktree

## 7. 当前提交序列

1. `4f5201de` — S3 专家先验路由迁移基线。
2. `fd2dc0e1` — xpert 正式答案资产库。
3. `e163b752` — 保留答案包内嵌 tmp 契约文件。
4. `fce73a71` — 最小外部依赖快照。
5. `02b84364` — 仓内依赖快照与离线重建重构。
6. `2d80cff0` — 迁移契约与项目身份文档。
7. `ab2b9a87` — 嵌套 governed 备份快照路径修正。

## 8. 验收标准

迁移完成的最低验收标准：

- `python3 scripts/gate.py --full` 通过。
- `python3 scripts/build_org_taxonomy.py --no-gh` 通过。
- `python3 scripts/build_asset_registry.py` 通过。
- `python3 scripts/route_bench.py --tier lexical --gate --threshold 0.94` 通过。
- 活跃代码和配置不出现 `/Users/pray/project/Sage_hub` 依赖。
- 活跃代码和配置不出现 `/Users/pray/project/xpert` 依赖。
- `assets/registry.yaml` 不包含机器绝对路径。
- 敏感文件名扫描不出现 session、secret、credential、token、password。
- xpert 顶层 `tmp/` 不存在。
- `answers/<tid>/tmp/` 存在。

## 9. 后续非目标

以下事项不属于本次迁移：

- 批量重命名内部 `lute_*` 标识。
- 重构 xpert 原始答案与 `xpert-skills` 的双层资产结构。
- 重建 Sage 桌面产品边界。
- 迁移运行态 SQLite 数据。
- 迁移用户机器上的 refinery 工作产物。
- force push 或重写远端历史。

## 10. 本轮验收结果

以下验收已在目标仓完成：

- `python3 scripts/gate.py --full`：PASS，23/23。
- backend pytest：PASS，包含在完整门禁中。
- frontend TypeScript：PASS，包含在完整门禁中。
- frontend production build：PASS，包含在完整门禁中。
- `python3 scripts/route_bench.py --tier lexical --gate --threshold 0.94`：PASS。
- 路由读数：`n=1313`、`hit@1=95.89%`、`hit@3=99.16%`、`hit@5=99.70%`、`MRR=0.9753`。
- clean clone + 空 `HOME` 的 taxonomy 离线重建：PASS。
- clean clone + 空 `HOME` 的 asset registry 离线重建：PASS。
- clean clone + 空 `HOME` 的专家路由单元测试：PASS。
- clean clone + 空 `HOME` 的路由门禁：PASS。
- clean clone 重建后的 registry 与目标仓 registry 语义一致。
- `assets/registry.yaml` 中 `/Users/pray` 绝对路径数为 0。
- `assets/sanbao-alignment.json` 中 `/Users/pray/project` 绝对路径数为 0。
- 精确高危密钥模式扫描未发现实际 secret。
- `xpert/.gitignore` 只保留历史 cookie 文件名排除规则。
- 答案包内嵌 `tmp/*.js` 与 `tmp/*.json` 未发现手机号、cookie、session、token、password 或 secret 字面量。

剩余 `/Users/pray` 命中已分类为以下非依赖内容：

- xpert 答案资产中的历史业务证据。
- 旧 skill eval report 的历史评测路径。
- 外部 Tier A 快照自身保存的原始操作手册路径。
- 后端测试用于验证脱敏逻辑的故意 fixture。
- provenance manifest 中的原始来源路径。

这些命中不参与运行时解析。

## 11. 公开可见性与 xlsx 内容扫描

推送前实测 GitHub 仓库可见性为 `public`。用户已明确批准公开推送。

推送后补做 xlsx 内容级扫描。扫描范围为 `xpert/` 下 7363 个 `.xlsx` 文件。结果为：

- 194 个文件含 email 或 11 位手机号样式字符串。
- 聚合得到 1002 个 email 样式值。
- 聚合得到 1985 个 11 位数字。
- 多数值可能来自 Xpert 合成业务数据、订单号、客户编号或长数字误报。
- 未发现 cookie/session 高危命中。
- 用户复核风险后明确选择保持仓库公开。

该记录不证明上述值全部为非真实个人信息。后续如需消除已公开历史，必须单独评估历史重写、force push 和 GitHub 缓存清理。
