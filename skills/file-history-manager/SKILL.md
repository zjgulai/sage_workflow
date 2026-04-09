---
name: file-history-manager
description: |
  管理 Claude Code 文件历史备份与回退。自动追踪文件变更、查看历史版本、
  恢复到指定版本。Use when user mentions "恢复文件", "找回历史版本", 
  "回退到之前", "/restore", "/history", "备份列表", 或需要查看/恢复文件历史。
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

## 核心功能

### 1. 查看文件历史
```bash
# 列出文件的所有历史版本
python skills/file-history-manager/scripts/list-history.py [filepath]

# 示例
python skills/file-history-manager/scripts/list-history.py src/main.py
```

### 2. 恢复指定版本
```bash
# 恢复到指定时间戳的版本
python skills/file-history-manager/scripts/restore-file.py --file [path] --version [timestamp]

# 恢复到最近版本
python skills/file-history-manager/scripts/restore-file.py --file [path] --latest
```

### 3. 手动创建备份点
```bash
# 立即备份指定文件
python skills/file-history-manager/scripts/backup-now.py [filepath]

# 批量备份整个目录
python skills/file-history-manager/scripts/backup-now.py --dir [dirpath]
```

### 4. 比较版本差异
```bash
# 比较当前版本与历史版本
python skills/file-history-manager/scripts/diff-version.py --file [path] --version [timestamp]
```

## 触发条件

**关键词触发**：
- "恢复文件", "回退文件", "找回历史"
- "查看备份", "历史版本", "文件历史"

**命令触发**：
- `/restore [filepath]` - 恢复文件
- `/history [filepath]` - 查看历史
- `/backup [filepath]` - 手动备份

**场景触发**：
- 用户执行破坏性操作前（删除、大量修改）
- 用户反馈"文件被覆盖了"
- 用户需要"撤销刚才的修改"

## 备份存储位置

- **默认路径**: `~/.claude/file-history/`
- **命名格式**: `{timestamp}_{filepath_hash}_{filename}`
- **元数据**: `~/.claude/file-history/.metadata/{filepath_hash}.json`

## 何时使用

- 需要回退到文件的某个历史版本
- 误删除或误覆盖文件需要找回
- 想查看文件变更历史
- 关键修改前手动创建备份点
- 批量备份项目文件

## 何时不该使用

- 文件在 Git 仓库中且已提交（优先用 `git checkout`）
- 需要恢复整个会话的所有文件（范围过大）
- 文件从未被编辑过（无历史记录）

## 工作流程

```
用户请求恢复
    ↓
列出该文件的所有历史版本（时间戳 + 文件大小 + 前50字预览）
    ↓
用户选择版本（或提供时间戳）
    ↓
显示差异摘要（当前 vs 目标版本）
    ↓
用户确认
    ↓
执行恢复，原文件备份为 .bak
    ↓
验证恢复成功
```

## 安全机制

1. **恢复前备份**: 恢复前自动备份当前文件为 `.bak`
2. **差异预览**: 恢复前必须显示差异，用户确认后才执行
3. **原子操作**: 恢复失败时自动回滚，不破坏现有文件
4. **权限检查**: 只恢复用户有权限修改的文件

## 示例对话

**查看历史**: 
```
用户: 查看 main.py 的历史版本
→ 执行 list-history.py，显示版本列表
```

**恢复文件**:
```
用户: 恢复 src/config.py 到 10分钟前
→ 找到最接近10分钟前的版本
→ 显示差异摘要
→ 用户确认后执行恢复
```

**手动备份**:
```
用户: /backup 关键修改前备份一下
→ 执行 backup-now.py 创建备份点
→ 返回备份成功确认
```
