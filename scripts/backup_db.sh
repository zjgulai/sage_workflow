#!/bin/bash
# 路特星链 — SQLite 数据库备份脚本
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(dirname "$SCRIPT_DIR")"
DB_PATH="$PROJECT_ROOT/data/lute_starlink.db"
BACKUP_DIR="$PROJECT_ROOT/data/backups"
TIMESTAMP=$(date +%Y%m%d_%H%M%S)
BACKUP_FILE="$BACKUP_DIR/lute_starlink_$TIMESTAMP.db.gz"

# Create backup directory if needed
mkdir -p "$BACKUP_DIR"

# Check if database exists
if [ ! -f "$DB_PATH" ]; then
    echo "⚠️  Database not found at $DB_PATH — nothing to backup"
    exit 0
fi

# Backup: copy then compress
echo "📦 Backing up database..."
cp "$DB_PATH" "$BACKUP_DIR/lute_starlink_$TIMESTAMP.db"
gzip "$BACKUP_DIR/lute_starlink_$TIMESTAMP.db"
echo "✅ Backup created: $BACKUP_FILE"

# Keep only last 10 backups
ls -t "$BACKUP_DIR"/*.gz 2>/dev/null | tail -n +11 | xargs rm -f 2>/dev/null || true

# Show backup size
BACKUP_SIZE=$(du -h "$BACKUP_FILE" | cut -f1)
echo "   Size: $BACKUP_SIZE"
echo "   Backups kept: $(ls "$BACKUP_DIR"/*.gz 2>/dev/null | wc -l)"
