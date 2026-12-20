#!/usr/bin/env bash
# Saves the instance into backups/: a PostgreSQL dump, the .n8n directory of n8n and a copy of .env.
# The copy of .env matters: the dump keeps the credentials encrypted with N8N_ENCRYPTION_KEY.
set -euo pipefail
export MSYS_NO_PATHCONV=1   # Git Bash for Windows must not rewrite the container paths

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"

BACKUP_DIR="$ROOT/backups"
BASE="$BACKUP_DIR/n8n-$(date +%Y%m%d-%H%M%S)"

mkdir -p "$BACKUP_DIR"
umask 077

docker compose exec -T postgres pg_dump -U n8n -d n8n --format=custom > "$BASE.dump"
docker compose exec -T n8n tar -C /home/node -czf - .n8n > "$BASE.n8n-data.tgz"
cp "$ROOT/.env" "$BASE.env"

echo "Backup written to:"
ls -l "$BASE.dump" "$BASE.n8n-data.tgz" "$BASE.env"
