#!/usr/bin/env bash
# Restores the database and the .n8n directory of n8n from a backup made by scripts/backup.sh.
#
# Usage: scripts/restore.sh backups/n8n-<stamp>
# The database is replaced completely. The restored credentials only decrypt
# when the N8N_ENCRYPTION_KEY of .env equals the one saved next to the dump.
set -euo pipefail
export MSYS_NO_PATHCONV=1   # Git Bash for Windows must not rewrite the container paths

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"

BASE="${1:?Usage: scripts/restore.sh backups/n8n-<stamp>}"
[[ -f "$BASE.dump" && -f "$BASE.n8n-data.tgz" ]] || { echo "!! $BASE.dump or $BASE.n8n-data.tgz not found" >&2; exit 1; }

docker compose stop n8n runners
docker compose exec -T postgres dropdb -U n8n --if-exists n8n
docker compose exec -T postgres createdb -U n8n -O n8n n8n
docker compose exec -T postgres pg_restore -U n8n -d n8n < "$BASE.dump"
# A one-off container of the n8n service: it has the n8n-data volume mounted
docker compose run --rm --no-deps -T --entrypoint sh n8n \
  -c 'find /home/node/.n8n -mindepth 1 -delete && tar -xzf - -C /home/node' < "$BASE.n8n-data.tgz"
docker compose up -d

echo "Restored from $BASE"
