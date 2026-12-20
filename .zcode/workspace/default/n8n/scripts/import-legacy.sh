#!/usr/bin/env bash
# Imports the workflows and credentials of the legacy n8n instance into this stack.
#
# The legacy instance is the container `n8n` of September 2026 (image 2.40.7, volume n8n_data).
# It is only read: the export runs on a throwaway copy of the volume. The credentials travel
# encrypted, so this stack has to use the N8N_ENCRYPTION_KEY of the legacy instance.
# n8n imports the workflows deactivated: activate them in the editor when needed.
# A repeated run creates no duplicates, but it replaces the items that are already there
# with their legacy versions.
#
# Usage with the stack up: scripts/import-legacy.sh [USER_ID]
# USER_ID assigns the imported items to that user, without it n8n decides on its own.
set -euo pipefail
export MSYS_NO_PATHCONV=1   # Git Bash for Windows must not rewrite the container paths

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT"

LEGACY_CONTAINER="${LEGACY_CONTAINER:-n8n}"
LEGACY_VOLUME="$(docker inspect "$LEGACY_CONTAINER" --format '{{range .Mounts}}{{if eq .Destination "/home/node/.n8n"}}{{.Name}}{{end}}{{end}}')"
# Pinned by digest: the tag of the legacy container ("latest") has moved on since September
LEGACY_IMAGE="$(docker inspect "$LEGACY_CONTAINER" --format '{{.Image}}')"
[[ -n "$LEGACY_VOLUME" ]] || { echo "!! Container $LEGACY_CONTAINER has no named volume at /home/node/.n8n" >&2; exit 1; }

legacy_key() {
  docker run --rm -v "$LEGACY_VOLUME:/data:ro" --entrypoint cat "$LEGACY_IMAGE" /data/config \
    | tr -d '\r' | sed -n 's/.*"encryptionKey"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p'
}
own_key() { tr -d '\r' < "$ROOT/.env" | sed -n 's/^N8N_ENCRYPTION_KEY=//p'; }
[[ -n "$(legacy_key)" && "$(legacy_key)" == "$(own_key)" ]] || {
  echo "!! N8N_ENCRYPTION_KEY of .env differs from the key of the legacy instance" >&2
  exit 1
}

COPY_VOLUME="n8n-legacy-copy-$$"
# The export container of a failed run may need a moment to disappear before the volume is free
remove_copy() { for _ in 1 2 3 4 5 6 7 8 9 10; do docker volume rm "$COPY_VOLUME" >/dev/null 2>&1 && return; sleep 1; done; }
trap remove_copy EXIT
docker volume create "$COPY_VOLUME" >/dev/null
docker run --rm --user 0:0 -v "$LEGACY_VOLUME:/from:ro" -v "$COPY_VOLUME:/to" \
  --entrypoint sh "$LEGACY_IMAGE" -c 'cp -a /from/. /to/'

legacy() { docker run --rm -i --entrypoint n8n -v "$COPY_VOLUME:/home/node/.n8n" "$LEGACY_IMAGE" "$@"; }
target() { docker compose exec -T n8n "$@"; }
# The legacy CLI prints a service line before the JSON array on stdout: keep the array only
json_only() { grep -E '^[{[]'; }

echo 'Workflows:'
legacy export:workflow --all | json_only | target n8n import:workflow --input=/dev/stdin ${1:+--userId="$1"}
echo 'Credentials:'
legacy export:credentials --all | json_only | target n8n import:credentials --input=/dev/stdin ${1:+--userId="$1"}

docker compose restart n8n

target_postgres() { docker compose exec -T postgres "$@"; }
target_postgres psql -U n8n -d n8n -Atc "select 'workflows in the database: ' || count(*) from workflow_entity"
target_postgres psql -U n8n -d n8n -Atc "select 'credentials in the database: ' || count(*) from credentials_entity"
