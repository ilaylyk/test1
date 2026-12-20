#!/usr/bin/env bash
# Creates .env from .env.example with generated secrets in place of every "change-me".
# An existing .env is left untouched. Set N8N_ENCRYPTION_KEY in the environment to keep an existing key.
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
ENV_FILE="$ROOT/.env"

if [[ -e "$ENV_FILE" ]]; then
  echo "$ENV_FILE already exists, left untouched"
  exit 0
fi

secret() { openssl rand -hex 32; }

sed \
  -e "s|^POSTGRES_PASSWORD=.*|POSTGRES_PASSWORD=$(secret)|" \
  -e "s|^N8N_ENCRYPTION_KEY=.*|N8N_ENCRYPTION_KEY=${N8N_ENCRYPTION_KEY:-$(secret)}|" \
  -e "s|^N8N_RUNNERS_AUTH_TOKEN=.*|N8N_RUNNERS_AUTH_TOKEN=$(secret)|" \
  "$ROOT/.env.example" > "$ENV_FILE"
chmod 600 "$ENV_FILE" || true

echo "Created $ENV_FILE with generated secrets"
