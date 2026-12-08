#!/usr/bin/env bash
set -euo pipefail

if [[ -n "${SAFU_DOCGEN_BIN:-}" && -x "${SAFU_DOCGEN_BIN}" ]]; then
  exec "${SAFU_DOCGEN_BIN}" "$@"
elif [[ -x "$HOME/Projects/safu-docgen/.venv/bin/safu-docgen" ]]; then
  exec "$HOME/Projects/safu-docgen/.venv/bin/safu-docgen" "$@"
elif command -v safu-docgen >/dev/null 2>&1; then
  exec safu-docgen "$@"
else
  echo "Ошибка: не найден safu-docgen. Установите проект в \$HOME/Projects/safu-docgen/.venv или в PATH." >&2
  exit 1
fi
