#!/bin/bash
set -eu
app="$(cd "$(dirname "$0")/.." && pwd)"
if [[ -d "$app/tmp" ]]; then
  export TMPDIR="$app/tmp"
fi
exec "$app/python/bin/python3" -I -X utf8 "$app/engine/cli.py" "$@"
