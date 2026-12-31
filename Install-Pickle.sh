#!/usr/bin/env bash
# Debian sandbox entry point. No shell profile, MCP, or system changes.
set -euo pipefail
umask 077
workspace="${1:-/workspace}"
if [[ $# -gt 1 || "$workspace" != /* || ! -d "$workspace" || ! -w "$workspace" ]]; then
  echo '사용법: bash Install-Pickle.sh [쓰기 가능한 작업 폴더의 절대 경로]' >&2
  exit 2
fi
workspace="$(cd "$workspace" && pwd -P)"
for entry in "$workspace/.ttokttak-ppt" "$workspace/PPT 편집"; do
  if [[ -e "$entry" || -L "$entry" ]]; then
    echo "기존 항목을 보존하고 중지했습니다. $entry" >&2
    exit 1
  fi
done
export TMPDIR="$workspace"
exec bash "$(dirname "$0")/Install-Linux.sh" --agent cli --workspace "$workspace" --portable-office
