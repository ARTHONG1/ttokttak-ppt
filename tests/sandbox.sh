#!/bin/bash
set -euo pipefail
test "$(id -u)" = 1000
test "$(uname -m)" = x86_64
test "$(getconf GNU_LIBC_VERSION)" = "glibc 2.41"
test "$(df -k --output=size /tmp | tail -1)" -le 131072
if command -v sudo || command -v libreoffice || /sbin/ldconfig -p | grep 'libicuuc\.so'; then
  exit 1
fi
cd /repo
bash Install-Pickle.sh
app=/workspace/.ttokttak-ppt
test ! -e "$HOME/.codex"
test ! -e "$HOME/.claude"
test ! -e "$HOME/.agents"
test ! -e "$app/mcp"
test -e "$app/SKILL.md"
export TMPDIR="$app/tmp"
office="$app/libreoffice"
program="$office/usr/lib/libreoffice/program"
if test -e "$program/soffice"; then
  LD_LIBRARY_PATH="$program:$office/usr/lib/x86_64-linux-gnu/" ldd "$program/libmergedlo.so" | grep 'not found' || true
  find "$office/usr/lib/libreoffice/share/registry" -xtype l -print
fi
bash "$app/tools/ppt-studio.sh" check
"$app/python/bin/python3" -I -X utf8 tests/installed.py /workspace --cli
if bash Install-Pickle.sh; then
  exit 1
fi
test -f "/workspace/PPT 편집/OUTPUT/테스트 양식.pptx"
df -h /tmp /workspace
du -sh "$app"
