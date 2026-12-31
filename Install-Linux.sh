#!/usr/bin/env bash
set -euo pipefail
umask 077
[[ "$(uname -s)" == Linux ]] || { echo "Linux에서 실행하세요." >&2; exit 1; }
for tool in curl tar gzip sha256sum getconf; do
  command -v "$tool" >/dev/null || { echo "필요한 도구가 없습니다: $tool" >&2; exit 1; }
done
libc="$(getconf GNU_LIBC_VERSION 2>/dev/null || true)"
if [[ ! "$libc" =~ ^glibc\ 2\.([0-9]+) ]] || (( BASH_REMATCH[1] < 35 )); then
  echo "glibc 2.35 이상이 필요합니다. Ubuntu 24.04 환경에서 검증합니다." >&2
  exit 1
fi
arch="$(uname -m)"
case "$arch" in
  x86_64) digest=af8720bd1e0d71d84f3da6cbf0d8ac93fc1bc381e868f173c880a3f134bd0b19 ;;
  aarch64) digest=0d5e1d3b73331d78d11d2d8653f20fb6efb1ac2fac62845cd7fdd87dc2da2758 ;;
  *) echo "x86-64 또는 ARM64 Linux가 필요합니다." >&2; exit 1 ;;
esac
if [[ " $* " != *" --portable-office "* ]] && ! command -v libreoffice >/dev/null && ! command -v soffice >/dev/null; then
  echo "LibreOffice Impress가 없어 화면 검수가 제한됩니다. 설치 후 check로 다시 확인하세요." >&2
fi
script_dir="$(cd "$(dirname "$0")" && pwd)"
tmp="$(mktemp -d)"
trap 'rm -rf -- "$tmp"' EXIT
export TMPDIR="$tmp"
curl -fsSL --retry 3 -o "$tmp/python.tar.gz" "https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.14.11%2B20261215-$arch-unknown-linux-gnu-install_only_stripped.tar.gz"
(cd "$tmp" && printf '%s  python.tar.gz\n' "$digest" | sha256sum -c -)
tar -xzf "$tmp/python.tar.gz" -C "$tmp"
"$tmp/python/bin/python3" -I -X utf8 "$script_dir/setup/install.py" "$@"
