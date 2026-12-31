#!/bin/bash
set -euo pipefail
[[ "$(uname -s)" == Darwin && "$(sw_vers -productVersion | cut -d. -f1)" -ge 14 ]] || { echo "macOS 14+ required" >&2; exit 1; }
cd "$(dirname "$0")"
if [[ "$(sysctl -n hw.optional.arm64 2>/dev/null || true)" == 1 || "$(uname -m)" == arm64 ]]; then
  arch=aarch64
  digest=31560ea435133f1f81691492e56a84471e618ce242a835eb87e24c79c57c993c
else
  arch=x86_64
  digest=9e108fdb39f20ebcd1e618c3ece8d34e9b98731429e5f81729c867e94604b191
fi
tmp="$(mktemp -d)"
trap 'rm -rf "$tmp"' EXIT
curl -fsSL --retry 2 -o "$tmp/python.tar.gz" "https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.14.11%2B20261215-$arch-apple-darwin-install_only_stripped.tar.gz"
[[ "$(shasum -a 256 "$tmp/python.tar.gz" | cut -d' ' -f1)" == "$digest" ]] || { echo 'Checksum failed' >&2; exit 1; }
tar -xzf "$tmp/python.tar.gz" -C "$tmp"
"$tmp/python/bin/python3" -I -X utf8 setup/install.py "$@"
