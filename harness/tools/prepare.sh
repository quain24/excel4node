#!/usr/bin/env bash
# Installs the harness tooling and excel4node exactly as a consumer would get it (npm pack tarball).
# Usage: tools/prepare.sh [path-to-excel4node]   (default: the repository root, ..)
set -euo pipefail
HERE="$(cd "$(dirname "$0")/.." && pwd)"
PKG="$(cd "${1:-$HERE/..}" && pwd)"
cd "$HERE"
npm ci --no-audit --no-fund
(cd "$PKG" && npm ci --no-audit --no-fund && npm run build --if-present)
TMPDIR="$(mktemp -d)"
(cd "$PKG" && npm pack --silent --pack-destination "$TMPDIR" >/dev/null)
npm install --no-save --no-audit --no-fund "$TMPDIR"/excel4node-*.tgz
rm -rf "$TMPDIR"
node -e "const p=require('excel4node/package.json'); console.log('excel4node', p.version, 'installed from tarball; node', process.version)"
