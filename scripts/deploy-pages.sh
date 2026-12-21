#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT_DIR"

npm run typecheck
npm test
npm run build

DIST_DIR="$ROOT_DIR/web/dist"
touch "$DIST_DIR/.nojekyll"

REMOTE_URL="$(git remote get-url origin)"
TMP_DIR="$(mktemp -d)"
trap 'rm -rf "$TMP_DIR"' EXIT

cp -R "$DIST_DIR/." "$TMP_DIR/"
cd "$TMP_DIR"
git init -b gh-pages
git add -A
git commit -m "Deploy TieCheck to GitHub Pages"
git push -f "$REMOTE_URL" gh-pages
echo "Deployed cleanly to gh-pages ($REMOTE_URL)"
