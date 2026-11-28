#!/usr/bin/env bash
# Records the website demo against the real model: builds the app, creates a sample workbook,
# drives two chat turns in a hidden window, and exports the conversation, documents and sheet
# previews as JSON (doc-studio-site replays it as HTML; no video or gif).
# Uses the model signed in under Settings. Usage: npm run demo [out.json]
# Default out: ../doc-studio-site/src/components/demo/demo.json (the replay script; RAW keeps the raw recording).
set -euo pipefail
DEFAULT_OUT="../doc-studio-site/src/components/demo/demo.json"
OUT="$(cd "$(dirname "${1:-$DEFAULT_OUT}")" && pwd)/$(basename "${1:-$DEFAULT_OUT}")"
RAW="${RAW:-${TMPDIR:-/tmp}/doc-studio-demo-raw.json}"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT

npm run build
node scripts/demo/make-sample.mjs "$TMP/2026年销售明细.xlsx"

DEMO_OUT="$RAW" DEMO_DIR="$TMP/run" DEMO_WORKSPACE="$TMP/run/ws" DEMO_DOC="$TMP/2026年销售明细.xlsx" \
DEMO_PROMPTS='["各区域上半年的销售额分别是多少？画个柱状图对比一下","帮我清洗这张表：去掉多余空格、删除重复行，销量统一成数字。直接执行，不用确认"]' \
  npx electron scripts/demo/record.mjs

node scripts/demo/to-site.mjs "$RAW" "$OUT"
echo "raw recording: $RAW"
