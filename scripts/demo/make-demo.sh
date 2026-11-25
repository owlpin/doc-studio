#!/usr/bin/env bash
# Records docs/demo.gif against the real model: builds the app, creates a sample workbook,
# drives two chat turns in a hidden window, and encodes the frames.
# Needs model settings (config/defaults.json or ANTHROPIC_API_KEY). Usage: npm run demo [out.gif]
set -euo pipefail
OUT="${1:-docs/demo.gif}"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT

npm run build
node scripts/demo/make-sample.mjs "$TMP/2026年销售明细.xlsx"
echo '{"providers":{}}' > "$TMP/settings.json"   # ignore your own Settings; use presets/env

DEMO_DIR="$TMP/run" DEMO_WORKSPACE="$TMP/run/ws" DEMO_DOC="$TMP/2026年销售明细.xlsx" \
DEMO_PROMPTS='["各区域上半年的销售额分别是多少？画个柱状图对比一下","帮我清洗这张表：去掉多余空格、删除重复行，销量统一成数字。直接执行，不用确认"]' \
DOC_STUDIO_SETTINGS="$TMP/settings.json" \
  npx electron scripts/demo/record.mjs

node scripts/demo/build-gif.mjs "$TMP/run" "$OUT" 1100
