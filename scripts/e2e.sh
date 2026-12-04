#!/usr/bin/env bash
# Runs the plugin's e2e specs against a Mirador test host, with Mirador's own Playwright.
# MIRADOR_DIR names Mirador's checkout; by default it sits next to this one.
# Usage: scripts/e2e.sh [Playwright arguments]
set -euo pipefail

plugin=$(cd "$(dirname "$0")/.." && pwd)
mirador=$(cd "${MIRADOR_DIR:-$plugin/../visualized-claude-sessions}" && pwd)
copy=$(mktemp -d "${TMPDIR:-/tmp}/mirador-google-sheets-e2e.XXXXXX")
trap 'rm -rf "$copy"' EXIT

existingOwnFiles() { while IFS= read -r -d '' file; do if [[ $file != */ && -e $file ]]; then printf '%s\0' "$file"; fi; done; }
(cd "$plugin" && git ls-files -z --cached --others --exclude-standard -- ':(exclude)node_modules' ':(exclude)e2e/node_modules' | existingOwnFiles | tar --null -T - -cf -) | tar -xf - -C "$copy"
ln -s "$plugin/node_modules" "$copy/node_modules"
(cd "$copy" && bun run build)
ln -sfn "$mirador/node_modules" "$plugin/e2e/node_modules"
cd "$mirador"
MIRADOR_DIR="$mirador" GOOGLE_SHEETS_PLUGIN_DIR="$copy" bunx playwright test -c "$plugin/e2e/playwright.config.ts" "$@"
