#!/usr/bin/env bash
# Installs the @docx4j/core-ts release the adapter is measured with, from npm, beside this script. Node 18 or later.
# CORE_TS_VERSION=... measures another. The header and footer operations need 0.10.0 or later.
set -euo pipefail
cd "$(dirname "$0")"
npm install --prefix . --no-save --no-package-lock --ignore-scripts --no-audit --no-fund --silent "@docx4j/core-ts@${CORE_TS_VERSION:-0.10.0}"
node -p "'@docx4j/core-ts ' + JSON.parse(require('fs').readFileSync('node_modules/@docx4j/core-ts/package.json')).version"
