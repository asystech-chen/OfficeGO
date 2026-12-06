#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")/.."

rm -rf obj bin build tests/obj tests/bin

echo "已清理：obj/ bin/ build/ tests/obj/ tests/bin/"
