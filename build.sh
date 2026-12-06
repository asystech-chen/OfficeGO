#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"
DOTNET="${DOTNET:-$HOME/.dotnet/dotnet}"

echo "== 运行逻辑测试 =="
"$DOTNET" run --project tests -c Release

echo
echo "== 构建 Windows exe =="
"$DOTNET" build OfficeGO.csproj -c Release -o build

echo
ls -lh build/OfficeGO.exe
