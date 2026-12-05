#!/usr/bin/env bash
# Gera dist/*.bas no formato que o Editor do VBA importa sem estragar acentos:
# Windows-1252 + CRLF. Os fontes em src/ ficam em UTF-8 + LF para o diff do git.
set -euo pipefail
cd "$(dirname "$0")"
rm -rf dist && mkdir -p dist
for f in src/*.bas; do
  out="dist/$(basename "$f")"
  iconv -f UTF-8 -t WINDOWS-1252 "$f" | sed 's/$/\r/' > "$out"
done
version=$(grep -oP 'SIGNDOCS_VBA_VERSION As String = "\K[^"]+' src/SignDocsBrasil.bas)
(cd dist && zip -q "signdocsbrasil-vba-$version.zip" *.bas && sha256sum *.bas *.zip > SHA256SUMS)
echo "dist/ pronto (versão $version)"
