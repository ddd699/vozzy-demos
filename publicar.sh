#!/bin/bash
set -e

cd "$(dirname "$0")"

git add -A
git commit -m "Actualización de demos - $(date '+%Y-%m-%d %H:%M')"
git push origin main

echo ""
echo "✓ Publicado en https://ddd699.github.io/vozzy-demos/"
echo "  Los cambios estarán visibles en ~1-2 minutos."
