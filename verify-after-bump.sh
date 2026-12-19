#!/usr/bin/env bash
# verify-after-bump.sh: prove every Hauzen patch is present after an Open WebUI
# image bump. The mount-overs and the fork branch both fail silently when an
# upstream change removes the string they patch, so this greps for a marker of
# each and fails loud if one is gone.
#
# Usage:  ./verify-after-bump.sh [container]
#   container defaults to hauzen-llm-open-webui-1
# Exit 0 all markers present, 1 any missing.

set -u
C="${1:-hauzen-llm-open-webui-1}"
ROOT=/app/backend/open_webui
missing=0

# marker | file (relative to ROOT)
checks=(
  "TikaWithOCRFallback|retrieval/loaders/main.py"
  "2026-11-17 FIX|utils/middleware.py"
  "params restored|utils/models.py"
  "# (Open WebUI) suffix removed|env.py"
  "# ==== Hauzen patch|routers/retrieval.py"
  "_hauzen_tags|routers/retrieval.py"
)

for entry in "${checks[@]}"; do
  marker="${entry%%|*}"
  file="${entry#*|}"
  if docker exec "$C" grep -qF "$marker" "$ROOT/$file" 2>/dev/null; then
    echo "OK    $marker  ($file)"
  else
    echo "MISS  $marker  ($file)"
    missing=$((missing+1))
  fi
done

echo "---"
if [ "$missing" -eq 0 ]; then
  echo "ALL PATCH MARKERS PRESENT in $C"
else
  echo "$missing MARKER(S) MISSING in $C - a patch has been reverted by the bump"
fi
exit $([ "$missing" -eq 0 ] && echo 0 || echo 1)
