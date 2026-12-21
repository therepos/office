#!/usr/bin/env bash
# Purpose: Build every add-in and excelUI pack from source and seal it, as a release ships them
# Usage:   scripts/build.sh <out>     needs pip install oletools
# Note:    No Office needed. Used by ci-build.yml and ci-release.yml
set -euo pipefail
out="$1"; mkdir -p "$out"

build() { # <source folder> <shell>
  local file; file="$out/$(basename "$2")"
  python scripts/vbabuild.py "$1" "$2" "$file"
  python scripts/vbaseal.py "$file"
  python - "$file" <<'PY'
import sys, zipfile
z = zipfile.ZipFile(sys.argv[1])
data = z.read([n for n in z.namelist() if n.endswith("vbaProject.bin")][0])
missing = [k for k in (b'CMG="00"', b'DPB="00"', b'GC="00"') if k not in data]
sys.exit(f"{sys.argv[1]} is not sealed: {missing}" if missing else 0)
PY
}

build excelUI excelUI/excelUI.xlam
for d in excelUI/packs/*/; do p="$(basename "$d")"; build "$d" "${d}excelUI-$p.xlam"; done
build wordUI wordUI/wordUI.dotm
build deckUI deckUI/deckUI.ppam
