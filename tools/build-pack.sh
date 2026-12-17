#!/usr/bin/env bash
# Usage: tools/build-pack.sh /path/to/xlflow-checkout [full-output-xlsm-path]
set -euo pipefail
project=$(cd "$(dirname "$0")/.." && pwd)
xlflow=$(cd "${1:?Provide a pinned xlflow checkout}" && pwd)
expected=e01d6733cd94e39ef1fb433248d61a0525c93995
actual=$(git -C "$xlflow" rev-parse HEAD)
[[ "$actual" = "$expected" ]] || { printf 'Expected xlflow commit %s\n' "$expected" >&2; exit 1; }
out=${2:-"$project/Tax-Cashflow-Rebuilt.xlsm"}
[[ "$out" = /* && "$out" = *.xlsm && ! -e "$out" ]] || { printf 'Choose a new absolute .xlsm output path.\n' >&2; exit 1; }
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT
# Go's overlay supplies the source file without changing the checked-out tool.
python - "$xlflow" "$project" "$work" <<'PY'
import json, pathlib, sys
xlflow, project, work = map(pathlib.Path,sys.argv[1:])
virtual = xlflow / 'cmd' / 'taxseed' / 'main.go'
(work/'overlay.json').write_text(json.dumps({'Replace':{str(virtual):str(project/'tools'/'seed_vba.go')}}))
PY
(cd "$xlflow" && go run -overlay "$work/overlay.json" ./cmd/taxseed "$work/seed.bin" && go build -o "$work/xlflow" ./cmd/xlflow)
python "$project/tools/make_demo.py" --seed "$work/seed.bin" --out "$work/Seed.xlsm"
(cd "$project" && "$work/xlflow" pack --template "$work/Seed.xlsm" --out "$out" --json)
