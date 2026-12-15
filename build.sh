#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
[[ $(uname -sm) == "Linux x86_64" ]] || { echo "需要 Linux x86_64 构建机"; exit 1; }
unset PYTHONHOME PYTHONPATH
export PYTHONNOUSERSITE=1 PYTHONDONTWRITEBYTECODE=1
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
out="$tmp/rd-platform"
mkdir -p "$out"/{frontend,tests,packages}
cp app.py *.sh README.md requirements.txt LICENSE config.env.example "$out/"
cp config.env.example "$out/config.env"
cp tests/check.py "$out/tests/"
cp frontend/*.{html,ts,css,json} "$out/frontend/"
if [[ -z ${PY_DIST:-} ]]; then
  uv python install 3.11
  PY_DIST=$(dirname "$(dirname "$(realpath "$(uv python find --managed-python 3.11)")")")
fi
cp -a "$(realpath "$PY_DIST")" "$out/runtime"
py="$out/runtime/bin/python3"
"$py" -c 'import sys; assert sys.version_info[:2] == (3,11)'
if [[ -n ${WHEEL_DIR:-} ]]; then
  cp "$WHEEL_DIR"/*.whl "$out/packages/"
else
  "$py" -m pip download --only-binary=:all: -r requirements.txt -d "$out/packages"
fi
"$py" -m pip install --no-index --find-links "$out/packages" --target "$out/vendor" -r requirements.txt
(
 cd frontend
 if [[ ${USE_INSTALLED_NODE_MODULES:-0} != 1 ]]; then npm ci; fi
 npm run build
)
cp -r static "$out/"
"$py" - <<'PY' > "$out/FRONTEND-LICENSES.txt"
from pathlib import Path
import json
for pkg in json.loads(Path('frontend/package-lock.json').read_text())['packages']:
    if pkg:
        for path in (Path('frontend')/pkg).glob('LICENSE*'):
            if path.is_file():
                print(pkg,path.read_text(errors='replace'))
PY
bash "$out/test.sh"
tar --mode='u+rwX,go-rwx' --exclude=__pycache__ -czf rd-platform-1.0-linux-x86_64.tar.gz -C "$tmp" rd-platform
sha256sum rd-platform-1.0-linux-x86_64.tar.gz
