#!/bin/bash
set -eu
cd "$(dirname "$0")"
export PYTHONPATH="$PWD/vendor:$PWD" PYTHONNOUSERSITE=1 PYTHONDONTWRITEBYTECODE=1
unset PYTHONHOME
runtime/bin/python3 tests/check.py
