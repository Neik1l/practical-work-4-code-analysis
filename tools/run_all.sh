#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/.."
source .venv/bin/activate
if [ -d .tools/bin ]; then export PATH="$PWD/.tools/bin:$PATH"; fi
export PYTHONIOENCODING=utf-8
export COVERAGE_CORE=pytrace
python tools/environment.py
python tools/analyze_static.py
if [ "${1:-}" != '--static-and-tests' ]; then
    python tools/analyze_dynamic.py
fi
python -m coverage run --branch --source=python_app -m pytest -q --junitxml=reports/raw/tests.xml | tee reports/raw/tests.txt
python -m coverage json -o reports/raw/test_coverage.json
python -m coverage report -m | tee reports/raw/test_coverage.txt
python tools/summarize.py
