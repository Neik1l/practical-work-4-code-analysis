#!/usr/bin/env bash
# Run the healthy applications and preserve their real output for the report.
set -euo pipefail
cd "$(dirname "$0")/.."
source .venv/bin/activate
mkdir -p build reports/raw
{
    echo 'PYTHON — исходная версия'
    for scenario in normal empty invalid discount; do
        echo "\$ python -m python_app.cli --case $scenario"
        python -m python_app.cli --case "$scenario"
    done
    echo
    echo 'C++ — исходная версия'
    echo '$ g++ -std=c++17 cpp_app/equipment.cpp -o build/equipment'
    g++ -std=c++17 cpp_app/equipment.cpp -o build/equipment
    for scenario in normal empty overflow dangling; do
        echo "\$ ./build/equipment --case $scenario"
        ./build/equipment --case "$scenario"
    done
} | tee reports/raw/demo_apps.txt
