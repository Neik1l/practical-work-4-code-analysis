"""Record exact versions and dependencies for the reproduced experiment."""
import importlib.metadata
import json
import platform
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
out = ROOT / 'reports' / 'raw'
out.mkdir(parents=True, exist_ok=True)
data = {'python': sys.version, 'platform': platform.platform()}
data['ruff_execution'] = ('Windows executable through WSL interoperability' if
                          (ROOT / '.tools/bin/ruff-windows.exe').exists() else 'native executable')
data['coverage_tracer'] = 'Python tracer on this run (C extension for another platform is not loaded)'
for tool in ('g++', 'cppcheck', 'flawfinder'):
    data[tool] = subprocess.check_output([tool, '--version'], text=True).splitlines()[0]
for package in ('pytest', 'coverage', 'pylint', 'ruff', 'bandit', 'flawfinder'):
    data[package] = importlib.metadata.version(package)
(out / 'environment.json').write_text(json.dumps(data, indent=2), encoding='utf-8')
freeze = subprocess.check_output([sys.executable, '-m', 'pip', 'freeze'], text=True)
(ROOT / 'requirements-lock.txt').write_text(freeze, encoding='utf-8')
print(json.dumps(data, indent=2))
