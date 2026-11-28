"""Verify every runtime mutation and the completeness of analyzer execution."""
import json
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


@pytest.mark.parametrize('analyzer', ['coverage', 'cProfile'])
@pytest.mark.parametrize('case,exception', [
    ('empty', 'ValueError'), ('invalid', 'ValueError'), ('discount', 'ZeroDivisionError')])
def test_python_mutations_reproduced(analyzer, case, exception):
    rows = json.loads((ROOT / 'reports/raw/dynamic/summary.json').read_text())
    row = next(r for r in rows if r['language'] == 'python' and
               r['variant'] == 'faults' and r['analyzer'] == analyzer and r['case'] == case)
    assert row['exit_code'] == 1
    assert row['exception']
    assert exception in row['observed']


@pytest.mark.parametrize('analyzer,case,diagnostic', [
    ('ASan', 'empty', 'heap-buffer-overflow'),
    ('UBSan', 'overflow', 'signed integer overflow'),
    ('ASan', 'dangling', 'heap-use-after-free'),
])
def test_cpp_mutations_reproduced(analyzer, case, diagnostic):
    log = (ROOT / f'reports/raw/dynamic/cpp_faults_{analyzer}/{case}.txt').read_text()
    assert diagnostic in log


def test_all_static_analyzers_executed():
    rows = json.loads((ROOT / 'reports/raw/static/summary.json').read_text())
    assert len(rows) == 12
    assert all(r['status'] == 'executed' for r in rows)
    assert all(isinstance(r['count'], int) for r in rows)


def test_all_baseline_dynamic_runs_successful():
    rows = json.loads((ROOT / 'reports/raw/dynamic/summary.json').read_text())
    baseline = [r for r in rows if r['variant'] == 'baseline']
    assert len(baseline) == 16
    assert all(r['exit_code'] == 0 for r in baseline)
