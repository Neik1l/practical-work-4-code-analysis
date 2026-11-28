"""Check C++ public functions and command-line results, including limits."""
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture(scope='module')
def binary(tmp_path_factory):
    target = tmp_path_factory.mktemp('cpp') / 'equipment'
    subprocess.run(['g++', '-std=c++17', '-Wall', '-Wextra',
                    str(ROOT / 'cpp_app/equipment.cpp'), '-o', str(target)], check=True)
    return target


@pytest.mark.parametrize('case,expected', [
    ('normal', 'normal=3000'), ('empty', 'empty=none'),
    ('overflow', 'overflow=none'), ('dangling', 'dangling=2500'),
])
def test_cpp_cli(binary, case, expected):
    result = subprocess.run([str(binary), '--case', case], text=True, capture_output=True)
    assert result.returncode == 0
    assert result.stdout.strip() == expected
    assert result.stderr == ''


def test_cpp_unknown_case(binary):
    result = subprocess.run([str(binary), '--case', 'unknown'], text=True, capture_output=True)
    assert result.returncode == 2
    assert result.stderr.strip() == 'unknown scenario'


def test_cpp_function_boundaries(tmp_path):
    source = tmp_path / 'checks.cpp'
    # Include the same production translation unit; replace only its CLI entry point.
    app = (ROOT / 'cpp_app/equipment.cpp').as_posix()
    source.write_text('''#define main equipment_cli_main
#include "''' + app + '''"
#undef main
#include <cassert>
int main() {
    assert(!average_cost({}).has_value());
    assert(average_cost({INT_MAX, INT_MAX}).value() == INT_MAX);
    assert(average_cost({INT_MIN, INT_MIN}).value() == INT_MIN);
    assert(average_cost({-3, 2}).value() == 0);
    assert(checked_sum(INT_MAX, 0).value() == INT_MAX);
    assert(checked_sum(INT_MIN, 0).value() == INT_MIN);
    assert(!checked_sum(INT_MAX, 1).has_value());
    assert(!checked_sum(INT_MIN, -1).has_value());
    assert(checked_sum(-8, 3).value() == -5);
    assert(safe_price() == 2500);
}
''', encoding='utf-8')
    target = tmp_path / 'checks'
    subprocess.run(['g++', '-std=c++17', str(source), '-o', str(target)], check=True)
    subprocess.run([str(target)], check=True)
