"""Динамический анализ: Coverage+cProfile для Python; ASan+UBSan для C++."""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "reports" / "raw" / "dynamic"
OUT.mkdir(parents=True, exist_ok=True)
PY_CASES = ["normal", "empty", "invalid", "discount"]
CPP_CASES = ["normal", "empty", "overflow", "dangling"]


def execute(command: list[str], destination: Path, cwd: Path = ROOT, env: dict | None = None, timeout: int = 25) -> dict:
    """Запустить изолированный процесс и сохранить журнал."""
    try:
        started = time.perf_counter()
        proc = subprocess.run(command, cwd=cwd, env=env, capture_output=True, text=True,
                              timeout=timeout, check=False)
        combined = f"$ {' '.join(command)}\nexit={proc.returncode}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        data = {"returncode": proc.returncode, "stdout": proc.stdout[-2000:], "stderr": proc.stderr[-4000:],
                "elapsed_seconds": round(time.perf_counter() - started, 4)}
    except (OSError, subprocess.TimeoutExpired) as exc:
        combined = str(exc)
        data = {"returncode": None, "stderr": str(exc), "status": "error"}
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(combined, encoding="utf-8")
    return data


def instrument_python() -> list[dict]:
    """Подменить модуль лишь в изолированной временной копии пакета."""
    outcomes = []
    with tempfile.TemporaryDirectory(prefix="lab4_py_") as location:
        tmp = Path(location)
        pkg = tmp / "python_app"
        pkg.mkdir()
        for relative in ("__init__.py", "cli.py"):
            shutil.copy2(ROOT / "python_app" / relative, pkg / relative)
        for variant in ("baseline", "faults"):
            src = ROOT / ("python_app/studio.py" if variant == "baseline" else "experiments/dynamic_faults/studio.py")
            shutil.copy2(src, pkg / "studio.py")
            # Avoid loading stale bytecode when two variants have equal sizes/timestamps.
            shutil.rmtree(pkg / "__pycache__", ignore_errors=True)
            (pkg / "__pycache__").mkdir(exist_ok=True)
            folder = OUT / f"python_{variant}"
            folder.mkdir(parents=True, exist_ok=True)
            coverage_file = folder / "coverage.data"
            if coverage_file.exists():
                coverage_file.unlink()
            env = os.environ.copy()
            env["PYTHONPATH"] = str(tmp)
            for case in PY_CASES:
                if __import__("importlib.util", fromlist=["find_spec"]).find_spec("coverage"):
                    command = [sys.executable, "-m", "coverage", "run", "--branch", "--append",
                               f"--data-file={coverage_file}", "--source=python_app", "-m", "python_app.cli", "--case", case]
                else:
                    raise RuntimeError("Coverage.py is required; install requirements-lock.txt")
                item = execute(command, folder / f"coverage_{case}.txt", tmp, env)
                outcomes.append({"language": "python", "variant": variant, "analyzer": "coverage", "case": case,
                                 "exit_code": item["returncode"], "exception": "Traceback" in item.get("stderr", ""),
                                 "elapsed_seconds": item.get("elapsed_seconds"),
                                 "observed": (item.get("stderr") or item.get("stdout", ""))[-250:]})
                prof = execute([sys.executable, "-m", "cProfile", "-s", "cumulative", "-m", "python_app.cli", "--case", case],
                               folder / f"profile_{case}.txt", tmp, env)
                outcomes.append({"language": "python", "variant": variant, "analyzer": "cProfile", "case": case,
                                 "exit_code": prof["returncode"], "exception": "Traceback" in prof.get("stderr", ""),
                                 "elapsed_seconds": prof.get("elapsed_seconds"),
                                 "observed": (prof.get("stderr") or prof.get("stdout", ""))[-250:]})
            if coverage_file.exists():
                execute([sys.executable, "-m", "coverage", "json", f"--data-file={coverage_file}",
                         "-o", str(folder / "coverage.json")], folder / "coverage_json_status.txt", tmp, env)
    return outcomes


def instrument_cpp() -> list[dict]:
    """Одна сборка отдельно под каждую пару анализатор/версия."""
    # GCC provides installed sanitizer runtimes in the WSL environment.
    compiler = shutil.which("g++")
    if not compiler:
        return [{"language": "cpp", "variant": version, "analyzer": analyzer,
                 "case": "all", "status": "unavailable", "exit_code": None}
                for version in ("baseline", "faults") for analyzer in ("ASan", "UBSan")]
    outcomes = []
    for variant in ("baseline", "faults"):
        src = ROOT / ("cpp_app/equipment.cpp" if variant == "baseline" else "experiments/dynamic_faults/equipment.cpp")
        for analyzer, flag in (("ASan", "address"), ("UBSan", "undefined")):
            folder = OUT / f"cpp_{variant}_{analyzer}"
            folder.mkdir(parents=True, exist_ok=True)
            binary = ROOT / "build" / f"equipment_{variant}_{flag}"
            binary.parent.mkdir(exist_ok=True)
            compilation = execute([compiler, "-std=c++17", "-O0", "-g", "-fno-omit-frame-pointer",
                                   f"-fsanitize={flag}", "-fno-sanitize-recover=all", "-no-pie", str(src), "-o", str(binary)],
                                  folder / "compile.txt")
            if compilation["returncode"] != 0:
                outcomes.append({"language": "cpp", "variant": variant, "analyzer": analyzer,
                                 "case": "compile", "exit_code": compilation["returncode"], "status": "compile_failed"})
                continue
            for case in CPP_CASES:
                env = os.environ.copy()
                env["ASAN_OPTIONS"] = "detect_leaks=1:halt_on_error=1"
                env["UBSAN_OPTIONS"] = "print_stacktrace=1:halt_on_error=1"
                item = execute([str(binary), "--case", case], folder / f"{case}.txt", env=env)
                stderr = item.get("stderr", "")
                issue = ("ERROR: AddressSanitizer" in stderr or "runtime error:" in stderr)
                outcomes.append({"language": "cpp", "variant": variant, "analyzer": analyzer,
                                 "case": case, "exit_code": item["returncode"], "detected": issue,
                                 "elapsed_seconds": item.get("elapsed_seconds"),
                                 "observed": stderr[-500:]})
    return outcomes


def main() -> None:
    rows = instrument_python() + instrument_cpp()
    (OUT / "summary.json").write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    for language in ("python", "cpp"):
        for variant in ("baseline", "faults"):
            subset = [row for row in rows if row["language"] == language and row["variant"] == variant]
            failures = sum(row.get("exit_code") not in (None, 0) for row in subset)
            print(f"{language:6} {variant:8}: {len(subset)} запусков, {failures} аварийных исходов")
    print(f"Сохранено: {OUT / 'summary.json'}")


if __name__ == "__main__":
    main()
