"""Запуск 3 статических анализаторов для каждого языка и сохранение сырых логов.

Пример: python tools/analyze_static.py
Отсутствие утилиты фиксируется как unavailable, не заменяется выдуманным отчётом.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import time
import csv
import io
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "reports" / "raw" / "static"
OUT.mkdir(parents=True, exist_ok=True)


def run_tool(command: list[str], stem: str, stream: str = "stdout") -> dict:
    """Запустить утилиту и сохранить stdout/stderr/код выхода."""
    executable = command[0]
    found = shutil.which(executable)
    if found is None:
        result = {"status": "unavailable", "tool": executable, "count": None}
        (OUT / f"{stem}.txt").write_text(f"NOT INSTALLED: {executable}\n", encoding="utf-8")
        return result
    try:
        started = time.perf_counter()
        proc = subprocess.run(command, cwd=ROOT, capture_output=True, text=True, timeout=80, check=False,
                              encoding="utf-8", errors="replace")
    except (OSError, subprocess.TimeoutExpired) as exc:
        result = {"status": "error", "tool": executable, "count": None, "detail": str(exc)}
        (OUT / f"{stem}.txt").write_text(str(exc), encoding="utf-8")
        return result
    raw = "$ " + " ".join(command) + f"\nexit={proc.returncode}\nSTDOUT:\n" + (proc.stdout or "") + "\nSTDERR:\n" + (proc.stderr or "")
    (OUT / f"{stem}.txt").write_text(raw, encoding="utf-8")
    data = proc.stdout if stream == "stdout" else proc.stderr
    return {"status": "executed", "tool": executable, "exit_code": proc.returncode, "raw": data,
            "command": command, "elapsed_seconds": round(time.perf_counter() - started, 4)}


def issue_count(name: str, data: str) -> int | None:
    """Сосчитать сообщения разных инструментов; без имитации результатов."""
    if name in {"pylint", "ruff"}:
        try:
            items = json.loads(data)
            return len(items) if isinstance(items, list) else None
        except json.JSONDecodeError:
            return None
    if name == "bandit":
        try:
            return len(json.loads(data).get("results", []))
        except (json.JSONDecodeError, AttributeError):
            return None
    if name == "cppcheck":
        try:
            elem = ET.fromstring(data)
            return sum(e.get('id') != 'checkersReport' for e in elem.findall(".//error"))
        except ET.ParseError:
            return None
    if name == "flawfinder":
        try:
            return len(list(csv.DictReader(io.StringIO(data))))
        except csv.Error:
            return None
    if name in {"clang-analyzer", "gcc-analyzer"}:
        return len(re.findall(r":\d+(?::\d+)?: (?:warning|error):", data))
    return None


def main() -> None:
    """Выполнить сравнение двух ревизий обоих проектов."""
    sources = {
        "baseline": {
            "python": "python_app/studio.py",
            "cpp": "cpp_app/equipment.cpp",
        },
        "faults": {
            "python": "experiments/static_faults/studio.py",
            "cpp": "experiments/static_faults/equipment.cpp",
        },
    }
    results: list[dict] = []
    for variant, files in sources.items():
        py_source, cpp_source = files["python"], files["cpp"]
        instruments = [
            ("python", "pylint", ["pylint", "--ignore-paths=", "--output-format=json", py_source], "stdout"),
            ("python", "ruff", ["ruff", "check", "--output-format=json", "--select=E,F,B,S,A", py_source], "stdout"),
            ("python", "bandit", ["bandit", "-f", "json", "-q", py_source], "stdout"),
            ("cpp", "cppcheck", ["cppcheck", "--enable=all", "--xml", "--xml-version=2", "--suppress=missingIncludeSystem", cpp_source], "stderr"),
            ("cpp", "flawfinder", ["flawfinder", "--csv", "--quiet", "--dataonly", cpp_source], "stdout"),
            ("cpp", "gcc-analyzer", ["g++", "-std=c++17", "-Wall", "-Wextra", "-Wpedantic", "-fanalyzer", "-c", "-o", os.devnull, cpp_source], "stderr"),
        ]
        for language, tool, cmd, stream in instruments:
            item = run_tool(cmd, f"{variant}_{language}_{tool}", stream)
            original = item.pop("raw", "")
            (OUT / f"{variant}_{language}_{tool}.data").write_text(original, encoding="utf-8")
            item.update({"variant": variant, "language": language, "analyzer": tool})
            if item["status"] == "executed":
                count = issue_count(tool, original)
                item["count"] = count
                if count is None:
                    item["status"] = "parse_failed"
            results.append(item)
            print(f"{variant:8} {language:6} {tool:14}: {item.get('count')} [{item['status']}]")
    output = OUT / "summary.json"
    output.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Сохранено: {output}")


if __name__ == "__main__":
    main()
