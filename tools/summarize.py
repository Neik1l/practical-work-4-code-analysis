"""Build machine-readable and readable aggregates from real analyzer logs."""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
raw = ROOT / 'reports/raw'
static = json.loads((raw / 'static/summary.json').read_text())
dynamic = json.loads((raw / 'dynamic/summary.json').read_text())
assert len(static) == 12 and all(r['status'] == 'executed' for r in static)
assert len(dynamic) == 32 and all('status' not in r for r in dynamic)
lines = ['# Фактические результаты', '',
         'Счётчик статического анализа означает количество сообщений, а не число независимых дефектов.', '',
         '| Язык | Анализатор | До | После |', '|---|---|---:|---:|']
for row in static[:6]:
    after = next(r for r in static if r['analyzer'] == row['analyzer'] and r['variant'] == 'faults')
    lines.append(f"| {row['language']} | {row['analyzer']} | {row['count']} | {after['count']} |")
lines.extend(['', '| Язык | Анализатор | Аварии до | Аварии после |', '|---|---|---:|---:|'])
for language, analyzer in [('python','coverage'), ('python','cProfile'), ('cpp','ASan'), ('cpp','UBSan')]:
    counts = [sum(r['exit_code'] != 0 for r in dynamic if r['language'] == language and
                  r['analyzer'] == analyzer and r['variant'] == v) for v in ('baseline','faults')]
    lines.append(f'| {language} | {analyzer} | {counts[0]}/4 | {counts[1]}/4 |')
lines.extend(['', 'Coverage.py измеряет покрытие; cProfile измеряет вызовы и время. Исключения Python',
              'фиксирует интерпретатор в stderr, а не самостоятельная диагностика этих профилировщиков.',
              'ASan и UBSan выдают специализированные сообщения об ошибках C++.', ''])
(ROOT / 'reports/RESULTS.md').write_text('\n'.join(lines), encoding='utf-8')
print('\n'.join(lines))
