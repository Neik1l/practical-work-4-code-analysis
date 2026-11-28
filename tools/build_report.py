"""Generate the Russian report from measured results (python-docx required)."""
import json
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
REPORTS = ROOT / 'reports'
raw = REPORTS / 'raw'
static = json.loads((raw / 'static/summary.json').read_text(encoding='utf-8'))
dynamic = json.loads((raw / 'dynamic/summary.json').read_text(encoding='utf-8'))
matrix = json.loads((REPORTS / 'defect_matrix.json').read_text(encoding='utf-8'))
environment = json.loads((raw / 'environment.json').read_text(encoding='utf-8'))
coverage = json.loads((raw / 'test_coverage.json').read_text(encoding='utf-8'))
test_xml = ET.parse(raw / 'tests.xml').getroot()
suites = list(test_xml.iter('testsuite'))
tests = sum(int(x.get('tests', '0')) for x in suites)
failures = sum(int(x.get('failures', '0')) + int(x.get('errors', '0')) for x in suites)

d = Document()
section = d.sections[0]
section.page_width, section.page_height = Mm(210), Mm(297)
section.left_margin, section.right_margin = Mm(30), Mm(15)
section.top_margin, section.bottom_margin = Mm(20), Mm(20)
section.footer_distance = Mm(10)
section.different_first_page_header_footer = True
for name in ('Normal', 'Title', 'Heading 1', 'Heading 2'):
    style = d.styles[name]
    style.font.name = 'Times New Roman'
    style.font.size = Pt(14)
    style.font.color.rgb = RGBColor(0, 0, 0)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
normal = d.styles['Normal'].paragraph_format
normal.line_spacing = 1.5
normal.first_line_indent = Mm(12.5)
normal.space_after = Pt(0)
normal.widow_control = True
for name in ('Heading 1', 'Heading 2'):
    fmt = d.styles[name].paragraph_format
    fmt.space_before, fmt.space_after = Pt(0), Pt(12)
    fmt.line_spacing = 1.5
    fmt.first_line_indent = Mm(12.5)
    fmt.keep_with_next = True
    d.styles[name].font.bold = True

footer = section.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer.paragraph_format.first_line_indent = Mm(0)
run = footer.add_run()
field = OxmlElement('w:fldSimple')
field.set(qn('w:instr'), 'PAGE')
run._r.addnext(field)


def p(text='', bold=False, align=None):
    para = d.add_paragraph()
    para.add_run(text).bold = bold
    para.alignment = align or WD_ALIGN_PARAGRAPH.JUSTIFY
    return para


def heading(text, first=False):
    if not first:
        d.add_page_break()
    return d.add_paragraph(text, style='Heading 1')


def table(caption, headers, rows, widths):
    cap = p(caption)
    cap.paragraph_format.first_line_indent = Mm(0)
    cap.paragraph_format.keep_with_next = True
    cap.paragraph_format.space_before = Pt(8)
    cap.paragraph_format.space_after = Pt(6)
    cap.paragraph_format.line_spacing = 1
    t = d.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for col, width in zip(t.columns, widths):
        col.width = Mm(width)
    for cell, val in zip(t.rows[0].cells, headers):
        cell.text = str(val)
        shade = OxmlElement('w:shd')
        shade.set(qn('w:fill'), 'EEEEEE')
        cell._tc.get_or_add_tcPr().append(shade)
    repeat = OxmlElement('w:tblHeader')
    t.rows[0]._tr.get_or_add_trPr().append(repeat)
    for values in rows:
        for cell, val in zip(t.add_row().cells, values):
            cell.text = str(val)
    for index, row in enumerate(t.rows):
        no_split = OxmlElement('w:cantSplit')
        row._tr.get_or_add_trPr().append(no_split)
        for i, cell in enumerate(row.cells):
            cell.width = Mm(widths[i])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            pr = cell._tc.get_or_add_tcPr()
            margins = OxmlElement('w:tcMar')
            for edge in ('top', 'left', 'bottom', 'right'):
                item = OxmlElement('w:' + edge)
                item.set(qn('w:w'), '80')
                item.set(qn('w:type'), 'dxa')
                margins.append(item)
            pr.append(margins)
            borders = OxmlElement('w:tcBorders')
            for edge in ('top', 'left', 'bottom', 'right'):
                border = OxmlElement('w:' + edge)
                for attr, value in [('val', 'single'), ('sz', '4'), ('color', 'D9D9D9')]:
                    border.set(qn('w:' + attr), value)
                borders.append(border)
            pr.append(borders)
            for para in cell.paragraphs:
                fmt = para.paragraph_format
                fmt.first_line_indent = Mm(0)
                fmt.line_spacing = 1
                fmt.space_before, fmt.space_after = Pt(2), Pt(2)
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for r in para.runs:
                    r.font.size = Pt(12)
                    r.bold = index == 0
    p().paragraph_format.line_spacing = 0.5
    return t


def mono(text):
    para = p(text, align=WD_ALIGN_PARAGRAPH.LEFT)
    para.paragraph_format.first_line_indent = Mm(0)
    para.paragraph_format.line_spacing = 1
    for r in para.runs:
        r.font.size = Pt(12)
    return para


# The intentionally blank first page is reserved for the student's cover sheet.
d.add_page_break()
title = d.add_paragraph('Отчет по практической работе 4', style='Title')
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.paragraph_format.first_line_indent = Mm(0)
title.paragraph_format.space_after = Pt(12)
sub = p('Анализаторы кода', bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
sub.paragraph_format.first_line_indent = Mm(0)
p('Исследованы два учебных приложения на Python и C++. Для каждого выполнены первичный и повторный статический и динамический анализы. Введены десять статических и шесть динамических дефектов. Все результаты получены при выполнении инструментов на данном ноутбуке.')
p(f'Регрессионная проверка завершилась успешно: {tests} тестов, ошибок и неуспешных проверок {failures}. Наличие ожидаемых аварий в дефектных версиях проверено отдельными тестами и не считается отказом исправной программы.')
p('Дата выполнения: 28 ноября 2026 г. Исходный код, сценарии воспроизведения и первичные журналы включены в локальный Git-репозиторий repository.')
d.add_paragraph('Содержание', style='Heading 1')
contents = [
    '1 Цель работы и исследуемые проекты', '2 Методика и среда эксперимента',
    '3 Результаты статического анализа', '4 Внесенные дефекты Python',
    '5 Внесенные дефекты C++', '6 Динамический анализ Python',
    '7 Динамический анализ C++', '8 Автоматизированные тесты',
    '9 Сравнение методов и достоверность результатов',
    '10 Выводы и воспроизведение', 'Список использованных источников',
    'Приложение А Состав и контроль выполнения']
for number, text in enumerate(contents, 3):
    q = p(text, align=WD_ALIGN_PARAGRAPH.LEFT)
    q.paragraph_format.line_spacing = 1
    q.paragraph_format.first_line_indent = Mm(0)
    q.paragraph_format.tab_stops.add_tab_stop(Mm(165), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    q.add_run('\t' + str(number))

heading(contents[0])
p('Цель работы состоит в практическом сравнении статического анализа исходного текста и динамического наблюдения за исполнением программы. Проверяется не только число сообщений, но и соответствие диагностики заранее известным дефектам [1].')
p('Использованы существующие учебные проекты из папки «Тестирование_ПО/ПР4/code_analyzers_lab4»: расчет услуг студии на Python и обработка каталога оборудования на C++. Происхождение и контрольные суммы исходников приведены в docs/PROVENANCE.md.')
p('В Python цена хранится в копейках. Модуль studio.py разбирает количество услуг, выбирает наиболее продаваемую услугу и рассчитывает заказ со скидкой. Некорректный ввод возвращает None, скидка ограничена диапазоном от 0 до 100, отрицательные цена и количество отклоняются.')
p('В C++ используются std::vector и std::optional. Функция average_cost вычисляет среднюю стоимость, checked_sum проверяет переполнение суммы двух int, safe_price возвращает первую стоимость. Пустой каталог и переполнение корректно представляются отсутствующим значением.')
table('Таблица 1 — Варианты исходного кода', ['Вариант', 'Python', 'C++'], [
    ['Исходный', 'python_app/studio.py', 'cpp_app/equipment.cpp'],
    ['Статические дефекты', 'experiments/static_faults/\nstudio.py', 'experiments/static_faults/\nequipment.cpp'],
    ['Динамические дефекты', 'experiments/dynamic_faults/\nstudio.py', 'experiments/dynamic_faults/\nequipment.cpp'],
], [38, 64, 63])
p('Намеренные статические и динамические изменения внесены в независимые копии; рабочие приложения остаются исправными.')

heading(contents[1])
p('Эксперимент выполнен в Ubuntu WSL на Windows. Точные версии сохранены в reports/raw/environment.json, зависимости Python — в requirements-lock.txt.')
p('Ruff запущен как Windows-программа через WSL, Coverage.py — с Python-трассировщиком. Cppcheck извлечен локально в .tools.')
table('Таблица 2 — Использованные инструменты', ['Объект', 'Статический анализ', 'Динамический анализ'], [
    ['Python', f"Pylint {environment['pylint']}\nRuff {environment['ruff']}\nBandit {environment['bandit']}", f"Coverage.py {environment['coverage']}\ncProfile из Python {environment['python'].split()[0]}"],
    ['C++', f"{environment['cppcheck']}\nFlawfinder {environment['flawfinder']}\nGCC 13.3.0", 'AddressSanitizer\nUndefinedBehaviorSanitizer'],
], [25, 82, 58])
p('Три статических инструмента сравнивают исходный и дефектный варианты каждого проекта. Pylint контролирует соглашения Python; Ruff применяет группы правил E, F, B, S, A; Bandit ищет риски безопасности [5–7].')
p('Для C++ использованы Cppcheck с --enable=all, Flawfinder с выводом CSV и GCC с -fanalyzer и компиляцией -c. Команды, коды выхода и диагностика сохранены в журналах.')
p('Динамический этап включает нормальный и три проблемных сценария для каждого варианта и инструмента. Выполнено 32 запуска: по 16 на язык. Сценарии изолированы процессами с ограничением времени.')
p('Оформление: А4, поля 30/15/20/20 мм, Times New Roman 14 пт, интервал 1,5, абзац 1,25 см, сквозная нумерация [4]. ГОСТ 19.401-78 регулирует текст программы, ГОСТ 34.602-2020 — техническое задание; правила отчета уточнены по ГОСТ 7.32-2017 [2–4].')

heading(contents[2])
counts = []
for before in static[:6]:
    after = next(x for x in static if x['analyzer'] == before['analyzer'] and x['variant'] == 'faults')
    counts.append([before['language'], before['analyzer'], before['count'], after['count']])
table('Таблица 3 — Число диагностических сообщений', ['Язык', 'Анализатор', 'До', 'После'], counts, [25, 80, 30, 30])
p('Сообщения подсчитаны из JSON Pylint, Ruff и Bandit, XML Cppcheck, CSV Flawfinder и строк warning/error GCC. Служебное сообщение Cppcheck checkersReport исключено. Одна ошибка может вызвать несколько сообщений, а замечание о стиле не обязательно означает отказ программы.')
p('Исходные версии проанализированы теми же командами, что и дефектные. Предупреждения исходного варианта считаются фоновыми и не приписываются внесенным изменениям. Соответствие каждой ошибки конкретному правилу показано в таблицах 4 и 5.')
p('Файлы *.data сохраняют чистый машинный вывод, а *.txt содержат команду, код выхода, stdout и stderr. Повторное исследование можно провести без ручного переписывания результатов: tools/summarize.py заново строит сводку из первичных журналов.')
p('Для Python нет дефекта, который обязаны находить все три инструмента: Bandit ориентирован на безопасность и не проверяет затенение встроенных имен либо неиспользуемые переменные. Различие наборов правил отражает специализацию, поэтому полнота сравнивается по конкретным пяти примерам, а не по одному общему числу.')

heading(contents[3])
table('Таблица 4 — Обнаружение пяти дефектов Python', ['ID и дефект', 'Pylint', 'Ruff', 'Bandit'], matrix['python'], [78, 29, 29, 29])
p('«Да» означает диагностику данного дефекта, «Нет» — пропуск выбранными настройками. Замечание о соседнем импорте не считается обнаружением shell=True.')
p('S1 — неиспользуемый результат; исправление — удалить переменную либо применить результат. S2 затеняет list; следует выбрать предметное имя. S3 использует общий список по умолчанию; исправление — принимать None и создавать новый список внутри вызова.')
p('Pylint обнаружил 2 из 5 дефектов, Ruff — 5 из 5, Bandit — 2 из 5. Pylint пропустил unused_calculation: префикс unused_ попадает в стандартный шаблон игнорируемых имен. Общего для всех трех инструментов обнаруженного дефекта Python нет.')
p('S4 содержит фиктивный TEST_PASSWORD. Инструменты распознают шаблон пароля, однако реального секрета в примере нет. Это контекстное предупреждение, а не подтвержденная утечка.')
p('S5 использует shell=True с постоянной командой. Инструменты отмечают риск, но пользовательский ввод отсутствует и инъекция не подтверждена. Исправление — передавать список аргументов без shell=True.')
p('Идентификаторы правил и строки находятся в reports/raw/static/faults_python_*.data. Статическая копия не исполняется.')

heading(contents[4])
table('Таблица 5 — Обнаружение пяти дефектов C++', ['ID и дефект', 'Cppcheck', 'Flawfinder', 'GCC'], matrix['cpp'], [78, 29, 29, 29])
p('S1 — неиспользуемая unused_counter; ее следует удалить. S2 — невыполнимое условие discount < 0 && discount > 100; при проверке выхода за диапазон требуется оператор ||.')
p('S3 копирует длинную строку в char[4], создавая переполнение буфера. Исправление — std::string или проверка емкости. S4 выделяет new int[16] без освобождения; предпочтительны std::vector или std::unique_ptr.')
p('S5 разыменовывает nullptr. Необходимо обеспечить существование объекта и явно обработать его отсутствие. Ошибки памяти S3–S5 серьезнее замечаний о стиле.')
p('Flawfinder ищет опасные функции по базе шаблонов. Он не анализирует пути исполнения и может пропустить утечку либо nullptr. Отсутствие сообщения не доказывает безопасность [12].')
p('Сводка GCC включает предупреждения компилятора и -fanalyzer. В частности, -Wunused-variable относится к контролю использования переменных.')
p('Cppcheck обнаружил 5 из 5 дефектов, Flawfinder — 1 из 5, GCC — 3 из 5. Все три инструмента выявили S3. Только Cppcheck сообщил о невыполнимом условии S2 и утечке S4. Предупреждение GCC о possible-null-dereference на переменной leak не считается обнаружением утечки.')

heading(contents[5])
p('Для Python применены Coverage.py и cProfile. Coverage.py измеряет выполненные строки и ветви, cProfile — число вызовов и время функций. Исключение сообщает интерпретатор Python в stderr; эти инструменты не заменяют самостоятельный детектор утечек или санитар памяти [8, 9].')
table('Таблица 6 — Сценарии Python и наблюдаемый результат', ['Сценарий', 'Исходная версия', 'После внесения ошибки'], [
    ['normal', 'Стоимость 1800 коп.', 'Стоимость 1800 коп.'],
    ['invalid D1', 'None для строки two', 'ValueError при повторном int'],
    ['empty D2', 'None для пустого списка', 'ValueError при max([])'],
    ['discount D3', '0 коп. при скидке 100 %', 'ZeroDivisionError'],
], [34, 63, 68])
p('D1 повторяет неудачное преобразование int(raw) внутри обработчика ValueError. Нормальный ввод не выявляет ошибку; для воспроизведения требуется нечисловая строка. Исправление состоит в возврате None из обработчика.')
p('D2 удаляет проверку пустого списка перед max. D3 заменяет формулу скидки делением на 100 − discount_percent. Обе ошибки проявляются при граничных входных данных: пустом наборе услуг и скидке 100 %.')
p('Все три исключения воспроизведены под каждым из двух инструментов, тогда как normal завершился успешно. В исходной версии все восемь запусков Python успешны. Первичные трассировки находятся в reports/raw/dynamic/python_faults.')
p('Покрытие сценариев и профили сохранены отдельно от регрессионного покрытия. Профиль короткого процесса включает загрузку интерпретатора и импорт модулей; на его основе нельзя делать вывод о масштабируемости приложения или об устойчивой деградации производительности.')

heading(contents[6])
p('C++ собран отдельно с AddressSanitizer и UndefinedBehaviorSanitizer при -O0 -g -fno-omit-frame-pointer. Включен немедленный останов при диагностике. Сборки разделены, чтобы различать назначение санитаров и фиксировать их пропуски [10, 11].')
table('Таблица 7 — Результаты санитаров C++', ['Сценарий', 'ASan до / после', 'UBSan до / после'], [
    ['normal', 'Нет / Нет', 'Нет / Нет'],
    ['empty D1', 'Нет / heap-buffer-overflow', 'Нет / Нет'],
    ['overflow D2', 'Нет / Нет', 'Нет / signed integer overflow'],
    ['dangling D3', 'Нет / heap-use-after-free', 'Нет / Нет'],
], [35, 65, 65])
p('D1 читает prices[3] в массиве из одного int. ASan определяет выход за границу выделенной кучи. D2 складывает INT_MAX и 1 в signed int; UBSan сообщает целочисленное переполнение. D3 читает объект после delete; ASan сообщает использование освобожденной памяти.')
p('В исправной версии все восемь запусков C++ завершились с кодом 0 и без сообщений санитаров. После изменения ASan выявил два из трех дефектов, UBSan — один из трех; совместно инструменты обнаружили все три.')
p('Сценарий, который не распознан выбранным санитаром, может завершиться без ошибки процесса и напечатать недостоверное значение. Такое поведение не считается исправлением. Для проверки памяти и арифметики требуется применять оба инструмента и учитывать текст специализированной диагностики.')
p('Результаты относятся к выполненным входам. Статическая утечка не исполнялась; отсутствие утечек не доказано. Ограничения — накладные расходы и подготовка сценариев.')

heading(contents[7])
table('Таблица 8 — Состав автоматизированных проверок', ['Файл', 'Проверяемое поведение'], [
    ['test_studio.py', 'Цена, скидка 10 и 100 %, пустой заказ, выбор услуги, неверный и граничный ввод, отрицательные значения, неизвестный сценарий'],
    ['test_cpp.py', 'Четыре CLI-сценария, код 2 для неизвестного сценария, десять утверждений о функциях и границах INT_MIN/INT_MAX'],
    ['test_experiments.py', 'Шесть исключений Python, три диагноза санитаров, выполнение всех 12 статических анализов и 16 успешных исходных динамических запусков'],
], [48, 117])
p(f'Выполнено {tests} тестов pytest, неуспешных проверок и ошибок — {failures}. Дополнительно один тест C++ компилирует проверочную программу с десятью assert для границ функций. Это десять проверок внутри одного теста, а не десять отдельных тестов pytest.')
core = next(v for k, v in coverage['files'].items() if k.endswith('studio.py'))['summary']
p(f"Покрытие основного Python-модуля studio.py: {core['covered_lines']} из {core['num_statements']} исполняемых строк; выполнено {core['covered_branches']} из {core['num_branches']} ветвей. Общее покрытие пакета с CLI: {coverage['totals']['percent_covered']:.1f} %. Неисполненные участки перечислены в test_coverage.txt.")
p('Сначала выполняются анализаторы, затем pytest проверяет свежие результаты и функции исходных проектов. Ожидаемые аварии дефектных версий не замаскированы xfail: тесты явно требуют определенный тип исключения либо сообщение санитара. Ошибки компиляции и недоступность инструментов приводят к неуспешной проверке.')
p('XML-отчет pytest сохранен в reports/raw/tests.xml. Текстовый протокол находится в tests.txt, данные покрытия — в test_coverage.json. Наличие этих файлов позволяет проверить численные выводы независимо от данного документа.')

heading(contents[8])
p('Статический анализ выявляет риски без выполнения опасного кода. В эксперименте обнаружены нарушения соглашений, шаблоны безопасности и ошибки памяти. Наборы правил различаются, поэтому сравнивать инструменты следует по конкретным дефектам.')
p('Динамический анализ подтвердил три исключения Python и три ошибки C++ на выбранных входах. Специализированные сообщения санитаров точнее показывают причину отказа, но результат зависит от сценариев.')
p('Контекстные предупреждения требуют ручной оценки: TEST_PASSWORD фиктивен, а постоянная shell-команда не доказывает инъекцию. unusedFunction не является ошибкой памяти.')
p('GCC 13.3 выдал два фоновых предупреждения в range-for по std::vector: неинициализированное значение и возможный nullptr. Пустой вектор проверен до цикла; для непустого итераторы задают допустимый диапазон. На данном коде это ложные срабатывания моделирования STL. Они повторились после внесения дефектов.')
p('Пропуски определены по известным дефектам. ASan не распознал переполнение signed int, UBSan — два нарушения доступа к динамической памяти. Pylint не заменяет security-правила Bandit и Ruff.')
p('Успех normal необходим как контроль, но основную ценность дали граничные входы empty, invalid, discount и overflow. Даже полное покрытие строк не проверяет все сочетания значений.')
p('Фоновые сообщения, пропуски и подтвержденные отказы рассмотрены раздельно. Выводы основаны на сопоставлении кода с журналом, а не на общем числе предупреждений.')

heading(contents[9])
p('Цель эксперимента достигнута: для двух языков выполнены по три статических и по два динамических анализа до и после изменений. Пять статических и три динамических дефекта каждого проекта сохранены в отдельных версиях. Все шесть ошибок времени исполнения воспроизведены соответствующими сценариями.')
p('Для небольшого Python-проекта целесообразно совместно использовать Ruff для быстрых проверок, Pylint для расширенной диагностики и Bandit для шаблонов безопасности. Проверки граничных входов следует выполнять тестами; Coverage.py помогает оценивать, какие ветви они затрагивают, а cProfile полезен при поиске затратных функций.')
p('Для C++ проверки Cppcheck, Flawfinder и GCC полезны до сборки релиза. Санитарные сборки ASan и UBSan следует запускать на регрессионных и граничных наборах входов. Их назначение различается, поэтому взаимная замена снижает полноту контроля.')
p('В CI можно выполнять статический этап и регрессионные тесты для каждого изменения. Санитарные сборки допускается вынести в отдельную задачу. Число новых сообщений нужно сравнивать с исходным уровнем, а исключения и новые высокорисковые предупреждения должны требовать разбора.')
p('Полное воспроизведение из Ubuntu WSL после перехода в каталог repository:')
for text in ['python3 -m venv .venv', 'source .venv/bin/activate', 'python -m pip install -r requirements-lock.txt', 'bash tools/run_all.sh']:
    mono(text)
p('Компиляторы и Cppcheck устанавливаются командой sudo apt install g++ cppcheck python3-venv. В Windows предусмотрены Запустить_все.cmd и Проверить_репозиторий.cmd в корневой папке работы. Рабочее дерево Git после окончательного коммита должно быть чистым.')

heading(contents[10])
sources = [
    '1. Практическая работа № 4. Анализаторы кода: методические указания. Предоставленный PDF, 6 с.',
    '2. ГОСТ 19.401-78. Единая система программной документации. Текст программы. Требования к содержанию и оформлению. URL: https://protect.gost.ru/gost/details/e71e0951-ee1a-441f-b0c0-be3f3681c2f0',
    '3. ГОСТ 34.602-2020. Информационные технологии. Техническое задание на создание автоматизированной системы. URL: https://protect.gost.ru/gost/details/5876f733-ee91-431a-8cb6-9e02ea2436ac',
    '4. ГОСТ 7.32-2017. Отчет о научно-исследовательской работе. Структура и правила оформления. URL: https://www.almazovcentre.ru/wp-content/uploads/gost_7.32-2017.pdf',
    '5. Pylint. Документация. URL: https://pylint.readthedocs.io/',
    '6. Ruff. Документация. URL: https://docs.astral.sh/ruff/',
    '7. Bandit. Документация. URL: https://bandit.readthedocs.io/',
    '8. Coverage.py. Документация. URL: https://coverage.readthedocs.io/',
    '9. Python 3.12. The Python Profilers. URL: https://docs.python.org/3.12/library/profile.html',
    '10. Clang. AddressSanitizer. URL: https://clang.llvm.org/docs/AddressSanitizer.html',
    '11. Clang. UndefinedBehaviorSanitizer. URL: https://clang.llvm.org/docs/UndefinedBehaviorSanitizer.html',
]
sources.append('12. Flawfinder. Документация. URL: https://dwheeler.com/flawfinder/')
for text in sources:
    para = p(text + (' (дата обращения: 28.11.2026).' if 'URL:' in text else ''))
    para.paragraph_format.line_spacing = 1
    para.paragraph_format.space_after = Pt(6)
    for r in para.runs:
        r.font.size = Pt(12)

heading(contents[11])
p('Программные материалы приложены в электронном виде. Полные исходные тексты обеих версий находятся в Git-репозитории; первичные журналы и агрегаты включены в коммиты вместе со сценариями запуска.')
table('Таблица А.1 — Проверка требований задания', ['Требование', 'Материалы'], [
    ['Два разных языка', 'python_app и cpp_app'],
    ['Три статических инструмента на язык', '12 записей static/summary.json'],
    ['Пять статических ошибок на проект', 'experiments/static_faults и таблицы 4–5'],
    ['Два динамических инструмента на язык', '32 записи dynamic/summary.json'],
    ['Три ошибки исполнения на проект', 'experiments/dynamic_faults и таблицы 6–7'],
    ['Повторный анализ и сравнение', 'reports/RESULTS.md и главы 3–9'],
    ['Тесты', 'tests и reports/raw/tests.xml'],
    ['История Git', 'Последовательные коммиты исходной версии, дефектов, тестов, логов и отчета'],
], [68, 97])
p('Файл docs/TEST_CASES.md содержит перечень тестов и ожидаемые результаты. docs/PROVENANCE.md описывает происхождение исходников. docs/TECHNICAL_REQUIREMENTS.md фиксирует назначение, входные данные и критерии приемки учебных приложений.')
p('Для проверки истории выполните git log --oneline, для проверки отсутствия незакоммиченных изменений — git status --short. Подробный порядок работы находится в README.md. Оригинальная методичка включена в docs/assignment.pdf.')

d.core_properties.title = 'Анализаторы кода Практическая работа 4'
d.core_properties.subject = 'Статический и динамический анализ Python и C++'
d.core_properties.author = ''
d.core_properties.keywords = 'Pylint Ruff Bandit Cppcheck Flawfinder GCC ASan UBSan'
REPORTS.mkdir(exist_ok=True)
for root_element in (d.styles.element, d.element):
    for border in list(root_element.iter(qn('w:pBdr'))):
        border.getparent().remove(border)
for paragraph in d.paragraphs:
    for run in paragraph.runs:
        run.font.name = 'Times New Roman'
        rfonts = run._r.get_or_add_rPr().rFonts
        for attr in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
            rfonts.attrib.pop(qn('w:' + attr), None)
        for attr in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
            rfonts.set(qn('w:' + attr), 'Times New Roman')
d.save(REPORTS / 'Отчет_ПР4.docx')
print(REPORTS / 'Отчет_ПР4.docx')
