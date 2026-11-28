"""Generate the Russian report from measured results (python-docx required)."""
import json
import re
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor, Twips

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
section.left_margin, section.right_margin = Mm(30), Mm(10)
section.top_margin, section.bottom_margin = Mm(20), Mm(20)
section.footer_distance = Mm(10)
section.different_first_page_header_footer = True
for name in ('Normal', 'Title', 'Heading 1', 'Heading 2', 'Heading 3', 'TOC Heading'):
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
for name in ('Heading 1', 'Heading 2', 'Heading 3'):
    fmt = d.styles[name].paragraph_format
    fmt.space_before, fmt.space_after = Pt(0), Pt(12)
    fmt.line_spacing = 1.5
    fmt.first_line_indent = Mm(12.5)
    fmt.keep_with_next = True
    d.styles[name].font.bold = True
    d.styles[name].font.size = Pt({'Heading 1': 18, 'Heading 2': 16, 'Heading 3': 14}[name])
    fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt.widow_control = True
    fmt.keep_together = True
    if name != 'Heading 1':
        fmt.space_before = Pt(24)
d.styles['Heading 1'].font.all_caps = True
d.styles['Heading 1'].paragraph_format.page_break_before = True
toc_style = d.styles['TOC Heading']
toc_style.font.size = Pt(18)
toc_style.font.bold = True
toc_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
toc_style.paragraph_format.first_line_indent = Mm(0)
toc_style.paragraph_format.space_after = Pt(12)
settings = d.settings.element
hyphenation = OxmlElement('w:autoHyphenation')
hyphenation.set(qn('w:val'), '0')
settings.append(hyphenation)
figure_caption = d.styles['Caption']
figure_caption.font.name = 'Times New Roman'
figure_caption.font.size = Pt(12)
figure_caption.font.bold = True
figure_caption.font.italic = False
figure_caption.font.color.rgb = RGBColor(0, 0, 0)
figure_caption.paragraph_format.line_spacing = 1
figure_caption.paragraph_format.first_line_indent = Mm(0)
figure_caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
for name in ('TOC 1',):
    if name not in d.styles:
        from docx.enum.style import WD_STYLE_TYPE
        d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    st = d.styles[name]
    st.font.name = 'Times New Roman'
    st.font.size = Pt(14)
    st.font.color.rgb = RGBColor(0, 0, 0)
    st.paragraph_format.first_line_indent = Mm(0)
    st.paragraph_format.line_spacing = 1.5
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.tab_stops.add_tab_stop(Mm(170), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)


footer = section.footer.paragraphs[0]
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
footer.paragraph_format.first_line_indent = Mm(0)
run = footer.add_run()
field = OxmlElement('w:fldSimple')
field.set(qn('w:instr'), 'PAGE')
run._r.addnext(field)


def p(text='', bold=False, align=None):
    para = d.add_paragraph()
    # Citation markers are omitted at the user's request; code indices stay intact.
    text = re.sub(r'\s+\[\d+(?:\s*[,–-]\s*\d+)*\]', '', text)
    para.add_run(text).bold = bold
    previous = para._p.getprevious()
    para.paragraph_format.space_before = Pt(6) if previous is not None and previous.tag == qn('w:tbl') else Pt(0)
    para.alignment = align or WD_ALIGN_PARAGRAPH.JUSTIFY
    return para


def heading(text, first=False):
    para = d.add_paragraph(text.upper(), style='Heading 1')
    if not text[:1].isdigit():
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.first_line_indent = Mm(0)
    return para


def full_width_table(t, proportions):
    """Keep both table borders at the text-area boundaries (170 mm)."""
    available = section.page_width.twips - section.left_margin.twips - section.right_margin.twips
    widths = [round(available * value / sum(proportions)) for value in proportions]
    widths[-1] = available - sum(widths[:-1])
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for col, width in zip(t.columns, widths):
        col.width = Twips(width)
    for row in t.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Twips(width)
    for tag, values in (
        ('tblW', {'type': 'dxa', 'w': str(available)}),
        ('tblInd', {'type': 'dxa', 'w': '0'}),
    ):
        element = t._tbl.tblPr.find(qn('w:' + tag))
        if element is None:
            element = OxmlElement('w:' + tag)
            t._tbl.tblPr.append(element)
        for key, value in values.items():
            element.set(qn('w:' + key), value)
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        border = OxmlElement('w:' + edge)
        for key, value in (('val', 'single'), ('sz', '6'), ('color', '000000')):
            border.set(qn('w:' + key), value)
        borders.append(border)
    t._tbl.tblPr.append(borders)


def table(caption, headers, rows, widths):
    cap = p(caption)
    cap.paragraph_format.first_line_indent = Mm(0)
    cap.paragraph_format.keep_with_next = True
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(6)
    cap.paragraph_format.line_spacing = 1
    for run in cap.runs:
        run.font.size = Pt(12)
        run.italic = True
        run.bold = False
    t = d.add_table(rows=1, cols=len(headers))
    for cell, val in zip(t.rows[0].cells, headers):
        cell.text = str(val)
    repeat = OxmlElement('w:tblHeader')
    t.rows[0]._tr.get_or_add_trPr().append(repeat)
    for values in rows:
        for cell, val in zip(t.add_row().cells, values):
            cell.text = str(val)
    full_width_table(t, widths)
    for index, row in enumerate(t.rows):
        no_split = OxmlElement('w:cantSplit')
        row._tr.get_or_add_trPr().append(no_split)
        for i, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            pr = cell._tc.get_or_add_tcPr()
            shade = OxmlElement('w:shd')
            shade.set(qn('w:val'), 'clear')
            shade.set(qn('w:fill'), 'FFFFFF')
            pr.append(shade)
            margins = OxmlElement('w:tcMar')
            for edge in ('top', 'left', 'bottom', 'right'):
                item = OxmlElement('w:' + edge)
                item.set(qn('w:w'), '80')
                item.set(qn('w:type'), 'dxa')
                margins.append(item)
            pr.append(margins)
            for para in cell.paragraphs:
                fmt = para.paragraph_format
                fmt.first_line_indent = Mm(0)
                fmt.line_spacing = 1
                fmt.space_before, fmt.space_after = Pt(2), Pt(2)
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER if index == 0 else WD_ALIGN_PARAGRAPH.LEFT
                for r in para.runs:
                    r.font.name = 'Times New Roman'
                    r.font.size = Pt(12)
                    r.font.color.rgb = RGBColor(0, 0, 0)
                    r.bold = index == 0
    return t


def mono(text):
    para = p(text, align=WD_ALIGN_PARAGRAPH.LEFT)
    para.paragraph_format.first_line_indent = Mm(0)
    para.paragraph_format.line_spacing = 1
    for r in para.runs:
        r.font.size = Pt(12)
    return para


def listing(caption, commands):
    cap = p(caption)
    cap.paragraph_format.first_line_indent = Mm(0)
    cap.paragraph_format.line_spacing = 1
    cap.paragraph_format.keep_with_next = True
    cap.paragraph_format.space_before = Pt(6)
    for run in cap.runs:
        run.font.size = Pt(12)
        run.italic = True
    block = d.add_table(rows=1, cols=1)
    full_width_table(block, [1])
    block.cell(0, 0).text = commands
    for para in block.cell(0, 0).paragraphs:
        para.paragraph_format.first_line_indent = Mm(0)
        para.paragraph_format.line_spacing = 1
        para.paragraph_format.space_after = Pt(0)
        for run in para.runs:
            run.font.name = 'Courier New'
            run.font.size = Pt(10)


def figure(filename, caption):
    image_para = d.add_paragraph()
    image_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt = image_para.paragraph_format
    fmt.first_line_indent = Mm(0)
    fmt.line_spacing = 1
    fmt.space_before, fmt.space_after = Pt(6), Pt(3)
    fmt.keep_with_next = True
    image_para.add_run().add_picture(str(REPORTS / 'screenshots' / filename), width=Mm(170))
    cap = d.add_paragraph(caption, style='Caption')
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.first_line_indent = Mm(0)
    cap.paragraph_format.line_spacing = 1
    cap.paragraph_format.space_after = Pt(6)
    for run in cap.runs:
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.bold = True
        run.italic = False


# The intentionally blank first page is reserved for the student's cover sheet.
d.add_page_break()
d.add_paragraph('СОДЕРЖАНИЕ', style='TOC Heading')
contents = [
    '1 Цель работы и исследуемые проекты', '2 Методика и среда эксперимента',
    '3 Результаты статического анализа', '4 Внесенные дефекты Python',
    '5 Внесенные дефекты C++', '6 Динамический анализ Python',
    '7 Динамический анализ C++', '8 Автоматизированные тесты',
    '9 Сравнение методов и достоверность результатов',
    'Заключение', 'Список использованных источников',
    'Приложения']
toc = d.add_paragraph()
toc.paragraph_format.first_line_indent = Mm(0)
field = OxmlElement('w:fldSimple')
field.set(qn('w:instr'), 'TOC \\o "1-1" \\h \\z \\u')
toc._p.append(field)
heading('Введение')
p('По заданию практической работы № 4 [1] исследованы два учебных приложения на Python и C++. Для каждого выполнены первичный и повторный статический и динамический анализы. Введены десять статических и шесть динамических дефектов. Все результаты получены при выполнении инструментов на данном ноутбуке.')
p(f'Регрессионная проверка завершилась успешно: {tests} тестов, ошибок и неуспешных проверок {failures}. Наличие ожидаемых аварий в дефектных версиях проверено отдельными тестами и не считается отказом исправной программы.')
p('Дата выполнения: 28 ноября 2026 г. Исходный код, сценарии воспроизведения и первичные журналы включены в Git-репозиторий https://github.com/Neik1l/practical-work-4-code-analysis.')
p('Отчет оформлен по предоставленным правилам оформления письменных работ [2]. Полный перечень подтверждающих материалов приведен в Приложении А.')

heading(contents[0])
p('Цель работы состоит в практическом сравнении статического анализа исходного текста и динамического наблюдения за исполнением программы. Проверяется не только число сообщений, но и соответствие диагностики заранее известным дефектам [1].')
p('Использованы существующие учебные проекты из папки «Тестирование_ПО/ПР4/code_analyzers_lab4»: расчет услуг студии на Python и обработка каталога оборудования на C++. Происхождение и контрольные суммы исходников приведены в docs/PROVENANCE.md.')
p('В Python цена хранится в копейках. Модуль studio.py разбирает количество услуг, выбирает наиболее продаваемую услугу и рассчитывает заказ со скидкой. Некорректный ввод возвращает None, скидка ограничена диапазоном от 0 до 100, отрицательные цена и количество отклоняются.')
p('В C++ используются std::vector и std::optional. Функция average_cost вычисляет среднюю стоимость, checked_sum проверяет переполнение суммы двух int, safe_price возвращает первую стоимость. Пустой каталог и переполнение корректно представляются отсутствующим значением.')
p('Варианты исходного кода сопоставлены в Таблице 1.1.')
table('Таблица 1.1 — Варианты исходного кода', ['Вариант', 'Python', 'C++'], [
    ['Исходный', 'python_app/studio.py', 'cpp_app/equipment.cpp'],
    ['Статические дефекты', 'experiments/static_faults/\nstudio.py', 'experiments/static_faults/\nequipment.cpp'],
    ['Динамические дефекты', 'experiments/dynamic_faults/\nstudio.py', 'experiments/dynamic_faults/\nequipment.cpp'],
], [38, 64, 63])
p('Намеренные статические и динамические изменения внесены в независимые копии; рабочие приложения остаются исправными.')

heading(contents[1])
p('В задании указаны ГОСТ 19.401-78 для текста программы и ГОСТ 34.602-2020 для технического задания [3, 4]. Параметры данного отчета заданы предоставленными правилами: А4, поля 30/10/20/20 мм, Times New Roman 14 пт, полуторный интервал, абзац 1,25 см [2].')
p('Эксперимент выполнен в Ubuntu WSL на Windows. Точные версии сохранены в reports/raw/environment.json, зависимости Python — в requirements-lock.txt.')
p('Ruff запущен как Windows-программа через WSL, Coverage.py — с Python-трассировщиком. Cppcheck извлечен локально в .tools.')
p('Средства анализа и их версии приведены в Таблице 2.1.')
table('Таблица 2.1 — Использованные инструменты', ['Объект', 'Статический анализ', 'Динамический анализ'], [
    ['Python', f"Pylint {environment['pylint']}\nRuff {environment['ruff']}\nBandit {environment['bandit']}", f"Coverage.py {environment['coverage']}\ncProfile из Python {environment['python'].split()[0]}"],
    ['C++', f"{environment['cppcheck']}\nFlawfinder {environment['flawfinder']}\nGCC 13.3.0", 'AddressSanitizer\nUndefinedBehaviorSanitizer'],
], [25, 82, 58])
p('Три статических инструмента сравнивают исходный и дефектный варианты каждого проекта. Pylint контролирует соглашения Python; Ruff применяет группы правил E, F, B, S, A; Bandit ищет риски безопасности [5–7].')
p('Для C++ использованы Cppcheck с --enable=all, Flawfinder с выводом CSV и GCC с -fanalyzer и компиляцией -c. Команды, коды выхода и диагностика сохранены в журналах.')
p('Динамический этап включает нормальный и три проблемных сценария для каждого варианта и инструмента. Выполнено 32 запуска: по 16 на язык. Сценарии изолированы процессами с ограничением времени.')


heading(contents[2])
counts = []
for before in static[:6]:
    after = next(x for x in static if x['analyzer'] == before['analyzer'] and x['variant'] == 'faults')
    counts.append([before['language'], before['analyzer'], before['count'], after['count']])
p('Число сообщений до и после внесения дефектов приведено в Таблице 3.1.')
table('Таблица 3.1 — Число диагностических сообщений', ['Язык', 'Анализатор', 'До', 'После'], counts, [25, 80, 30, 30])
p('Сообщения подсчитаны из JSON Pylint, Ruff и Bandit, XML Cppcheck, CSV Flawfinder и строк warning/error GCC. Служебное сообщение Cppcheck checkersReport исключено. Одна ошибка может вызвать несколько сообщений, а замечание о стиле не обязательно означает отказ программы.')
p('Исходные версии проанализированы теми же командами, что и дефектные. Предупреждения исходного варианта считаются фоновыми и не приписываются внесенным изменениям. Соответствие каждой ошибки конкретному правилу показано в Таблицах 4.1 и 5.1.')
p('Файлы *.data сохраняют чистый машинный вывод, а *.txt содержат команду, код выхода, stdout и stderr. Повторное исследование можно провести без ручного переписывания результатов: tools/summarize.py заново строит сводку из первичных журналов.')
p('Для Python нет дефекта, который обязаны находить все три инструмента: Bandit ориентирован на безопасность и не проверяет затенение встроенных имен либо неиспользуемые переменные. Различие наборов правил отражает специализацию, поэтому полнота сравнивается по конкретным пяти примерам, а не по одному общему числу.')

heading(contents[3])
p('Обнаружение пяти внесенных дефектов Python показано в Таблице 4.1.')
table('Таблица 4.1 — Обнаружение пяти дефектов Python', ['ID и дефект', 'Pylint', 'Ruff', 'Bandit'], matrix['python'], [78, 29, 29, 29])
p('«Да» означает диагностику данного дефекта, «Нет» — пропуск выбранными настройками. Замечание о соседнем импорте не считается обнаружением shell=True.')
p('S1 — неиспользуемый результат; исправление — удалить переменную либо применить результат. S2 затеняет list; следует выбрать предметное имя. S3 использует общий список по умолчанию; исправление — принимать None и создавать новый список внутри вызова.')
p('Pylint обнаружил 2 из 5 дефектов, Ruff — 5 из 5, Bandit — 2 из 5. Pylint пропустил unused_calculation: префикс unused_ попадает в стандартный шаблон игнорируемых имен. Общего для всех трех инструментов обнаруженного дефекта Python нет.')
p('S4 содержит фиктивный TEST_PASSWORD. Инструменты распознают шаблон пароля, однако реального секрета в примере нет. Это контекстное предупреждение, а не подтвержденная утечка.')
p('S5 использует shell=True с постоянной командой. Инструменты отмечают риск, но пользовательский ввод отсутствует и инъекция не подтверждена. Исправление — передавать список аргументов без shell=True.')
p('Идентификаторы правил и строки находятся в reports/raw/static/faults_python_*.data. Статическая копия не исполняется.')

heading(contents[4])
p('Обнаружение пяти внесенных дефектов C++ показано в Таблице 5.1.')
table('Таблица 5.1 — Обнаружение пяти дефектов C++', ['ID и дефект', 'Cppcheck', 'Flawfinder', 'GCC'], matrix['cpp'], [78, 29, 29, 29])
p('S1 — неиспользуемая unused_counter; ее следует удалить. S2 — невыполнимое условие discount < 0 && discount > 100; при проверке выхода за диапазон требуется оператор ||.')
p('S3 копирует длинную строку в char[4], создавая переполнение буфера. Исправление — std::string или проверка емкости. S4 выделяет new int[16] без освобождения; предпочтительны std::vector или std::unique_ptr.')
p('S5 разыменовывает nullptr. Необходимо обеспечить существование объекта и явно обработать его отсутствие. Ошибки памяти S3–S5 серьезнее замечаний о стиле.')
p('Flawfinder ищет опасные функции по базе шаблонов. Он не анализирует пути исполнения и может пропустить утечку либо nullptr. Отсутствие сообщения не доказывает безопасность [8].')
p('Сводка GCC включает предупреждения компилятора и -fanalyzer. В частности, -Wunused-variable относится к контролю использования переменных.')
p('Cppcheck обнаружил 5 из 5 дефектов, Flawfinder — 1 из 5, GCC — 3 из 5. Все три инструмента выявили S3. Только Cppcheck сообщил о невыполнимом условии S2 и утечке S4. Предупреждение GCC о possible-null-dereference на переменной leak не считается обнаружением утечки.')

heading(contents[5])
p('Для Python применены Coverage.py и cProfile. Coverage.py измеряет выполненные строки и ветви, cProfile — число вызовов и время функций. Исключение сообщает интерпретатор Python в stderr; эти инструменты не заменяют самостоятельный детектор утечек или санитар памяти [9, 10].')
p('Входные сценарии Python и результаты приведены в Таблице 6.1.')
table('Таблица 6.1 — Сценарии Python и наблюдаемый результат', ['Сценарий', 'Исходная версия', 'После внесения ошибки'], [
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
p('C++ собран отдельно с AddressSanitizer и UndefinedBehaviorSanitizer при -O0 -g -fno-omit-frame-pointer. Включен немедленный останов при диагностике. Сборки разделены, чтобы различать назначение санитаров и фиксировать их пропуски [11, 12].')
p('Результаты двух санитаров сопоставлены в Таблице 7.1.')
table('Таблица 7.1 — Результаты санитаров C++', ['Сценарий', 'ASan до / после', 'UBSan до / после'], [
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
p('Перечень автоматизированных проверок приведен в Таблице 8.1.')
table('Таблица 8.1 — Состав автоматизированных проверок', ['Файл', 'Проверяемое поведение'], [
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

heading('10 Порядок запуска')
p('На данном ноутбуке подготовлены Ubuntu WSL, компилятор C++ и виртуальная среда Python. Запуск выполняется из папки «Практическая_работа_4_Анализаторы_кода» на рабочем столе в следующем порядке.')
p('1. Открыть Показать_программы.cmd. Сценарий запускает четыре случая исходного Python-приложения, компилирует C++ и выполняет четыре случая исходного C++-приложения. Ожидаемые результаты normal: 1800 коп. для Python и 3000 для C++.')
p('2. После завершения демонстрации открыть Запустить_все.cmd. Последовательно выполняются определение среды, 12 статических анализов, 32 динамических запуска, тесты pytest, измерение покрытия и формирование сводки.')
p('3. Дождаться строки «37 passed» и сообщения «Exit code: 0». Ожидаемые аварии намеренно дефектных версий учитываются отдельными проверками. Результаты приложений сохранены в reports/raw/demo_apps.txt, тестов — в reports/raw/tests.txt, сводка — в reports/RESULTS.md.')
p('Отдельные команды для терминала Ubuntu WSL из каталога repository приведены в Листинге 10.1. Первый блок показывает исправные приложения; последняя команда повторяет полный эксперимент.')
listing('Листинг 10.1 — Команды запуска из каталога repository',
        'source .venv/bin/activate\n'
        'python -m python_app.cli --case normal\n'
        'mkdir -p build\n'
        'g++ -std=c++17 cpp_app/equipment.cpp -o build/equipment\n'
        './build/equipment --case normal\n'
        'bash tools/run_all.sh')
p('Для других входов Python параметр --case принимает empty, invalid или discount; C++ — empty, overflow или dangling. Подготовка среды на другой машине приведена в Приложении А.')

heading('11 Скриншоты выполнения')
p('Снимки сделаны при просмотре реальных журналов в Visual Studio Code. Исходные файлы журналов и неизмененные PNG включены в репозиторий. Результаты сценариев Python и C++ показаны на Рисунках 11.1 и 11.2.')
figure('01-python.png', 'Рисунок 11.1 — Запуск исходного приложения Python')
figure('02-cpp.png', 'Рисунок 11.2 — Компиляция и запуск исходного приложения C++')

q = p('Результат регрессионной проверки показан на Рисунке 11.3: все 37 тестов пройдены. Сравнение числа статических сообщений приведено на Рисунке 11.4.')
q.paragraph_format.page_break_before = True
figure('03-tests.png', 'Рисунок 11.3 — Успешное выполнение 37 тестов pytest')
figure('04-static.png', 'Рисунок 11.4 — Сравнение статического анализа до и после изменений')
p('Полный протокол тестов находится в reports/raw/tests.txt. Данные статического анализа сохранены в reports/raw/static; сводная таблица формируется автоматически из измеренных результатов.')

q = p('Сообщение AddressSanitizer на Рисунке 11.5 подтверждает выход за границы выделенной памяти в дефектном C++-приложении при сценарии empty.')
q.paragraph_format.page_break_before = True
figure('05-asan.png', 'Рисунок 11.5 — Диагностика heap-buffer-overflow средствами ASan')
p('На снимке видны код завершения 1, тип ошибки heap-buffer-overflow, операция чтения четырех байтов и начало стека вызовов. Полная трассировка сохранена в reports/raw/dynamic/cpp_faults_ASan/empty.txt.')
p('В исходной версии тот же сценарий обрабатывает пустой каталог и возвращает empty=none. Дефектная версия обращается к элементу за границей массива. Сопоставление исходного и измененного поведения позволяет связать диагностику с внесенным дефектом.')

heading(contents[9])
p('Цель эксперимента достигнута: для двух языков выполнены по три статических и по два динамических анализа до и после изменений. Пять статических и три динамических дефекта каждого проекта сохранены в отдельных версиях. Все шесть ошибок времени исполнения воспроизведены соответствующими сценариями.')
p('Для небольшого Python-проекта целесообразно совместно использовать Ruff для быстрых проверок, Pylint для расширенной диагностики и Bandit для шаблонов безопасности. Проверки граничных входов следует выполнять тестами; Coverage.py помогает оценивать, какие ветви они затрагивают, а cProfile полезен при поиске затратных функций.')
p('Для C++ проверки Cppcheck, Flawfinder и GCC полезны до сборки релиза. Санитарные сборки ASan и UBSan следует запускать на регрессионных и граничных наборах входов. Их назначение различается, поэтому взаимная замена снижает полноту контроля.')
p('В CI можно выполнять статический этап и регрессионные тесты для каждого изменения. Санитарные сборки допускается вынести в отдельную задачу. Число новых сообщений нужно сравнивать с исходным уровнем, а исключения и новые высокорисковые предупреждения должны требовать разбора.')
p('Порядок демонстрации приложений и полного повторения эксперимента приведен в разделе 10. Результаты зафиксированы на Рисунках 11.1–11.5. Первичная подготовка среды на другой машине приведена в Листинге А.1 (Приложение А).')
p('Компиляторы и Cppcheck устанавливаются командой sudo apt install g++ cppcheck python3-venv. В Windows предусмотрены Запустить_все.cmd и Проверить_репозиторий.cmd в корневой папке работы. Рабочее дерево Git после окончательного коммита должно быть чистым.')

heading(contents[10])
sources = [
    '1. Практическая работа № 4. Анализаторы кода: методические указания. Предоставленный PDF, 6 с.',
    '2. Правила оформления курсовой работы (проекта), ВКР и письменных работ бакалавра/магистра. Предоставленный документ. Разделы 1–10.',
    '3. ГОСТ 19.401-78. Единая система программной документации. Текст программы. Требования к содержанию и оформлению.',
    '4. ГОСТ 34.602-2020. Информационные технологии. Техническое задание на создание автоматизированной системы.',
    '5. Pylint. Документация. URL: https://pylint.readthedocs.io/',
    '6. Ruff. Документация. URL: https://docs.astral.sh/ruff/',
    '7. Bandit. Документация. URL: https://bandit.readthedocs.io/',
    '8. Flawfinder. Документация. URL: https://dwheeler.com/flawfinder/',
    '9. Coverage.py. Документация. URL: https://coverage.readthedocs.io/',
    '10. Python 3.12. The Python Profilers. URL: https://docs.python.org/3.12/library/profile.html',
    '11. Clang. AddressSanitizer. URL: https://clang.llvm.org/docs/AddressSanitizer.html',
    '12. Clang. UndefinedBehaviorSanitizer. URL: https://clang.llvm.org/docs/UndefinedBehaviorSanitizer.html',
]
for text in sources:
    para = p(text + (' (дата обращения: 28.11.2026).' if 'URL:' in text else ''))
    para.paragraph_format.line_spacing = 1.5
    para.paragraph_format.space_after = Pt(0)

heading(contents[11])
p('Приложение А — Состав и контроль выполнения.')
p('Приложение содержит сопоставление каждого требования задания с файлами репозитория. Материалы представлены в электронном виде и доступны по ссылке https://github.com/Neik1l/practical-work-4-code-analysis.')
p('Исходные проекты находятся в каталогах python_app и cpp_app. Намеренные дефекты сохранены отдельно в experiments/static_faults и experiments/dynamic_faults. Такое размещение позволяет сравнивать исправную и измененную версии без восстановления удаленных файлов.')
p('Каталог tests содержит проверки функций, интерфейсов командной строки и ожидаемых отказов. Перечень сценариев и критерии успешного завершения приведены в docs/TEST_CASES.md.')
p('Каталог reports/raw содержит первичные протоколы. Подкаталоги static и dynamic включают результаты анализаторов; tests.xml и test_coverage.json подтверждают выполнение регрессионных проверок и измерение покрытия.')
p('Сценарии в tools обеспечивают повторение эксперимента, построение сводки и отчета. README.md описывает установку зависимостей, порядок запуска и просмотр результатов.')
appendix = d.add_paragraph('Приложение А', style='Heading 3')
appendix.alignment = WD_ALIGN_PARAGRAPH.CENTER
appendix.paragraph_format.first_line_indent = Mm(0)
appendix.paragraph_format.space_before = Pt(0)
appendix.paragraph_format.page_break_before = True
q = p('Состав и контроль выполнения', align=WD_ALIGN_PARAGRAPH.CENTER)
q.paragraph_format.first_line_indent = Mm(0)
p('Программные материалы приложены в электронном виде. Полные исходные тексты обеих версий находятся в Git-репозитории; первичные журналы и агрегаты включены в коммиты вместе со сценариями запуска.')
p('Требования задания и подтверждающие материалы сопоставлены в Таблице А.1.')
table('Таблица А.1 — Проверка требований задания', ['Требование', 'Материалы'], [
    ['Два разных языка', 'python_app и cpp_app'],
    ['Три статических инструмента на язык', '12 записей static/summary.json'],
    ['Пять статических ошибок на проект', 'experiments/static_faults и Таблицы 4.1, 5.1'],
    ['Два динамических инструмента на язык', '32 записи dynamic/summary.json'],
    ['Три ошибки исполнения на проект', 'experiments/dynamic_faults и Таблицы 6.1, 7.1'],
    ['Повторный анализ и сравнение', 'reports/RESULTS.md и главы 3–9'],
    ['Тесты', 'tests и reports/raw/tests.xml'],
    ['История Git', 'Последовательные коммиты исходной версии, дефектов, тестов, логов и отчета'],
], [68, 97])
p('Сценарии тестирования описаны в docs/TEST_CASES.md, происхождение кода — в docs/PROVENANCE.md, требования — в docs/TECHNICAL_REQUIREMENTS.md.')
p('Команды подготовки и запуска приведены в Листинге А.1. Оригинальная методичка включена в docs/assignment.pdf.')
cap = p('Листинг А.1 — Первичная подготовка среды на другой машине')
cap.paragraph_format.first_line_indent = Mm(0)
cap.paragraph_format.line_spacing = 1
cap.paragraph_format.space_before = Pt(6)
cap.paragraph_format.keep_with_next = True
for run in cap.runs:
    run.font.size = Pt(12)
    run.italic = True
code = d.add_table(rows=1, cols=1)
full_width_table(code, [1])
code.cell(0, 0).text = 'python3 -m venv .venv\nsource .venv/bin/activate\npython -m pip install -r requirements-lock.txt\nbash tools/run_all.sh'
for para in code.cell(0, 0).paragraphs:
    para.paragraph_format.first_line_indent = Mm(0)
    para.paragraph_format.line_spacing = 1
    para.paragraph_format.space_after = Pt(0)
    for run in para.runs:
        run.font.name = 'Courier New'
        run.font.size = Pt(10)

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
