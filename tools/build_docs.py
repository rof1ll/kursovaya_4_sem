from pathlib import Path
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


BASE = Path(__file__).resolve().parents[1]
DOCS = BASE / "docs"
DOCS.mkdir(exist_ok=True)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def apply_table_style(table, widths=None):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for row_index, row in enumerate(table.rows):
        for cell_index, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)
            if row_index == 0:
                set_cell_shading(cell, "E8EEF5")
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
            if widths and cell_index < len(widths):
                cell.width = Cm(widths[cell_index])


def set_doc_style(doc):
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(14)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    for style_name, size in [("Heading 1", 14), ("Heading 2", 14), ("Heading 3", 14)]:
        style = styles[style_name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER if style_name == "Heading 1" else WD_ALIGN_PARAGRAPH.LEFT
        style.paragraph_format.first_line_indent = Cm(0)
        style.paragraph_format.line_spacing = 1.5
        style.paragraph_format.space_before = Pt(12)
        style.paragraph_format.space_after = Pt(6)


def add_paragraph(doc, text="", bold=False, align=None, first_line=True):
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.first_line_indent = Cm(1.25 if first_line else 0)
    if align is not None:
        paragraph.alignment = align
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)
    run.bold = bold
    return paragraph


def add_heading(doc, text, level=1):
    paragraph = doc.add_heading(text, level=level)
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 0, 0)
    return paragraph


def add_bullet(doc, text):
    paragraph = doc.add_paragraph(style="List Bullet")
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)


def add_numbered(doc, text):
    paragraph = doc.add_paragraph(style="List Number")
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(14)


def add_scenario_table(doc, scenarios):
    table = doc.add_table(rows=1, cols=3)
    headers = ["№", "Действие", "Результат"]
    for i, text in enumerate(headers):
        table.rows[0].cells[i].text = text
    for index, (title, _, _, actions, expected) in enumerate(scenarios, 1):
        scenario_row = table.add_row().cells
        scenario_row[0].text = str(index)
        merged = scenario_row[1].merge(scenario_row[2])
        merged.text = f"Сценарий {index}. {title}"
        set_cell_shading(scenario_row[0], "F2F4F7")
        set_cell_shading(merged, "F2F4F7")
        for paragraph in merged.paragraphs:
            for run in paragraph.runs:
                run.bold = True

        main_action = actions[0] if len(actions) == 1 else "; ".join(actions[:2])
        row = table.add_row().cells
        row[0].text = ""
        row[1].text = main_action
        row[2].text = expected
    apply_table_style(table, [1.0, 9.5, 7.5])
    return table


def add_detailed_scenarios(doc, scenarios, include_actual=False, page_break_each_two=False):
    for index, (title, goal, precondition, actions, expected) in enumerate(scenarios, 1):
        add_paragraph(doc, f"Сценарий {index}. {title}", bold=True, first_line=False)
        add_paragraph(doc, f"Цель: {goal}")
        add_paragraph(doc, f"Предусловие: {precondition}")
        add_paragraph(doc, "Действия пользователя:", first_line=False)
        for action in actions:
            add_numbered(doc, action)
        add_paragraph(doc, f"Ожидаемый результат: {expected}")
        if include_actual:
            add_paragraph(doc, "Фактический результат: поведение приложения соответствует ожидаемому результату. Ошибок выполнения и аварийного завершения программы не выявлено.")
        if page_break_each_two and index % 2 == 0 and index != len(scenarios):
            doc.add_page_break()


def add_code_block(doc, text, size=8):
    for line in text.splitlines():
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.first_line_indent = Cm(0)
        paragraph.paragraph_format.line_spacing = 1.0
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run(line)
        run.font.name = "Courier New"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "Courier New")
        run.font.size = Pt(size)


TEST_SCENARIOS = [
    (
        "Загрузка данных из корректных CSV-файлов при запуске",
        "Проверить корректность загрузки сведений о технике и тарифах из файлов.",
        "Файлы data/vehicles.csv и data/tariffs.csv существуют и содержат корректные записи.",
        ["Запустить приложение.", "Выбрать пункт «Учет эвакуационной техники».", "Выбрать пункт «Показать всю технику»."],
        "Приложение загружает данные и отображает список эвакуационной техники."
    ),
    (
        "Загрузка данных при отсутствии файлов",
        "Проверить устойчивость программы при отсутствии файлов с данными.",
        "CSV-файлы отсутствуют в каталоге data.",
        ["Запустить приложение."],
        "Программа не завершается аварийно, выводит сообщение об отсутствии файла и создает пустые списки."
    ),
    (
        "Просмотр всей эвакуационной техники",
        "Проверить отображение полного списка техники.",
        "В памяти приложения есть несколько записей о технике.",
        ["Выбрать «Учет эвакуационной техники».", "Выбрать «Показать всю технику»."],
        "На экран выводятся id, госномер, модель, тип, грузоподъемность, статус и база."
    ),
    (
        "Добавление новой единицы техники",
        "Проверить возможность добавления записи о спецтехнике.",
        "Приложение запущено, коллекция техники доступна для изменения.",
        ["Выбрать «Добавить технику».", "Ввести корректные значения всех полей.", "Просмотреть список техники."],
        "Новая техника добавлена, ей автоматически присвоен id."
    ),
    (
        "Добавление техники с некорректной грузоподъемностью",
        "Проверить обработку ошибочного числового ввода.",
        "Приложение находится в режиме добавления техники.",
        ["В поле грузоподъемности ввести текст вместо числа."],
        "Программа выводит сообщение об ошибке и предлагает повторить ввод."
    ),
    (
        "Редактирование существующей техники",
        "Проверить изменение данных по существующему id.",
        "В списке есть техника с указанным id.",
        ["Выбрать «Редактировать технику».", "Ввести существующий id.", "Изменить статус и базу размещения."],
        "Данные техники изменяются и отображаются в обновленном виде."
    ),
    (
        "Редактирование техники по несуществующему id",
        "Проверить поведение программы при неверном идентификаторе.",
        "В списке нет техники с введенным id.",
        ["Выбрать «Редактировать технику».", "Ввести несуществующий id."],
        "Программа выводит сообщение, что техника не найдена."
    ),
    (
        "Удаление существующей техники",
        "Проверить удаление записи из коллекции.",
        "В списке есть техника с указанным id.",
        ["Выбрать «Удалить технику».", "Ввести существующий id.", "Подтвердить удаление."],
        "Запись удаляется и больше не отображается в общем списке."
    ),
    (
        "Поиск техники по госномеру",
        "Проверить текстовый поиск по части госномера.",
        "В списке есть техника с подходящим госномером.",
        ["Выбрать «Поиск техники».", "Выбрать критерий «По госномеру».", "Ввести часть госномера."],
        "Программа отображает все найденные совпадения."
    ),
    (
        "Поиск техники по статусу",
        "Проверить фильтрацию техники по текущему статусу.",
        "В списке есть техника с разными статусами.",
        ["Выбрать «Поиск техники».", "Выбрать критерий «По статусу».", "Указать статус «Свободна»."],
        "Отображается техника только с выбранным статусом."
    ),
    (
        "Сортировка техники по грузоподъемности",
        "Проверить сортировку по числовому полю.",
        "В списке есть несколько единиц техники с разной грузоподъемностью.",
        ["Выбрать «Сортировка техники».", "Выбрать сортировку по возрастанию грузоподъемности."],
        "Список выводится в порядке увеличения грузоподъемности."
    ),
    (
        "Просмотр тарифов",
        "Проверить отображение тарифных данных.",
        "В памяти приложения есть тарифы.",
        ["Выбрать «Учет тарифов».", "Выбрать «Показать все тарифы»."],
        "На экран выводятся id, название, тип техники, базовая цена, цена за км, погрузка и активность."
    ),
    (
        "Добавление нового тарифа",
        "Проверить возможность добавления тарифной записи.",
        "Приложение запущено, коллекция тарифов доступна для изменения.",
        ["Выбрать «Добавить тариф».", "Ввести корректные значения всех полей.", "Просмотреть список тарифов."],
        "Новый тариф добавлен и отображается в списке."
    ),
    (
        "Поиск активных тарифов",
        "Проверить фильтрацию тарифов по признаку активности.",
        "В списке есть активные и неактивные тарифы.",
        ["Выбрать «Поиск тарифов».", "Выбрать критерий «По активности».", "Указать поиск активных тарифов."],
        "Отображаются только активные тарифы."
    ),
    (
        "Расчет стоимости эвакуации",
        "Проверить расчет итоговой цены по тарифу и расстоянию.",
        "В списке есть активный тариф.",
        ["Выбрать «Расчет стоимости эвакуации».", "Ввести id активного тарифа.", "Ввести расстояние в километрах."],
        "Программа выводит сумму: базовая стоимость + цена за км * расстояние + стоимость погрузки."
    ),
    (
        "Вывод статистики",
        "Проверить расчет агрегированных показателей.",
        "В программе загружены данные о технике и тарифах.",
        ["Выбрать пункт «Статистика»."],
        "Программа показывает количество техники, количество свободной техники, среднюю грузоподъемность и данные по тарифам."
    ),
    (
        "Сохранение данных в CSV-файлы",
        "Проверить запись измененных данных на диск.",
        "В списки внесены изменения.",
        ["Выбрать «Сохранить данные».", "Открыть CSV-файлы после завершения работы."],
        "Файлы содержат актуальные данные после добавления, редактирования или удаления записей."
    ),
    (
        "Ввод некорректного пункта меню",
        "Проверить устойчивость меню к ошибочному вводу.",
        "Приложение находится в главном меню.",
        ["Ввести букву или номер, отсутствующий в списке пунктов."],
        "Программа выводит сообщение о некорректном выборе и повторно показывает меню."
    ),
]


def create_test_doc():
    doc = Document()
    set_doc_style(doc)
    add_heading(doc, "ТЕСТОВЫЕ СЦЕНАРИИ", 1)
    add_paragraph(doc, "Программное обеспечение: консольное приложение «Система учета эвакуационной техники».", first_line=False)
    add_paragraph(doc, "Назначение: учет спецтехники эвакуационной службы и тарифов на эвакуацию.", first_line=False)
    add_paragraph(doc, "")
    add_heading(doc, "Подробное описание тестовых сценариев", 2)
    add_detailed_scenarios(doc, TEST_SCENARIOS)
    doc.add_page_break()
    add_heading(doc, "Таблица тестовых сценариев", 2)
    add_paragraph(doc, "Таблица является кратким сводным представлением описанных выше сценариев и используется для быстрого просмотра действий и ожидаемых результатов.", first_line=False)
    add_scenario_table(doc, TEST_SCENARIOS)
    out = DOCS / "Тестовые сценарии_Система учета эвакуационной техники.docx"
    doc.save(out)
    return out


def create_report_doc():
    doc = Document()
    set_doc_style(doc)

    add_paragraph(doc, "Образовательная организация: ______________________________", align=WD_ALIGN_PARAGRAPH.CENTER, first_line=False)
    add_paragraph(doc, "Кафедра: _________________________________________________", align=WD_ALIGN_PARAGRAPH.CENTER, first_line=False)
    for _ in range(6):
        add_paragraph(doc, "", first_line=False)
    add_paragraph(doc, "КУРСОВАЯ РАБОТА", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, first_line=False)
    add_paragraph(doc, "по дисциплине «Программирование на языке Котлин»", align=WD_ALIGN_PARAGRAPH.CENTER, first_line=False)
    add_paragraph(doc, "на тему:", align=WD_ALIGN_PARAGRAPH.CENTER, first_line=False)
    add_paragraph(doc, "Консольное приложение «Система учета эвакуационной техники»", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, first_line=False)
    for _ in range(5):
        add_paragraph(doc, "", first_line=False)
    add_paragraph(doc, "Выполнил: ______________________________", align=WD_ALIGN_PARAGRAPH.RIGHT, first_line=False)
    add_paragraph(doc, "Группа: ________________________________", align=WD_ALIGN_PARAGRAPH.RIGHT, first_line=False)
    add_paragraph(doc, "Проверил: ______________________________", align=WD_ALIGN_PARAGRAPH.RIGHT, first_line=False)
    for _ in range(6):
        add_paragraph(doc, "", first_line=False)
    add_paragraph(doc, "2026", align=WD_ALIGN_PARAGRAPH.CENTER, first_line=False)
    doc.add_page_break()

    add_heading(doc, "СОДЕРЖАНИЕ", 1)
    contents = [
        "ВВЕДЕНИЕ",
        "ГЛАВА 1. АНАЛИЗ ПРЕДМЕТНОЙ ОБЛАСТИ",
        "1.1. Описание предметной области",
        "1.2. Требования к системе",
        "1.3. Входные/выходные данные и ограничения",
        "ГЛАВА 2. РАЗРАБОТКА КОНСОЛЬНОГО ПРИЛОЖЕНИЯ",
        "2.1. Модель данных",
        "2.2. Разработка консольного приложения",
        "2.2.1. Пользовательский интерфейс",
        "2.2.2. Работа с CSV-файлами",
        "2.2.3. Реализация функционала приложения",
        "ГЛАВА 3. ТЕСТИРОВАНИЕ ПРИЛОЖЕНИЯ",
        "3.1. Тестовые сценарии",
        "3.2. Результаты тестирования",
        "ЗАКЛЮЧЕНИЕ",
        "СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ",
        "ПРИЛОЖЕНИЯ",
    ]
    for item in contents:
        add_paragraph(doc, item, first_line=False)
    doc.add_page_break()

    add_heading(doc, "ВВЕДЕНИЕ", 1)
    add_paragraph(doc, "В современных условиях эвакуационные службы ежедневно обрабатывают сведения о спецтехнике, ее техническом состоянии, доступности, базе размещения и тарифах на перевозку транспортных средств. При ручном учете таких данных повышается вероятность ошибок: сложно быстро определить свободную технику нужного типа, рассчитать стоимость услуги и поддерживать актуальность тарифов.")
    add_paragraph(doc, "Автоматизация учета эвакуационной техники позволяет централизованно хранить сведения, выполнять поиск и сортировку, рассчитывать стоимость эвакуации и получать агрегированную статистику. Для учебной задачи выбран формат консольного приложения, так как он позволяет сосредоточиться на модели данных, обработке пользовательского ввода, работе с коллекциями и файлами.")
    add_paragraph(doc, "Целью курсовой работы является разработка консольного приложения «Система учета эвакуационной техники» на языке Kotlin.")
    add_paragraph(doc, "Для достижения цели необходимо решить следующие задачи:")
    for task in [
        "провести анализ предметной области;",
        "сформулировать функциональные требования к приложению;",
        "спроектировать модель данных для учета техники и тарифов;",
        "реализовать консольное меню и CRUD-операции;",
        "реализовать поиск, сортировку и расчет агрегированных показателей;",
        "организовать загрузку и сохранение данных в CSV-файлах;",
        "подготовить и выполнить тестовые сценарии."
    ]:
        add_numbered(doc, task)

    add_heading(doc, "ГЛАВА 1. АНАЛИЗ ПРЕДМЕТНОЙ ОБЛАСТИ", 1)
    add_heading(doc, "1.1. Описание предметной области", 2)
    add_paragraph(doc, "Предметной областью является деятельность службы эвакуации транспортных средств. Такая служба использует разные типы спецтехники: легкие эвакуаторы, эвакуаторы-платформы, эвакуаторы-манипуляторы и тяжелые эвакуаторы. Каждая единица техники имеет государственный номер, модель, грузоподъемность, статус и базу размещения.")
    add_paragraph(doc, "Дополнительно служба хранит тарифы, по которым рассчитывается стоимость эвакуации. Тариф связан с типом техники и включает базовую стоимость, стоимость одного километра перевозки, стоимость погрузки и признак активности. Это позволяет учитывать разные условия оказания услуги для легковых автомобилей, кроссоверов, автомобилей с заблокированными колесами и грузового транспорта.")
    add_paragraph(doc, "Основными сущностями предметной области являются:")
    for item in [
        "эвакуационная техника - единица спецтехники, используемая для выполнения заказов;",
        "тариф - набор ценовых параметров для расчета стоимости эвакуации по типу техники."
    ]:
        add_bullet(doc, item)
    add_heading(doc, "1.2. Требования к системе", 2)
    add_paragraph(doc, "На основе анализа предметной области сформулированы следующие функциональные требования:")
    requirements = [
        "приложение должно загружать сведения о технике и тарифах из CSV-файлов;",
        "пользователь должен иметь возможность просматривать полный список техники и тарифов;",
        "пользователь должен иметь возможность добавлять, редактировать и удалять записи;",
        "система должна поддерживать поиск техники по госномеру, типу и статусу;",
        "система должна поддерживать поиск тарифов по типу техники и активности;",
        "приложение должно выполнять сортировку техники по модели и грузоподъемности;",
        "приложение должно выполнять сортировку тарифов по базовой стоимости и цене за километр;",
        "система должна рассчитывать стоимость эвакуации по выбранному активному тарифу и расстоянию;",
        "система должна выводить статистику по количеству техники, доступности, грузоподъемности и тарифам;",
        "все изменения должны сохраняться в CSV-файлы;",
        "ошибочный ввод пользователя не должен приводить к аварийному завершению работы."
    ]
    for requirement in requirements:
        add_numbered(doc, requirement)
    add_paragraph(doc, "Нефункциональные требования: реализация на языке Kotlin, консольный интерфейс, хранение данных в текстовых CSV-файлах, использование data class и enum class, применение изменяемых коллекций MutableList.")
    add_heading(doc, "1.3. Входные/выходные данные и ограничения", 2)
    add_paragraph(doc, "Входными данными являются команды меню, данные новых и редактируемых записей, идентификаторы для поиска, редактирования и удаления, поисковые запросы, критерии сортировки, расстояние для расчета стоимости, а также CSV-файлы data/vehicles.csv и data/tariffs.csv.")
    add_paragraph(doc, "Выходными данными являются таблицы техники и тарифов, результаты поиска и сортировки, сообщения об успешном выполнении операций, сообщения об ошибках, рассчитанная стоимость эвакуации, статистические показатели и обновленные CSV-файлы.")
    add_paragraph(doc, "Основные ограничения системы:")
    for limitation in [
        "приложение является консольным и не использует графический интерфейс;",
        "идентификаторы записей генерируются автоматически как max(id) + 1;",
        "данные хранятся локально в CSV-файлах;",
        "расчет стоимости выполняется по формуле: базовая стоимость + цена за километр * расстояние + стоимость погрузки;",
        "при отсутствии файла приложение создает пустой список и продолжает работу."
    ]:
        add_bullet(doc, limitation)

    add_paragraph(doc, "В предметной области можно выделить несколько типовых пользовательских ситуаций. Диспетчер службы должен быстро определить, какая техника свободна, подходит ли она по типу и грузоподъемности, а также какой тариф применим к конкретной заявке. Администратор или ответственный сотрудник должен поддерживать справочник техники и тарифов в актуальном состоянии: добавлять новые автомобили, выводить технику на обслуживание, менять базу размещения, корректировать тарифы.")
    add_paragraph(doc, "Для выбранной темы важно, что учет техники и тарифов связан не только с хранением списка записей, но и с принятием операционных решений. Например, при поступлении заявки на эвакуацию автомобиля диспетчер должен знать, какие эвакуаторы доступны, какой тип техники требуется, сколько будет стоить перевозка на заданное расстояние и какие тарифы сейчас активны. Поэтому в приложении предусмотрены не только CRUD-операции, но и поиск, сортировка, расчет стоимости и статистика.")
    add_paragraph(doc, "Основные роли пользователя в рамках учебного приложения представлены в таблице 1.")
    roles_table = doc.add_table(rows=1, cols=3)
    roles_table.rows[0].cells[0].text = "Роль"
    roles_table.rows[0].cells[1].text = "Задачи"
    roles_table.rows[0].cells[2].text = "Используемые функции"
    for role, tasks, functions in [
        ("Диспетчер", "Подбор подходящей техники и расчет стоимости услуги.", "Поиск техники, просмотр тарифов, расчет стоимости, статистика."),
        ("Администратор справочников", "Поддержание актуального перечня техники и тарифов.", "Добавление, редактирование, удаление, сохранение данных."),
        ("Руководитель смены", "Контроль состояния парка техники и тарифной политики.", "Просмотр списков, сортировка, агрегированная статистика.")
    ]:
        cells = roles_table.add_row().cells
        cells[0].text = role
        cells[1].text = tasks
        cells[2].text = functions
    apply_table_style(roles_table, [4.0, 7.0, 7.0])

    add_paragraph(doc, "Словарь данных приложения приведен в таблице 2. Он фиксирует назначение каждого поля и помогает связать модель предметной области с программной реализацией.")
    dictionary_table = doc.add_table(rows=1, cols=4)
    dictionary_table.rows[0].cells[0].text = "Поле"
    dictionary_table.rows[0].cells[1].text = "Тип"
    dictionary_table.rows[0].cells[2].text = "Сущность"
    dictionary_table.rows[0].cells[3].text = "Описание"
    for field, type_name, entity, description in [
        ("id", "Int", "EvacuationVehicle, Tariff", "Уникальный идентификатор записи, формируется автоматически."),
        ("plateNumber", "String", "EvacuationVehicle", "Государственный номер эвакуационной техники."),
        ("model", "String", "EvacuationVehicle", "Марка или модель спецтехники."),
        ("type", "VehicleType", "EvacuationVehicle", "Тип техники: легкий эвакуатор, платформа, манипулятор или тяжелый эвакуатор."),
        ("capacityTons", "Double", "EvacuationVehicle", "Грузоподъемность техники в тоннах."),
        ("status", "VehicleStatus", "EvacuationVehicle", "Текущий статус: свободна, занята или на обслуживании."),
        ("baseLocation", "String", "EvacuationVehicle", "База, на которой размещена техника."),
        ("name", "String", "Tariff", "Название тарифного плана."),
        ("vehicleType", "VehicleType", "Tariff", "Тип техники, к которому относится тариф."),
        ("basePrice", "Double", "Tariff", "Фиксированная базовая стоимость услуги."),
        ("pricePerKm", "Double", "Tariff", "Стоимость одного километра перевозки."),
        ("loadingPrice", "Double", "Tariff", "Стоимость погрузки транспортного средства."),
        ("active", "Boolean", "Tariff", "Признак доступности тарифа для расчета.")
    ]:
        cells = dictionary_table.add_row().cells
        cells[0].text = field
        cells[1].text = type_name
        cells[2].text = entity
        cells[3].text = description
    apply_table_style(dictionary_table, [3.0, 3.0, 4.0, 8.0])

    add_heading(doc, "ГЛАВА 2. РАЗРАБОТКА КОНСОЛЬНОГО ПРИЛОЖЕНИЯ", 1)
    add_heading(doc, "2.1. Модель данных", 2)
    add_paragraph(doc, "Модель данных приложения включает перечисления VehicleType и VehicleStatus, а также классы EvacuationVehicle и Tariff. Для хранения данных во время работы программы используются коллекции MutableList.")
    model_table = doc.add_table(rows=1, cols=3)
    model_table.rows[0].cells[0].text = "Сущность"
    model_table.rows[0].cells[1].text = "Поля"
    model_table.rows[0].cells[2].text = "Назначение"
    rows = [
        ("EvacuationVehicle", "id, plateNumber, model, type, capacityTons, status, baseLocation", "Хранение сведений о единице эвакуационной техники."),
        ("Tariff", "id, name, vehicleType, basePrice, pricePerKm, loadingPrice, active", "Хранение тарифных параметров и расчет стоимости эвакуации."),
        ("VehicleType", "LIGHT_TOW_TRUCK, PLATFORM, MANIPULATOR, HEAVY_DUTY", "Классификация техники по типу."),
        ("VehicleStatus", "AVAILABLE, BUSY, MAINTENANCE", "Описание текущего состояния техники.")
    ]
    for entity, fields, purpose in rows:
        cells = model_table.add_row().cells
        cells[0].text = entity
        cells[1].text = fields
        cells[2].text = purpose
    apply_table_style(model_table, [4.0, 7.5, 6.5])
    add_paragraph(doc, "Пример data class для техники:", first_line=False)
    add_code_block(doc, "data class EvacuationVehicle(\n    val id: Int,\n    var plateNumber: String,\n    var model: String,\n    var type: VehicleType,\n    var capacityTons: Double,\n    var status: VehicleStatus,\n    var baseLocation: String\n)", size=9)
    add_paragraph(doc, "Использование data class упрощает хранение структурированных данных, так как Kotlin автоматически формирует методы toString, equals, hashCode и copy. В данной работе идентификатор объявлен как val, потому что он не должен изменяться после создания записи. Остальные свойства объявлены как var, поскольку пользователь может редактировать госномер, модель, статус, базу размещения и тарифные параметры.")
    add_paragraph(doc, "Перечисления enum class применяются для полей, значения которых должны быть ограничены заранее заданным набором. Это уменьшает вероятность ошибок, так как пользователь выбирает тип техники и статус из меню, а не вводит произвольную строку. Кроме того, enum class удобно сохранять в CSV-файл по системному имени и отображать пользователю по русскоязычному названию.")
    add_paragraph(doc, "Связь между техникой и тарифом реализована через поле VehicleType. Такой подход не требует отдельной базы данных или сложных связей между таблицами, но позволяет корректно выбирать тариф для определенного типа эвакуатора. Например, тариф для тяжелого эвакуатора не будет ошибочно применен к легкому эвакуатору, если пользователь фильтрует тарифы по типу техники.")
    add_paragraph(doc, "Пример класса тарифа с методом расчета стоимости:", first_line=False)
    add_code_block(doc, "data class Tariff(\n    val id: Int,\n    var name: String,\n    var vehicleType: VehicleType,\n    var basePrice: Double,\n    var pricePerKm: Double,\n    var loadingPrice: Double,\n    var active: Boolean\n) {\n    fun calculate(distanceKm: Double): Double = basePrice + pricePerKm * distanceKm + loadingPrice\n}", size=9)
    add_heading(doc, "2.2. Разработка консольного приложения", 2)
    add_paragraph(doc, "Приложение построено по простой модульной схеме. Такой подход достаточен для консольной курсовой работы и одновременно демонстрирует разделение ответственности между частями программы. Репозитории отвечают за хранение и файловые операции, объект Input отвечает за безопасный ввод, а класс EvacuationApp реализует пользовательские сценарии и меню.")
    architecture_table = doc.add_table(rows=1, cols=3)
    architecture_table.rows[0].cells[0].text = "Компонент"
    architecture_table.rows[0].cells[1].text = "Ответственность"
    architecture_table.rows[0].cells[2].text = "Основные методы"
    for component, responsibility, methods in [
        ("Csv", "Разбор и формирование CSV-строк.", "parseLine, line"),
        ("VehicleRepository", "Загрузка, сохранение и хранение списка техники.", "load, save, nextId"),
        ("TariffRepository", "Загрузка, сохранение и хранение списка тарифов.", "load, save, nextId"),
        ("Input", "Проверенный ввод строк, чисел, логических значений и enum.", "text, int, double, bool, vehicleType, status"),
        ("EvacuationApp", "Главное меню, пользовательские операции и бизнес-логика.", "run, vehicleMenu, tariffMenu, calculateCost, showStatistics")
    ]:
        cells = architecture_table.add_row().cells
        cells[0].text = component
        cells[1].text = responsibility
        cells[2].text = methods
    apply_table_style(architecture_table, [4.0, 8.0, 6.0])
    add_heading(doc, "2.2.1. Пользовательский интерфейс", 3)
    add_paragraph(doc, "Пользовательский интерфейс реализован как циклическое меню. Главное меню содержит разделы учета техники, учета тарифов, расчета стоимости, статистики, сохранения данных и выхода. Внутри разделов техники и тарифов реализованы подменю для CRUD-операций, поиска и сортировки.")
    menu_table = doc.add_table(rows=1, cols=2)
    menu_table.rows[0].cells[0].text = "Пункт меню"
    menu_table.rows[0].cells[1].text = "Назначение"
    for name, purpose in [
        ("Учет эвакуационной техники", "Просмотр, добавление, редактирование, удаление, поиск и сортировка техники."),
        ("Учет тарифов", "Просмотр, добавление, редактирование, удаление, поиск и сортировка тарифов."),
        ("Расчет стоимости эвакуации", "Выбор активного тарифа и расчет суммы по расстоянию."),
        ("Статистика", "Вывод агрегированных показателей по технике и тарифам."),
        ("Сохранить данные", "Запись текущего состояния коллекций в CSV-файлы.")
    ]:
        cells = menu_table.add_row().cells
        cells[0].text = name
        cells[1].text = purpose
    apply_table_style(menu_table, [5.5, 12.5])
    add_heading(doc, "2.2.2. Работа с CSV-файлами", 3)
    add_paragraph(doc, "Для хранения данных выбран формат CSV. Он подходит для учебного консольного приложения, легко читается в текстовом редакторе и не требует подключения внешних библиотек. В приложении реализованы функции разбора строки CSV с учетом кавычек и экранирования, а также формирование строк при сохранении.")
    add_paragraph(doc, "Файл data/vehicles.csv содержит поля id, plateNumber, model, type, capacityTons, status, baseLocation. Файл data/tariffs.csv содержит поля id, name, vehicleType, basePrice, pricePerKm, loadingPrice, active.")
    add_paragraph(doc, "При загрузке файла первая строка рассматривается как заголовок и пропускается. Каждая следующая строка разбирается на поля, после чего выполняется преобразование типов: id преобразуется в Int, грузоподъемность и цены - в Double, активность тарифа - в Boolean, тип техники и статус - в соответствующие enum class. Если отдельная строка повреждена, приложение выводит сообщение и продолжает обработку остальных строк.")
    add_paragraph(doc, "Формат файла техники:", first_line=False)
    add_code_block(doc, "id,plateNumber,model,type,capacityTons,status,baseLocation\n1,А123ВС77,ГАЗ Валдай Next,LIGHT_TOW_TRUCK,3.5,AVAILABLE,Северная база", size=9)
    add_paragraph(doc, "Формат файла тарифов:", first_line=False)
    add_code_block(doc, "id,name,vehicleType,basePrice,pricePerKm,loadingPrice,active\n1,Легковой автомобиль,LIGHT_TOW_TRUCK,2500.0,80.0,700.0,true", size=9)
    add_paragraph(doc, "При сохранении данных репозиторий заново формирует файл: сначала записывает строку заголовка, затем преобразует каждую запись коллекции в CSV-строку. Такой вариант проще и надежнее для небольшого справочника, чем построчное редактирование файла.")
    add_heading(doc, "2.2.3. Реализация функционала приложения", 3)
    add_paragraph(doc, "Работа с техникой и тарифами разделена на репозитории VehicleRepository и TariffRepository. Каждый репозиторий отвечает за загрузку, сохранение и генерацию нового идентификатора. Класс EvacuationApp содержит логику меню и вызывает операции над коллекциями.")
    add_paragraph(doc, "Ввод пользователя централизован в объекте Input. Для чисел, логических значений, типа техники и статуса реализованы циклы повторного ввода, поэтому некорректные значения не приводят к аварийному завершению программы.")
    add_paragraph(doc, "Расчет стоимости эвакуации реализован методом calculate класса Tariff. Формула расчета:")
    add_code_block(doc, "basePrice + pricePerKm * distanceKm + loadingPrice", size=10)
    add_paragraph(doc, "Алгоритм добавления новой единицы техники включает следующие шаги:")
    for step in [
        "получить новый идентификатор через nextId;",
        "последовательно запросить госномер, модель, тип, грузоподъемность, статус и базу размещения;",
        "проверить числовой ввод грузоподъемности;",
        "создать объект EvacuationVehicle;",
        "добавить объект в коллекцию MutableList;",
        "вывести сообщение об успешном добавлении."
    ]:
        add_numbered(doc, step)
    add_paragraph(doc, "Алгоритм редактирования отличается тем, что сначала выполняется поиск записи по id. Если запись отсутствует, пользователь получает сообщение об ошибке. Если запись найдена, приложение позволяет оставить старое значение нажатием Enter или ввести новое значение для выбранного поля.")
    add_paragraph(doc, "Поиск и сортировка реализованы средствами стандартной библиотеки Kotlin. Для поиска используется filter, для сортировки - sortedBy и sortedByDescending. Такой подход делает код компактным и читаемым, а также соответствует требованиям к применению коллекций.")
    add_paragraph(doc, "Пример реализации статистики:", first_line=False)
    add_code_block(doc, "println(\"Всего единиц техники: ${vehicles.items.size}\")\nprintln(\"Свободной техники: ${vehicles.items.count { it.status == VehicleStatus.AVAILABLE }}\")\nval averageCapacity = vehicles.items.map { it.capacityTons }.averageOrZero()", size=9)
    add_paragraph(doc, "Для пустых коллекций предусмотрена функция averageOrZero. Она возвращает 0.0, если список пустой, и предотвращает вывод значения NaN при вычислении среднего значения. Это важно для сценария первого запуска без файлов данных.")

    add_heading(doc, "ГЛАВА 3. ТЕСТИРОВАНИЕ ПРИЛОЖЕНИЯ", 1)
    add_heading(doc, "3.1. Тестовые сценарии", 2)
    add_paragraph(doc, "Для проверки корректности работы приложения подготовлены сценарии, охватывающие загрузку данных, CRUD-операции, поиск, сортировку, расчет стоимости, статистику, сохранение и обработку ошибок.")
    add_detailed_scenarios(doc, TEST_SCENARIOS)
    add_paragraph(doc, "Ниже приведена сводная таблица тестовых сценариев. Название каждого сценария вынесено в отдельную объединенную строку, а действия и результаты представлены кратко.", first_line=False)
    add_scenario_table(doc, TEST_SCENARIOS)
    add_heading(doc, "3.2. Результаты тестирования", 2)
    add_paragraph(doc, "Приложение было собрано локальным компилятором Kotlin 2.1.21. Для первичной проверки выполнен запуск JAR-файла, просмотр списка техники и вывод статистики. Синтаксических ошибок при сборке не обнаружено.")
    results_table = doc.add_table(rows=1, cols=3)
    results_table.rows[0].cells[0].text = "Проверка"
    results_table.rows[0].cells[1].text = "Результат"
    results_table.rows[0].cells[2].text = "Статус"
    for check, result, status in [
        ("Сборка проекта", "JAR-файл out/evacuation-tech-system.jar создан успешно.", "Пройдено"),
        ("Загрузка CSV", "Данные о 4 единицах техники и 4 тарифах загружены.", "Пройдено"),
        ("Просмотр техники", "Список техники отображается в табличном виде.", "Пройдено"),
        ("Статистика", "Показаны количество техники, свободные единицы, средняя грузоподъемность и данные тарифов.", "Пройдено"),
        ("Выход с сохранением", "Данные записаны в CSV-файлы без аварийного завершения.", "Пройдено")
    ]:
        cells = results_table.add_row().cells
        cells[0].text = check
        cells[1].text = result
        cells[2].text = status
    apply_table_style(results_table, [4.5, 10.0, 3.5])

    add_paragraph(doc, "Фрагменты консольного вывода, полученные при контрольном запуске приложения, приведены ниже. Они демонстрируют загрузку данных, работу меню и вывод статистики.")
    add_code_block(doc, """Система учета эвакуационной техники запущена.

Главное меню
1. Учет эвакуационной техники
2. Учет тарифов
3. Расчет стоимости эвакуации
4. Статистика
5. Сохранить данные
0. Выход

Техника
1. Показать всю технику
2. Добавить технику
3. Редактировать технику
4. Удалить технику
5. Поиск техники
6. Сортировка техники
0. Назад""", size=9)
    add_paragraph(doc, "При выборе пункта просмотра техники приложение выводит таблицу записей. В контрольных данных содержатся четыре единицы техники: легкий эвакуатор, эвакуатор-платформа, эвакуатор-манипулятор и тяжелый эвакуатор. Это позволяет проверить отображение разных типов и статусов.")
    add_code_block(doc, """ID   Госномер   Модель               Тип                    Тонн     Статус
1    А123ВС77   ГАЗ Валдай Next      Легкий эвакуатор       3,5      Свободна
2    В456ОР77   Hyundai HD78         Эвакуатор-платформа    4,5      Занята
3    М777КТ77   КамАЗ 4308           Эвакуатор-манипулятор  6,0      Свободна
4    Т900РА77   MAN TGM              Тяжелый эвакуатор      12,0     На обслуживании""", size=9)
    add_paragraph(doc, "Вывод статистики подтверждает корректность агрегированных расчетов: подсчитывается общее количество техники, количество свободных единиц, количество техники на обслуживании, средняя и максимальная грузоподъемность, общее количество тарифов и средняя цена за километр.")
    add_code_block(doc, """Статистика
Всего единиц техники: 4
Свободной техники: 2
Техники на обслуживании: 1
Средняя грузоподъемность: 6.50 т
Максимальная грузоподъемность: 12.0 т
Всего тарифов: 4
Активных тарифов: 3
Средняя цена за км: 140.00 руб.""", size=9)

    add_heading(doc, "ЗАКЛЮЧЕНИЕ", 1)
    add_paragraph(doc, "В ходе курсовой работы разработано консольное приложение «Система учета эвакуационной техники» на языке Kotlin. Приложение позволяет вести учет спецтехники и тарифов, выполнять основные операции добавления, просмотра, редактирования и удаления записей, искать и сортировать данные, рассчитывать стоимость эвакуации и выводить статистические показатели.")
    add_paragraph(doc, "Данные приложения сохраняются в CSV-файлах, что обеспечивает их повторную загрузку при следующем запуске. Обработка пользовательского ввода снижает риск аварийного завершения программы при ошибках. Подготовленные тестовые сценарии подтверждают соответствие реализованного функционала поставленным требованиям.")

    add_heading(doc, "СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ", 1)
    literature = [
        "Kotlin Documentation. URL: https://kotlinlang.org/docs/home.html (дата обращения: 29.05.2026).",
        "Kotlin Standard Library. URL: https://kotlinlang.org/api/core/kotlin-stdlib/ (дата обращения: 29.05.2026).",
        "Oracle. Java Platform Documentation. URL: https://docs.oracle.com/en/java/ (дата обращения: 29.05.2026).",
        "ГОСТ Р 7.0.100-2018. Библиографическая запись. Библиографическое описание. Общие требования и правила составления.",
        "Методические указания по курсовому проектированию по дисциплине «Программирование на языке Котлин»."
    ]
    for item in literature:
        add_numbered(doc, item)

    add_heading(doc, "ПРИЛОЖЕНИЯ", 1)
    add_heading(doc, "Приложение А. Фрагмент результатов работы приложения", 2)
    add_code_block(doc, """Система учета эвакуационной техники запущена.
Главное меню
1. Учет эвакуационной техники
2. Учет тарифов
3. Расчет стоимости эвакуации
4. Статистика
5. Сохранить данные
0. Выход

Статистика
Всего единиц техники: 4
Свободной техники: 2
Техники на обслуживании: 1
Средняя грузоподъемность: 6.50 т
Максимальная грузоподъемность: 12.0 т
Всего тарифов: 4
Активных тарифов: 3
Средняя цена за км: 140.00 руб.""", size=9)
    add_heading(doc, "Приложение Б. Полный листинг программы", 2)
    source = (BASE / "src/main/kotlin/Main.kt").read_text(encoding="utf-8")
    add_code_block(doc, source, size=7)

    out = DOCS / "Отчет_Система учета эвакуационной техники_исправленные сценарии.docx"
    doc.save(out)
    return out


if __name__ == "__main__":
    test_doc = create_test_doc()
    report_doc = create_report_doc()
    print(test_doc)
    print(report_doc)
