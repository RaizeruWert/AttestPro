
from io import BytesIO

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT


YEARS = [
    "2021-2022",
    "2022-2023",
    "2023-2024",
    "2024-2025",
    "2025-2026",
]

LEVELS = [
    ("republican", "Республиканский"),
    ("municipal", "Муниципальный"),
    ("institutional", "Институциональный"),
]

KIND_NAMES = {
    "ege": "ЕГЭ",
    "gia": "ГИА",
    "dpr": "ДПР",
    "internal_control": "Внутренний административный контроль",
    "olympiad": "Олимпиады",
    "iou": "ИОУ",
    "contest": "Конкурсы",
    "organized_event": "Организация мероприятий по профилю",
    "professional_event": "Участие в профессиональных мероприятиях",
    "association": "Профессиональные объединения",
    "professional_contest": "Профессиональные конкурсы",
    "mentoring": "Наставническая деятельность",
    "publication": "Публикации",
    "methodical_theme": "Методическая тема",
    "other": "Другая информация",
}


def value(obj, field):
    result = getattr(obj, field, "")
    if result is None:
        return ""
    return str(result).strip()


def records_for(case):
    return list(
        case.performance_records.all().order_by(
            "academic_year",
            "created_at",
            "id"
        )
    )


def display_kind(record):
    return KIND_NAMES.get(
        record.kind,
        value(record, "kind")
    )


def level_name(record):
    try:
        return record.get_level_display()
    except Exception:
        return value(record, "level")


def prepare_document(document, landscape=False):
    section = document.sections[0]

    if landscape:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Cm(29.7)
        section.page_height = Cm(21)

    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)

    styles = document.styles

    styles["Normal"].font.name = "Times New Roman"
    styles["Normal"].font.size = Pt(9)

    for style_name in ("Title", "Heading 1", "Heading 2"):
        styles[style_name].font.name = "Times New Roman"

    return document


def add_title(document, title, subtitle=None):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = paragraph.add_run(title)
    run.bold = True
    run.font.name = "Times New Roman"
    run.font.size = Pt(14)

    if subtitle:
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        run = paragraph.add_run(subtitle)
        run.font.name = "Times New Roman"
        run.font.size = Pt(10)


def set_cell(cell, text):
    cell.text = str(text or "")
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for paragraph in cell.paragraphs:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

        for run in paragraph.runs:
            run.font.name = "Times New Roman"
            run.font.size = Pt(7)


def append_cell(cell, text):
    text = str(text or "").strip()

    if not text:
        return

    existing = cell.text.strip()

    if existing:
        set_cell(cell, existing + "\n" + text)
    else:
        set_cell(cell, text)


def make_table(document, rows, columns, headers=None):
    table = document.add_table(
        rows=rows,
        cols=columns
    )

    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    if headers:
        for index, header in enumerate(headers):
            set_cell(
                table.rows[0].cells[index],
                header
            )

    return table


def save_document(document):
    buffer = BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def teacher_information(case):
    return (
        f"Ф.И.О.: {case.teacher_name}\n"
        f"Должность: {case.position}\n"
        f"Место работы: {case.school}\n"
        f"Предмет: {case.subjects}\n"
        f"Квалификационная категория: "
        f"{case.get_category_display()}\n"
        f"Педагогический стаж: "
        f"{case.experience_years} лет"
    )


def format_monitoring(record):
    result = []

    if value(record, "success_rate"):
        result.append(
            f"Успеваемость: {value(record, 'success_rate')}%"
        )

    if value(record, "quality_rate"):
        result.append(
            f"Качество: {value(record, 'quality_rate')}%"
        )

    if value(record, "participants_count"):
        result.append(
            f"Количество обучающихся: "
            f"{value(record, 'participants_count')}"
        )

    if value(record, "winners_count"):
        result.append(
            f"Победители и призёры: "
            f"{value(record, 'winners_count')}"
        )

    if value(record, "result"):
        result.append(value(record, "result"))

    if value(record, "notes"):
        result.append(value(record, "notes"))

    return "; ".join(result)


def format_event(record):
    parts = [
        value(record, "title"),
        level_name(record),
        value(record, "event_date"),
        value(record, "venue"),
        value(record, "result"),
        value(record, "notes"),
    ]

    return "; ".join(
        part for part in parts if part
    )


def fill_simple_year_table(table, records, kinds):
    """
    Таблица: показатель + пять учебных лет.
    Для каждого вида показателя предусмотрена отдельная строка.
    """

    row_by_kind = {
        kind: index + 1
        for index, kind in enumerate(kinds)
    }

    for kind, row_index in row_by_kind.items():
        set_cell(
            table.rows[row_index].cells[0],
            KIND_NAMES.get(kind, kind)
        )

    for record in records:
        if record.kind not in row_by_kind:
            continue

        if record.academic_year not in YEARS:
            continue

        row_index = row_by_kind[record.kind]
        year_index = YEARS.index(record.academic_year)

        cell = table.rows[row_index].cells[year_index + 1]

        append_cell(
            cell,
            format_monitoring(record)
        )


def fill_internal_control_table(table, records):
    """
    Внутренний контроль имеет один тип записи,
    поэтому строки различаются по названию показателя.
    """

    titles = []

    for record in records:
        if record.kind != "internal_control":
            continue

        title = value(record, "title") or "Внутренний контроль"

        if title not in titles:
            titles.append(title)

    # В исходной структуре предусмотрено три строки показателей.
    titles = titles[:3]

    for index, title in enumerate(titles, 1):
        set_cell(
            table.rows[index].cells[0],
            title
        )

    for record in records:
        if record.kind != "internal_control":
            continue

        if record.academic_year not in YEARS:
            continue

        title = value(record, "title") or "Внутренний контроль"

        if title not in titles:
            continue

        row_index = titles.index(title) + 1
        year_index = YEARS.index(record.academic_year)

        append_cell(
            table.rows[row_index].cells[year_index + 1],
            format_monitoring(record)
        )


def fill_achievement_table(table, records):
    """
    Таблица достижений:
    пять лет, для каждого года два столбца:
    участники и победители/призёры.
    """

    row_mapping = {
        "olympiad": 2,
        "contest": 3,
        "iou": 4,
        "other": 6,
    }

    # Объединяем ячейки годов в верхней строке.
    for year_index, year in enumerate(YEARS):
        first_col = 2 + year_index * 2
        second_col = first_col + 1

        merged = table.rows[0].cells[first_col].merge(
            table.rows[0].cells[second_col]
        )

        set_cell(merged, year)

        set_cell(
            table.rows[1].cells[first_col],
            "Участники"
        )

        set_cell(
            table.rows[1].cells[second_col],
            "Победители и призёры"
        )

    table.rows[0].cells[0].merge(
        table.rows[1].cells[0]
    )

    table.rows[0].cells[1].merge(
        table.rows[1].cells[1]
    )

    set_cell(
        table.rows[0].cells[0],
        "Направление"
    )

    set_cell(
        table.rows[0].cells[1],
        "Уровень"
    )

    row_names = {
        2: "Олимпиады",
        3: "Конкурсы",
        4: "ИОУ",
        5: "Другие достижения",
        6: "Другая информация",
    }

    for row_index, name in row_names.items():
        set_cell(
            table.rows[row_index].cells[0],
            name
        )

    for record in records:
        if record.kind not in row_mapping:
            continue

        if record.academic_year not in YEARS:
            continue

        row_index = row_mapping[record.kind]
        year_index = YEARS.index(record.academic_year)

        row = table.rows[row_index]

        set_cell(
            row.cells[1],
            level_name(record)
        )

        participant_col = 2 + year_index * 2
        winner_col = participant_col + 1

        participants = value(
            record,
            "participants_count"
        )

        winners = value(
            record,
            "winners_count"
        )

        append_cell(
            row.cells[participant_col],
            participants
        )

        append_cell(
            row.cells[winner_col],
            winners
        )

        if record.kind == "other":
            append_cell(
                row.cells[0],
                value(record, "title")
            )


def fill_record_table(
    table,
    records,
    kind,
    columns
):
    selected = [
        record for record in records
        if record.kind == kind
    ]

    for index, record in enumerate(selected[:len(table.rows) - 1], 1):
        row = table.rows[index]

        for column_index, field in enumerate(columns):
            if field == "level":
                text = level_name(record)

            elif field == "event":
                text = format_event(record)

            elif field == "date_venue":
                text = "; ".join(
                    part for part in [
                        value(record, "event_date"),
                        value(record, "venue"),
                    ] if part
                )

            elif field == "participants":
                text = value(record, "participants_count")

            elif field == "meetings":
                text = value(record, "meetings_count")

            elif field == "people":
                text = value(record, "people_count")

            else:
                text = value(record, field)

            set_cell(
                row.cells[column_index],
                text
            )


def fill_expert_document(case):
    doc = prepare_document(Document())
    records = records_for(case)

    add_title(
        doc,
        "ЭКСПЕРТНОЕ ЗАКЛЮЧЕНИЕ",
        "о результатах деятельности педагогического работника"
    )

    doc.add_paragraph(
        teacher_information(case)
    )

    doc.add_paragraph(
        "Материалы представлены для предварительного рассмотрения "
        "результатов профессиональной деятельности педагогического "
        "работника."
    )

    doc.add_heading(
        "I. Оценка результативности педагогической деятельности",
        level=1
    )

    doc.add_heading(
        "1. Внешний мониторинг результатов обучения",
        level=2
    )

    table = make_table(
        doc,
        4,
        6,
        ["Показатель"] + YEARS
    )

    fill_simple_year_table(
        table,
        records,
        ["ege", "gia", "dpr"]
    )

    doc.add_heading(
        "2. Внутренний административный контроль",
        level=2
    )

    table = make_table(
        doc,
        4,
        6,
        ["Показатель"] + YEARS
    )

    fill_internal_control_table(
        table,
        records
    )

    doc.add_heading(
        "3. Достижения обучающихся",
        level=2
    )

    table = make_table(
        doc,
        7,
        12
    )

    fill_achievement_table(
        table,
        records
    )

    doc.add_heading(
        "II. Методическая и профессиональная деятельность",
        level=1
    )

    doc.add_heading(
        "4. Методическая тема",
        level=2
    )

    table = make_table(
        doc,
        3,
        3,
        ["Учебный год", "Тема", "Результат"]
    )

    methodical_records = [
        record for record in records
        if record.kind == "methodical_theme"
    ]

    for index, record in enumerate(methodical_records[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            value(record, "academic_year")
        )

        set_cell(
            table.rows[index].cells[1],
            value(record, "title")
        )

        set_cell(
            table.rows[index].cells[2],
            value(record, "result") or value(record, "notes")
        )

    doc.add_heading(
        "5. Организация мероприятий по профилю",
        level=2
    )

    table = make_table(
        doc,
        3,
        4,
        [
            "Мероприятие и уровень",
            "Место и дата",
            "Цели и задачи",
            "Количество участников",
        ]
    )

    organized = [
        record for record in records
        if record.kind == "organized_event"
    ]

    for index, record in enumerate(organized[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            f"{value(record, 'title')}; {level_name(record)}"
        )

        set_cell(
            table.rows[index].cells[1],
            f"{value(record, 'venue')}; "
            f"{value(record, 'event_date')}"
        )

        set_cell(
            table.rows[index].cells[2],
            value(record, "objectives")
        )

        set_cell(
            table.rows[index].cells[3],
            value(record, "participants_count")
        )

    doc.add_heading(
        "6. Участие в профессиональных мероприятиях",
        level=2
    )

    table = make_table(
        doc,
        3,
        3,
        [
            "Мероприятие и уровень",
            "Место и дата",
            "Форма участия и результат",
        ]
    )

    professional_events = [
        record for record in records
        if record.kind == "professional_event"
    ]

    for index, record in enumerate(professional_events[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            f"{value(record, 'title')}; {level_name(record)}"
        )

        set_cell(
            table.rows[index].cells[1],
            f"{value(record, 'venue')}; "
            f"{value(record, 'event_date')}"
        )

        set_cell(
            table.rows[index].cells[2],
            f"{value(record, 'participation_format')}; "
            f"{value(record, 'result')}"
        )

    doc.add_heading(
        "7. Участие в профессиональных объединениях",
        level=2
    )

    table = make_table(
        doc,
        3,
        3,
        [
            "Учебный год",
            "Уровень и направление",
            "Результат",
        ]
    )

    associations = [
        record for record in records
        if record.kind == "association"
    ]

    for index, record in enumerate(associations[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            value(record, "academic_year")
        )

        set_cell(
            table.rows[index].cells[1],
            f"{level_name(record)}; "
            f"{value(record, 'title')}"
        )

        set_cell(
            table.rows[index].cells[2],
            f"Заседаний: {value(record, 'meetings_count')}; "
            f"{value(record, 'result')}"
        )

    doc.add_heading(
        "8. Профессиональные конкурсы",
        level=2
    )

    table = make_table(
        doc,
        3,
        3,
        [
            "Название и уровень",
            "Дата и место",
            "Результат",
        ]
    )

    contests = [
        record for record in records
        if record.kind == "professional_contest"
    ]

    for index, record in enumerate(contests[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            f"{value(record, 'title')}; {level_name(record)}"
        )

        set_cell(
            table.rows[index].cells[1],
            f"{value(record, 'event_date')}; "
            f"{value(record, 'venue')}"
        )

        set_cell(
            table.rows[index].cells[2],
            value(record, "result")
        )

    doc.add_heading(
        "9. Публикации и методические материалы",
        level=2
    )

    table = make_table(
        doc,
        7,
        6,
        [
            "№",
            "Название",
            "Вид",
            "Библиографические данные",
            "Объём",
            "Соавторы",
        ]
    )

    publications = [
        record for record in records
        if record.kind == "publication"
    ]

    for index, record in enumerate(publications[:6], 1):
        row = table.rows[index]

        set_cell(row.cells[0], index)
        set_cell(row.cells[1], value(record, "title"))
        set_cell(row.cells[2], "Публикация")

        set_cell(
            row.cells[3],
            value(record, "bibliographic_data")
        )

        set_cell(
            row.cells[4],
            value(record, "volume")
        )

        set_cell(
            row.cells[5],
            value(record, "coauthors")
        )

    doc.add_heading(
        "10. Наставническая деятельность",
        level=2
    )

    mentoring = [
        record for record in records
        if record.kind == "mentoring"
    ]

    table = make_table(
        doc,
        max(2, len(mentoring) + 1),
        4,
        [
            "Учебный год",
            "Направление деятельности",
            "Количество человек",
            "Результат",
        ]
    )

    for index, record in enumerate(mentoring, 1):
        set_cell(
            table.rows[index].cells[0],
            value(record, "academic_year")
        )

        set_cell(
            table.rows[index].cells[1],
            value(record, "title")
        )

        set_cell(
            table.rows[index].cells[2],
            value(record, "people_count")
        )

        set_cell(
            table.rows[index].cells[3],
            value(record, "result")
        )

    doc.add_heading(
        "11. Иная информация",
        level=2
    )

    other_records = [
        record for record in records
        if record.kind == "other"
    ]

    if other_records:
        for record in other_records:
            doc.add_paragraph(
                f"{value(record, 'academic_year')}. "
                f"{value(record, 'title')}. "
                f"{value(record, 'result')}. "
                f"{value(record, 'notes')}"
            )
    else:
        doc.add_paragraph(
            "Дополнительная информация не внесена."
        )

    doc.add_heading(
        "III. Выводы экспертной группы",
        level=1
    )

    doc.add_paragraph(
        "\nВыводы: _________________________________________________\n\n"
        "__________________________________________________________\n\n"
        "__________________________________________________________\n\n"
        "Подписи членов экспертной группы:\n\n"
        "__________________________________________________________\n\n"
        "Дата: ____________________"
    )

    doc.add_paragraph(
        "Примечание: документ сформирован автоматически на основе "
        "введённых пользователем сведений и требует проверки."
    )

    return save_document(doc)


def short_row_for_kind(kind):
    return {
        "ege": 3,
        "gia": 4,
        "dpr": 5,
        "olympiad": 6,
        "iou": 7,
        "contest": 8,
        "organized_event": 