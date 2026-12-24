
from io import BytesIO

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.enum.table import (
    WD_TABLE_ALIGNMENT,
    WD_CELL_VERTICAL_ALIGNMENT,
)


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
            "id",
        )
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

    document.styles["Normal"].font.name = "Times New Roman"
    document.styles["Normal"].font.size = Pt(9)

    for style_name in ("Title", "Heading 1", "Heading 2"):
        document.styles[style_name].font.name = "Times New Roman"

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
        cols=columns,
    )

    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    if headers:
        for index, header in enumerate(headers):
            set_cell(table.rows[0].cells[index], header)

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
            f"Качество знаний: {value(record, 'quality_rate')}%"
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
        value(record, "participation_format"),
        value(record, "result"),
        value(record, "notes"),
    ]

    return "; ".join(part for part in parts if part)


def fill_simple_year_table(table, records, kinds):
    row_by_kind = {
        kind: index + 1
        for index, kind in enumerate(kinds)
    }

    for kind, row_index in row_by_kind.items():
        set_cell(
            table.rows[row_index].cells[0],
            KIND_NAMES.get(kind, kind),
        )

    for record in records:
        if record.kind not in row_by_kind:
            continue

        if record.academic_year not in YEARS:
            continue

        row_index = row_by_kind[record.kind]
        year_index = YEARS.index(record.academic_year)

        append_cell(
            table.rows[row_index].cells[year_index + 1],
            format_monitoring(record),
        )


def fill_internal_control_table(table, records):
    selected = [
        record for record in records
        if record.kind == "internal_control"
        and record.academic_year in YEARS
    ]

    titles = []

    for record in selected:
        title = value(record, "title") or "Внутренний контроль"

        if title not in titles:
            titles.append(title)

    # При необходимости добавляем строки для всех показателей.
    for _ in range(max(0, len(titles) + 1 - len(table.rows))):
        table.add_row()

    for index, title in enumerate(titles, 1):
        set_cell(table.rows[index].cells[0], title)

    for record in selected:
        title = value(record, "title") or "Внутренний контроль"

        row_index = titles.index(title) + 1
        year_index = YEARS.index(record.academic_year)

        text = format_monitoring(record)

        append_cell(
            table.rows[row_index].cells[year_index + 1],
            text,
        )


def fill_achievement_table(table, records):
    row_mapping = {
        "olympiad": 2,
        "contest": 3,
        "iou": 4,
        "other": 6,
    }

    for year_index, year in enumerate(YEARS):
        first_col = 2 + year_index * 2
        second_col = first_col + 1

        merged = table.rows[0].cells[first_col].merge(
            table.rows[0].cells[second_col]
        )

        set_cell(merged, year)

        set_cell(
            table.rows[1].cells[first_col],
            "Участники",
        )

        set_cell(
            table.rows[1].cells[second_col],
            "Победители и призёры",
        )

    table.rows[0].cells[0].merge(
        table.rows[1].cells[0]
    )

    table.rows[0].cells[1].merge(
        table.rows[1].cells[1]
    )

    set_cell(table.rows[0].cells[0], "Направление")
    set_cell(table.rows[0].cells[1], "Уровень")

    row_names = {
        2: "Олимпиады",
        3: "Конкурсы",
        4: "ИОУ",
        5: "Другие достижения",
        6: "Другая информация",
    }

    for row_index, name in row_names.items():
        set_cell(table.rows[row_index].cells[0], name)

    for record in records:
        if record.kind not in row_mapping:
            continue

        if record.academic_year not in YEARS:
            continue

        row_index = row_mapping[record.kind]
        year_index = YEARS.index(record.academic_year)

        row = table.rows[row_index]

        description = (
            f"{value(record, 'title')}; {level_name(record)}"
        ).strip("; ")

        if description:
            append_cell(row.cells[1], description)

        participant_col = 2 + year_index * 2
        winner_col = participant_col + 1

        participants = value(record, "participants_count")
        winners = value(record, "winners_count")

        if participants:
            text = participants

            if value(record, "title"):
                text = f"{value(record, 'title')}: {text}"

            append_cell(row.cells[participant_col], text)

        if winners:
            text = winners

            if value(record, "title"):
                text = f"{value(record, 'title')}: {text}"

            append_cell(row.cells[winner_col], text)


def add_records_table(document, title, headers, records, row_builder):
    document.add_heading(title, level=2)

    table = make_table(
        document,
        max(2, len(records) + 1),
        len(headers),
        headers,
    )

    for index, record in enumerate(records, 1):
        values = row_builder(record)

        for column_index, text in enumerate(values):
            set_cell(
                table.rows[index].cells[column_index],
                text,
            )

    return table


def fill_expert_document(case):
    doc = prepare_document(Document())
    records = records_for(case)

    add_title(
        doc,
        "ЭКСПЕРТНОЕ ЗАКЛЮЧЕНИЕ",
        "о результатах деятельности педагогического работника",
    )

    doc.add_paragraph(teacher_information(case))

    doc.add_paragraph(
        "Материалы представлены для предварительного рассмотрения "
        "результатов профессиональной деятельности педагогического "
        "работника."
    )

    doc.add_heading(
        "I. Оценка результативности педагогической деятельности",
        level=1,
    )

    doc.add_heading(
        "1. Внешний мониторинг результатов обучения",
        level=2,
    )

    table = make_table(
        doc,
        4,
        6,
        ["Показатель"] + YEARS,
    )

    fill_simple_year_table(
        table,
        records,
        ["ege", "gia", "dpr"],
    )

    doc.add_heading(
        "2. Внутренний административный контроль",
        level=2,
    )

    table = make_table(
        doc,
        4,
        6,
        ["Показатель"] + YEARS,
    )

    fill_internal_control_table(table, records)

    doc.add_heading(
        "3. Достижения обучающихся",
        level=2,
    )

    table = make_table(doc, 7, 12)
    fill_achievement_table(table, records)

    doc.add_heading(
        "II. Методическая и профессиональная деятельность",
        level=1,
    )

    methodical = [
        record for record in records
        if record.kind == "methodical_theme"
    ]

    add_records_table(
        doc,
        "4. Методическая тема",
        ["Учебный год", "Тема", "Цели и задачи", "Результат"],
        methodical,
        lambda record: [
            value(record, "academic_year"),
            value(record, "title"),
            value(record, "objectives"),
            value(record, "result") or value(record, "notes"),
        ],
    )

    organized = [
        record for record in records
        if record.kind == "organized_event"
    ]

    add_records_table(
        doc,
        "5. Организация мероприятий по профилю",
        [
            "Мероприятие и уровень",
            "Место и дата",
            "Цели и задачи",
            "Количество участников",
            "Результат",
        ],
        organized,
        lambda record: [
            f"{value(record, 'title')}; {level_name(record)}",
            f"{value(record, 'venue')}; {value(record, 'event_date')}",
            value(record, "objectives"),
            value(record, "participants_count"),
            value(record, "result"),
        ],
    )

    professional_events = [
        record for record in records
        if record.kind == "professional_event"
    ]

    add_records_table(
        doc,
        "6. Участие в профессиональных мероприятиях",
        [
            "Мероприятие и уровень",
            "Место и дата",
            "Форма участия",
            "Результат",
        ],
        professional_events,
        lambda record: [
            f"{value(record, 'title')}; {level_name(record)}",
            f"{value(record, 'venue')}; {value(record, 'event_date')}",
            value(record, "participation_format"),
            value(record, "result"),
        ],
    )

    associations = [
        record for record in records
        if record.kind == "association"
    ]

    add_records_table(
        doc,
        "7. Участие в профессиональных объединениях",
        [
            "Учебный год",
            "Уровень и направление",
            "Количество заседаний",
            "Результат",
        ],
        associations,
        lambda record: [
            value(record, "academic_year"),
            f"{level_name(record)}; {value(record, 'title')}",
            value(record, "meetings_count"),
            value(record, "result"),
        ],
    )

    contests = [
        record for record in records
        if record.kind == "professional_contest"
    ]

    add_records_table(
        doc,
        "8. Профессиональные конкурсы",
        [
            "Название и уровень",
            "Дата и место",
            "Результат",
            "Дополнительные сведения",
        ],
        contests,
        lambda record: [
            f"{value(record, 'title')}; {level_name(record)}",
            f"{value(record, 'event_date')}; {value(record, 'venue')}",
            value(record, "result"),
            value(record, "notes"),
        ],
    )

    publications = [
        record for record in records
        if record.kind == "publication"
    ]

    add_records_table(
        doc,
        "9. Публикации и методические материалы",
        [
            "№",
            "Название",
            "Библиографические данные",
            "Объём",
            "Соавторы",
        ],
        publications,
        lambda record: [
            str(publications.index(record) + 1),
            value(record, "title"),
            value(record, "bibliographic_data"),
            value(record, "volume"),
            value(record, "coauthors"),
        ],
    )

    mentoring = [
        record for record in records
        if record.kind == "mentoring"
    ]

    add_records_table(
        doc,
        "10. Наставническая деятельность",
        [
            "Учебный год",
            "Направление деятельности",
            "Количество человек",
            "Результат",
        ],
        mentoring,
        lambda record: [
            value(record, "academic_year"),
            value(record, "title"),
            value(record, "people_count"),
            value(record, "result"),
        ],
    )

    other_records = [
        record for record in records
        if record.kind == "other"
    ]

    doc.add_heading("11. Иная информация", level=2)

    if other_records:
        for record in other_records:
            doc.add_paragraph(
                f"{value(record, 'academic_year')}. "
                f"{value(record, 'title')}. "
                f"{value(record, 'level')}. "
                f"{value(record, 'result')}. "
                f"{value(record, 'notes')}"
            )
    else:
        doc.add_paragraph(
            "Дополнительная информация не внесена."
        )

    doc.add_heading(
        "III. Выводы экспертной группы",
        level=1,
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
        "organized_event": 9,
        "professional_event": 10,
        "association": 11,
        "professional_contest": 12,
        "mentoring": 13,
        "publication": 14,
        "other": 15,
        "internal_control": 15,
        "methodical_theme": 15,
    }.get(kind, 15)


def short_record_text(record):
    parts = [
        value(record, "title"),
        value(record, "subject_or_form"),
        value(record, "success_rate"),
        value(record, "quality_rate"),
        value(record, "participants_count"),
        value(record, "winners_count"),
        value(record, "presentations_count"),
        value(record, "meetings_count"),
        value(record, "people_count"),
        value(record, "event_date"),
        value(record, "venue"),
        value(record, "participation_format"),
        value(record, "objectives"),
        value(record, "result"),
        value(record, "bibliographic_data"),
        value(record, "volume"),
        value(record, "coauthors"),
        value(record, "notes"),
    ]

    return "; ".join(part for part in parts if part)


def fill_short_document(case):
    doc = prepare_document(Document(), landscape=True)
    records = records_for(case)

    add_title(
        doc,
        "КРАТКАЯ ИНФОРМАЦИЯ",
        "о результатах деятельности педагогического работника",
    )

    doc.add_paragraph(teacher_information(case))

    doc.add_paragraph(
        "Сведения представлены по направлениям деятельности "
        "за пять учебных лет."
    )

    table = make_table(doc, 16, 16)

    set_cell(table.rows[0].cells[0], "Направления деятельности")

    # Заголовки трёх уровней.
    for level_index, (level_code, level_title) in enumerate(LEVELS):
        start_col = 1 + level_index * 5
        end_col = start_col + 4

        merged = table.rows[0].cells[start_col].merge(
            table.rows[0].cells[end_col]
        )

        set_cell(merged, level_title)

    # Учебные годы в каждом блоке.
    for level_index in range(3):
        for year_index, year in enumerate(YEARS):
            col_index = 1 + level_index * 5 + year_index
            set_cell(table.rows[1].cells[col_index], year)

    set_cell(table.rows[1].cells[0], "Показатель")

    row_names = {
        3: "Результаты ЕГЭ",
        4: "Результаты ГИА",
        5: "Результаты ДПР",
        6: "Олимпиады",
        7: "ИОУ",
        8: "Конкурсы",
        9: "Организация мероприятий по профилю",
        10: "Участие в профессиональных мероприятиях",
        11: "Профессиональные объединения",
        12: "Профессиональные конкурсы",
        13: "Наставническая деятельность",
        14: "Публикации",
        15: "Другая информация",
    }

    for row_index, title in row_names.items():
        set_cell(table.rows[row_index].cells[0], title)

    for record in records:
        if record.academic_year not in YEARS:
            continue

        year_index = YEARS.index(record.academic_year)

        # Международные показатели включаются в раздел
        # «Другая информация» с отдельной пометкой.
        if record.level == "international":
            row_index = 15
            level_index = 0
            text = (
                "Международный уровень: "
                f"{KIND_NAMES.get(record.kind, record.kind)}. "
                f"{short_record_text(record)}"
            )

        else:
            if record.level not in [
                "republican",
                "municipal",
                "institutional",
            ]:
                continue

            # Институциональный уровень за 2021–2022
            # не заполняется.
            if (
                record.level == "institutional"
                and record.academic_year == "2021-2022"
            ):
                continue

            row_index = short_row_for_kind(record.kind)

            level_index = {
                "republican": 0,
                "municipal": 1,
                "institutional": 2,
            }[record.level]

            text = short_record_text(record)

            if record.kind in ("internal_control", "methodical_theme"):
                text = (
                    f"{KIND_NAMES.get(record.kind, record.kind)}: "
                    f"{text}"
                )

        if not text:
            continue

        col_index = 1 + level_index * 5 + year_index

        append_cell(
            table.rows[row_index].cells[col_index],
            text,
        )

    doc.add_paragraph(
        "Примечание: международные показатели размещены "
        "в разделе «Другая информация», поскольку отдельный "
        "международный блок в используемой структуре таблицы "
        "не предусмотрен."
    )

    doc.add_paragraph(
        "Документ сформирован автоматически на основе сведений, "
        "внесённых пользователем. Перед использованием необходимо "
        "проверить полноту и правильность информации."
    )

    return save_document(doc)
