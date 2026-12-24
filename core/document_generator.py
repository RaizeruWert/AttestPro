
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
    "internal_control": "Внутренний контроль",
    "olympiad": "Олимпиады",
    "iou": "ИОУ",
    "contest": "Конкурсы",
    "organized_event": "Организация мероприятий",
    "professional_event": "Участие в мероприятиях",
    "association": "Профессиональные объединения",
    "professional_contest": "Профессиональные конкурсы",
    "mentoring": "Наставничество",
    "publication": "Публикации",
    "other": "Другая информация",
}


def value(obj, field):
    result = getattr(obj, field, "")
    if result is None:
        return ""
    return str(result).strip()


def records_for(case):
    return list(case.performance_records.all())


def display_kind(record):
    return KIND_NAMES.get(
        record.kind,
        value(record, "kind")
    )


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
    styles["Normal"].font.size = Pt(10)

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
        paragraph.add_run(subtitle).bold = True


def set_cell(cell, text):
    cell.text = str(text or "")
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.name = "Times New Roman"
            run.font.size = Pt(8)


def make_table(document, rows, columns, headers=None):
    table = document.add_table(rows=rows, cols=columns)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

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
            f"Качество: {value(record, 'quality_rate')}%"
        )

    if value(record, "result"):
        result.append(value(record, "result"))

    if value(record, "notes"):
        result.append(value(record, "notes"))

    return "; ".join(result)


def fill_year_table(table, records, kinds):
    for record in records:
        if record.kind not in kinds:
            continue

        if record.academic_year not in YEARS:
            continue

        year_index = YEARS.index(record.academic_year)
        row_index = kinds.index(record.kind) + 1

        if row_index >= len(table.rows):
            continue

        cell = table.rows[row_index].cells[year_index + 1]
        text = format_monitoring(record)

        if cell.text.strip():
            cell.text += "\n" + text
        else:
            cell.text = text

        set_cell(
            table.rows[row_index].cells[0],
            display_kind(record)
        )


def fill_achievement_table(table, records):
    row_mapping = {
        "olympiad": 2,
        "contest": 3,
        "iou": 4,
        "other": 6,
    }

    for record in records:
        if record.kind not in row_mapping:
            continue

        if record.academic_year not in YEARS:
            continue

        row_index = row_mapping[record.kind]
        year_index = YEARS.index(record.academic_year)

        row = table.rows[row_index]

        set_cell(row.cells[0], display_kind(record))
        set_cell(row.cells[1], value(record, "level"))

        participant_col = 2 + year_index * 2
        winner_col = participant_col + 1

        set_cell(
            row.cells[participant_col],
            value(record, "participants_count")
        )

        set_cell(
            row.cells[winner_col],
            value(record, "winners_count")
        )

        if record.kind == "other":
            set_cell(
                row.cells[1],
                value(record, "title")
            )


def fill_expert_document(case):
    doc = prepare_document(Document())
    records = records_for(case)

    add_title(
        doc,
        "ЭКСПЕРТНОЕ ЗАКЛЮЧЕНИЕ",
        "о соответствии результатов деятельности педагогического работника"
    )

    doc.add_paragraph(teacher_information(case))

    doc.add_paragraph(
        "Рассмотрение результатов деятельности педагогического "
        "работника проводится в соответствии с установленными "
        "требованиями к аттестации."
    )

    doc.add_heading(
        "I. Оценка результативности педагогической деятельности",
        level=1
    )

    doc.add_heading(
        "1. Внешний мониторинг результатов обучения",
        level=2
    )

    monitoring_kinds = ["ege", "gia", "dpr"]

    table = make_table(
        doc,
        4,
        6,
        ["Показатель"] + YEARS
    )

    fill_year_table(table, records, monitoring_kinds)

    doc.add_heading(
        "2. Внутренний контроль результатов обучения",
        level=2
    )

    table = make_table(
        doc,
        4,
        6,
        ["Показатель"] + YEARS
    )

    fill_year_table(
        table,
        records,
        ["internal_control"] * 3
    )

    # Для внутреннего контроля используем отдельную обработку,
    # чтобы записи не терялись при одинаковом типе показателя.
    for record in records:
        if record.kind != "internal_control":
            continue

        if record.academic_year not in YEARS:
            continue

        year_index = YEARS.index(record.academic_year)
        cell = table.rows[1].cells[year_index + 1]

        item = format_monitoring(record)

        if cell.text.strip():
            cell.text += "\n" + item
        else:
            cell.text = item

        set_cell(
            table.rows[1].cells[0],
            "Внутренний контроль"
        )

    doc.add_heading(
        "3. Достижения обучающихся",
        level=2
    )

    table = make_table(doc, 7, 12)

    set_cell(table.rows[0].cells[0], "Направление")
    set_cell(table.rows[0].cells[1], "Уровень")

    for index, year in enumerate(YEARS):
        col = 2 + index * 2
        set_cell(table.rows[0].cells[col], year)
        set_cell(table.rows[0].cells[col + 1], year)

    for row_index, name in [
        (2, "Олимпиады"),
        (3, "Конкурсы"),
        (4, "Спортивные соревнования"),
        (5, "Смотры"),
        (6, "Другая информация"),
    ]:
        set_cell(table.rows[row_index].cells[0], name)

    fill_achievement_table(table, records)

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
        r for r in records
        if r.kind == "other"
        and "методичес" in value(r, "title").lower()
    ]

    for index, record in enumerate(methodical_records[:2], 1):
        set_cell(table.rows[index].cells[0], record.academic_year)
        set_cell(table.rows[index].cells[1], record.title)
        set_cell(table.rows[index].cells[2], record.result)

    doc.add_heading(
        "5. Организация мероприятий",
        level=2
    )

    table = make_table(
        doc,
        3,
        4,
        ["Мероприятие и уровень", "Место и дата",
         "Цели и задачи", "Количество участников"]
    )

    organized = [
        r for r in records
        if r.kind == "organized_event"
    ]

    for index, record in enumerate(organized[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            f"{record.title}; {record.get_level_display()}"
        )
        set_cell(
            table.rows[index].cells[1],
            f"{value(record, 'venue')}; {value(record, 'event_date')}"
        )
        set_cell(table.rows[index].cells[2], record.objectives)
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
        ["Мероприятие и уровень", "Место и дата", "Форма участия и результат"]
    )

    professional_events = [
        r for r in records
        if r.kind == "professional_event"
    ]

    for index, record in enumerate(professional_events[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            f"{record.title}; {record.get_level_display()}"
        )
        set_cell(
            table.rows[index].cells[1],
            f"{value(record, 'venue')}; {value(record, 'event_date')}"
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
        ["Учебный год", "Уровень и направление", "Результат"]
    )

    associations = [
        r for r in records
        if r.kind == "association"
    ]

    for index, record in enumerate(associations[:2], 1):
        set_cell(table.rows[index].cells[0], record.academic_year)
        set_cell(
            table.rows[index].cells[1],
            f"{record.get_level_display()}; {record.title}"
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
        ["Название и уровень", "Дата и место", "Результат"]
    )

    contests = [
        r for r in records
        if r.kind == "professional_contest"
    ]

    for index, record in enumerate(contests[:2], 1):
        set_cell(
            table.rows[index].cells[0],
            f"{record.title}; {record.get_level_display()}"
        )
        set_cell(
            table.rows[index].cells[1],
            f"{value(record, 'event_date')}; {value(record, 'venue')}"
        )
        set_cell(table.rows[index].cells[2], record.result)

    doc.add_heading(
        "9. Публикации и методические материалы",
        level=2
    )

    table = make_table(
        doc,
        7,
        6,
        ["№", "Название", "Вид", "Библиографические данные",
         "Объём", "Соавторы"]
    )

    publications = [
        r for r in records
        if r.kind == "publication"
    ]

    for index, record in enumerate(publications[:6], 1):
        row = table.rows[index]
        set_cell(row.cells[0], index)
        set_cell(row.cells[1], record.title)
        set_cell(row.cells[2], "Публикация")
        set_cell(row.cells[3], record.bibliographic_data)
        set_cell(row.cells[4], record.volume)
        set_cell(row.cells[5], record.coauthors)

    doc.add_heading(
        "10. Наставническая деятельность",
        level=2
    )

    mentoring = [
        r for r in records
        if r.kind == "mentoring"
    ]

    for record in mentoring:
        doc.add_paragraph(
            f"{record.academic_year}. {record.title}. "
            f"Количество человек: {value(record, 'people_count')}. "
            f"Результат: {record.result}"
        )

    doc.add_heading(
        "11. Иная информация",
        level=2
    )

    other_records = [
        r for r in records
        if r.kind == "other"
        and r not in methodical_records
    ]

    for record in other_records:
        doc.add_paragraph(
            f"{record.academic_year}. {record.title}. "
            f"{record.result}. {record.notes}"
        )

    doc.add_heading(
        "III. Выводы экспертной группы",
        level=1
    )

    doc.add_paragraph(
        "\n\n\n"
        "Выводы: ____________________________________________________\n\n"
        "____________________________________________________________\n\n"
        "Подписи членов экспертной группы:\n\n"
        "____________________________________________________________\n\n"
        "Дата: ____________________"
    )

    return save_document(doc)


def fill_short_document(case):
    doc = prepare_document(Document(), landscape=True)
    records = records_for(case)

    add_title(
        doc,
        "КРАТКАЯ ИНФОРМАЦИЯ",
        "о результатах деятельности учителя-предметника"
    )

    doc.add_paragraph(teacher_information(case))

    table = make_table(doc, 16, 16)

    set_cell(table.rows[0].cells[0], "Направление деятельности")

    for level_index, (level_code, level_name) in enumerate(LEVELS):
        for year_index, year in enumerate(YEARS):
            col = 1 + level_index * 5 + year_index
            set_cell(
                table.rows[0].cells[col],
                level_name
            )
            set_cell(
                table.rows[1].cells[col],
                year
            )

    set_cell(table.rows[1].cells[0], "Учебный год")

    row_mapping = {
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
    }

    for kind, row_index in row_mapping.items():
        set_cell(
            table.rows[row_index].cells[0],
            KIND_NAMES[kind]
        )

    for record in records:
        if record.kind not in row_mapping:
            continue

        if record.academic_year not in YEARS:
            continue

        if record.level not in [
            level[0] for level in LEVELS
        ]:
            continue

        year_index = YEARS.index(record.academic_year)
        level_index = [
            level[0] for level in LEVELS
        ].index(record.level)

        # Институциональный уровень в 2021–2022
        # в исходной краткой форме не заполняется.
        if (
            record.level == "institutional"
            and record.academic_year == "2021-2022"
        ):
            continue

        column = 1 + level_index * 5 + year_index
        row_index = row_mapping[record.kind]

        if record.kind in ("ege", "gia", "dpr"):
            item = format_monitoring(record)

        elif record.kind in ("olympiad", "iou", "contest"):
            item = (
                f"Участники: {value(record, 'participants_count')}; "
                f"победители и призёры: "
                f"{value(record, 'winners_count')}"
            )

        elif record.kind == "organized_event":
            item = (
                f"{record.title}; участников: "
                f"{value(record, 'participants_count')}"
            )

        elif record.kind == "professional_event":
            item = (
                f"{record.title}; "
                f"{value(record, 'participation_format')}"
            )

        elif record.kind == "association":
            item = (
                f"{record.title}; заседаний: "
                f"{value(record, 'meetings_count')}"
            )

        elif record.kind == "professional_contest":
            item = f"{record.title}; {record.result}"

        elif record.kind == "mentoring":
            item = (
                f"{record.title}; человек: "
                f"{value(record, 'people_count')}"
            )

        elif record.kind == "publication":
            item = record.title

        else:
            item = f"{record.title}; {record.result}"

        cell = table.rows[row_index].cells[column]

        if cell.text.strip():
            cell.text += "\n" + item
        else:
            cell.text = item

        set_cell(cell, cell.text)

    doc.add_paragraph(
        "\nПримечание: международные и иные уровни, "
        "не предусмотренные отдельными графами формы, "
        "требуют отдельного отражения в разделе "
        "«Другая информация»."
    )

    return save_document(doc)
