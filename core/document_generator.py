
from pathlib import Path
from io import BytesIO

from django.conf import settings
from docx import Document


TEMPLATE_DIR = (
    Path(settings.BASE_DIR)
    / "core"
    / "document_templates"
)

EXPERT_TEMPLATE = (
    TEMPLATE_DIR
    / "Eksp_zakl_dlya_pedag_rabot.docx"
)

SHORT_TEMPLATE = (
    TEMPLATE_DIR
    / "Kratk_inf_o_rez_deyat_ychit-predmet_OOO_.docx"
)


def text(value):
    if value is None:
        return ""
    return str(value).strip()


def choice_value(record, field):
    return text(getattr(record, field, ""))


def set_cell(cell, value):
    cell.text = text(value)


def add_table_row(table, values):
    row = table.add_row()

    for cell, value in zip(row.cells, values):
        set_cell(cell, value)

    return row


def clear_data_rows(table, first_row=1):
    while len(table.rows) > first_row:
        table._tbl.remove(table.rows[first_row]._tr)


def save_document(document):
    buffer = BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def records_for(case, kinds=None):
    records = list(
        case.performance_records.all()
    )

    if kinds:
        records = [
            record for record in records
            if record.kind in kinds
        ]

    return records


def fill_expert_document(case):
    if not EXPERT_TEMPLATE.exists():
        raise FileNotFoundError(
            f"Не найден шаблон: {EXPERT_TEMPLATE}"
        )

    doc = Document(EXPERT_TEMPLATE)

    # Основные сведения о педагоге
    replacements = {
        2: (
            f"{case.teacher_name}, "
            f"{case.position}, {case.school}"
        ),
        4: (
            f"Присвоении квалификационной категории: "
            f"{case.get_category_display()}"
        ),
    }

    for index, value in replacements.items():
        if index < len(doc.paragraphs):
            doc.paragraphs[index].text = value

    records = records_for(case)

    # 1. Внешний мониторинг
    monitoring = [
        r for r in records
        if r.kind in ("ege", "gia", "dpr")
    ]

    table = doc.tables[0]
    clear_data_rows(table)

    for record in monitoring:
        add_table_row(table, [
            (
                f"{record.get_kind_display()}: "
                f"{record.subject_or_form or record.title}"
            ),
            record.academic_year,
            f"Успеваемость: {text(record.success_rate)}%",
            f"Качество: {text(record.quality_rate)}%",
            text(record.result),
            text(record.notes),
        ])

    # 2. Внутренний контроль
    internal = [
        r for r in records
        if r.kind == "internal_control"
    ]

    table = doc.tables[1]
    clear_data_rows(table)

    for record in internal:
        add_table_row(table, [
            record.subject_or_form or record.title,
            record.academic_year,
            f"Успеваемость: {text(record.success_rate)}%",
            f"Качество: {text(record.quality_rate)}%",
            text(record.result),
            text(record.notes),
        ])

    # 3. Олимпиады, ИОУ, конкурсы и другие достижения
    achievement_kinds = {
        "olympiad": 2,
        "iou": 3,
        "contest": 4,
        "other": 6,
    }

    table = doc.tables[2]

    for record in records:
        if record.kind not in achievement_kinds:
            continue

        row_index = achievement_kinds[record.kind]
        year_index = [
            "2021-2022",
            "2022-2023",
            "2023-2024",
            "2024-2025",
            "2025-2026",
        ].index(record.academic_year)

        row = table.rows[row_index]

        row.cells[0].text = record.get_kind_display()
        row.cells[1].text = record.get_level_display()

        participant_col = 2 + year_index * 2
        winner_col = participant_col + 1

        row.cells[participant_col].text = text(
            record.participants_count
        )

        row.cells[winner_col].text = text(
            record.winners_count
        )

    # 4. Методическая тема
    # Заполняется только при наличии отдельной записи
    # соответствующего типа в модели.

    # 5. Организация мероприятий
    table = doc.tables[4]
    clear_data_rows(table)

    for record in records:
        if record.kind != "organized_event":
            continue

        add_table_row(table, [
            (
                f"{record.title} "
                f"({record.get_level_display()})"
            ),
            (
                f"{record.venue} "
                f"{text(record.event_date)}"
            ),
            record.objectives,
            text(record.participants_count),
        ])

    # 6. Участие в профессиональных мероприятиях
    table = doc.tables[5]
    clear_data_rows(table)

    for record in records:
        if record.kind != "professional_event":
            continue

        add_table_row(table, [
            (
                f"{record.title} "
                f"({record.get_level_display()})"
            ),
            (
                f"{record.venue} "
                f"{text(record.event_date)}"
            ),
            (
                f"{record.participation_format}. "
                f"{record.result}"
            ),
        ])

    # 7. Профессиональные объединения
    table = doc.tables[6]
    clear_data_rows(table)

    for record in records:
        if record.kind != "association":
            continue

        add_table_row(table, [
            record.academic_year,
            (
                f"{record.get_level_display()}. "
                f"{record.title}"
            ),
            (
                f"Заседаний: {text(record.meetings_count)}. "
                f"{record.result}"
            ),
        ])

    # 8. Профессиональные конкурсы
    table = doc.tables[7]
    clear_data_rows(table)

    for record in records:
        if record.kind != "professional_contest":
            continue

        add_table_row(table, [
            (
                f"{record.title} "
                f"({record.get_level_display()})"
            ),
            (
                f"{text(record.event_date)} "
                f"{record.venue}"
            ),
            record.result,
        ])

    # 9. Публикации
    table = doc.tables[8]

    while len(table.rows) > 2:
        table._tbl.remove(table.rows[2]._tr)

    publications = [
        r for r in records
        if r.kind == "publication"
    ]

    for number, record in enumerate(publications, 1):
        add_table_row(table, [
            number,
            record.title,
            "Публикация",
            record.bibliographic_data,
            record.volume,
            record.coauthors,
        ])

    # 10. Наставничество и 11. Иная информация
    # Добавляем сведения в конец документа,
    # не удаляя исходные подписи и заключительные поля.

    mentoring = [
        r for r in records
        if r.kind == "mentoring"
    ]

    other = [
        r for r in records
        if r.kind == "other"
    ]

    doc.add_page_break()
    doc.add_heading(
        "Дополнительные сведения по показателям",
        level=1
    )

    if mentoring:
        doc.add_heading(
            "Наставническая деятельность",
            level=2
        )

        for record in mentoring:
            doc.add_paragraph(
                f"{record.academic_year}: "
                f"{record.title}. "
                f"Количество человек: "
                f"{text(record.people_count)}. "
                f"{record.result}"
            )

    if other:
        doc.add_heading(
            "Иная информация",
            level=2
        )

        for record in other:
            doc.add_paragraph(
                f"{record.academic_year}: "
                f"{record.title}. "
                f"{record.result}. "
                f"{record.notes}"
            )

    return save_document(doc)


def fill_short_document(case):
    if not SHORT_TEMPLATE.exists():
        raise FileNotFoundError(
            f"Не найден шаблон: {SHORT_TEMPLATE}"
        )

    doc = Document(SHORT_TEMPLATE)

    if len(doc.paragraphs) > 1:
        doc.paragraphs[1].text = (
            "Краткая информация о результатах деятельности "
            f"учителя-предметника организации общего образования "
            f"{case.teacher_name}, {case.position}, {case.school}"
        )

    table = doc.tables[0]

    records = records_for(case)

    years = [
        "2021-2022",
        "2022-2023",
        "2023-2024",
        "2024-2025",
        "2025-2026",
    ]

    levels = [
        "republican",
        "municipal",
        "institutional",
    ]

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

    for record in records:
        if record.kind not in row_mapping:
            continue

        if record.academic_year not in years:
            continue

        if record.level not in levels:
            continue

        year_index = years.index(record.academic_year)
        level_index = levels.index(record.level)

        column = 1 + level_index * 5 + year_index

        row_index = row_mapping[record.kind]

        if row_index >= len(table.rows):
            continue

        if column >= len(table.rows[row_index].cells):
            continue

        cell = table.rows[row_index].cells[column]

        if record.kind in ("ege", "gia", "dpr"):
            value = (
                f"Усп. {text(record.success_rate)}%; "
                f"кач. {text(record.quality_rate)}%"
            )

        elif record.kind in (
            "olympiad",
            "iou",
            "contest",
        ):
            value = (
                f"Участники: {text(record.participants_count)}; "
                f"победители/призёры: "
                f"{text(record.winners_count)}"
            )

        elif record.kind == "organized_event":
            value = "Мероприятий: 1"

        elif record.kind == "professional_event":
            value = (
                f"Выступлений: "
                f"{text(record.presentations_count)}"
            )

        elif record.kind == "association":
            value = (
                f"Заседаний: "
                f"{text(record.meetings_count)}"
            )

        elif record.kind == "professional_contest":
            value = record.result

        elif record.kind == "mentoring":
            value = (
                f"Человек: {text(record.people_count)}"
            )

        elif record.kind == "publication":
            value = "1"

        else:
            value = record.title or record.result

        existing = cell.text.strip()

        if existing:
            cell.text = existing + "\n" + value
        else:
            cell.text = value

    return save_document(doc)
