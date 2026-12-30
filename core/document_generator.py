
from copy import deepcopy
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.shared import Pt


YEARS = [
    "2021-2022",
    "2022-2023",
    "2023-2024",
    "2024-2025",
    "2025-2026",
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


def kind_name(record):
    try:
        return record.get_kind_display()
    except Exception:
        return KIND_NAMES.get(
            value(record, "kind"),
            value(record, "kind"),
        )


def record_year(record):
    return value(record, "academic_year")


def record_date(record):
    date = getattr(record, "event_date", None)

    if not date:
        return ""

    return date.strftime("%d.%m.%Y")


def nonempty(parts):
    return [str(part).strip() for part in parts if str(part or "").strip()]


def join_parts(parts):
    return "; ".join(nonempty(parts))


def save_document(document):
    buffer = BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def set_cell(cell, text):
    """Заполняет ячейку, стараясь сохранить оформление первого абзаца."""
    text = "" if text is None else str(text).strip()

    if not cell.paragraphs:
        cell.add_paragraph()

    first = cell.paragraphs[0]

    if first.runs:
        first.runs[0].text = text

        for run in first.runs[1:]:
            run.text = ""
    else:
        first.add_run(text)

    for paragraph in cell.paragraphs[1:]:
        for run in paragraph.runs:
            run.text = ""


def append_cell(cell, text):
    """Добавляет текст в ячейку, не стирая уже внесённые сведения."""
    text = "" if text is None else str(text).strip()

    if not text:
        return

    if cell.text.strip():
        paragraph = cell.add_paragraph()
    else:
        paragraph = cell.paragraphs[0]

    paragraph.add_run(text)


def set_paragraph(paragraph, text):
    text = "" if text is None else str(text).strip()

    if paragraph.runs:
        paragraph.runs[0].text = text

        for run in paragraph.runs[1:]:
            run.text = ""
    elif text:
        paragraph.add_run(text)


def replace_underscores(paragraph, replacement):
    """Заменяет линию для заполнения, сохраняя остальной текст абзаца."""
    original = paragraph.text

    if "_" not in original:
        set_paragraph(paragraph, replacement)
        return

    updated = original.replace(
        "_" * 5,
        replacement,
        1,
    )

    set_paragraph(paragraph, updated)


def add_template_row(table, source_index=None):
    """
    Добавляет строку с копированием структуры и оформления
    указанной строки исходной таблицы.
    """
    if source_index is None:
        source_index = len(table.rows) - 1

    source = table.rows[source_index]._tr
    new_row = deepcopy(source)

    table._tbl.append(new_row)

    return table.rows[-1]


def ensure_rows(table, required_rows, source_index=None):
    while len(table.rows) < required_rows:
        add_template_row(table, source_index)


def prepare_teacher_text(case):
    category = ""

    try:
        category = case.get_category_display()
    except Exception:
        category = value(case, "category")

    return join_parts([
        value(case, "teacher_name"),
        value(case, "position"),
        value(case, "school"),
        f"Предмет: {value(case, 'subjects')}",
        f"Категория: {category}",
        f"Педагогический стаж: {value(case, 'experience_years')} лет",
    ])


def monitoring_text(record):
    return join_parts([
        f"Успеваемость: {value(record, 'success_rate')}%"
        if value(record, "success_rate") else "",
        f"Качество знаний: {value(record, 'quality_rate')}%"
        if value(record, "quality_rate") else "",
        value(record, "result"),
        value(record, "notes"),
    ])


def fill_monitoring_table(table, records):
    """
    Заполняет таблицу мониторинга:
    первый столбец — предмет или форма мониторинга,
    следующие пять — учебные годы.
    """
    grouped = {}

    for record in records:
        year = record_year(record)

        if year not in YEARS:
            continue

        subject = (
            value(record, "subject_or_form")
            or value(record, "title")
            or kind_name(record)
        )

        grouped.setdefault(subject, []).append(record)

    ensure_rows(
        table,
        2 + len(grouped),
        source_index=2,
    )

    for row_index, (subject, subject_records) in enumerate(
        grouped.items(),
        start=2,
    ):
        set_cell(table.rows[row_index].cells[0], subject)

        for record in subject_records:
            year_index = YEARS.index(record_year(record))
            text = monitoring_text(record)

            append_cell(
                table.rows[row_index].cells[year_index + 1],
                text,
            )


def achievement_description(record):
    return join_parts([
        value(record, "title"),
        level_name(record),
        value(record, "result"),
        value(record, "notes"),
    ])


def fill_achievement_table(table, records):
    """
    Заполняет таблицу достижений учащихся.
    Для ИОУ и прочих показателей используется строка «Другое»,
    предусмотренная официальным бланком.
    """
    row_mapping = {
        "olympiad": 2,
        "contest": 3,
        "iou": 6,
        "other": 6,
    }

    row_labels = {
        2: "Олимпиады",
        3: "Конкурсы",
        6: "ИОУ и другие мероприятия",
    }

    for row_index, label in row_labels.items():
        set_cell(table.rows[row_index].cells[0], label)

    for record in records:
        kind = value(record, "kind")

        if kind not in row_mapping:
            continue

        year = record_year(record)

        if year not in YEARS:
            continue

        row_index = row_mapping[kind]
        year_index = YEARS.index(year)

        row = table.rows[row_index]

        description = achievement_description(record)

        if description:
            append_cell(row.cells[1], description)

        participant_col = 2 + year_index * 2
        winner_col = participant_col + 1

        if value(record, "participants_count"):
            append_cell(
                row.cells[participant_col],
                value(record, "participants_count"),
            )

        if value(record, "winners_count"):
            append_cell(
                row.cells[winner_col],
                value(record, "winners_count"),
            )


def fill_regular_table(table, records, builder):
    """
    Заполняет таблицу раздела, сохраняя заголовок.
    Если записей больше двух, добавляет необходимые строки.
    """
    ensure_rows(
        table,
        len(records) + 1,
        source_index=1,
    )

    for index, record in enumerate(records, start=1):
        values = builder(record)

        for col_index, text in enumerate(values):
            if col_index < len(table.columns):
                set_cell(
                    table.rows[index].cells[col_index],
                    text,
                )


def fill_expert_document(case):
    """
    Заполняет официальный шаблон экспертного заключения.
    Выводы, подписи и даты экспертной группы не заполняются.
    """
    template_path = Path(__file__).with_name(
        "expert_template.docx"
    )

    if not template_path.is_file():
        raise FileNotFoundError(
            "Не найден файл core/expert_template.docx"
        )

    doc = Document(str(template_path))
    records = records_for(case)

    # Сведения об аттестуемом.
    if len(doc.paragraphs) > 2:
        replace_underscores(
            doc.paragraphs[2],
            prepare_teacher_text(case),
        )

    # Вид аттестации / квалификационная категория.
    category = ""

    try:
        category = case.get_category_display()
    except Exception:
        category = value(case, "category")

    if len(doc.paragraphs) > 5:
        original = doc.paragraphs[5].text
        prefix = original.split("_")[0].rstrip()

        set_paragraph(
            doc.paragraphs[5],
            f"{prefix} {category}",
        )

    if len(doc.tables) < 9:
        raise ValueError(
            "Структура экспертного шаблона отличается "
            "от ожидаемой: необходимо 9 таблиц."
        )

    # 1. Внешний мониторинг.
    external = [
        record for record in records
        if value(record, "kind") in ("ege", "gia", "dpr")
    ]

    fill_monitoring_table(
        doc.tables[0],
        external,
    )

    # 2. Внутренний административный контроль.
    internal = [
        record for record in records
        if value(record, "kind") == "internal_control"
    ]

    fill_monitoring_table(
        doc.tables[1],
        internal,
    )

    # 3. Достижения обучающихся.
    achievements = [
        record for record in records
        if value(record, "kind") in (
            "olympiad",
            "contest",
            "iou",
            "other",
        )
    ]

    fill_achievement_table(
        doc.tables[2],
        achievements,
    )

    # 4. Методическая тема.
    methodical = [
        record for record in records
        if value(record, "kind") == "methodical_theme"
    ]

    fill_regular_table(
        doc.tables[3],
        methodical,
        lambda record: [
            record_year(record),
            value(record, "title"),
            value(record, "result") or value(record, "notes"),
        ],
    )

    # 5. Организация мероприятий.
    organized = [
        record for record in records
        if value(record, "kind") == "organized_event"
    ]

    fill_regular_table(
        doc.tables[4],
        organized,
        lambda record: [
            join_parts([
                value(record, "title"),
                level_name(record),
            ]),
            join_parts([
                value(record, "venue"),
                record_date(record),
            ]),
            value(record, "objectives"),
            value(record, "participants_count"),
        ],
    )

    # 6. Участие в профессиональных мероприятиях.
    professional_events = [
        record for record in records
        if value(record, "kind") == "professional_event"
    ]

    fill_regular_table(
        doc.tables[5],
        professional_events,
        lambda record: [
            join_parts([
                value(record, "title"),
                level_name(record),
            ]),
            join_parts([
                value(record, "venue"),
                record_date(record),
            ]),
            value(record, "participation_format")
            or value(record, "result"),
        ],
    )

    # 7. Профессиональные объединения.
    associations = [
        record for record in records
        if value(record, "kind") == "association"
    ]

    fill_regular_table(
        doc.tables[6],
        associations,
        lambda record: [
            record_year(record),
            join_parts([
                level_name(record),
                value(record, "title"),
            ]),
            value(record, "result")
            or value(record, "meetings_count"),
        ],
    )

    # 8. Профессиональные конкурсы.
    professional_contests = [
        record for record in records
        if value(record, "kind") == "professional_contest"
    ]

    fill_regular_table(
        doc.tables[7],
        professional_contests,
        lambda record: [
            join_parts([
                value(record, "title"),
                level_name(record),
            ]),
            join_parts([
                record_date(record),
                value(record, "venue"),
            ]),
            value(record, "result"),
        ],
    )

    # 9. Публикации.
    publications = [
        record for record in records
        if value(record, "kind") == "publication"
    ]

    publication_table = doc.tables[8]

    publication_rows = [2, 3, 5, 6]

    for index, record in enumerate(publications):
        if index < len(publication_rows):
            row_index = publication_rows[index]
        else:
            row = add_template_row(
                publication_table,
                source_index=len(publication_table.rows) - 1,
            )
            row_index = len(publication_table.rows) - 1

        row = publication_table.rows[row_index]

        values = [
            str(index + 1),
            value(record, "title"),
            kind_name(record),
            value(record, "bibliographic_data"),
            value(record, "volume"),
            value(record, "coauthors"),
        ]

        for col_index, text in enumerate(values):
            if col_index < len(row.cells):
                set_cell(row.cells[col_index], text)

    # 10. Наставническая деятельность.
    mentoring = [
        record for record in records
        if value(record, "kind") == "mentoring"
    ]

    if mentoring and len(doc.paragraphs) > 34:
        text = "\n".join(
            join_parts([
                record_year(record),
                value(record, "title"),
                f"Количество человек: {value(record, 'people_count')}"
                if value(record, "people_count") else "",
                value(record, "result"),
                value(record, "notes"),
            ])
            for record in mentoring
        )

        set_paragraph(doc.paragraphs[34], text)

    # 11. Другие информационные и аналитические данные.
    other_records = [
        record for record in records
        if value(record, "kind") == "other"
    ]

    if other_records and len(doc.paragraphs) > 36:
        text = "\n".join(
            join_parts([
                record_year(record),
                value(record, "title"),
                level_name(record),
                value(record, "result"),
                value(record, "notes"),
            ])
            for record in other_records
        )

        set_paragraph(doc.paragraphs[36], text)

    return save_document(doc)


SHORT_ROW_BY_KIND = {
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
}


def short_record_text(record):
    return join_parts([
        value(record, "title"),
        value(record, "subject_or_form"),
        f"Успеваемость: {value(record, 'success_rate')}%"
        if value(record, "success_rate") else "",
        f"Качество знаний: {value(record, 'quality_rate')}%"
        if value(record, "quality_rate") else "",
        f"Участники: {value(record, 'participants_count')}"
        if value(record, "participants_count") else "",
        f"Победители и призёры: {value(record, 'winners_count')}"
        if value(record, "winners_count") else "",
        f"Выступления: {value(record, 'presentations_count')}"
        if value(record, "presentations_count") else "",
        f"Заседания: {value(record, 'meetings_count')}"
        if value(record, "meetings_count") else "",
        f"Количество человек: {value(record, 'people_count')}"
        if value(record, "people_count") else "",
        record_date(record),
        value(record, "venue"),
        value(record, "participation_format"),
        value(record, "objectives"),
        value(record, "result"),
        value(record, "bibliographic_data"),
        value(record, "volume"),
        value(record, "coauthors"),
        value(record, "notes"),
    ])


def fill_short_document(case):
    """
    Заполняет официальный шаблон краткой информации.
    Сохраняет его исходную таблицу, заголовки и примечания.
    """
    template_path = Path(__file__).with_name(
        "short_info_template.docx"
    )

    if not template_path.is_file():
        raise FileNotFoundError(
            "Не найден файл core/short_info_template.docx"
        )

    doc = Document(str(template_path))
    records = records_for(case)

    if not doc.tables:
        raise ValueError(
            "В шаблоне краткой информации отсутствует таблица."
        )

    table = doc.tables[0]

    if len(table.rows) < 16 or len(table.columns) < 16:
        raise ValueError(
            "Структура краткой информации отличается "
            "от ожидаемой: требуется таблица 16 × 16."
        )

    # Удаляем служебную надпись шаблона.
    if doc.paragraphs:
        set_paragraph(doc.paragraphs[0], "")

    # Заполняем сведения об учителе в исходной строке шаблона.
    if len(doc.paragraphs) > 1:
        replace_underscores(
            doc.paragraphs[1],
            prepare_teacher_text(case),
        )

    for record in records:
        year = record_year(record)

        if year not in YEARS:
            continue

        kind = value(record, "kind")
        level = value(record, "level")

        # Международные сведения согласно примечанию шаблона
        # относятся к строке «Другая информация».
        if level == "international":
            row_index = 15
            level_index = 0

            text = join_parts([
                "Международный уровень",
                kind_name(record),
                short_record_text(record),
            ])

        elif level in ("republican", "municipal", "institutional"):
            row_index = SHORT_ROW_BY_KIND.get(kind, 15)

            level_index = {
                "republican": 0,
                "municipal": 1,
                "institutional": 2,
            }[level]

            # В официальном бланке институциональный уровень
            # за 2021–2022 учебный год не предусмотрен.
            if (
                level == "institutional"
                and year == "2021-2022"
            ):
                continue

            text = short_record_text(record)

            if kind in ("internal_control", "methodical_theme"):
                text = join_parts([
                    kind_name(record),
                    text,
                ])

        else:
            # Запись без указанного уровня нельзя достоверно
            # отнести к одной из трёх колонок уровня.
            continue

        if not text:
            continue

        year_index = YEARS.index(year)
        col_index = 1 + level_index * 5 + year_index

        append_cell(
            table.rows[row_index].cells[col_index],
            text,
        )

    return save_document(doc)
