
from io import BytesIO
from pathlib import Path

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


def _template_cell(cell, text):
    """Заполняет ячейку шаблона, сохраняя её форматирование насколько возможно."""
    text = "" if text is None else str(text).strip()
    if cell.paragraphs:
        paragraph = cell.paragraphs[0]
        if paragraph.runs:
            paragraph.runs[0].text = text
            for run in paragraph.runs[1:]:
                run.text = ""
        else:
            paragraph.add_run(text)
        for extra in cell.paragraphs[1:]:
            for run in extra.runs:
                run.text = ""
    else:
        cell.text = text


def _template_paragraph(paragraph, text):
    text = "" if text is None else str(text).strip()
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    elif text:
        paragraph.add_run(text)


def _record_date(record):
    date = getattr(record, "event_date", None)
    return date.strftime("%d.%m.%Y") if date else ""


def _fill_rows(table, records, builder):
    # В официальном бланке предусмотрено по две строки для большинства разделов.
    for row_index, record in enumerate(records[:len(table.rows) - 1], start=1):
        values = builder(record)
        for col_index, text in enumerate(values[:len(table.columns)]):
            _template_cell(table.rows[row_index].cells[col_index], text)


def fill_expert_document(case):
    """Заполняет исходный официальный бланк, не создавая новый документ."""
    template_path = Path(__file__).with_name("expert_template.docx")
    if not template_path.is_file():
        raise FileNotFoundError(
            "Не найден официальный шаблон core/expert_template.docx"
        )

    doc = Document(str(template_path))
    records = records_for(case)
    paragraphs = doc.paragraphs

    # Реквизиты аттестуемого и вид аттестации — только имеющиеся сведения.
    teacher_parts = [
        value(case, "teacher_name"),
        value(case, "position"),
        value(case, "school"),
    ]
    _template_paragraph(paragraphs[2], ", ".join(x for x in teacher_parts if x))
    category = ""
    try:
        category = case.get_category_display()
    except Exception:
        category = value(case, "category")
    _template_paragraph(paragraphs[5], category)

    # 1. Внешний мониторинг: таблица сохраняет исходные пять годовых колонок.
    monitoring = [r for r in records if r.kind in ("ege", "gia", "dpr")]
    table = doc.tables[0]
    for row_index, record in enumerate(monitoring[:3], start=1):
        _template_cell(table.rows[row_index].cells[0],
                       value(record, "subject_or_form") or value(record, "title"))
        for year_index, year in enumerate(YEARS, start=1):
            if value(record, "academic_year") == year:
                _template_cell(table.rows[row_index].cells[year_index],
                               " / ".join(x for x in [value(record, "success_rate"), value(record, "quality_rate")] if x))

    # 2. Внутренний контроль.
    internal = [r for r in records if r.kind == "internal_control"]
    table = doc.tables[1]
    for row_index, record in enumerate(internal[:3], start=1):
        _template_cell(table.rows[row_index].cells[0],
                       value(record, "subject_or_form") or value(record, "title"))
        for year_index, year in enumerate(YEARS, start=1):
            if value(record, "academic_year") == year:
                _template_cell(table.rows[row_index].cells[year_index],
                               " / ".join(x for x in [value(record, "success_rate"), value(record, "quality_rate")] if x))

    # 3. Достижения обучающихся. Группировка соответствует строкам бланка.
    table = doc.tables[2]
    achievement_rows = {"olympiad": 2, "contest": 3, "iou": 6}
    for kind, row_index in achievement_rows.items():
        matching = [r for r in records if r.kind == kind]
        for record in matching:
            year_index = YEARS.index(value(record, "academic_year")) if value(record, "academic_year") in YEARS else None
            _template_cell(table.rows[row_index].cells[1], level_name(record))
            if year_index is not None:
                col = 2 + year_index * 2
                if col + 1 < len(table.columns):
                    _template_cell(table.rows[row_index].cells[col], value(record, "participants_count"))
                    _template_cell(table.rows[row_index].cells[col + 1], value(record, "winners_count"))
            if value(record, "title"):
                existing = table.rows[row_index].cells[0].text.strip()
                _template_cell(table.rows[row_index].cells[0], existing + ": " + value(record, "title"))

    # 4. Методическая тема.
    _fill_rows(doc.tables[3], [r for r in records if r.kind == "methodical_theme"],
               lambda r: [value(r, "academic_year"), value(r, "title"), value(r, "result") or value(r, "notes")])

    # 5. Организация мероприятий.
    _fill_rows(doc.tables[4], [r for r in records if r.kind == "organized_event"],
               lambda r: ["; ".join(x for x in [value(r, "title"), level_name(r)] if x),
                          "; ".join(x for x in [value(r, "venue"), _record_date(r)] if x),
                          value(r, "objectives"), value(r, "participants_count")])

    # 6. Участие в мероприятиях.
    _fill_rows(doc.tables[5], [r for r in records if r.kind == "professional_event"],
               lambda r: ["; ".join(x for x in [value(r, "title"), level_name(r)] if x),
                          "; ".join(x for x in [value(r, "venue"), _record_date(r)] if x),
                          value(r, "participation_format") or value(r, "result")])

    # 7. Профессиональные объединения.
    _fill_rows(doc.tables[6], [r for r in records if r.kind == "association"],
               lambda r: [value(r, "academic_year"),
                          "; ".join(x for x in [level_name(r), value(r, "title")] if x),
                          value(r, "result") or value(r, "meetings_count")])

    # 8. Профессиональные конкурсы.
    _fill_rows(doc.tables[7], [r for r in records if r.kind == "professional_contest"],
               lambda r: ["; ".join(x for x in [value(r, "title"), level_name(r)] if x),
                          "; ".join(x for x in [value(r, "venue"), _record_date(r)] if x),
                          value(r, "result")])

    # 9. Публикации — заполняем строки нужного раздела, не меняя таблицу.
    publications = [r for r in records if r.kind == "publication"]
    publication_table = doc.tables[8]
    pub_rows = [2, 3, 5, 6]
    for number, (row_index, record) in enumerate(zip(pub_rows, publications), start=1):
        vals = [str(number), value(record, "title"), value(record, "notes"),
                value(record, "bibliographic_data"), value(record, "volume"), value(record, "coauthors")]
        for col_index, text in enumerate(vals):
            _template_cell(publication_table.rows[row_index].cells[col_index], text)

    # 10–11. В шаблоне это текстовые поля, а не отдельные таблицы.
    mentoring = [r for r in records if r.kind == "mentoring"]
    if mentoring:
        _template_paragraph(paragraphs[34], "\n".join(
            "; ".join(x for x in [value(r, "academic_year"), value(r, "title"),
                                    value(r, "people_count"), value(r, "result")] if x)
            for r in mentoring))
    other = [r for r in records if r.kind == "other"]
    if other:
        _template_paragraph(paragraphs[36], "\n".join(
            "; ".join(x for x in [value(r, "academic_year"), value(r, "title"),
                                    level_name(r), value(r, "result"), value(r, "notes")] if x)
            for r in other))

    # Выводы, даты и подписи не генерируются автоматически: их заполняет экспертная группа.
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