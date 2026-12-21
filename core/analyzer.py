
"""Извлечение текста и предварительная проверка документов.
Не подтверждает подлинность и полное соответствие нормативным требованиям."""

from pathlib import Path
import re

from docx import Document
from pypdf import PdfReader
from openpyxl import load_workbook


ALLOWED = {
    ".pdf", ".docx", ".xlsx", ".txt",
    ".png", ".jpg", ".jpeg", ".tif", ".tiff"
}

MAX_SIZE = 15 * 1024 * 1024

STATUS_OK = "Подходит по проверенным признакам"
STATUS_MANUAL = "Требуется ручная проверка"
STATUS_FAIL = "Не обнаружены необходимые признаки"


def extract_text(path):
    p = Path(path)
    ext = p.suffix.lower()

    if ext == ".pdf":
        reader = PdfReader(str(p))
        return "\n".join(
            page.extract_text() or "" for page in reader.pages
        )

    if ext == ".docx":
        d = Document(str(p))
        chunks = [x.text for x in d.paragraphs]

        for table in d.tables:
            for row in table.rows:
                chunks.append(
                    " | ".join(c.text for c in row.cells)
                )

        return "\n".join(chunks)

    if ext == ".xlsx":
        wb = load_workbook(
            p, data_only=True, read_only=True
        )

        return "\n".join(
            " | ".join(
                str(c) for c in row if c is not None
            )
            for ws in wb.worksheets
            for row in ws.iter_rows(values_only=True)
        )

    if ext == ".txt":
        return p.read_text(
            encoding="utf-8", errors="ignore"
        )

    if ext in {".png", ".jpg", ".jpeg", ".tif", ".tiff"}:
        try:
            from PIL import Image
            import pytesseract

            return pytesseract.image_to_string(
                Image.open(p), lang="rus+eng"
            )
        except Exception:
            return ""

    return ""


def analyze_document(evidence):
    try:
        text = extract_text(evidence.file.path)
    except Exception:
        return "", (
            f"{STATUS_MANUAL}. "
            "Не удалось прочитать файл. "
            "Возможно, он повреждён или имеет неподдерживаемый формат."
        )

    text = text[:50000]
    low = text.lower()

    if not text.strip():
        return "", (
            f"{STATUS_MANUAL}. "
            "Текст не обнаружен. Файл может быть пустым, "
            "сканом без распознавания или изображением, "
            "для которого OCR недоступен."
        )

    # Образование
    if evidence.kind == "education":
        checks = [
            any(x in low for x in [
                "образован", "диплом", "специальност"
            ]),
            any(x in low for x in [
                "квалификац", "учитель", "педагог"
            ]),
            any(x in low for x in [
                "учрежден", "университет", "институт",
                "колледж", "учебн"
            ])
        ]

        if sum(checks) >= 2:
            return text, (
                f"{STATUS_OK}. "
                "Обнаружены сведения об образовании, "
                "квалификации или учебном учреждении."
            )

        return text, (
            f"{STATUS_FAIL}. "
            "Не удалось обнаружить достаточное количество "
            "признаков документа об образовании. "
            "Проверьте наличие сведений об учебном учреждении, "
            "специальности и квалификации."
        )

    # Повышение квалификации
    elif evidence.kind == "training":
        has_type = any(x in low for x in [
            "удостовер", "сертификат",
            "повышени", "обучени"
        ])

        has_hours = bool(
            re.search(r"72\s*(час|ч\b)", low)
        )

        if has_type and has_hours:
            return text, (
                f"{STATUS_OK}. "
                "Обнаружены сведения о повышении квалификации "
                "и упоминание 72 часов."
            )

        if not has_type and not has_hours:
            reason = (
                "Не найдены признаки документа о повышении "
                "квалификации и не обнаружено количество часов."
            )
        elif not has_type:
            reason = (
                "Указано количество часов, но не обнаружены "
                "признаки документа о повышении квалификации."
            )
        else:
            reason = (
                "Обнаружены признаки повышения квалификации, "
                "но не найдено явное указание 72 часов."
            )

        return text, (
            f"{STATUS_FAIL}. {reason} "
            "Проверьте название программы и объём обучения."
        )

    # Достижения учащихся
    elif evidence.kind == "student":
        keywords = [
            "олимпиад", "конкурс", "диплом",
            "приз", "побед"
        ]

        found = [word for word in keywords if word in low]

        if found:
            return text, (
                f"{STATUS_OK}. "
                "Обнаружены упоминания достижений учащихся: "
                + ", ".join(found) + "."
            )

        return text, (
            f"{STATUS_FAIL}. "
            "Не обнаружены типичные сведения об олимпиадах, "
            "конкурсах, дипломах или победах учащихся."
        )

    # Профессиональная деятельность
    elif evidence.kind == "teacher":
        keywords = [
            "профессиональн", "педагогическ",
            "методическ", "опыт работы",
            "открытый урок", "мастер-класс",
            "публикац", "выступлен"
        ]

        found = [word for word in keywords if word in low]

        if len(found) >= 2:
            return text, (
                f"{STATUS_OK}. "
                "Обнаружены признаки профессиональной "
                "или методической деятельности: "
                + ", ".join(found) + "."
            )

        return text, (
            f"{STATUS_MANUAL}. "
            "Текст прочитан, но недостаточно признаков "
            "для автоматической оценки профессиональной "
            "деятельности. Проверьте содержание вручную."
        )

    # Сохранность контингента
    elif evidence.kind == "retention":
        has_year = bool(
            re.search(r"20\d{2}\s*[-–—]\s*20\d{2}", low)
        )

        has_numbers = bool(
            re.search(r"\d+", low)
        )

        has_students = any(x in low for x in [
            "учащ", "ученик", "контингент",
            "количество обучающихся"
        ])

        if has_year and has_numbers and has_students:
            return text, (
                f"{STATUS_OK}. "
                "Обнаружены учебные годы, числовые показатели "
                "и упоминания учащихся. "
                "Правильность расчётов автоматически не подтверждается."
            )

        return text, (
            f"{STATUS_MANUAL}. "
            "Не удалось обнаружить все ожидаемые элементы "
            "таблицы динамики контингента. "
            "Проверьте учебные годы и числовые показатели."
        )

    return text, (
        f"{STATUS_MANUAL}. "
        "Для этого раздела автоматические критерии не настроены."
    )


def document_status(evidence):
    """Возвращает статус по результату предварительного анализа."""

    if not evidence.extracted_text and not evidence.analysis:
        return "Загружен"

    analysis = evidence.analysis or ""

    if analysis.startswith(STATUS_OK):
        return STATUS_OK

    if analysis.startswith(STATUS_FAIL):
        return STATUS_FAIL

    return STATUS_MANUAL


def case_report(case):
    required = {
        "education": "Документ об образовании",
        "training": "Повышение квалификации",
        "student": "Достижения учащихся",
        "teacher": "Профессиональная деятельность",
        "retention": "Данные о динамике/сохранности контингента",
    }

    present = {}
    issues = []

    for kind, label in required.items():
        files = list(case.evidence.filter(kind=kind))
        present[kind] = len(files)

        if not files:
            issues.append(f"Нет загруженных файлов: {label}.")
            continue

        for ev in files:
            status = document_status(ev)

            if status == STATUS_FAIL:
                issues.append(
                    f"{label}: файл «{ev.original_name}» — "
                    f"{ev.analysis}"
                )

            elif status == STATUS_MANUAL:
                issues.append(
                    f"{label}: файл «{ev.original_name}» "
                    "требует ручной проверки."
                )

    minimum = {
        "second": 3,
        "first": 5,
        "highest": 7
    }.get(case.category, 0)

    if minimum and case.experience_years < minimum:
        issues.append(
            f"Стаж {case.experience_years} лет; "
            f"ориентир минимального стажа для выбранной категории — "
            f"{minimum} лет. Проверьте актуальные нормативные требования."
        )

    return required, present, issues
