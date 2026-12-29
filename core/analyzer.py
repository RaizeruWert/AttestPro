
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
        extracted = "\n".join(
            page.extract_text() or ""
            for page in reader.pages
        ).strip()

        # Если PDF является сканом, извлекаем изображения страниц
        # и распознаём их через Tesseract OCR.
        if len(extracted) >= 40:
            return extracted

        try:
            import pytesseract
            import pypdfium2 as pdfium

            pdf = pdfium.PdfDocument(str(p))
            pages_text = []
            try:
                for index in range(min(len(pdf), 10)):
                    page = pdf[index]
                    bitmap = page.render(scale=2)
                    image = bitmap.to_pil()
                    try:
                        pages_text.append(
                            pytesseract.image_to_string(
                                image,
                                lang="rus+eng"
                            )
                        )
                    finally:
                        image.close()
                        page.close()
            finally:
                pdf.close()

            ocr_text = "\n".join(pages_text).strip()
            return ocr_text if len(ocr_text) > len(extracted) else extracted
        except Exception:
            # Если OCR не установлен или не настроен, оставляем
            # доступный текстовый слой; анализатор выдаст MANUAL,
            # а оригинал всё равно можно будет включить в ZIP.
            return extracted

    if ext == ".docx":
        doc = Document(str(p))
        chunks = [paragraph.text for paragraph in doc.paragraphs]

        for table in doc.tables:
            for row in table.rows:
                chunks.append(
                    " | ".join(cell.text for cell in row.cells)
                )

        return "\n".join(chunks)

    if ext == ".xlsx":
        workbook = load_workbook(
            p,
            data_only=True,
            read_only=True
        )

        try:
            return "\n".join(
                " | ".join(
                    str(cell)
                    for cell in row
                    if cell is not None
                )
                for worksheet in workbook.worksheets
                for row in worksheet.iter_rows(values_only=True)
            )
        finally:
            workbook.close()

    if ext == ".txt":
        return p.read_text(
            encoding="utf-8",
            errors="ignore"
        )

    if ext in {".png", ".jpg", ".jpeg", ".tif", ".tiff"}:
        try:
            from PIL import Image
            import pytesseract

            with Image.open(p) as image:
                return pytesseract.image_to_string(
                    image,
                    lang="rus+eng"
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

    # Документ об образовании
    if evidence.kind == "education":
        checks = [
            any(word in low for word in [
                "образован", "диплом", "специальност"
            ]),
            any(word in low for word in [
                "квалификац", "учитель", "педагог"
            ]),
            any(word in low for word in [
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
            "Проверьте сведения об учебном учреждении, "
            "специальности и квалификации."
        )

    # Повышение квалификации
    elif evidence.kind == "training":
        has_type = any(word in low for word in [
            "удостовер", "сертификат",
            "повышени", "обучени",
            "переподготовк"
        ])

        has_hours = bool(
            re.search(r"\b\d+\s*(час(?:а|ов)?|ч\.)", low)
        )

        if has_type and has_hours:
            return text, (
                f"{STATUS_OK}. "
                "Обнаружены признаки документа о повышении "
                "квалификации и указание продолжительности обучения. "
                "Соответствие объёма требованиям автоматически "
                "не подтверждается."
            )

        if has_type:
            return text, (
                f"{STATUS_MANUAL}. "
                "Обнаружены признаки повышения квалификации, "
                "но продолжительность обучения не распознана. "
                "Проверьте документ вручную."
            )

        return text, (
            f"{STATUS_FAIL}. "
            "Не обнаружены достаточные признаки документа "
            "о повышении квалификации. "
            "Проверьте название программы и вид документа."
        )

    # Достижения учащихся
    elif evidence.kind == "student":
        keywords = [
            "олимпиад", "конкурс", "диплом",
            "приз", "побед"
        ]

        found = [
            word for word in keywords
            if word in low
        ]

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

        found = [
            word for word in keywords
            if word in low
        ]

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

    # Дополнительные сведения: проверяем, что текст действительно
    # прочитан и содержит осмысленное описание. Содержательную
    # достоверность таких сведений система не подтверждает.
    elif evidence.kind == "other":
        words = re.findall(r"[а-яёa-z0-9-]+", low)
        if len(words) >= 5 and len(text.strip()) >= 30:
            return text, (
                f"{STATUS_OK}. "
                "Текстовый файл прочитан, обнаружено содержимое. "
                "Содержательная достоверность и соответствие "
                "критериям аттестации требуют оценки педагогом."
            )

        return text, (
            f"{STATUS_MANUAL}. "
            "Файл прочитан, но в нём слишком мало содержимого "
            "для предварительной проверки. Проверьте его вручную."
        )

    # Динамика / сохранность контингента
    elif evidence.kind == "retention":
        has_year = bool(
            re.search(r"20\d{2}\s*[-–—]\s*20\d{2}", low)
        )

        has_numbers = bool(
            re.search(r"\d+", low)
        )

        has_students = any(word in low for word in [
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
    """Возвращает статус предварительного анализа."""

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
        files = list(
            case.evidence.filter(kind=kind)
        )

        present[kind] = len(files)

        if not files:
            issues.append(
                f"Нет загруженных файлов: {label}."
            )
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

    return required, present, issues
