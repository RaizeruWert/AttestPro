"""Извлечение текста и ориентировочная проверка доказательств.
Не подтверждает подлинность документа и не заменяет экспертную оценку."""
from pathlib import Path
import re
from docx import Document
from pypdf import PdfReader
from openpyxl import load_workbook

ALLOWED = {".pdf",".docx",".xlsx",".txt",".png",".jpg",".jpeg",".tif",".tiff"}
MAX_SIZE = 15 * 1024 * 1024

def extract_text(path):
    p = Path(path); ext = p.suffix.lower()
    if ext == ".pdf":
        reader = PdfReader(str(p))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    if ext == ".docx":
        d = Document(str(p))
        chunks = [x.text for x in d.paragraphs]
        for table in d.tables:
            for row in table.rows:
                chunks.append(" | ".join(c.text for c in row.cells))
        return "\n".join(chunks)
    if ext == ".xlsx":
        wb = load_workbook(p, data_only=True, read_only=True)
        return "\n".join(" | ".join(str(c) for c in row if c is not None)
                         for ws in wb.worksheets for row in ws.iter_rows(values_only=True))
    if ext == ".txt":
        return p.read_text(encoding="utf-8", errors="ignore")
    if ext in {".png",".jpg",".jpeg",".tif",".tiff"}:
        try:
            from PIL import Image
            import pytesseract
            return pytesseract.image_to_string(Image.open(p), lang="rus+eng")
        except Exception as e:
            return "[OCR недоступен: установите Tesseract OCR и языковой пакет rus.]"
    return ""


def analyze_document(evidence):
    text = ""
    notes = []

    try:
        text = extract_text(evidence.file.path)
    except Exception:
        notes.append("Не удалось прочитать файл. Возможно, он повреждён.")

    low = text.lower()

    if not text.strip():
        notes.append(
            "Текст не обнаружен. Возможно, файл пустой, "
            "это скан без распознавания или изображение."
        )
    else:
        if evidence.kind == "training":
            if re.search(r"72\s*(час|ч\b)", low):
                notes.append("Найдено упоминание 72 часов. Проверьте даты и программу обучения.")
            elif re.search(r"час|академ", low):
                notes.append("Найдены упоминания часов, но сумма 72 часа не подтверждена.")
            else:
                notes.append("Не найдено явное количество часов. Проверьте документ вручную.")

            if not any(x in low for x in ["удостовер", "сертификат", "повышени", "обучени"]):
                notes.append("Не удалось распознать документ о повышении квалификации.")

        elif evidence.kind == "education":
            notes.append("Проверьте ФИО, учреждение, квалификацию и приложение к диплому.")

        elif evidence.kind == "student":
            if not any(x in low for x in ["олимпиад", "конкурс", "диплом", "приз", "побед"]):
                notes.append("Не обнаружены типичные слова о достижениях учащихся.")
            notes.append("Проверьте уровень мероприятия, дату, ФИО учащегося и связь с предметом.")

        elif evidence.kind == "teacher":
            notes.append("Проверьте дату, уровень распространения опыта и подтверждающие реквизиты.")

        elif evidence.kind == "retention":
            notes.append("Проверьте исходные и итоговые показатели и учебные годы.")

        else:
            notes.append("Определите, какой критерий аттестации подтверждает этот документ.")

        if len(text) < 80:
            notes.append("Извлечено мало текста. Возможно, документ неполный.")

    result = " ".join(notes) if notes else "Требуется ручная проверка."
    return text[:50000], result



def document_status(evidence):
    """Определяет предварительный статус загруженного документа."""

    if not evidence.extracted_text and not evidence.analysis:
        return "Загружен"

    if not evidence.is_readable:
        return "Требуется ручная проверка"

    analysis = evidence.analysis or ""

    if evidence.kind == "training":
        if (
            "Найдено упоминание 72 часов" in analysis
            and "Не удалось распознать документ" not in analysis
        ):
            return "Найдены признаки"

    elif evidence.kind == "student":
        if "Не обнаружены типичные слова" not in analysis:
            keywords = ["олимпиад", "конкурс", "диплом", "приз", "побед"]
            text = evidence.extracted_text.lower()
            if any(word in text for word in keywords):
                return "Найдены признаки"

    return "Текст прочитан"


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

        unreadable = sum(1 for ev in files if not ev.is_readable)

        if unreadable:
            issues.append(
                f"{label}: {unreadable} файл(ов) требуют ручной проверки."
            )

    minimum = {"second": 3, "first": 5, "highest": 7}[case.category]

    if case.experience_years < minimum:
        issues.append(
            f"Стаж {case.experience_years} лет; ориентир минимального стажа "
            f"для выбранной категории — {minimum} лет. "
            "Проверьте актуальную редакцию нормативных требований."
        )

    return required, present, issues
