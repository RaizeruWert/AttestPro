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
    name = evidence.original_name.lower()
    text = extract_text(evidence.file.path)
    low = text.lower()
    notes = []
    if not text.strip():
        notes.append("Не удалось извлечь текст. Возможно, это скан без OCR или файл пустой.")
    if evidence.kind == "training":
        if re.search(r"72\s*(час|ч\b)", low):
            notes.append("Найдено упоминание 72 часов. Проверьте даты, название программы и документ об обучении.")
        elif re.search(r"час|академ", low):
            notes.append("Найдены упоминания часов, но сумма 72 часа автоматически не подтверждена.")
        else:
            notes.append("Не найдено явное количество часов. Проверьте документ вручную.")
        if not any(x in low for x in ["удостовер", "сертификат", "повышени", "обучени"]):
            notes.append("По тексту не удалось уверенно распознать документ о повышении квалификации.")
    elif evidence.kind == "education":
        notes.append("Проверьте ФИО, наименование учреждения, квалификацию и приложение к диплому при необходимости.")
    elif evidence.kind == "student":
        if not any(x in low for x in ["олимпиад", "конкурс", "диплом", "приз", "побед"]):
            notes.append("Не обнаружены типичные слова о достижениях учащихся; проверьте, тот ли это файл.")
        notes.append("Уточните уровень мероприятия, дату, ФИО учащегося и связь с вашим предметом.")
    elif evidence.kind == "teacher":
        notes.append("Проверьте дату, уровень распространения опыта, публикацию/мероприятие и подтверждающие реквизиты.")
    elif evidence.kind == "retention":
        notes.append("Проверьте исходные и итоговые числовые показатели, учебные годы и сопоставимость данных.")
    else:
        notes.append("Определите, какой критерий аттестации подтверждает этот документ.")
    if len(text) > 0 and len(text) < 80:
        notes.append("Извлечено мало текста: возможно, документ неполный или это скан.")
    result = " ".join(notes) if notes else "Требуется ручная проверка."
    return text[:50000], result

def case_report(case):
    required = {
      "education":"Документ об образовании",
      "training":"Повышение квалификации (суммарно не менее 72 часов за межаттестационный период)",
      "student":"Достижения учащихся",
      "teacher":"Профессиональная деятельность",
      "retention":"Данные о динамике/сохранности контингента",
    }
    present = {k: case.evidence.filter(kind=k).count() for k in required}
    issues = []
    for k, label in required.items():
        if not present[k]: issues.append(f"Нет загруженных файлов: {label}.")
    minimum = {"second":3,"first":5,"highest":7}[case.category]
    if case.experience_years < minimum:
        issues.append(f"Стаж {case.experience_years} лет; ориентир минимального стажа для выбранной категории — {minimum} лет. Проверьте актуальную редакцию нормативных требований.")
    return required, present, issues
