from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from io import BytesIO
from django.contrib import messages
from django.contrib.auth import login
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse, Http404
from django.shortcuts import render, redirect, get_object_or_404
from django.urls import reverse
from django.core.files.storage import default_storage
from .forms import RegisterForm, CaseForm, EvidenceForm
from .models import Case, Evidence
from .analyzer import ALLOWED, MAX_SIZE, analyze_document, case_report, document_status
from docx import Document

def home(request): return render(request,"home.html")
def register(request):
    if request.method == "POST":
        form = RegisterForm(request.POST)
        if form.is_valid():
            user = form.save(); login(request,user); return redirect("dashboard")
    else: form = RegisterForm()
    return render(request,"register.html",{"form":form})

@login_required
def dashboard(request):
    try:
        cases = Case.objects.filter(owner=request.user)
        return render(request, "dashboard.html", {"cases": cases})
    except Exception as e:
        import traceback
        print("ОШИБКА DASHBOARD:")
        traceback.print_exc()
        return HttpResponse(
            "<pre>" + traceback.format_exc() + "</pre>",
            status=500
        )

@login_required
def create_case(request):
    if request.method == "POST":
        form = CaseForm(request.POST)
        if form.is_valid():
            case=form.save(commit=False); case.owner=request.user; case.save()
            return redirect("case_detail",case_id=case.id)
    else: form=CaseForm()
    return render(request,"case_form.html",{"form":form})


@login_required
def case_detail(request, case_id):
    import traceback

    try:
        case = get_object_or_404(
            Case, pk=case_id, owner=request.user
        )

        if request.method == "POST":
            form = EvidenceForm(request.POST, request.FILES)
            if form.is_valid():
                f = form.cleaned_data["file"]
                ext = Path(f.name).suffix.lower()

                if ext not in ALLOWED:
                    messages.error(request, "Этот формат пока не поддерживается.")
                elif f.size == 0:
                    messages.error(request, "Нельзя загрузить пустой файл.")
                elif f.size > MAX_SIZE:
                    messages.error(request, "Файл больше 15 МБ.")
                else:
                    ev = form.save(commit=False)
                    ev.case = case
                    ev.original_name = f.name
                    ev.save()

                    try:
                        ev.extracted_text, ev.analysis = analyze_document(ev)

                        ev.is_readable = (
                            bool(ev.extracted_text.strip())
                            and not ev.extracted_text.startswith("[OCR недоступен")
                        )

                        ev.save(update_fields=[
                            "extracted_text",
                            "analysis",
                            "is_readable"
                        ])

                    except Exception:
                        ev.is_readable = False
                        ev.analysis = "Не удалось обработать файл. Проверьте его вручную."
                        ev.save(update_fields=["analysis", "is_readable"])

                    return redirect("case_detail", case_id=case.id)
        else:
            form = EvidenceForm()

        required, present, issues = case_report(case)

        documents = case.evidence.all()

        for ev in documents:
            ev.status = document_status(ev)

        return render(request, "detail.html", {
            "case": case,
            "form": form,
            "required": required,
            "present": present,
            "issues": issues,
            "documents": documents
        })

    except Exception:
        print("ОШИБКА CASE_DETAIL:")
        traceback.print_exc()
        return HttpResponse("Ошибка страницы документов.", status=500)


@login_required
def delete_evidence(request,case_id,evidence_id):
    ev=get_object_or_404(Evidence,pk=evidence_id,case__id=case_id,case__owner=request.user)
    if request.method=="POST": ev.file.delete(save=False); ev.delete()
    return redirect("case_detail",case_id=case_id)


@login_required
def export_zip(request, case_id):
    case = get_object_or_404(
        Case, pk=case_id, owner=request.user
    )

    required, present, issues = case_report(case)
    documents = list(case.evidence.all())

    mem = BytesIO()

    with ZipFile(mem, "w", ZIP_DEFLATED) as z:

        # Формируем текстовый отчёт
        report = [
            "АТТЕСТПРО — ПРЕДВАРИТЕЛЬНЫЙ ОТЧЁТ",
            "",
            f"Педагог: {case.teacher_name}",
            f"Организация: {case.school}",
            f"Должность: {case.position}",
            f"Предметы: {case.subjects}",
            f"Категория: {case.get_category_display()}",
            f"Педагогический стаж: {case.experience_years} лет",
            "",
            "1. КОМПЛЕКТНОСТЬ ДОКУМЕНТОВ",
            ""
        ]

        for kind, label in required.items():
            report.append(
                f"{label}: загружено файлов — {present[kind]}"
            )

        report.extend([
            "",
            "2. РЕЗУЛЬТАТЫ ПРЕДВАРИТЕЛЬНОГО АНАЛИЗА",
            ""
        ])

        status_counts = {}

        for ev in documents:
            status = document_status(ev)
            status_counts[status] = status_counts.get(status, 0) + 1

            report.extend([
                f"Файл: {ev.original_name}",
                f"Раздел: {ev.get_kind_display()}",
                f"Статус: {status}",
                f"Результат анализа: {ev.analysis or 'Анализ отсутствует.'}",
                ""
            ])

        report.extend([
            "3. СВОДКА ПО СТАТУСАМ",
            ""
        ])

        statuses = [
            "Загружен",
            "Текст прочитан",
            "Найдены признаки",
            "Требуется ручная проверка"
        ]

        for status in statuses:
            report.append(
                f"{status}: {status_counts.get(status, 0)}"
            )

        report.extend([
            "",
            "4. ЗАМЕЧАНИЯ И ОТСУТСТВУЮЩИЕ МАТЕРИАЛЫ",
            ""
        ])

        if issues:
            report.extend(issues)
        else:
            report.append(
                "По базовому чек-листу отсутствующих типов файлов нет."
            )

        report.extend([
            "",
            "ВАЖНО:",
            "Проверка является автоматической и предварительной.",
            "Обнаружение ключевых слов не подтверждает соответствие "
            "документа требованиям.",
            "Система не подтверждает подлинность документов "
            "и не заменяет экспертную оценку."
        ])

        z.writestr(
            "00_Отчет/Полный_предварительный_отчет.txt",
            "\n".join(report)
        )

        # Добавляем оригиналы документов и отдельные анализы
        for ev in documents:
            status = document_status(ev)

            try:
                z.write(
                    ev.file.path,
                    f"Доказательства/{ev.get_kind_display()}/"
                    f"{Path(ev.original_name).name}"
                )
            except Exception:
                pass

            analysis_report = (
                f"Файл: {ev.original_name}\n"
                f"Раздел: {ev.get_kind_display()}\n"
                f"Статус: {status}\n\n"
                f"Результат анализа:\n{ev.analysis or 'Анализ отсутствует.'}\n"
            )

            z.writestr(
                f"00_Отчет/Анализ_{ev.id}.txt",
                analysis_report
            )

        # Создаём рабочий макет экспертного заключения
        doc = Document()
        doc.add_heading(
            "Рабочий макет экспертного заключения", 0
        )

        doc.add_paragraph(f"Педагог: {case.teacher_name}")
        doc.add_paragraph(f"Организация: {case.school}")
        doc.add_paragraph(f"Должность: {case.position}")
        doc.add_paragraph(f"Предметы: {case.subjects}")
        doc.add_paragraph(
            f"Заявленная категория: {case.get_category_display()}"
        )

        doc.add_paragraph(
            "Этот файл — рабочий черновик для проверки и заполнения, "
            "не официальный бланк."
        )

        for ev in documents:
            doc.add_heading(ev.original_name, level=2)
            doc.add_paragraph(
                f"Статус: {document_status(ev)}"
            )
            doc.add_paragraph(ev.analysis or "Анализ отсутствует.")

        b = BytesIO()
        doc.save(b)

        z.writestr(
            "Документы/Рабочий_макет_экспертного_заключения.docx",
            b.getvalue()
        )

        # Создаём краткую сводную таблицу
        short = Document()
        short.add_heading(
            "Краткая таблица комплектности", 0
        )

        table = short.add_table(rows=1, cols=3)
        table.style = "Table Grid"

        headers = [
            "Раздел",
            "Количество файлов",
            "Замечания"
        ]

        for cell, value in zip(table.rows[0].cells, headers):
            cell.text = value

        for kind, label in required.items():
            cells = table.add_row().cells
            cells[0].text = label
            cells[1].text = str(present[kind])

            if present[kind] == 0:
                cells[2].text = "Файлы отсутствуют"
            else:
                cells[2].text = "См. полный предварительный отчёт"

        b = BytesIO()
        short.save(b)

        z.writestr(
            "Документы/Краткая_таблица_комплектности.docx",
            b.getvalue()
        )

    mem.seek(0)

    response = HttpResponse(
        mem.getvalue(),
        content_type="application/zip"
    )

    response["Content-Disposition"] = (
        'attachment; filename="AtestPro_materialy.zip"'
    )

    return response

