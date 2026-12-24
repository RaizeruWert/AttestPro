
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from io import BytesIO

from django.contrib import messages
from django.contrib.auth import login
from django.contrib.auth.decorators import login_required
from django.http import HttpResponse
from django.shortcuts import render, redirect, get_object_or_404

from .forms import (
    RegisterForm,
    CaseForm,
    EvidenceForm,
    PerformanceRecordForm,
)

from .models import Case, Evidence, PerformanceRecord

from .analyzer import (
    ALLOWED,
    MAX_SIZE,
    analyze_document,
    case_report,
    document_status,
    STATUS_MANUAL,
    STATUS_FAIL,
)

from .document_generator import (
    fill_expert_document,
    fill_short_document,
)


def home(request):
    return render(request, "home.html")


def register(request):
    if request.method == "POST":
        form = RegisterForm(request.POST)

        if form.is_valid():
            user = form.save()
            login(request, user)
            return redirect("dashboard")
    else:
        form = RegisterForm()

    return render(request, "register.html", {"form": form})


@login_required
def dashboard(request):
    try:
        cases = Case.objects.filter(owner=request.user)

        return render(request, "dashboard.html", {
            "cases": cases
        })

    except Exception:
        import traceback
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
            case = form.save(commit=False)
            case.owner = request.user
            case.save()

            return redirect("case_detail", case_id=case.id)
    else:
        form = CaseForm()

    return render(request, "case_form.html", {
        "form": form
    })


@login_required
def case_detail(request, case_id):
    import traceback

    try:
        case = get_object_or_404(
            Case,
            pk=case_id,
            owner=request.user
        )

        if request.method == "POST":
            form = EvidenceForm(request.POST, request.FILES)

            if form.is_valid():
                f = form.cleaned_data["file"]
                ext = Path(f.name).suffix.lower()

                if ext not in ALLOWED:
                    messages.error(
                        request,
                        "Этот формат файла пока не поддерживается."
                    )

                elif f.size == 0:
                    messages.error(
                        request,
                        "Нельзя загрузить пустой файл."
                    )

                elif f.size > MAX_SIZE:
                    messages.error(
                        request,
                        "Размер файла превышает 15 МБ."
                    )

                else:
                    ev = form.save(commit=False)
                    ev.case = case
                    ev.original_name = f.name
                    ev.save()

                    try:
                        ev.extracted_text, ev.analysis = analyze_document(ev)

                        ev.is_readable = bool(
                            ev.extracted_text.strip()
                        )

                        ev.save(update_fields=[
                            "extracted_text",
                            "analysis",
                            "is_readable"
                        ])

                    except Exception:
                        ev.is_readable = False
                        ev.analysis = (
                            f"{STATUS_MANUAL}. "
                            "Не удалось обработать файл. "
                            "Требуется ручная проверка."
                        )

                        ev.save(update_fields=[
                            "analysis",
                            "is_readable"
                        ])

                    messages.success(
                        request,
                        f"Файл «{ev.original_name}» загружен."
                    )

                    return redirect(
                        "case_detail",
                        case_id=case.id
                    )
        else:
            form = EvidenceForm()

        required, present, issues = case_report(case)

        documents = case.evidence.all()

        for ev in documents:
            ev.status = document_status(ev)

        performance_form = PerformanceRecordForm()
        performance_records = case.performance_records.all()

        return render(request, "detail.html", {
            "case": case,
            "form": form,
            "required": required,
            "present": present,
            "issues": issues,
            "documents": documents,
            "performance_form": performance_form,
            "performance_records": performance_records
        })

    except Exception:
        print("ОШИБКА CASE_DETAIL:")
        traceback.print_exc()

        return HttpResponse(
            "Ошибка страницы документов.",
            status=500
        )


@login_required
def delete_evidence(request, case_id, evidence_id):
    ev = get_object_or_404(
        Evidence,
        pk=evidence_id,
        case__id=case_id,
        case__owner=request.user
    )

    if request.method == "POST":
        ev.file.delete(save=False)
        ev.delete()

        messages.success(
            request,
            "Документ удалён."
        )

    return redirect(
        "case_detail",
        case_id=case_id
    )


@login_required
def export_zip(request, case_id):
    case = get_object_or_404(
        Case,
        pk=case_id,
        owner=request.user
    )

    required, present, issues = case_report(case)
    documents = list(case.evidence.all())

    errors = []

    # Проверка обязательных разделов
    for kind, label in required.items():
        if present[kind] == 0:
            errors.append(
                f"Раздел «{label}»: не загружено ни одного файла."
            )

    # Проверка результатов анализа
    for ev in documents:
        status = document_status(ev)

        if status == STATUS_FAIL:
            errors.append(
                f"Файл «{ev.original_name}»: "
                f"{ev.analysis or 'Не обнаружены необходимые признаки.'}"
            )

    # Проверка доступности оригиналов
    file_data = {}

    for ev in documents:
        try:
            ev.file.open("rb")
            content = ev.file.read()
            ev.file.close()

            if not content:
                errors.append(
                    f"Файл «{ev.original_name}» пуст или недоступен."
                )
            else:
                file_data[ev.id] = content

        except Exception:
            try:
                ev.file.close()
            except Exception:
                pass

            errors.append(
                f"Не удалось прочитать оригинал файла "
                f"«{ev.original_name}»."
            )

    # При наличии ошибок ZIP не создаётся
    if errors:
        error_text = (
            "Невозможно сформировать ZIP-пакет.\n\n"
            + "\n".join(
                f"• {error}" for error in errors
            )
        )

        messages.error(request, error_text)

        return redirect(
            "case_detail",
            case_id=case.id
        )

    mem = BytesIO()

    with ZipFile(mem, "w", ZIP_DEFLATED) as z:

        # Полный предварительный отчёт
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

            status_counts[status] = (
                status_counts.get(status, 0) + 1
            )

            report.extend([
                f"Файл: {ev.original_name}",
                f"Раздел: {ev.get_kind_display()}",
                f"Статус: {status}",
                f"Результат анализа: "
                f"{ev.analysis or 'Анализ отсутствует.'}",
                ""
            ])

        report.extend([
            "3. СВОДКА ПО СТАТУСАМ",
            ""
        ])

        for status, count in status_counts.items():
            report.append(
                f"{status}: {count}"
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

        manual_documents = [
            ev for ev in documents
            if document_status(ev) == STATUS_MANUAL
        ]

        report.extend([
            "",
            "5. ДОКУМЕНТЫ, ТРЕБУЮЩИЕ РУЧНОЙ ПРОВЕРКИ",
            ""
        ])

        if manual_documents:
            for ev in manual_documents:
                report.append(
                    f"{ev.original_name}: "
                    f"{ev.analysis or 'Требуется ручная проверка.'}"
                )
        else:
            report.append(
                "Документы с таким статусом отсутствуют."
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

        # Оригиналы доказательств и результаты анализа
        for ev in documents:
            status = document_status(ev)
            file_name = Path(ev.original_name).name

            z.writestr(
                f"Доказательства/{ev.get_kind_display()}/{file_name}",
                file_data[ev.id]
            )

            analysis_report = (
                f"Файл: {ev.original_name}\n"
                f"Раздел: {ev.get_kind_display()}\n"
                f"Статус: {status}\n\n"
                f"Результат анализа:\n"
                f"{ev.analysis or 'Анализ отсутствует.'}\n"
            )

            z.writestr(
                f"00_Отчет/Анализ_{ev.id}.txt",
                analysis_report
            )

        # Генерация документов
        expert_document = fill_expert_document(case)

        z.writestr(
            "Документы/Экспертное_заключение.docx",
            expert_document
        )

        short_document = fill_short_document(case)

        z.writestr(
            "Документы/Краткая_информация.docx",
            short_document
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


@login_required
def add_performance_record(request, case_id):
    case = get_object_or_404(
        Case,
        pk=case_id,
        owner=request.user
    )

    if request.method != "POST":
        return redirect(
            "case_detail",
            case_id=case.id
        )

    form = PerformanceRecordForm(request.POST)

    if form.is_valid():
        record = form.save(commit=False)
        record.case = case
        record.save()

        messages.success(
            request,
            "Показатель профессиональной деятельности добавлен."
        )

        return redirect(
            "case_detail",
            case_id=case.id
        )

    required, present, issues = case_report(case)

    documents = case.evidence.all()

    for ev in documents:
        ev.status = document_status(ev)

    return render(request, "detail.html", {
        "case": case,
        "form": EvidenceForm(),
        "required": required,
        "present": present,
        "issues": issues,
        "documents": documents,
        "performance_form": form,
        "performance_records": case.performance_records.all()
    })


@login_required
def delete_performance_record(request, case_id, record_id):
    record = get_object_or_404(
        PerformanceRecord,
        pk=record_id,
        case__id=case_id,
        case__owner=request.user
    )

    if request.method == "POST":
        record.delete()

        messages.success(
            request,
            "Показатель удалён."
        )

    return redirect(
        "case_detail",
        case_id=case_id
    )
