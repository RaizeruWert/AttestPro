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
def export_zip(request,case_id):
    case=get_object_or_404(Case,pk=case_id,owner=request.user)
    required,present,issues=case_report(case)
    mem=BytesIO()
    with ZipFile(mem,"w",ZIP_DEFLATED) as z:
        z.writestr("00_Отчет/Проверка_комплектности.txt",
            f"АттестПро — предварительный отчет\nПедагог: {case.teacher_name}\nОрганизация: {case.school}\nКатегория: {case.get_category_display()}\n\n" +
            "\n".join(issues or ["По базовому чек-листу отсутствующих типов файлов нет."]) +
            "\n\nПроверка автоматическая и предварительная. Подлинность и юридическую силу документов система не подтверждает.")
        for ev in case.evidence.all():
            try: z.write(ev.file.path, f"Доказательства/{ev.get_kind_display()}/{Path(ev.original_name).name}")
            except Exception: pass
            z.writestr(f"00_Отчет/Анализ_{ev.id}.txt",f"Файл: {ev.original_name}\nТип: {ev.get_kind_display()}\n\n{ev.analysis}")
        doc=Document()
        doc.add_heading("Рабочий макет экспертного заключения",0)
        doc.add_paragraph(f"Педагог: {case.teacher_name}")
        doc.add_paragraph(f"Организация: {case.school}")
        doc.add_paragraph(f"Должность: {case.position}")
        doc.add_paragraph(f"Предметы: {case.subjects}")
        doc.add_paragraph(f"Заявленная категория: {case.get_category_display()}")
        doc.add_paragraph("Этот файл — черновик для проверки и заполнения, не официальный бланк.")
        for ev in case.evidence.all():
            doc.add_heading(ev.original_name,level=2); doc.add_paragraph(ev.analysis)
        b=BytesIO(); doc.save(b); z.writestr("Документы/Рабочий_макет_экспертного_заключения.docx",b.getvalue())
        short=Document(); short.add_heading("Краткая таблица — рабочий макет",0)
        t=short.add_table(rows=1,cols=3); t.style="Table Grid"
        for c,v in zip(t.rows[0].cells,["Раздел","Количество файлов","Комментарий"]): c.text=v
        for k,label in required.items():
            cells=t.add_row().cells; cells[0].text=label; cells[1].text=str(present[k]); cells[2].text="См. предварительный анализ файлов"
        b=BytesIO(); short.save(b); z.writestr("Документы/Краткая_таблица_рабочий_макет.docx",b.getvalue())
    mem.seek(0)
    response=HttpResponse(mem.getvalue(),content_type="application/zip")
    response["Content-Disposition"]='attachment; filename="AtestPro_materialy.zip"'
    return response
