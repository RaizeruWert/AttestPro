
from django import forms
from django.contrib.auth.forms import UserCreationForm
from django.contrib.auth.models import User

from .models import Case, Evidence, PerformanceRecord


class RegisterForm(UserCreationForm):
    email = forms.EmailField(required=False)

    class Meta:
        model = User
        fields = ("username", "email", "password1", "password2")


class CaseForm(forms.ModelForm):
    class Meta:
        model = Case
        fields = (
            "teacher_name",
            "school",
            "position",
            "subjects",
            "category",
            "experience_years",
        )

        widgets = {
            "subjects": forms.TextInput(attrs={
                "placeholder": "Например: математика, информатика"
            }),
        }


class EvidenceForm(forms.ModelForm):
    class Meta:
        model = Evidence
        fields = ("kind", "file")


class PerformanceRecordForm(forms.ModelForm):
    class Meta:
        model = PerformanceRecord
        labels = {
            "kind": "Вид показателя",
            "academic_year": "Учебный год",
            "level": "Уровень",
        }

        fields = (
            "kind",
            "academic_year",
            "level",
            "title",
            "subject_or_form",
            "success_rate",
            "quality_rate",
            "participants_count",
            "winners_count",
            "presentations_count",
            "meetings_count",
            "people_count",
            "event_date",
            "venue",
            "participation_format",
            "objectives",
            "result",
            "bibliographic_data",
            "volume",
            "coauthors",
            "notes",
        )

        widgets = {
            "event_date": forms.DateInput(attrs={
                "type": "date"
            }),
            "objectives": forms.Textarea(attrs={
                "rows": 3
            }),
            "result": forms.Textarea(attrs={
                "rows": 3
            }),
            "bibliographic_data": forms.Textarea(attrs={
                "rows": 3
            }),
            "notes": forms.Textarea(attrs={
                "rows": 3
            }),
        }
