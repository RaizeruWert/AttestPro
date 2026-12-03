from django import forms
from django.contrib.auth.forms import UserCreationForm
from django.contrib.auth.models import User
from .models import Case, Evidence
class RegisterForm(UserCreationForm):
    email = forms.EmailField(required=False)
    class Meta:
        model = User
        fields = ("username","email","password1","password2")
class CaseForm(forms.ModelForm):
    class Meta:
        model = Case
        fields = ("teacher_name","school","position","subjects","category","experience_years")
        widgets = {"subjects":forms.TextInput(attrs={"placeholder":"Например: математика, информатика"})}
class EvidenceForm(forms.ModelForm):
    class Meta:
        model = Evidence
        fields = ("kind","file")
