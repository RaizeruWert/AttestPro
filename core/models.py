from django.db import models
from django.contrib.auth.models import User
class Case(models.Model):
    CATEGORY = [("second","Вторая"),("first","Первая"),("highest","Высшая")]
    owner = models.ForeignKey(User, on_delete=models.CASCADE)
    teacher_name = models.CharField(max_length=200)
    school = models.CharField(max_length=250)
    position = models.CharField(max_length=150, default="Учитель")
    subjects = models.CharField(max_length=500)
    category = models.CharField(max_length=20, choices=CATEGORY)
    experience_years = models.PositiveIntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)
    def __str__(self): return f"{self.teacher_name} — {self.get_category_display()}"
class Evidence(models.Model):
    TYPES = [
      ("education","Образование"),("training","Повышение квалификации"),
      ("student","Результаты и достижения учащихся"),("teacher","Профессиональная деятельность"),
      ("retention","Сохранность контингента"),("other","Другое")]
    case = models.ForeignKey(Case, on_delete=models.CASCADE, related_name="evidence")
    kind = models.CharField(max_length=20, choices=TYPES)
    file = models.FileField(upload_to="evidence/%Y/%m/")
    original_name = models.CharField(max_length=255)
    uploaded_at = models.DateTimeField(auto_now_add=True)
    extracted_text = models.TextField(blank=True)
    analysis = models.TextField(blank=True)
    is_readable = models.BooleanField(default=False)
    def __str__(self): return self.original_name
