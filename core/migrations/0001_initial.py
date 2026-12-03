from django.conf import settings
from django.db import migrations, models
import django.db.models.deletion
class Migration(migrations.Migration):
    initial=True
    dependencies=[migrations.swappable_dependency(settings.AUTH_USER_MODEL)]
    operations=[
      migrations.CreateModel(name="Case",fields=[
       ("id",models.BigAutoField(auto_created=True,primary_key=True,serialize=False,verbose_name="ID")),
       ("teacher_name",models.CharField(max_length=200)),("school",models.CharField(max_length=250)),
       ("position",models.CharField(default="Учитель",max_length=150)),("subjects",models.CharField(max_length=500)),
       ("category",models.CharField(choices=[("second","Вторая"),("first","Первая"),("highest","Высшая")],max_length=20)),
       ("experience_years",models.PositiveIntegerField(default=0)),("created_at",models.DateTimeField(auto_now_add=True)),
       ("owner",models.ForeignKey(on_delete=django.db.models.deletion.CASCADE,to=settings.AUTH_USER_MODEL))]),
      migrations.CreateModel(name="Evidence",fields=[
       ("id",models.BigAutoField(auto_created=True,primary_key=True,serialize=False,verbose_name="ID")),
       ("kind",models.CharField(choices=[("education","Образование"),("training","Повышение квалификации"),("student","Результаты и достижения учащихся"),("teacher","Профессиональная деятельность"),("retention","Сохранность контингента"),("other","Другое")],max_length=20)),
       ("file",models.FileField(upload_to="evidence/%Y/%m/")),("original_name",models.CharField(max_length=255)),
       ("uploaded_at",models.DateTimeField(auto_now_add=True)),("extracted_text",models.TextField(blank=True)),
       ("analysis",models.TextField(blank=True)),("case",models.ForeignKey(on_delete=django.db.models.deletion.CASCADE,related_name="evidence",to="core.case"))])]
