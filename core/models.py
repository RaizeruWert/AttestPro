
from django.db import models
from django.contrib.auth.models import User


class Case(models.Model):
    CATEGORY = [
        ("second", "Вторая"),
        ("first", "Первая"),
        ("highest", "Высшая"),
    ]

    owner = models.ForeignKey(User, on_delete=models.CASCADE)
    teacher_name = models.CharField(max_length=200)
    school = models.CharField(max_length=250)
    position = models.CharField(max_length=150, default="Учитель")
    subjects = models.CharField(max_length=500)
    category = models.CharField(max_length=20, choices=CATEGORY)
    experience_years = models.PositiveIntegerField(default=0)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.teacher_name} — {self.get_category_display()}"


class Evidence(models.Model):
    TYPES = [
        ("education", "Образование"),
        ("training", "Повышение квалификации"),
        ("student", "Результаты и достижения учащихся"),
        ("teacher", "Профессиональная деятельность"),
        ("retention", "Сохранность контингента"),
        ("other", "Другое"),
    ]

    case = models.ForeignKey(
        Case,
        on_delete=models.CASCADE,
        related_name="evidence"
    )
    kind = models.CharField(max_length=20, choices=TYPES)
    file = models.FileField(upload_to="evidence/%Y/%m/")
    original_name = models.CharField(max_length=255)
    uploaded_at = models.DateTimeField(auto_now_add=True)
    extracted_text = models.TextField(blank=True)
    analysis = models.TextField(blank=True)
    is_readable = models.BooleanField(default=False)

    def __str__(self):
        return self.original_name


class PerformanceRecord(models.Model):

    KIND_CHOICES = [
        ("ege", "Результаты ЕГЭ"),
        ("gia", "Результаты ГИА"),
        ("dpr", "Результаты ДПР"),
        ("internal_control", "Внутренний административный контроль"),
        ("olympiad", "Олимпиады"),
        ("iou", "ИОУ"),
        ("contest", "Конкурсы"),
        ("organized_event", "Организация мероприятий по профилю"),
        ("professional_event", "Участие в профессиональных мероприятиях"),
        ("association", "Участие в профессиональных объединениях"),
        ("professional_contest", "Профессиональные конкурсы"),
        ("mentoring", "Наставническая деятельность"),
        ("publication", "Публикации"),
        ("other", "Другая информация"),
    ]

    LEVEL_CHOICES = [
        ("institutional", "Институциональный"),
        ("municipal", "Муниципальный"),
        ("republican", "Республиканский"),
        ("international", "Международный"),
    ]

    YEAR_CHOICES = [
        ("2021-2022", "2021–2022"),
        ("2022-2023", "2022–2023"),
        ("2023-2024", "2023–2024"),
        ("2024-2025", "2024–2025"),
        ("2025-2026", "2025–2026"),
    ]

    case = models.ForeignKey(
        Case,
        on_delete=models.CASCADE,
        related_name="performance_records"
    )

    kind = models.CharField(
        max_length=30,
        choices=KIND_CHOICES
    )

    academic_year = models.CharField(
        max_length=9,
        choices=YEAR_CHOICES
    )

    level = models.CharField(
        max_length=20,
        choices=LEVEL_CHOICES,
        blank=True
    )

    title = models.CharField(
        max_length=500,
        blank=True,
        verbose_name="Название мероприятия или показателя"
    )

    subject_or_form = models.CharField(
        max_length=250,
        blank=True,
        verbose_name="Предмет или форма мониторинга"
    )

    success_rate = models.DecimalField(
        max_digits=5,
        decimal_places=2,
        null=True,
        blank=True,
        verbose_name="Успеваемость, %"
    )

    quality_rate = models.DecimalField(
        max_digits=5,
        decimal_places=2,
        null=True,
        blank=True,
        verbose_name="Качество знаний, %"
    )

    participants_count = models.PositiveIntegerField(
        null=True,
        blank=True,
        verbose_name="Количество участников"
    )

    winners_count = models.PositiveIntegerField(
        null=True,
        blank=True,
        verbose_name="Количество победителей и призёров"
    )

    presentations_count = models.PositiveIntegerField(
        null=True,
        blank=True,
        verbose_name="Количество выступлений"
    )

    meetings_count = models.PositiveIntegerField(
        null=True,
        blank=True,
        verbose_name="Количество заседаний"
    )

    people_count = models.PositiveIntegerField(
        null=True,
        blank=True,
        verbose_name="Количество человек"
    )

    event_date = models.DateField(
        null=True,
        blank=True,
        verbose_name="Дата проведения"
    )

    venue = models.CharField(
        max_length=300,
        blank=True,
        verbose_name="Место проведения"
    )

    participation_format = models.CharField(
        max_length=300,
        blank=True,
        verbose_name="Форма участия"
    )

    objectives = models.TextField(
        blank=True,
        verbose_name="Цели и задачи"
    )

    result = models.TextField(
        blank=True,
        verbose_name="Результат деятельности"
    )

    bibliographic_data = models.TextField(
        blank=True,
        verbose_name="Библиографические данные публикации"
    )

    volume = models.CharField(
        max_length=100,
        blank=True,
        verbose_name="Объём публикации"
    )

    coauthors = models.CharField(
        max_length=500,
        blank=True,
        verbose_name="Соавторы"
    )

    notes = models.TextField(
        blank=True,
        verbose_name="Дополнительные сведения"
    )

    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["academic_year", "kind", "level"]

    def __str__(self):
        return (
            f"{self.get_kind_display()} — "
            f"{self.academic_year} — "
            f"{self.case.teacher_name}"
        )
