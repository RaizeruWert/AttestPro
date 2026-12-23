
from django.db import migrations, models
import django.db.models.deletion


class Migration(migrations.Migration):

    dependencies = [
        ("core", "0002_evidence_is_readable"),
    ]

    operations = [
        migrations.CreateModel(
            name="PerformanceRecord",
            fields=[
                (
                    "id",
                    models.BigAutoField(
                        auto_created=True,
                        primary_key=True,
                        serialize=False,
                        verbose_name="ID",
                    ),
                ),
                (
                    "kind",
                    models.CharField(
                        max_length=30,
                        choices=[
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
                        ],
                    ),
                ),
                (
                    "academic_year",
                    models.CharField(
                        max_length=9,
                        choices=[
                            ("2021-2022", "2021–2022"),
                            ("2022-2023", "2022–2023"),
                            ("2023-2024", "2023–2024"),
                            ("2024-2025", "2024–2025"),
                            ("2025-2026", "2025–2026"),
                        ],
                    ),
                ),
                (
                    "level",
                    models.CharField(
                        max_length=20,
                        blank=True,
                        choices=[
                            ("institutional", "Институциональный"),
                            ("municipal", "Муниципальный"),
                            ("republican", "Республиканский"),
                            ("international", "Международный"),
                        ],
                    ),
                ),
                (
                    "title",
                    models.CharField(
                        max_length=500,
                        blank=True,
                        verbose_name="Название мероприятия или показателя",
                    ),
                ),
                (
                    "subject_or_form",
                    models.CharField(
                        max_length=250,
                        blank=True,
                        verbose_name="Предмет или форма мониторинга",
                    ),
                ),
                (
                    "success_rate",
                    models.DecimalField(
                        max_digits=5,
                        decimal_places=2,
                        null=True,
                        blank=True,
                        verbose_name="Успеваемость, %",
                    ),
                ),
                (
                    "quality_rate",
                    models.DecimalField(
                        max_digits=5,
                        decimal_places=2,
                        null=True,
                        blank=True,
                        verbose_name="Качество знаний, %",
                    ),
                ),
                (
                    "participants_count",
                    models.PositiveIntegerField(
                        null=True,
                        blank=True,
                        verbose_name="Количество участников",
                    ),
                ),
                (
                    "winners_count",
                    models.PositiveIntegerField(
                        null=True,
                        blank=True,
                        verbose_name="Количество победителей и призёров",
                    ),
                ),
                (
                    "presentations_count",
                    models.PositiveIntegerField(
                        null=True,
                        blank=True,
                        verbose_name="Количество выступлений",
                    ),
                ),
                (
                    "meetings_count",
                    models.PositiveIntegerField(
                        null=True,
                        blank=True,
                        verbose_name="Количество заседаний",
                    ),
                ),
                (
                    "people_count",
                    models.PositiveIntegerField(
                        null=True,
                        blank=True,
                        verbose_name="Количество человек",
                    ),
                ),
                (
                    "event_date",
                    models.DateField(
                        null=True,
                        blank=True,
                        verbose_name="Дата проведения",
                    ),
                ),
                (
                    "venue",
                    models.CharField(
                        max_length=300,
                        blank=True,
                        verbose_name="Место проведения",
                    ),
                ),
                (
                    "participation_format",
                    models.CharField(
                        max_length=300,
                        blank=True,
                        verbose_name="Форма участия",
                    ),
                ),
                (
                    "objectives",
                    models.TextField(
                        blank=True,
                        verbose_name="Цели и задачи",
                    ),
                ),
                (
                    "result",
                    models.TextField(
                        blank=True,
                        verbose_name="Результат деятельности",
                    ),
                ),
                (
                    "bibliographic_data",
                    models.TextField(
                        blank=True,
                        verbose_name="Библиографические данные публикации",
                    ),
                ),
                (
                    "volume",
                    models.CharField(
                        max_length=100,
                        blank=True,
                        verbose_name="Объём публикации",
                    ),
                ),
                (
                    "coauthors",
                    models.CharField(
                        max_length=500,
                        blank=True,
                        verbose_name="Соавторы",
                    ),
                ),
                (
                    "notes",
                    models.TextField(
                        blank=True,
                        verbose_name="Дополнительные сведения",
                    ),
                ),
                (
                    "created_at",
                    models.DateTimeField(auto_now_add=True),
                ),
                (
                    "case",
                    models.ForeignKey(
                        on_delete=django.db.models.deletion.CASCADE,
                        related_name="performance_records",
                        to="core.case",
                    ),
                ),
            ],
            options={
                "ordering": ["academic_year", "kind", "level"],
            },
        ),
    ]
