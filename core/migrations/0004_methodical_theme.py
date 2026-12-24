from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ("core", "0003_performancerecord"),
    ]

    operations = [
        migrations.AlterField(
            model_name="performancerecord",
            name="kind",
            field=models.CharField(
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
                    ("methodical_theme", "Методическая тема"),
                    ("other", "Другая информация"),
                ],
            ),
        ),
    ]