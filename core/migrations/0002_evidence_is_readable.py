from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        ("core", "0001_initial"),
    ]

    operations = [
        migrations.AddField(
            model_name="evidence",
            name="is_readable",
            field=models.BooleanField(default=False),
        ),
    ]