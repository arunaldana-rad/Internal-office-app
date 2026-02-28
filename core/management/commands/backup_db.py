import os
import shutil
from datetime import datetime
from django.core.management.base import BaseCommand
from django.conf import settings

class Command(BaseCommand):
    help = "Backup SQLite database by copying db file"

    def handle(self, *args, **options):
        db_path = settings.DATABASES["default"]["NAME"]
        db_path = str(db_path)

        if not os.path.exists(db_path):
            self.stdout.write(self.style.ERROR(f"Database not found: {db_path}"))
            return

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_name = f"backup_sqlite_{ts}.sqlite3"

        shutil.copy2(db_path, backup_name)
        self.stdout.write(self.style.SUCCESS(f"Backup created: {backup_name}"))
