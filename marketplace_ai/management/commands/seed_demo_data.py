from datetime import date, timedelta
from decimal import Decimal
import random

from django.core.management.base import BaseCommand
from django.contrib.auth.models import User

from marketplace_ai.models import WBSalesSnapshot

# Демо-артикулы: (nm_id, название)
DEMO_ARTICLES = [
    (264930816, "407_Юбка прямая экокожа 90 см - хаки с карманами"),
    (265049841, "404_Юбка прямая экокожа 90 см - черная с карманами"),
    (266111222, "501_Платье летнее свободное - белое"),
]

# 7 дней, заканчивая 2026-10-25
DEMO_DATES = [date(2026, 10, 19) + timedelta(days=i) for i in range(7)]


class Command(BaseCommand):
    help = "Создаёт демо-данные продаж для проверки страницы трендов. Флаг --clear удаляет их."

    def add_arguments(self, parser):
        parser.add_argument(
            "--clear",
            action="store_true",
            help="Удалить демо-данные (за указанные даты и артикулы) вместо создания",
        )
        parser.add_argument(
            "--username",
            type=str,
            default=None,
            help="Имя пользователя, для которого создать данные (по умолчанию — все)",
        )

    def handle(self, *args, **options):
        clear = options["clear"]
        username = options["username"]

        users = User.objects.all()
        if username:
            users = users.filter(username=username)

        if not users.exists():
            self.stdout.write(self.style.ERROR("❌ Не найдено ни одного пользователя."))
            return

        if clear:
            self._clear(users)
        else:
            self._seed(users)

    def _clear(self, users):
        qs = WBSalesSnapshot.objects.filter(
            user__in=users,
            nm_id__in=[nm for nm, _ in DEMO_ARTICLES],
            sale_date__in=DEMO_DATES,
        )
        count = qs.count()
        qs.delete()
        self.stdout.write(self.style.SUCCESS(f"🗑️  Удалено демо-записей: {count}"))

    def _seed(self, users):
        created_total = 0
        updated_total = 0

        for user in users:
            self.stdout.write(f"\n👤 Пользователь: {user.username}")
            for nm_id, article in DEMO_ARTICLES:
                for sale_date in DEMO_DATES:
                    revenue, returns, sales_count, returns_count = (
                        self._random_numbers()
                    )
                    obj, created = WBSalesSnapshot.objects.update_or_create(
                        user=user,
                        nm_id=nm_id,
                        sale_date=sale_date,
                        defaults={
                            "supplier_article": article,
                            "revenue": revenue,
                            "returns": returns,
                            "sales_count": sales_count,
                            "returns_count": returns_count,
                        },
                    )
                    if created:
                        created_total += 1
                    else:
                        updated_total += 1

        self.stdout.write(
            self.style.SUCCESS(
                f"\n✅ Готово. Новых: {created_total}, обновлено: {updated_total}"
            )
        )

    def _random_numbers(self):
        """Случайные числа, похожие на реальные."""
        sales_count = random.randint(1, 8)
        price = Decimal("2257.20")
        revenue = (price * sales_count).quantize(Decimal("0.01"))

        returns_count = random.choice([0, 0, 0, 1, 1, 2])
        returns = (price * -returns_count).quantize(Decimal("0.01"))

        return revenue, returns, sales_count, returns_count
