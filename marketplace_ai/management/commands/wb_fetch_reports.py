import time

from django.core.management.base import BaseCommand
from django.contrib.auth import get_user_model
from datetime import date, timedelta

from marketplace_ai.models import UserMarketplaceSettings
from marketplace_ai.logic.wb import (
    get_sales_data,
    get_orders_data,
    get_funnel_data,
    allow_wb_requests,
    disallow_wb_requests,
    aggregate_sales_by_article,
    save_sales_snapshot,
    aggregate_orders_by_article,
    save_orders_snapshot,
    aggregate_funnel_by_article,
    save_funnel_snapshot,
)

User = get_user_model()


class Command(BaseCommand):
    help = "Забирает отчёты WB (продажи, заказы, воронка) за дату и сохраняет в БД"

    def add_arguments(self, parser):
        parser.add_argument(
            "--date",
            help="Дата отчёта в формате YYYY-MM-DD (по умолчанию — вчера)",
        )
        parser.add_argument(
            "--only",
            choices=["sales", "orders", "funnel"],
            help="Выполнить только один тип отчёта (sales / orders / funnel)",
        )

    def handle(self, *args, **options):
        report_date = (
            date.fromisoformat(options["date"])
            if options.get("date")
            else date.today() - timedelta(days=1)
        )
        only = options.get("only")

        settings_qs = UserMarketplaceSettings.objects.exclude(
            wb_api_token__isnull=True
        ).exclude(wb_api_token="")

        if not settings_qs.exists():
            self.stdout.write("Нет пользователей с настроенным WB-токеном. Выход.")
            return

        self.stdout.write(f"=== Дата отчёта: {report_date} ===")
        if only:
            self.stdout.write(f"=== Режим: только {only} ===")
        else:
            self.stdout.write("=== Режим: все отчёты ===")

        for settings_obj in settings_qs:
            user = settings_obj.user
            token = settings_obj.wb_api_token

            self.stdout.write(f"--- Пользователь: {user} ---")

            allow_wb_requests()
            try:
                # --- ПРОДАЖИ ---
                if only in (None, "sales"):
                    sales = get_sales_data(
                        token, date_from=report_date, date_to=report_date
                    )
                    if sales:
                        agg = aggregate_sales_by_article(sales, report_date)
                        created, updated = save_sales_snapshot(user, agg)
                        self.stdout.write(
                            f"  Продажи {report_date}: +{created} / ~{updated}"
                        )
                    else:
                        self.stdout.write(f"  Продажи {report_date}: пусто")

                    # Пауза между разными типами отчётов (если запущены все сразу)
                    if only is None:
                        time.sleep(5)

                # --- ЗАКАЗЫ ---
                if only in (None, "orders"):
                    orders = get_orders_data(
                        token, date_from=report_date, date_to=report_date
                    )
                    if orders:
                        agg = aggregate_orders_by_article(orders, report_date)
                        created, updated = save_orders_snapshot(user, agg)
                        self.stdout.write(
                            f"  Заказы {report_date}: +{created} / ~{updated}"
                        )
                    else:
                        self.stdout.write(f"  Заказы {report_date}: пусто")

                    if only is None:
                        time.sleep(5)

                # --- ВОРОНКА ---
                if only in (None, "funnel"):
                    funnel = get_funnel_data(
                        token, date_from=report_date, date_to=report_date
                    )
                    if funnel:
                        agg = aggregate_funnel_by_article(funnel, report_date)
                        created, updated = save_funnel_snapshot(user, agg)
                        self.stdout.write(
                            f"  Воронка {report_date}: +{created} / ~{updated}"
                        )
                    else:
                        self.stdout.write(f"  Воронка {report_date}: пусто")

                    # Воронка — самый строгий лимит (3 запроса/мин, интервал 20 сек).
                    # Пауза после воронки нужна, если пользователей несколько.
                    if settings_qs.count() > 1:
                        time.sleep(20)

            finally:
                disallow_wb_requests()

            # Пауза перед следующим пользователем (если пользователей несколько)
            if settings_qs.count() > 1 and only != "funnel":
                time.sleep(5)
