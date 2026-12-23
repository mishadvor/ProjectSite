"""
Management-команда: синхронизация цен WB с эталонами.

Меняет цену продавца до скидки (price), оставляя текущую скидку (discount) без изменений.
Эталонная цена (WBPriceReference.target_price) = цена продавца после скидки (discountedPrice).

Запуск:
    python manage.py sync_wb_prices --user mishadvor
    python manage.py sync_wb_prices --user mishadvor --dry-run
"""

import logging
import time
from decimal import Decimal, ROUND_HALF_UP

import requests
from django.core.management.base import BaseCommand
from django.contrib.auth.models import User

from marketplace_ai.models import (
    UserMarketplaceSettings,
    WBPriceReference,
)

logger = logging.getLogger(__name__)

PAGE_SIZE = 1000
MAX_RETRIES = 3
POLL_INTERVAL = 5  # секунд между проверками статуса
TOLERANCE = Decimal("1")  # допуск: если разница меньше 1 рубля — считаем совпадением


class Command(BaseCommand):
    help = "Синхронизировать цены WB с эталонами (изменение price при текущей скидке)"

    def add_arguments(self, parser):
        parser.add_argument(
            "--user",
            type=str,
            help="Username пользователя (если не указан — обрабатываются все)",
        )
        parser.add_argument(
            "--dry-run",
            action="store_true",
            help="Только показать, что будет изменено, без отправки",
        )

    def handle(self, *args, **options):
        users = User.objects.all()
        if options["user"]:
            users = users.filter(username=options["user"])

        if not users.exists():
            self.stderr.write(self.style.ERROR("Пользователи не найдены"))
            return

        for user in users:
            self._sync_for_user(user, dry_run=options["dry_run"])

    def _sync_for_user(self, user, dry_run=False):
        self.stdout.write("")
        self.stdout.write(self.style.HTTP_INFO(f"=== {user.username} ==="))

        settings_obj, _ = UserMarketplaceSettings.objects.get_or_create(user=user)

        sandbox = bool(settings_obj.wb_sandbox)

        if sandbox:
            token = settings_obj.wb_sandbox_token
            if not token:
                self.stderr.write(
                    self.style.WARNING(
                        f"[{user.username}] Режим песочницы включён, "
                        f"но тестовый токен не задан. Пропускаем."
                    )
                )
                return
        else:
            token = settings_obj.wb_write_token or settings_obj.wb_prices_read_token
            if not token:
                self.stderr.write(
                    self.style.WARNING(
                        f"[{user.username}] Нет боевого токена для цен. "
                        f"Заполните wb_prices_read_token или wb_write_token. Пропускаем."
                    )
                )
                return

        refs = list(WBPriceReference.objects.filter(user=user))
        if not refs:
            self.stdout.write(
                self.style.WARNING(
                    f"[{user.username}] Нет эталонных цен в WBPriceReference. Пропускаем."
                )
            )
            return

        self.stdout.write(f"Режим: {'🧪 ПЕСОЧНИЦА' if sandbox else '🚀 БОЕВОЙ'}")

        self._token = token
        self._sandbox = sandbox

        # Читаем текущие цены
        self.stdout.write("Получаем текущие цены из WB...")
        current_prices = self._fetch_all_prices()

        if current_prices is None:
            self.stderr.write(
                self.style.ERROR(f"[{user.username}] Не удалось получить цены из WB")
            )
            return

        self.stdout.write(f"Получено товаров с ценами: {len(current_prices)}")

        # Формируем пакет на изменение
        to_update = []
        for ref in refs:
            nm_id = int(ref.nm_id)
            ref_price = Decimal(str(ref.target_price))

            cur = current_prices.get(nm_id)
            if not cur:
                self.stdout.write(f"  ❓ {nm_id}: товар не найден в ценах WB")
                continue

            cur_discounted = cur.get("discountedPrice")
            if cur_discounted is None:
                self.stdout.write(
                    f"  ⚠️  {nm_id}: WB не вернул discountedPrice (price={cur.get('price')}, discount={cur.get('discount')})"
                )
                continue

            cur_price = Decimal(str(cur_discounted))

            # Допуск: если разница меньше 1 рубля — считаем, что совпадает
            if abs(cur_price - ref_price) < TOLERANCE:
                continue

            discount = cur.get("discount")
            if discount is None:
                self.stdout.write(
                    f"  ⚠️  {nm_id}: нет discount, не можем вычислить price"
                )
                continue

            # Вычисляем новый price (цену до скидки)
            # target_price = price * (1 - discount/100)
            # price = target_price / (1 - discount/100)
            discount_factor = Decimal("1") - Decimal(str(discount)) / Decimal("100")
            if discount_factor <= 0:
                self.stdout.write(f"  ⚠️  {nm_id}: скидка {discount}% слишком большая")
                continue

            new_price = (ref_price / discount_factor).quantize(
                Decimal("1"), rounding=ROUND_HALF_UP
            )

            to_update.append(
                {
                    "nmID": nm_id,
                    "price": int(new_price),
                    "discount": int(discount),
                    "current_discounted": float(cur_price),
                    "target": float(ref_price),
                }
            )

        if not to_update:
            self.stdout.write("Все цены уже соответствуют эталону. Нечего менять.")
            return

        self.stdout.write(f"Товаров к изменению: {len(to_update)}")
        for item in to_update[:10]:
            self.stdout.write(
                f"  nmID={item['nmID']}: текущая {item['current_discounted']} ₽ → "
                f"эталон {item['target']} ₽ "
                f"(price={item['price']}, discount={item['discount']}%)"
            )
        if len(to_update) > 10:
            self.stdout.write(f"  ... и ещё {len(to_update) - 10}")

        if dry_run:
            self.stdout.write(self.style.WARNING("DRY-RUN: изменения не отправлены."))
            return

        # Отправляем пакетами
        for i in range(0, len(to_update), PAGE_SIZE):
            batch = to_update[i : i + PAGE_SIZE]
            self._upload_batch(batch)

    def _fetch_all_prices(self):
        """Читает ВСЕ товары с ценами напрямую через HTTP."""
        token = self._token
        sandbox = self._sandbox

        if sandbox:
            base_url = "https://discounts-prices-api-sandbox.wildberries.ru"
        else:
            base_url = "https://discounts-prices-api.wildberries.ru"

        url = f"{base_url}/api/v2/list/goods/filter"
        headers = {"Authorization": token}

        result = {}
        offset = 0

        while True:
            params = {"limit": PAGE_SIZE, "offset": offset}

            try:
                response = requests.get(url, headers=headers, params=params, timeout=30)
            except requests.RequestException as e:
                self.stderr.write(self.style.ERROR(f"Ошибка сети: {e}"))
                return None

            if response.status_code == 401:
                self.stderr.write(self.style.ERROR("Ошибка авторизации (401)"))
                return None
            if response.status_code == 403:
                self.stderr.write(
                    self.style.ERROR(f"Доступ запрещён (403): {response.text}")
                )
                return None
            if response.status_code == 429:
                self.stderr.write(self.style.ERROR("Слишком много запросов (429)"))
                return None
            if response.status_code != 200:
                self.stderr.write(
                    self.style.ERROR(
                        f"Неожиданный статус {response.status_code}: {response.text}"
                    )
                )
                return None

            data = response.json()
            goods = (data.get("data") or {}).get("listGoods") or []

            if not goods:
                break

            for item in goods:
                nm_id = item.get("nmID")
                if nm_id is None:
                    continue

                sizes = item.get("sizes") or []
                first_size = sizes[0] if sizes else {}

                result[int(nm_id)] = {
                    "price": first_size.get("price"),
                    "discount": item.get("discount"),
                    "discountedPrice": first_size.get("discountedPrice"),
                    "raw": item,
                }

            offset += PAGE_SIZE
            if len(goods) < PAGE_SIZE:
                break

        return result

    def _upload_batch(self, batch):
        """Отправляет пакет на изменение цен и проверяет статус."""
        token = self._token
        sandbox = self._sandbox

        if sandbox:
            base_url = "https://discounts-prices-api-sandbox.wildberries.ru"
        else:
            base_url = "https://discounts-prices-api.wildberries.ru"

        url = f"{base_url}/api/v2/upload/task"
        headers = {
            "Authorization": token,
            "Content-Type": "application/json",
        }

        payload = {
            "data": [
                {
                    "nmID": item["nmID"],
                    "price": item["price"],
                    "discount": item["discount"],
                }
                for item in batch
            ]
        }

        try:
            response = requests.post(url, headers=headers, json=payload, timeout=30)
        except requests.RequestException as e:
            self.stderr.write(self.style.ERROR(f"Ошибка сети при отправке: {e}"))
            return

        if response.status_code == 400:
            # "already set" — не ошибка, цены уже такие
            if "already set" in response.text.lower():
                self.stdout.write(
                    self.style.WARNING(
                        "Пакет уже применён (already set) — считаем успехом."
                    )
                )
                return
            self.stderr.write(self.style.ERROR(f"Ошибка 400: {response.text}"))
            return

        if response.status_code != 200:
            self.stderr.write(
                self.style.ERROR(
                    f"Неожиданный статус {response.status_code}: {response.text}"
                )
            )
            return

        data = response.json()
        if data.get("error"):
            self.stderr.write(
                self.style.ERROR(f"Ошибка в ответе: {data.get('errorText')}")
            )
            return

        upload_id = (data.get("data") or {}).get("id")
        if not upload_id:
            self.stderr.write(self.style.ERROR(f"Не получен uploadID: {data}"))
            return

        self.stdout.write(f"Отправлено, uploadID={upload_id}. Ожидание...")

        # Ждём и проверяем статус
        self._check_upload_status(upload_id)

    def _check_upload_status(self, upload_id):
        """Проверяет статус загрузки через GET /api/v2/history/tasks."""
        token = self._token
        sandbox = self._sandbox

        if sandbox:
            base_url = "https://discounts-prices-api-sandbox.wildberries.ru"
        else:
            base_url = "https://discounts-prices-api.wildberries.ru"

        url = f"{base_url}/api/v2/history/tasks"
        headers = {"Authorization": token}
        params = {"uploadID": upload_id}

        for attempt in range(MAX_RETRIES):
            time.sleep(POLL_INTERVAL)

            try:
                response = requests.get(url, headers=headers, params=params, timeout=30)
            except requests.RequestException as e:
                self.stderr.write(
                    self.style.ERROR(f"Ошибка сети при проверке статуса: {e}")
                )
                continue

            if response.status_code != 200:
                self.stderr.write(
                    self.style.ERROR(f"Статус {response.status_code}: {response.text}")
                )
                continue

            data = response.json()
            print(f"[DEBUG] history/tasks ответ: {data}")
            print(f"[DEBUG] type(data): {type(data)}")
            print(f"[DEBUG] type(data.get('data')): {type(data.get('data'))}")

            if data.get("error"):
                self.stderr.write(
                    self.style.ERROR(f"Ошибка в статусе: {data.get('errorText')}")
                )
                continue

            # data — это объект с полями uploadID, status, overAllGoodsNumber...
            our_upload = data.get("data")

            if not isinstance(our_upload, dict):
                self.stdout.write(
                    f"  Ответ WB: {data} (ожидался объект, получено {type(our_upload).__name__})"
                )
                continue

            status = our_upload.get("status")
            over_all = our_upload.get("overAllGoodsNumber")
            success = our_upload.get("successfulGoodsNumber")
            error_count = our_upload.get("errorGoodsNumber")

            self.stdout.write(
                f"  Статус: {status}, всего: {over_all}, успешно: {success}, ошибок: {error_count}"
            )

            if status == 3:
                self.stdout.write(
                    self.style.SUCCESS("✅ Загрузка обработана без ошибок.")
                )
                return
            elif status == 5:
                self.stdout.write(
                    self.style.WARNING(
                        "⚠️ Часть товаров с ошибками. Проверьте детализацию."
                    )
                )
                return
            elif status == 6:
                self.stderr.write(
                    self.style.ERROR(
                        "❌ Ошибки во всех товарах. Проверьте детализацию."
                    )
                )
                return
            elif status == 4:
                self.stdout.write(self.style.WARNING("⚠️ Загрузка отменена."))
                return
            else:
                self.stdout.write(f"  Статус {status}, ждём...")

        self.stderr.write(
            self.style.WARNING(
                f"Не удалось получить финальный статус за {MAX_RETRIES} попыток."
            )
        )
