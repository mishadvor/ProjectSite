"""
Management-команда: проверка текущих цен WB против эталонов.

Пока только ЧТЕНИЕ. Никаких изменений не отправляет.
Запуск:
    python manage.py check_wb_prices
    python manage.py check_wb_prices --user admin
"""

import logging
from decimal import Decimal

from django.core.management.base import BaseCommand
from django.contrib.auth.models import User

from marketplace_ai.models import (
    UserMarketplaceSettings,
    WBPriceReference,
)
from wbsdk import WBClient
from wbsdk.exceptions import WBAuthError, WBRateLimitError

logger = logging.getLogger(__name__)

PAGE_SIZE = 1000  # WB отдаёт максимум 1000 товаров за раз


class Command(BaseCommand):
    help = "Проверить текущие цены WB против эталонов (только чтение)"

    def add_arguments(self, parser):
        parser.add_argument(
            "--user",
            type=str,
            help="Username пользователя (если не указан — обрабатываются все)",
        )

    def handle(self, *args, **options):
        users = User.objects.all()
        if options["user"]:
            users = users.filter(username=options["user"])

        if not users.exists():
            self.stderr.write(self.style.ERROR("Пользователи не найдены"))
            return

        for user in users:
            self._check_for_user(user)

    def _check_for_user(self, user):
        self.stdout.write("")
        self.stdout.write(self.style.HTTP_INFO(f"=== {user.username} ==="))

        settings_obj, _ = UserMarketplaceSettings.objects.get_or_create(user=user)

        # Выбор токена в зависимости от режима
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
            # Для чтения цен в боевом режиме — отдельный токен.
            # wb_write_token тоже подходит (он с той же категорией),
            # но приоритет у специального поля для чтения.
            token = settings_obj.wb_prices_read_token or settings_obj.wb_write_token
            if not token:
                self.stderr.write(
                    self.style.WARNING(
                        f"[{user.username}] Нет боевого токена для цен. "
                        f"Заполните wb_prices_read_token. Пропускаем."
                    )
                )
                return

        # Эталоны
        refs = list(WBPriceReference.objects.filter(user=user))
        if not refs:
            self.stdout.write(
                self.style.WARNING(
                    f"[{user.username}] Нет эталонных цен в WBPriceReference. "
                    f"Пропускаем."
                )
            )
            return

        # WBClient
        self.stdout.write(f"Режим: {'🧪 ПЕСОЧНИЦА' if sandbox else '🚀 БОЕВОЙ'}")

        client = WBClient(token=token, sandbox=sandbox)
        self._client = client
        self._token = token
        self._sandbox = sandbox

        # Читаем текущие цены
        self.stdout.write("Получаем текущие цены из WB...")
        current_prices = self._fetch_all_prices(client)

        if current_prices is None:
            self.stderr.write(
                self.style.ERROR(f"[{user.username}] Не удалось получить цены из WB")
            )
            return

        self.stdout.write(f"Получено товаров с ценами: {len(current_prices)}")

        # Сравниваем
        self._compare(refs, current_prices)

    def _fetch_all_prices(self, client):
        """
        Читает ВСЕ товары с ценами напрямую через HTTP (минуя wbsdk).
        Возвращает dict: {nm_id: {"price": ..., "discount": ..., "discountedPrice": ...}}
        """
        import requests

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

    def _extract_items(self, response):
        """
        Достаём список товаров из ответа wbsdk.
        Структура может быть разной — пробуем несколько вариантов.
        """
        if response is None:
            return []

        # Pydantic-объект с полем data
        data = getattr(response, "data", None)
        if data is not None:
            if isinstance(data, list):
                return data
            if isinstance(data, dict):
                return data.get("data") or data.get("goods") or []

        # Словарь
        if isinstance(response, dict):
            return response.get("data") or response.get("goods") or []

        # Просто список
        if isinstance(response, list):
            return response

        return []

    def _get_attr(self, item, *names):
        """
        Пытается достать поле из объекта (Pydantic) или словаря.
        Пробует имена по очереди.
        """
        for name in names:
            if isinstance(item, dict) and name in item:
                return item[name]
            if hasattr(item, name):
                return getattr(item, name)
        return None

    def _compare(self, refs, current_prices):
        """Сравнивает эталоны с текущими ценами и печатает результат."""
        total = len(refs)
        matched = 0
        mismatched = 0
        not_found = 0

        self.stdout.write("")
        self.stdout.write("Сравнение:")
        self.stdout.write("-" * 70)

        for ref in refs:
            nm_id = int(ref.nm_id)
            ref_price = Decimal(str(ref.target_price))

            cur = current_prices.get(nm_id)
            if not cur:
                not_found += 1
                self.stdout.write(f"  ❓ {nm_id}: товар не найден в ценах WB")
                continue

            cur_discounted = cur.get("discountedPrice")

            # Если price нет — пробуем получить цену через get_size_nm
            if cur_discounted is None and cur.get("price") is None:
                print(f"[DEBUG] price=None для {nm_id}, пробуем get_size_nm...")
                try:
                    size_response = self._client.prices.get_size_nm(
                        nmID=nm_id,
                        limit=100,
                        offset=0,
                    )
                    print(f"[DEBUG] get_size_nm ответ: {size_response}")
                    print(f"[DEBUG] type: {type(size_response)}")
                    print(
                        f"[DEBUG] dir: {[a for a in dir(size_response) if not a.startswith('_')]}"
                    )
                    # Попробуем достать данные
                    if hasattr(size_response, "data"):
                        print(f"[DEBUG] data: {size_response.data}")
                except Exception as e:
                    print(f"[DEBUG] Ошибка get_size_nm: {type(e).__name__}: {e}")

                self.stdout.write(
                    f"  ⚠️  {nm_id}: price=None, нужен get_size_nm (см. DEBUG выше)"
                )
                continue

            cur_price = Decimal(str(cur_discounted))

            # Допуск: если разница меньше 1 рубля — считаем, что совпадает
            if abs(cur_price - ref_price) < Decimal("1"):
                matched += 1
                self.stdout.write(f"  ✅ {nm_id}: {cur_price} ₽ — совпадает")
            else:
                mismatched += 1
                diff = cur_price - ref_price
                sign = "+" if diff > 0 else ""
                self.stdout.write(
                    self.style.WARNING(
                        f"  ❌ {nm_id}: текущая {cur_price} ₽, "
                        f"эталон {ref_price} ₽ "
                        f"(разница {sign}{diff})"
                    )
                )

        self.stdout.write("-" * 70)
        self.stdout.write(
            f"Итого: {total} | совпадает: {matched} | "
            f"расхождений: {mismatched} | не найдено: {not_found}"
        )
