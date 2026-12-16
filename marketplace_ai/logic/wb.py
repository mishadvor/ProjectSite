import json
import logging
from wbsdk import WBClient
from wbsdk.exceptions import WBRateLimitError, WBAuthError
from openai import OpenAI

logger = logging.getLogger(__name__)

# ============ ЗАЩИТА ОТ ЗАПРОСОВ ВНЕ КНОПКИ «ПУСК» ============
_ALLOW_WB_REQUESTS = False


def allow_wb_requests():
    """Разрешает запросы к WB (вызывать только из POST-ветки view)."""
    global _ALLOW_WB_REQUESTS
    _ALLOW_WB_REQUESTS = True


def disallow_wb_requests():
    """Запрещает запросы к WB (вызывать после завершения POST-запроса)."""
    global _ALLOW_WB_REQUESTS
    _ALLOW_WB_REQUESTS = False


def _check_wb_allowed():
    """Проверяет, разрешены ли запросы к WB."""
    if not _ALLOW_WB_REQUESTS:
        print("[WB] Запрос заблокирован: разрешён только через кнопку «Пуск».")
        return False
    return True


# ============================================================

# ============ ФЛАГ РЕЖИМА ============
USE_REAL_DATA = True
# ====================================

# ============ НАСТРОЙКИ ============
AITUNNEL_BASE_URL = "https://api.aitunnel.ru/v1"
MODEL = "gpt-oss-20b"

DATE_FROM = "2026-10-25"
DATE_TO = "2026-10-26"
FLAG = 1
# ===================================


TRAINING_DATA = [
    {
        "saleID": "S25768225295",
        "supplierArticle": "407_Юбка прямая экокожа 90 см - хаки с карманами",
        "nmId": 264930816,
        "brand": "Vellet",
        "techSize": "54",
        "forPay": 2257.2,
        "finishedPrice": 2492,
        "discountPercent": 78,
        "warehouseName": "Склад WB РФ",
        "regionName": "Тульская область",
        "date": "2026-10-25T13:25:43",
    },
    {
        "saleID": "S25768573643",
        "supplierArticle": "407_Юбка прямая экокожа 90 см - хаки с карманами",
        "nmId": 264930816,
        "brand": "Vellet",
        "techSize": "60",
        "forPay": 2257.2,
        "finishedPrice": 2630,
        "discountPercent": 78,
        "warehouseName": "Склад WB РФ",
        "regionName": "Московская область",
        "date": "2026-10-25T13:25:43",
    },
    {
        "saleID": "R666035816",
        "supplierArticle": "404_Юбка прямая экокожа 90 см - черная с карманами",
        "nmId": 265049841,
        "brand": "Vellet",
        "techSize": "54",
        "forPay": -2208.75,
        "finishedPrice": -2553,
        "discountPercent": 78,
        "warehouseName": "Склад WB РФ",
        "regionName": "Санкт-Петербург",
        "date": "2026-10-25T16:29:07",
    },
]

STUB_ANALYSIS = """Это тестовый текст анализа (заглушка).

1. Общая выручка: 4 514,40 ₽
2. Общая сумма возвратов: −2 208,75 ₽
3. Топ-1 артикул: 407_Юбка прямая экокожа 90 см - хаки с карманами (2 продажи)
4. Доля возвратов: 33,3%
5. Краткий вывод: доля возвратов высокая, стоит обратить внимание.

(Здесь будет реальный анализ от ИИ, когда USE_REAL_DATA = True)"""


def _filter_by_nm_id(data, nm_id):
    """Фильтрует список словарей по nmId, если он указан."""
    if nm_id and data:
        filtered = [item for item in data if item.get("nmId") == nm_id]
        print(f"После фильтрации по nmId={nm_id}: {len(filtered)} записей")
        return filtered
    return data


def get_sales_data(wb_token=None, date_from=None, date_to=None, nm_id=None):
    if not _check_wb_allowed():
        return None
    if not USE_REAL_DATA:
        print("[ЗАГЛУШКА] Возвращаем учебные данные (продажи) без запроса к WB.")
        return _filter_by_nm_id(TRAINING_DATA, nm_id)

    if not wb_token:
        return None

    print(f"Запрос к WB (sales): {date_from or DATE_FROM} — {date_to or DATE_TO}")
    client = WBClient(token=wb_token, sandbox=False)
    try:
        sales = client.reports.get_sales(
            date_from=date_from or DATE_FROM,
            date_to=date_to or DATE_TO,
            flag=FLAG,
        )
    except (WBAuthError, WBRateLimitError) as e:
        logger.warning("Ошибка WB (sales): %s: %s", type(e).__name__, e)
        return None
    except Exception:
        logger.exception("Неожиданная ошибка WB (sales)")
        return None

    if not sales:
        return []
    return _filter_by_nm_id(sales, nm_id)


def get_orders_data(wb_token=None, date_from=None, date_to=None, nm_id=None):
    if not _check_wb_allowed():
        return None
    if not USE_REAL_DATA:
        print("[ЗАГЛУШКА] Возвращаем учебные данные (заказы) без запроса к WB.")
        return _filter_by_nm_id(TRAINING_DATA, nm_id)

    if not wb_token:
        return None

    print(f"Запрос к WB (orders): {date_from or DATE_FROM} — {date_to or DATE_TO}")
    client = WBClient(token=wb_token, sandbox=False)
    try:
        orders = client.reports.get_orders(
            date_from=date_from or DATE_FROM,
            date_to=date_to or DATE_TO,
            flag=FLAG,
        )
    except TypeError:
        # На случай, если wbsdk в другой версии не принимает flag
        orders = client.reports.get_orders(
            date_from=date_from or DATE_FROM,
            date_to=date_to or DATE_TO,
        )
    except (WBAuthError, WBRateLimitError) as e:
        logger.warning("Ошибка WB (orders): %s: %s", type(e).__name__, e)
        return None
    except Exception:
        logger.exception("Неожиданная ошибка WB (orders)")
        return None

    if not orders:
        return []

    # Приводим к списку словарей (на случай pydantic-моделей)
    if hasattr(orders[0], "dict"):
        orders = [o.dict() for o in orders]

    # Локально фильтруем по date_to (WB не принимает его в запросе)
    if date_to:
        date_to_str = (
            date_to if isinstance(date_to, str) else date_to.strftime("%Y-%m-%d")
        )
        orders = [o for o in orders if str(o.get("date", ""))[:10] <= date_to_str]

    return _filter_by_nm_id(orders, nm_id)


def get_stocks_data(wb_token=None, date_from=None, nm_id=None):
    if not _check_wb_allowed():
        return None
    if not USE_REAL_DATA:
        print("[ЗАГЛУШКА] Возвращаем учебные данные (остатки) без запроса к WB.")
        return _filter_by_nm_id(TRAINING_DATA, nm_id)

    if not wb_token:
        return None

    print(f"Запрос к WB (stocks): с {date_from or DATE_FROM}")
    client = WBClient(token=wb_token, sandbox=False)
    try:
        stocks = client.reports.get_stocks(
            date_from=date_from or DATE_FROM,
        )
    except (WBAuthError, WBRateLimitError) as e:
        logger.warning("Ошибка WB (stocks): %s: %s", type(e).__name__, e)
        return None
    except Exception:
        logger.exception("Неожиданная ошибка WB (stocks)")
        return None

    if not stocks:
        return []
    return _filter_by_nm_id(stocks, nm_id)


def get_incomes_data(wb_token=None, date_from=None, nm_id=None):
    if not _check_wb_allowed():
        return None
    if not USE_REAL_DATA:
        print("[ЗАГЛУШКА] Возвращаем учебные данные (поставки) без запроса к WB.")
        return _filter_by_nm_id(TRAINING_DATA, nm_id)

    if not wb_token:
        return None

    print(f"Запрос к WB (incomes): с {date_from or DATE_FROM}")
    client = WBClient(token=wb_token, sandbox=False)
    try:
        incomes = client.reports.get_incomes(
            date_from=date_from or DATE_FROM,
        )
    except (WBAuthError, WBRateLimitError) as e:
        logger.warning("Ошибка WB (incomes): %s: %s", type(e).__name__, e)
        return None
    except Exception:
        logger.exception("Неожиданная ошибка WB (incomes)")
        return None

    if not incomes:
        return []
    return _filter_by_nm_id(incomes, nm_id)


def get_funnel_data(wb_token=None, date_from=None, date_to=None, nm_id=None):
    if not _check_wb_allowed():
        return None
    if not USE_REAL_DATA:
        print("[ЗАГЛУШКА] Возвращаем учебные данные (воронка) без запроса к WB.")
        return _filter_by_nm_id(TRAINING_DATA, nm_id)

    if not wb_token:
        return None

    print(f"Запрос к WB (funnel): {date_from or DATE_FROM} — {date_to or DATE_TO}")
    client = WBClient(token=wb_token, sandbox=False)

    # WB ждёт в JSON строки, а из формы приходит datetime.date.
    # Превращаем дату в строку "YYYY-MM-DD" до вызова.
    def _to_str(d):
        if not d:
            return None
        return d if isinstance(d, str) else d.strftime("%Y-%m-%d")

    start_str = _to_str(date_from or DATE_FROM)
    end_str = _to_str(date_to or DATE_TO)

    try:
        funnel = client.analytics.get_sales_funnel_products(
            selected_period={
                "start": start_str,
                "end": end_str,
            },
        )
    except (WBAuthError, WBRateLimitError) as e:
        logger.warning("Ошибка WB (funnel): %s: %s", type(e).__name__, e)
        return None
    except Exception:
        logger.exception("Неожиданная ошибка WB (funnel)")
        return None

    # Достаём список товаров из ответа wbsdk.
    # wbsdk может вернуть:
    #   1) список pydantic-объектов
    #   2) словарь {"products": [...], ...}
    #   3) pydantic-объект с полем .products
    data = []
    if funnel is not None:
        raw = getattr(funnel, "data", funnel)

        products = None
        if isinstance(raw, dict):
            products = raw.get("products") or raw.get("items") or []
        elif isinstance(raw, list):
            products = raw
        elif hasattr(raw, "products"):
            products = raw.products
        elif hasattr(raw, "data"):
            inner = raw.data
            if isinstance(inner, dict):
                products = inner.get("products") or inner.get("items") or []
            elif isinstance(inner, list):
                products = inner

        for item in products or []:
            if hasattr(item, "dict"):
                data.append(item.dict())
            elif hasattr(item, "model_dump"):  # pydantic v2
                data.append(item.model_dump())
            else:
                data.append(item)

    return _filter_by_nm_id(data, nm_id)


def _json_default(obj):
    """Помогает json.dumps превращать Decimal и date в строки/числа."""
    from decimal import Decimal
    from datetime import date, datetime

    if isinstance(obj, Decimal):
        return float(obj)
    if isinstance(obj, (date, datetime)):
        return obj.isoformat()
    raise TypeError(f"Object of type {type(obj).__name__} is not JSON serializable")


def get_analysis(data, aitunnel_key=None, data_type="sales"):
    if not USE_REAL_DATA:
        print("[ЗАГЛУШКА] Возвращаем тестовый анализ без запроса к AITUNNEL.")
        return STUB_ANALYSIS

    if not aitunnel_key:
        return None

    client = OpenAI(base_url=AITUNNEL_BASE_URL, api_key=aitunnel_key)

    data_str = json.dumps(
        data,
        ensure_ascii=False,
        indent=2,
        default=_json_default,
    )

    if data_type == "sales":
        prompt = f"""Ты — аналитик продаж на Wildberries. Проанализируй данные о продажах.

Данные уже сгруппированы по артикулам. Каждая строка — один артикул:
- nm_id — числовой ID артикула,
- supplier_article — название,
- revenue — выручка в рублях (уже просуммирована),
- returns — возвраты в рублях (уже просуммированы, со знаком минус),
- sales_count — количество продаж, штук,
- returns_count — количество возвратов, штук.

Данные (JSON):
{data_str}

Do the following:

Provide a brief summary: which products sell most frequently, and which sell the least.

Keep your response concise and structured, and include figures."""

    elif data_type == "orders":
        prompt = f"""Ты — аналитик заказов на Wildberries. Проанализируй данные о заказах.

Данные уже сгруппированы по артикулам. Каждая строка — один артикул:
- nm_id — числовой ID артикула,
- supplier_article — название,
- orders_count — количество заказов, штук,
- canceled_count — количество отмен, штук,
- total_price — сумма заказов в рублях (уже просуммирована).

Данные (JSON):
{data_str}

Сделай следующее:
1. Общее количество заказов (сумма orders_count).
2. Общую сумму заказов (сумма total_price).
3. Долю отмен (сумма canceled_count / сумма orders_count * 100).
4. Топ-1 и топ-3 артикула по количеству заказов.
5. Краткий вывод: какие товары заказывают чаще всего, есть ли проблемы с отменами.

Отвечай структурированно, с цифрами."""

    elif data_type == "stocks":
        prompt = f"""Ты — аналитик остатков на Wildberries. Проанализируй данные об остатках.

Данные (JSON):
{data_str}

Сделай следующее:
1. Общее количество остатков (сумма quantity или amount).
2. Топ-1 артикул по остаткам.
3. Товары с нулевым остатком (если есть).
4. Распределение остатков по складам (если есть warehouseName).
5. Краткий вывод: какие товары заканчиваются, что стоит пополнить.

Отвечай структурированно, с цифрами."""

    elif data_type == "incomes":
        prompt = f"""Ты — аналитик поставок на Wildberries. Проанализируй данные о поставках.

Данные (JSON):
{data_str}

Сделай следующее:
1. Общее количество поставок (количество строк).
2. Общая сумма поставок (если есть сумма).
3. Топ-1 артикул по количеству поставок.
4. Распределение поставок по складам (если есть warehouseName).
5. Краткий вывод: какие товары поставляются чаще, есть ли перекосы.

Отвечай структурированно, с цифрами."""

    elif data_type == "funnel":
        prompt = f"""Ты — аналитик воронки продаж на Wildberries. Проанализируй данные воронки.

Данные уже сгруппированы по артикулам. Каждая строка — один артикул:
- nm_id — числовой ID артикула,
- supplier_article — название,
- open_count — переходы в карточку (показы),
- cart_count — добавления в корзину,
- order_count — количество заказов,
- order_sum — сумма заказов,
- buyout_count — количество выкупов,
- buyout_sum — сумма выкупов,
- cancel_count — отмены,
- add_to_cart_percent — конверсия в корзину, %,
- cart_to_order_percent — конверсия в заказ, %,
- buyout_percent — процент выкупа, %.

Данные (JSON):
{data_str}

Сделай следующее:
1. Общее количество показов (сумма open_count).
2. Общее количество заказов (сумма order_count) и сумму (сумма order_sum).
3. Общую конверсию из показа в заказ (order_count / open_count * 100).
4. Топ-3 артикула по количеству заказов.
5. Краткий вывод: на каком этапе воронки теряется больше всего клиентов (сравни конверсии).

Отвечай структурированно, с цифрами."""

    else:
        prompt = f"""Проанализируй данные с маркетплейса Wildberries.

Данные (JSON):
{data_str}

Сделай краткий вывод по данным.

Отвечай структурированно, с цифрами."""

    response = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": "Ты — опытный аналитик маркетплейсов."},
            {"role": "user", "content": prompt},
        ],
        max_tokens=1500,
    )
    return response.choices[0].message.content


# ============ АГРЕГАЦИЯ И СОХРАНЕНИЕ ============


def aggregate_sales_by_article(sales, sale_date):
    """
    Из списка сырых продаж WB делает список словарей,
    сгруппированных по артикулу за ОДНУ дату.
    """
    from decimal import Decimal
    from collections import defaultdict

    grouped = defaultdict(
        lambda: {
            "nm_id": None,
            "supplier_article": "",
            "revenue": Decimal("0"),
            "returns": Decimal("0"),
            "sales_count": 0,
            "returns_count": 0,
        }
    )

    for row in sales or []:
        nm_id = row.get("nmId")
        if not nm_id:
            continue

        cell = grouped[nm_id]
        cell["nm_id"] = nm_id
        cell["supplier_article"] = row.get("supplierArticle", cell["supplier_article"])

        sale_id = str(row.get("saleID", ""))
        for_pay = Decimal(str(row.get("forPay", 0) or 0))

        if sale_id.startswith("S"):
            cell["revenue"] += for_pay
            cell["sales_count"] += 1
        elif sale_id.startswith("R"):
            cell["returns"] += for_pay
            cell["returns_count"] += 1

    result = []
    for cell in grouped.values():
        cell["sale_date"] = sale_date
        result.append(cell)
    return result


def save_sales_snapshot(user, aggregated_rows):
    """
    Сохраняет агрегированные строки в базу.
    Если за этот день по этому артикулу уже есть строка — обновляет её.
    Иначе — создаёт новую.
    Возвращает (сколько создано, сколько обновлено).
    """
    from ..models import WBSalesSnapshot

    created_count = 0
    updated_count = 0

    for row in aggregated_rows:
        _, created = WBSalesSnapshot.objects.update_or_create(
            user=user,
            nm_id=row["nm_id"],
            sale_date=row["sale_date"],
            defaults={
                "supplier_article": row["supplier_article"],
                "revenue": row["revenue"],
                "returns": row["returns"],
                "sales_count": row["sales_count"],
                "returns_count": row["returns_count"],
            },
        )
        if created:
            created_count += 1
        else:
            updated_count += 1

    return created_count, updated_count


# ============ АГРЕГАЦИЯ И СОХРАНЕНИЕ ЗАКАЗОВ ============


def aggregate_orders_by_article(orders, order_date):
    """
    Из списка сырых заказов WB делает список словарей,
    сгруппированных по артикулу за ОДНУ дату.
    Аналог aggregate_sales_by_article, но для заказов.
    """
    from decimal import Decimal
    from collections import defaultdict

    grouped = defaultdict(
        lambda: {
            "nm_id": None,
            "supplier_article": "",
            "orders_count": 0,
            "canceled_count": 0,
            "total_price": Decimal("0"),
        }
    )

    for row in orders or []:
        nm_id = row.get("nmId")
        if not nm_id:
            continue

        cell = grouped[nm_id]
        cell["nm_id"] = nm_id
        cell["supplier_article"] = row.get("supplierArticle", cell["supplier_article"])

        cell["orders_count"] += 1
        if row.get("isCancel"):
            cell["canceled_count"] += 1

        price = row.get("priceWithDisc") or row.get("totalPrice") or 0
        cell["total_price"] += Decimal(str(price))

    result = []
    for cell in grouped.values():
        cell["order_date"] = order_date
        result.append(cell)
    return result


def save_orders_snapshot(user, aggregated_rows):
    """
    Сохраняет агрегированные заказы в базу.
    Если за этот день по этому артикулу уже есть строка — обновляет её.
    Иначе — создаёт новую.
    Возвращает (сколько создано, сколько обновлено).
    """
    from ..models import WBOrdersSnapshot

    created_count = 0
    updated_count = 0

    for row in aggregated_rows:
        _, created = WBOrdersSnapshot.objects.update_or_create(
            user=user,
            nm_id=row["nm_id"],
            order_date=row["order_date"],
            defaults={
                "supplier_article": row["supplier_article"],
                "orders_count": row["orders_count"],
                "canceled_count": row["canceled_count"],
                "total_price": row["total_price"],
            },
        )
        if created:
            created_count += 1
        else:
            updated_count += 1

    return created_count, updated_count


# ============ АГРЕГАЦИЯ И СОХРАНЕНИЕ ВОРОНКИ ============


def aggregate_funnel_by_article(products, report_date):
    """
    Из ответа WB (список товаров с метриками воронки) делает список словарей,
    сгруппированных по артикулу за ОДНУ дату.
    """
    from decimal import Decimal

    result = []

    for item in products or []:
        product = item.get("product") or {}
        stat = item.get("statistic") or {}
        selected = stat.get("selected") or {}

        nm_id = product.get("nmId")
        if not nm_id:
            continue

        conversions = selected.get("conversions") or {}

        stocks = product.get("stocks") or {}

        result.append(
            {
                "nm_id": nm_id,
                "supplier_article": product.get("vendorCode")
                or product.get("title")
                or "",
                "brand_name": product.get("brandName") or "",
                "subject_name": product.get("subjectName") or "",
                "open_count": selected.get("openCount") or 0,
                "cart_count": selected.get("cartCount") or 0,
                "order_count": selected.get("orderCount") or 0,
                "order_sum": Decimal(str(selected.get("orderSum") or 0)),
                "buyout_count": selected.get("buyoutCount") or 0,
                "buyout_sum": Decimal(str(selected.get("buyoutSum") or 0)),
                "cancel_count": selected.get("cancelCount") or 0,
                "cancel_sum": Decimal(str(selected.get("cancelSum") or 0)),
                "add_to_wishlist": selected.get("addToWishlist") or 0,
                "avg_price": Decimal(str(selected.get("avgPrice") or 0)),
                "share_order_percent": Decimal(
                    str(selected.get("shareOrderPercent") or 0)
                ),
                "stocks_wb": stocks.get("wb") or 0,
                "stocks_mp": stocks.get("mp") or 0,
                "stocks_balance_sum": Decimal(str(stocks.get("balanceSum") or 0)),
                "add_to_cart_percent": Decimal(
                    str(conversions.get("addToCartPercent") or 0)
                ),
                "cart_to_order_percent": Decimal(
                    str(conversions.get("cartToOrderPercent") or 0)
                ),
                "buyout_percent": Decimal(str(conversions.get("buyoutPercent") or 0)),
                "report_date": report_date,
            }
        )

    return result


def save_funnel_snapshot(user, aggregated_rows):
    """
    Сохраняет агрегированные строки воронки в базу.
    Если за этот день по этому артикулу уже есть строка — обновляет её.
    Иначе — создаёт новую.
    Возвращает (сколько создано, сколько обновлено).
    """
    from ..models import WBFunnelSnapshot

    created_count = 0
    updated_count = 0

    for row in aggregated_rows:
        _, created = WBFunnelSnapshot.objects.update_or_create(
            user=user,
            nm_id=row["nm_id"],
            report_date=row["report_date"],
            defaults={
                "supplier_article": row["supplier_article"],
                "brand_name": row["brand_name"],
                "subject_name": row["subject_name"],
                "open_count": row["open_count"],
                "cart_count": row["cart_count"],
                "order_count": row["order_count"],
                "order_sum": row["order_sum"],
                "buyout_count": row["buyout_count"],
                "buyout_sum": row["buyout_sum"],
                "cancel_count": row["cancel_count"],
                "cancel_sum": row["cancel_sum"],
                "add_to_wishlist": row["add_to_wishlist"],
                "avg_price": row["avg_price"],
                "share_order_percent": row["share_order_percent"],
                "stocks_wb": row["stocks_wb"],
                "stocks_mp": row["stocks_mp"],
                "stocks_balance_sum": row["stocks_balance_sum"],
                "add_to_cart_percent": row["add_to_cart_percent"],
                "cart_to_order_percent": row["cart_to_order_percent"],
                "buyout_percent": row["buyout_percent"],
            },
        )
        if created:
            created_count += 1
        else:
            updated_count += 1

    return created_count, updated_count
