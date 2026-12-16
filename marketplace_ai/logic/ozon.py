import json
import requests
from openai import OpenAI

# ============ НАСТРОЙКИ ============
# Данные для доступа к Ozon Seller API
OZON_CLIENT_ID = "ваш_client_id"
OZON_API_KEY = "ваш_api_key"

# Ключ AITUNNEL (тот же, что и для WB)
AITUNNEL_API_KEY = "sk-aitunnel-ваш_ключ"
AITUNNEL_BASE_URL = "https://api.aitunnel.ru/v1"
MODEL = "gpt-oss-20b"

# Параметры запроса (пример: аналитика за период)
DATE_FROM = "2026-10-25"
DATE_TO = "2026-10-26"
# ===================================


# Учебные данные для Ozon (если API вернёт пусто или ошибку)
TRAINING_DATA_OZON = [
    {
        "dimension": {"id": "SKU-001", "name": "Юбка прямая экокожа 90 см - хаки"},
        "metrics": {"revenue": 4514.4, "ordered_units": 2, "returns": 1},
    },
    {
        "dimension": {"id": "SKU-002", "name": "Юбка карандаш джерси 70 см - черная"},
        "metrics": {"revenue": 1966.2, "ordered_units": 1, "returns": 0},
    },
]


def get_sales_data():
    """Возвращает данные о продажах из Ozon Seller API или учебные данные."""
    print("Запрос к Ozon Seller API...")

    url = "https://api-seller.ozon.ru/v1/analytics/data"
    headers = {
        "Client-Id": OZON_CLIENT_ID,
        "Api-Key": OZON_API_KEY,
        "Content-Type": "application/json",
    }
    payload = {
        "date_from": DATE_FROM,
        "date_to": DATE_TO,
        "metrics": ["revenue", "ordered_units", "returns"],
        "dimension": ["sku"],
        "limit": 1000,
        "offset": 0,
    }

    try:
        response = requests.post(url, headers=headers, json=payload, timeout=60)
        response.raise_for_status()
        data = response.json()
    except requests.exceptions.HTTPError as e:
        print(f"HTTP ошибка Ozon API: {e}")
        if e.response.status_code == 429:
            print("429 Too Many Requests. Ozon рекомендует подождать.")
        return TRAINING_DATA_OZON
    except Exception as e:
        print(f"Ошибка запроса к Ozon: {type(e).__name__}: {e}")
        return TRAINING_DATA_OZON

    # Извлекаем данные из ответа
    # Структура ответа Ozon: {"result": {"data": [...]}}
    result_data = data.get("result", {}).get("data", [])

    if not result_data:
        print("Ozon API вернул 0 записей. Используем учебные данные.")
        return TRAINING_DATA_OZON

    return result_data


def get_analysis(data):
    """Отправляет данные Ozon в AITUNNEL и возвращает текст анализа."""
    client = OpenAI(base_url=AITUNNEL_BASE_URL, api_key=AITUNNEL_API_KEY)

    data_str = json.dumps(data, ensure_ascii=False, indent=2)

    prompt = f"""Ты — аналитик продаж на Ozon. Проанализируй данные.

Данные (JSON):
{data_str}

Сделай следующее:
1. Общая выручка (сумма revenue по всем SKU).
2. Общее количество заказанных единиц (сумма ordered_units).
3. Общее количество возвратов (сумма returns).
4. Топ-1 SKU по выручке.
5. Краткий вывод: какая ситуация с продажами и возвратами.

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
