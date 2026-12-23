from django.contrib.auth.decorators import login_required
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib import messages
from django_ratelimit.decorators import ratelimit
from .logic.wb import (
    get_sales_data,
    get_orders_data,
    get_stocks_data,
    get_incomes_data,
    get_funnel_data,
    get_analysis,
    allow_wb_requests,
    disallow_wb_requests,
    aggregate_sales_by_article,
    save_sales_snapshot,
    aggregate_orders_by_article,
    save_orders_snapshot,
    aggregate_funnel_by_article,
    save_funnel_snapshot,
)
from .models import UserMarketplaceSettings, WBPriceReference, WBPriceCheckResult
from .forms import (
    UserMarketplaceSettingsForm,
    AnalysisSettingsForm,
    WBPriceReferenceForm,
)


@login_required
def marketplace_settings_view(request):
    """Страница настройки токенов WB и AITUNNEL для текущего пользователя."""
    settings_obj, _ = UserMarketplaceSettings.objects.get_or_create(user=request.user)

    if request.method == "POST":
        form = UserMarketplaceSettingsForm(request.POST, instance=settings_obj)
        if form.is_valid():
            form.save()
            messages.success(request, "✅ Токены сохранены.")
            return redirect("marketplace_ai:wb_analysis")
        else:
            messages.error(request, "❌ Проверьте правильность заполнения формы.")
    else:
        form = UserMarketplaceSettingsForm(instance=settings_obj)

    return render(
        request,
        "marketplace_ai/settings.html",
        {"form": form, "settings_obj": settings_obj},
    )


@login_required
@ratelimit(key="user", rate="1/m", block=True, method="POST")
def wb_analysis_view(request):
    settings_obj, _ = UserMarketplaceSettings.objects.get_or_create(user=request.user)

    if not settings_obj.wb_api_token:
        messages.warning(request, "Настройте API-токен Wildberries в профиле.")
        return redirect("marketplace_ai:settings")
    if not settings_obj.aitunnel_api_key:
        messages.warning(request, "Настройте ключ AITUNNEL в профиле.")
        return redirect("marketplace_ai:settings")

    form = AnalysisSettingsForm()
    sales = None
    aggregated = None
    analysis_text = None
    data_type = None
    with_analysis = True

    if request.method == "POST":
        form = AnalysisSettingsForm(request.POST)
        if form.is_valid():
            report_date = form.cleaned_data["report_date"]
            data_type = form.cleaned_data["data_type"]
            nm_id = form.cleaned_data.get("nm_id")
            with_analysis = form.cleaned_data.get("with_analysis", True)

            # Жёсткая защита: разрешаем запросы к WB только здесь
            allow_wb_requests()
            try:
                if data_type == "sales":
                    sales = get_sales_data(
                        settings_obj.wb_api_token,
                        date_from=report_date,
                        date_to=report_date,
                        nm_id=nm_id,
                    )
                elif data_type == "orders":
                    sales = get_orders_data(
                        settings_obj.wb_api_token,
                        date_from=report_date,
                        date_to=report_date,
                        nm_id=nm_id,
                    )
                elif data_type == "stocks":
                    sales = get_stocks_data(
                        settings_obj.wb_api_token,
                        date_from=report_date,
                        nm_id=nm_id,
                    )
                elif data_type == "incomes":
                    sales = get_incomes_data(
                        settings_obj.wb_api_token,
                        date_from=report_date,
                        nm_id=nm_id,
                    )
                elif data_type == "funnel":
                    sales = get_funnel_data(
                        settings_obj.wb_api_token,
                        date_from=report_date,
                        date_to=report_date,
                        nm_id=nm_id,
                    )
            finally:
                disallow_wb_requests()

            # Агрегация и сохранение в базу — пока только для продаж
            if data_type == "sales" and sales:
                aggregated = aggregate_sales_by_article(sales, report_date)
                created, updated = save_sales_snapshot(request.user, aggregated)
                messages.success(
                    request,
                    f"💾 Сохранено в историю: новых {created}, обновлено {updated}.",
                )
            elif data_type == "orders" and sales:
                aggregated = aggregate_orders_by_article(sales, report_date)
                created, updated = save_orders_snapshot(request.user, aggregated)
                messages.success(
                    request,
                    f"💾 Заказы сохранены в историю: новых {created}, обновлено {updated}.",
                )
            elif data_type == "funnel" and sales:
                aggregated = aggregate_funnel_by_article(sales, report_date)
                created, updated = save_funnel_snapshot(request.user, aggregated)
                messages.success(
                    request,
                    f"💾 Воронка сохранена в историю: новых {created}, обновлено {updated}.",
                )

            # Отладка: посмотреть поля в не-продажах
            if sales and data_type != "sales":
                print(f"Пример записи ({data_type}): {sales[0]}")

            if sales is not None and with_analysis:
                # Для продаж — отправляем в GPT уже агрегированные данные
                if data_type == "sales":
                    data_for_ai = aggregated or aggregate_sales_by_article(
                        sales, report_date
                    )
                elif data_type == "orders":
                    data_for_ai = aggregated or aggregate_orders_by_article(
                        sales, report_date
                    )
                elif data_type == "funnel":
                    data_for_ai = aggregated or aggregate_funnel_by_article(
                        sales, report_date
                    )
                else:
                    data_for_ai = sales

                analysis_text = get_analysis(
                    data_for_ai,
                    settings_obj.aitunnel_api_key,
                    data_type=data_type,
                )

            # Сохраняем результаты в сессии и делаем redirect (POST → GET)
            request.session["wb_result"] = {
                "sales": _clean_for_json(sales),
                "aggregated": _clean_for_json(aggregated),
                "analysis_text": analysis_text,
                "data_type": data_type,
                "with_analysis": with_analysis,
            }
            return redirect("marketplace_ai:wb_analysis")

    else:
        # GET: читаем результаты из сессии (если есть)
        result = request.session.get("wb_result")
        if result:
            sales = result.get("sales")
            aggregated = result.get("aggregated")  # <-- ДОБАВИЛИ
            analysis_text = result.get("analysis_text")
            data_type = result.get("data_type")
            with_analysis = result.get("with_analysis", True)

    context = {
        "form": form,
        "sales": sales,
        "aggregated": aggregated,
        "analysis_text": analysis_text,
        "marketplace": "Wildberries",
        "has_result": sales is not None,
        "data_type": data_type,
        "with_analysis": with_analysis,
    }

    # Метрики считаем только для продаж
    if sales and data_type == "sales":
        total_revenue = sum(
            s.get("forPay", 0)
            for s in sales
            if isinstance(s, dict) and str(s.get("saleID", "")).startswith("S")
        )
        total_returns = sum(
            s.get("forPay", 0)
            for s in sales
            if isinstance(s, dict) and str(s.get("saleID", "")).startswith("R")
        )
        total_rows = len(sales)
        returns_count = sum(
            1
            for s in sales
            if isinstance(s, dict) and str(s.get("saleID", "")).startswith("R")
        )
        # НОВОЕ: сколько всего продаж в штуках
        sales_count = sum(
            1
            for s in sales
            if isinstance(s, dict) and str(s.get("saleID", "")).startswith("S")
        )
        # НОВОЕ: чистые продажи = продажи − возвраты (в штуках)
        net_sales_count = sales_count - returns_count

        return_rate = (returns_count / total_rows * 100) if total_rows else 0

        context.update(
            {
                "total_revenue": round(total_revenue, 2),
                "total_returns": round(total_returns, 2),
                "return_rate": round(return_rate, 1),
                "net_sales_count": net_sales_count,  # <-- ДОБАВИЛИ
            }
        )
    # Метрики для заказов
    elif sales and data_type == "orders":
        total_orders = len(sales)
        canceled_count = sum(
            1 for o in sales if isinstance(o, dict) and o.get("isCancel")
        )
        orders_count = total_orders - canceled_count
        total_sum = sum(
            float(o.get("priceWithDisc") or o.get("totalPrice") or 0)
            for o in sales
            if isinstance(o, dict)
        )
        cancel_rate = (canceled_count / total_orders * 100) if total_orders else 0

        context.update(
            {
                "total_orders": total_orders,
                "orders_count": orders_count,
                "canceled_count": canceled_count,
                "total_sum": round(total_sum, 2),
                "cancel_rate": round(cancel_rate, 1),
            }
        )
    # Метрики для воронки (используем сырые данные WB: openCount и т.д.)
    elif sales and data_type == "funnel":
        total_open = 0
        total_cart = 0
        total_orders = 0
        total_buyout = 0
        total_order_sum = 0.0

        for item in sales:
            if not isinstance(item, dict):
                continue
            stat = (item.get("statistic") or {}).get("selected") or {}
            total_open += int(stat.get("openCount") or 0)
            total_cart += int(stat.get("cartCount") or 0)
            total_orders += int(stat.get("orderCount") or 0)
            total_buyout += int(stat.get("buyoutCount") or 0)
            total_order_sum += float(stat.get("orderSum") or 0)

        # Конверсия из перехода в заказ, %
        conversion_to_order = (total_orders / total_open * 100) if total_open else 0
        # Средний чек
        avg_order_price = (total_order_sum / total_orders) if total_orders else 0

        context.update(
            {
                "total_open": total_open,
                "total_cart": total_cart,
                "total_orders": total_orders,
                "total_buyout": total_buyout,
                "total_order_sum": round(total_order_sum, 2),
                "conversion_to_order": round(conversion_to_order, 1),
                "avg_order_price": round(avg_order_price, 2),
            }
        )

    return render(request, "marketplace_ai/analysis.html", context)


@login_required
def wb_new_analysis_view(request):
    """Очищает сохранённые результаты и возвращает к форме."""
    request.session.pop("wb_result", None)
    return redirect("marketplace_ai:wb_analysis")


@login_required
def wb_trends_view(request):
    """Страница трендов: два графика по сохранённым данным."""
    from .models import WBSalesSnapshot
    from collections import defaultdict

    snapshots = WBSalesSnapshot.objects.filter(user=request.user).order_by("sale_date")

    if not snapshots.exists():
        return render(
            request,
            "marketplace_ai/trends.html",
            {"has_data": False},
        )

    # Собираем данные для графиков
    dates_set = set()
    article_names = {}  # nm_id -> название
    by_article = defaultdict(lambda: defaultdict(int))  # nm_id -> {date: net_count}
    by_date = defaultdict(int)  # date -> net_count (по всем артикулам)

    # Какие метрики можно показать
    METRIC_MAP = {
        "revenue": ("revenue", "Выручка, ₽"),
        "returns": ("returns", "Возвраты, ₽"),
        "sales_count": ("sales_count", "Продаж, шт."),
        "returns_count": ("returns_count", "Возвратов, шт."),
    }

    metric = request.GET.get("metric") or "sales_count"
    if metric not in METRIC_MAP:
        metric = "sales_count"

    metric_field, metric_label = METRIC_MAP[metric]

    for s in snapshots:
        d = s.sale_date
        net = getattr(s, metric_field) or 0

        dates_set.add(d)
        article_names[s.nm_id] = s.supplier_article or str(s.nm_id)

        by_article[s.nm_id][d] += net
        by_date[d] += net

    # Сортируем даты по возрастанию
    dates = sorted(dates_set)
    date_labels = [d.strftime("%d.%m") for d in dates]

    # График 1: общие продажи по дням (столбики)
    total_by_date = [by_date[d] for d in dates]

    # График 2: продажи по артикулам (линии)
    palette = [
        "#667eea",
        "#f56565",
        "#48bb78",
        "#ed8936",
        "#4299e1",
        "#9f7aea",
        "#38b2ac",
        "#e53e3e",
        "#d69e2e",
        "#805ad5",
    ]

    datasets = []
    for i, (nm_id, per_date) in enumerate(by_article.items()):
        article_name = article_names.get(nm_id, str(nm_id))
        short_name = article_name[:60] + "…" if len(article_name) > 60 else article_name
        datasets.append(
            {
                "label": short_name,
                "data": [per_date.get(d, 0) for d in dates],
                "borderColor": palette[i % len(palette)],
                "backgroundColor": palette[i % len(palette)],
                "tension": 0,
            }
        )

    # Список артикулов для чекбоксов
    all_articles = []
    for nm_id, article_name in article_names.items():
        all_articles.append(
            {
                "nm_id": nm_id,
                "name": article_name,
                "short_name": (
                    article_name[:60] + "…" if len(article_name) > 60 else article_name
                ),
            }
        )
    all_articles.sort(key=lambda x: x["name"])

    context = {
        "has_data": True,
        "date_labels": date_labels,
        "total_by_date": total_by_date,
        "datasets": datasets,
        "all_articles": all_articles,
        "period_from": dates[0].strftime("%d.%m.%Y"),
        "period_to": dates[-1].strftime("%d.%m.%Y"),
        "articles_count": len(by_article),
        "dates_count": len(dates),
        "metric": metric,
        "metric_label": metric_label,
        "metric_choices": [
            {"value": k, "label": v[1], "selected": k == metric}
            for k, v in METRIC_MAP.items()
        ],
    }
    return render(request, "marketplace_ai/trends.html", context)


@login_required
def wb_orders_trends_view(request):
    """Страница трендов заказов: два графика по сохранённым данным."""
    from .models import WBOrdersSnapshot
    from collections import defaultdict

    snapshots = WBOrdersSnapshot.objects.filter(user=request.user).order_by(
        "order_date"
    )

    if not snapshots.exists():
        return render(
            request,
            "marketplace_ai/orders_trends.html",
            {"has_data": False},
        )

    dates_set = set()
    article_names = {}
    by_article = defaultdict(lambda: defaultdict(int))
    by_date = defaultdict(int)

    for s in snapshots:
        d = s.order_date
        net = (s.orders_count or 0) - (s.canceled_count or 0)

        dates_set.add(d)
        article_names[s.nm_id] = s.supplier_article or str(s.nm_id)

        by_article[s.nm_id][d] += net
        by_date[d] += net

    dates = sorted(dates_set)
    date_labels = [d.strftime("%d.%m") for d in dates]
    total_by_date = [by_date[d] for d in dates]

    palette = [
        "#667eea",
        "#f56565",
        "#48bb78",
        "#ed8936",
        "#4299e1",
        "#9f7aea",
        "#38b2ac",
        "#e53e3e",
        "#d69e2e",
        "#805ad5",
    ]

    datasets = []
    for i, (nm_id, per_date) in enumerate(by_article.items()):
        article_name = article_names.get(nm_id, str(nm_id))
        short_name = article_name[:60] + "…" if len(article_name) > 60 else article_name
        datasets.append(
            {
                "label": short_name,
                "data": [per_date.get(d, 0) for d in dates],
                "borderColor": palette[i % len(palette)],
                "backgroundColor": palette[i % len(palette)],
                "tension": 0,
            }
        )

    all_articles = []
    for nm_id, article_name in article_names.items():
        all_articles.append(
            {
                "nm_id": nm_id,
                "name": article_name,
                "short_name": (
                    article_name[:60] + "…" if len(article_name) > 60 else article_name
                ),
            }
        )
    all_articles.sort(key=lambda x: x["name"])

    context = {
        "has_data": True,
        "date_labels": date_labels,
        "total_by_date": total_by_date,
        "datasets": datasets,
        "all_articles": all_articles,
        "period_from": dates[0].strftime("%d.%m.%Y"),
        "period_to": dates[-1].strftime("%d.%m.%Y"),
        "articles_count": len(by_article),
        "dates_count": len(dates),
    }
    return render(request, "marketplace_ai/orders_trends.html", context)


@login_required
def wb_funnel_trends_view(request):
    """Страница трендов воронки: два графика по сохранённым данным."""
    from .models import WBFunnelSnapshot
    from collections import defaultdict

    # Какие метрики можно показать
    METRIC_MAP = {
        "open_count": ("open_count", "Переходы"),
        "cart_count": ("cart_count", "В корзину"),
        "order_count": ("order_count", "Заказы"),
        "buyout_count": ("buyout_count", "Выкупы"),
        "cancel_count": ("cancel_count", "Отмены"),
        "add_to_wishlist": ("add_to_wishlist", "В отложенные"),
    }

    # Что выбрал пользователь (по умолчанию — заказы)
    metric = request.GET.get("metric") or "order_count"
    if metric not in METRIC_MAP:
        metric = "order_count"

    metric_field, metric_label = METRIC_MAP[metric]

    metric_choices = [
        {"value": k, "label": v[1], "selected": k == metric}
        for k, v in METRIC_MAP.items()
    ]

    snapshots = WBFunnelSnapshot.objects.filter(user=request.user).order_by(
        "report_date"
    )

    if not snapshots.exists():
        return render(
            request,
            "marketplace_ai/funnel_trends.html",
            {
                "has_data": False,
                "metric": metric,
                "metric_label": metric_label,
                "metric_choices": metric_choices,
            },
        )

    dates_set = set()
    article_names = {}
    by_article = defaultdict(lambda: defaultdict(int))
    by_date = defaultdict(int)

    for s in snapshots:
        d = s.report_date
        net = getattr(s, metric_field) or 0

        dates_set.add(d)
        article_names[s.nm_id] = s.supplier_article or str(s.nm_id)

        by_article[s.nm_id][d] += net
        by_date[d] += net

    dates = sorted(dates_set)
    date_labels = [d.strftime("%d.%m") for d in dates]
    total_by_date = [by_date[d] for d in dates]

    palette = [
        "#667eea",
        "#f56565",
        "#48bb78",
        "#ed8936",
        "#4299e1",
        "#9f7aea",
        "#38b2ac",
        "#e53e3e",
        "#d69e2e",
        "#805ad5",
    ]

    datasets = []
    for i, (nm_id, per_date) in enumerate(by_article.items()):
        article_name = article_names.get(nm_id, str(nm_id))
        short_name = article_name[:60] + "…" if len(article_name) > 60 else article_name
        datasets.append(
            {
                "label": short_name,
                "data": [per_date.get(d, 0) for d in dates],
                "borderColor": palette[i % len(palette)],
                "backgroundColor": palette[i % len(palette)],
                "tension": 0,
            }
        )

    all_articles = []
    for nm_id, article_name in article_names.items():
        all_articles.append(
            {
                "nm_id": nm_id,
                "name": article_name,
                "short_name": (
                    article_name[:60] + "…" if len(article_name) > 60 else article_name
                ),
            }
        )
    all_articles.sort(key=lambda x: x["name"])

    context = {
        "has_data": True,
        "date_labels": date_labels,
        "total_by_date": total_by_date,
        "datasets": datasets,
        "all_articles": all_articles,
        "period_from": dates[0].strftime("%d.%m.%Y"),
        "period_to": dates[-1].strftime("%d.%m.%Y"),
        "articles_count": len(by_article),
        "dates_count": len(dates),
        "metric": metric,
        "metric_label": metric_label,
        "metric_choices": metric_choices,
    }
    return render(request, "marketplace_ai/funnel_trends.html", context)


def _clean_for_json(obj):
    """Превращает Decimal/date в JSON-совместимые типы (рекурсивно)."""
    from decimal import Decimal
    from datetime import date, datetime

    if isinstance(obj, dict):
        return {k: _clean_for_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [_clean_for_json(v) for v in obj]
    if isinstance(obj, Decimal):
        return float(obj)
    if isinstance(obj, (date, datetime)):
        return obj.isoformat()
    return obj


def ratelimited_error(request, exception):
    from django_ratelimit.core import get_usage

    # Спрашиваем у библиотеки, сколько осталось ждать
    usage = get_usage(
        request,
        group="marketplace_ai.views.wb_analysis_view",  # группа = имя вьюхи
        key="user",
        rate="1/m",
        method="POST",
        increment=False,  # не увеличиваем счётчик, просто смотрим
    )

    time_left = usage.get("time_left", 60) if usage else 60

    return render(
        request,
        "marketplace_ai/ratelimited.html",
        {"time_left": time_left},
        status=429,
    )


@login_required
def wb_delete_data_view(request):
    """Удаляет данные WBSalesSnapshot за выбранный период для текущего пользователя."""
    from .models import WBSalesSnapshot
    from .forms import DeleteDataForm
    from datetime import date

    deleted_count = None

    if request.method == "POST":
        form = DeleteDataForm(request.POST)
        if form.is_valid():
            date_from = form.cleaned_data["date_from"]
            date_to = form.cleaned_data["date_to"]

            if date_from > date_to:
                messages.error(request, "❌ «Дата с» не может быть позже «Дата по».")
            else:
                qs = WBSalesSnapshot.objects.filter(
                    user=request.user,
                    sale_date__gte=date_from,
                    sale_date__lte=date_to,
                )
                deleted_count = qs.count()
                qs.delete()
                messages.success(
                    request,
                    f"🗑️ Удалено записей: {deleted_count} "
                    f"(с {date_from.strftime('%d.%m.%Y')} по {date_to.strftime('%d.%m.%Y')}).",
                )
                return redirect("marketplace_ai:wb_trends")
    else:
        # По умолчанию — сегодняшняя дата в оба поля
        today = date.today()
        form = DeleteDataForm(initial={"date_from": today, "date_to": today})

    return render(
        request,
        "marketplace_ai/delete_data.html",
        {"form": form, "deleted_count": deleted_count},
    )


@login_required
def wb_price_references_view(request):
    """Страница управления эталонными ценами."""

    if request.method == "POST":
        form = WBPriceReferenceForm(request.POST)
        if form.is_valid():
            ref = form.save(commit=False)
            ref.user = request.user
            ref.save()
            messages.success(
                request,
                f"Эталонная цена для {ref.nm_id} сохранена: {ref.target_price} ₽",
            )
            return redirect("marketplace_ai:wb_price_references")
    else:
        form = WBPriceReferenceForm()

    references = WBPriceReference.objects.filter(user=request.user).order_by("nm_id")

    return render(
        request,
        "marketplace_ai/price_references.html",
        {
            "form": form,
            "references": references,
        },
    )


@login_required
def wb_price_reference_delete_view(request, pk):
    """Удалить эталонную цену."""
    ref = get_object_or_404(WBPriceReference, pk=pk, user=request.user)
    nm_id = ref.nm_id
    ref.delete()
    messages.success(request, f"Эталонная цена для {nm_id} удалена")
    return redirect("marketplace_ai:wb_price_references")


@login_required
def wb_pricer_home_view(request):
    """Главная страница модуля управления ценами WB."""
    settings_obj, _ = UserMarketplaceSettings.objects.get_or_create(user=request.user)

    references_count = WBPriceReference.objects.filter(user=request.user).count()
    last_check = WBPriceCheckResult.objects.filter(user=request.user).first()

    return render(
        request,
        "marketplace_ai/pricer_home.html",
        {
            "references_count": references_count,
            "has_write_token": bool(settings_obj.wb_write_token),
            "sandbox": settings_obj.wb_sandbox,
            "last_check": last_check,
        },
    )


from io import StringIO
from django.core.management import call_command


@login_required
def wb_pricer_sync_view(request):
    """Запускает sync_wb_prices и показывает результат на странице."""
    if request.method != "POST":
        return redirect("marketplace_ai:wb_pricer_home")

    output = StringIO()
    error = None

    try:
        call_command(
            "sync_wb_prices",
            user=request.user.username,
            stdout=output,
            stderr=output,
            no_color=True,
        )
    except Exception as e:
        error = f"{type(e).__name__}: {e}"

    result_text = output.getvalue()

    return render(
        request,
        "marketplace_ai/pricer_sync_result.html",
        {
            "output": result_text,
            "error": error,
        },
    )


@login_required
def wb_price_reference_edit_view(request, pk):
    """Редактирование эталонной цены."""
    ref = get_object_or_404(WBPriceReference, pk=pk, user=request.user)

    if request.method == "POST":
        form = WBPriceReferenceForm(request.POST, instance=ref)
        if form.is_valid():
            form.save()
            messages.success(
                request,
                f"Эталонная цена для {ref.nm_id} обновлена: {ref.target_price} ₽",
            )
            return redirect("marketplace_ai:wb_price_references")
    else:
        form = WBPriceReferenceForm(instance=ref)

    return render(
        request,
        "marketplace_ai/price_reference_edit.html",
        {
            "form": form,
            "ref": ref,
        },
    )


@login_required
def wb_pricer_check_view(request):
    """Запускает check_wb_prices и показывает результат (только чтение)."""
    if request.method != "POST":
        return redirect("marketplace_ai:wb_pricer_home")

    output = StringIO()
    error = None

    try:
        call_command(
            "check_wb_prices",
            user=request.user.username,
            stdout=output,
            stderr=output,
            no_color=True,
        )
    except Exception as e:
        error = f"{type(e).__name__}: {e}"

    result_text = output.getvalue()

    return render(
        request,
        "marketplace_ai/pricer_sync_result.html",
        {
            "output": result_text,
            "error": error,
            "title": "Результат проверки цен",
        },
    )
